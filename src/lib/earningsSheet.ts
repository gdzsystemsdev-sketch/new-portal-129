/* Earnings Day store — local-only data layer matching the exact A–W column
   layout of Mini_Cookies_2026_2027_Single_Sheet.xlsx. One row per
   (model_name, earning_date) with per-platform USD/Tokens cells, derived
   totals, split columns and a streaming_day_worked flag. Persisted in the
   shared snapshot store (earnings_day_rows table in minicookies_snapshot,
   baselined by src/data/projectSnapshot.json) so it exports/imports with
   projectSnapshot.json. Upserts are keyed on (model_name, earning_date), so
   overlapping CSV uploads REPLACE the existing day row in place instead of
   doubling totals. Zero Supabase, zero network.

   Column map (A–W):
   A Date · B Model · C Row Type ('Day') · D/E Stripchat USD/Tokens ·
   F/G Chaturbate USD/Tokens · H/I MyFreeCams USD/Tokens · J WhatsApp ·
   K Telegram · L Snapchat · M Viber · N OnlyFans · O Total Streaming (USD) ·
   P Total Tokens · Q Total Off-Platform (USD) · R Total Subscription (USD) ·
   S Sub Agency Split (USD) · T Sub Model Split (USD) · U Total Gross (USD) ·
   V Agency Split (USD) · W Net Model Payout (USD) · flag streaming_day_worked
   · updated_at.

   Derived-column rules (recomputed on every write):
   - O total_streaming_usd   = D + F + H
   - P total_tokens          = E + G + I
   - Q total_off_platform_usd= J + K + L + M
   - R total_subscription_usd= N
   - S sub_agency_split_usd  = stored input (agency share of subscription)
   - T sub_model_split_usd   = stored value when provided, else R - S
   - U total_gross_usd       = stored value when provided, else O + Q + R
   - V agency_split_usd      = stored input (agency share of everything)
   - W net_model_payout_usd  = stored value when provided, else U - V
   - streaming_day_worked    = O > 0 */

import { readTable, writeTable } from '@/lib/snapshotStore';
import { safeObj, safeTrim } from '@/lib/strings';

export const EARNINGS_DAY_TABLE = 'earnings_day_rows';

/** Row Type column — every row in this store is a Day row. */
export const EARNINGS_ROW_TYPE = 'Day' as const;

export interface EarningsDayRow {
  /* A */ earning_date: string; // ISO yyyy-mm-dd (display dd/mm/yyyy)
  /* B */ model_name: string;
  /* C */ row_type: typeof EARNINGS_ROW_TYPE;
  /* D */ stripchat_usd: number;
  /* E */ stripchat_tokens: number;
  /* F */ chaturbate_usd: number;
  /* G */ chaturbate_tokens: number;
  /* H */ myfreecams_usd: number;
  /* I */ myfreecams_tokens: number;
  /* J */ whatsapp_usd: number;
  /* K */ telegram_usd: number;
  /* L */ snapchat_usd: number;
  /* M */ viber_usd: number;
  /* N */ onlyfans_usd: number;
  /* O */ total_streaming_usd: number;
  /* P */ total_tokens: number;
  /* Q */ total_off_platform_usd: number;
  /* R */ total_subscription_usd: number;
  /* S */ sub_agency_split_usd: number;
  /* T */ sub_model_split_usd: number;
  /* U */ total_gross_usd: number;
  /* V */ agency_split_usd: number;
  /* W */ net_model_payout_usd: number;
  streaming_day_worked: boolean;
  updated_at: string;
}

/* Write input: platform cells + split inputs; totals may be passed for
   round-tripping exact spreadsheet values and are kept when provided. */
export type EarningsDayInput = Partial<
  Omit<EarningsDayRow, 'earning_date' | 'model_name' | 'row_type' | 'updated_at'>
> & {
  earning_date: string;
  model_name: string;
};

const round2 = (value: number): number => Math.round(value * 100) / 100;

function num(value: unknown): number {
  const parsed = typeof value === 'number' ? value : Number(value);
  return Number.isFinite(parsed) && parsed !== 0 ? parsed : 0;
}

export function dayKeyOf(modelName: string, earningDate: string): string {
  return safeTrim(modelName).toLowerCase() + '\u0000' + safeTrim(earningDate);
}

/* Recomputes every derived column from the platform cells (honoring
   explicitly provided totals so exact spreadsheet values survive). */
export function recomputeDayRowTotals(row: EarningsDayRow): EarningsDayRow {
  const totalStreaming = round2(row.stripchat_usd + row.chaturbate_usd + row.myfreecams_usd);
  const totalTokens = row.stripchat_tokens + row.chaturbate_tokens + row.myfreecams_tokens;
  const totalOffPlatform = round2(row.whatsapp_usd + row.telegram_usd + row.snapchat_usd + row.viber_usd);
  const totalSubscription = round2(row.onlyfans_usd);
  const subAgency = round2(row.sub_agency_split_usd);
  const subModel = round2(row.sub_model_split_usd || totalSubscription - subAgency);
  const totalGross = round2(row.total_gross_usd || totalStreaming + totalOffPlatform + totalSubscription);
  const netPayout = round2(row.net_model_payout_usd || totalGross - round2(row.agency_split_usd));
  return {
    ...row,
    total_streaming_usd: totalStreaming,
    total_tokens: totalTokens,
    total_off_platform_usd: totalOffPlatform,
    total_subscription_usd: totalSubscription,
    sub_agency_split_usd: subAgency,
    sub_model_split_usd: subModel,
    total_gross_usd: totalGross,
    net_model_payout_usd: netPayout,
    streaming_day_worked: totalStreaming > 0,
  };
}

function normalizeDayRow(raw: unknown): EarningsDayRow | null {
  const source = safeObj(raw);
  const earningDate = safeTrim(source.earning_date);
  const modelName = safeTrim(source.model_name);
  if (!/^\d{4}-\d{2}-\d{2}$/.test(earningDate) || !modelName) return null;
  const base: EarningsDayRow = {
    earning_date: earningDate,
    model_name: modelName,
    row_type: EARNINGS_ROW_TYPE,
    stripchat_usd: num(source.stripchat_usd),
    stripchat_tokens: num(source.stripchat_tokens),
    chaturbate_usd: num(source.chaturbate_usd),
    chaturbate_tokens: num(source.chaturbate_tokens),
    myfreecams_usd: num(source.myfreecams_usd),
    myfreecams_tokens: num(source.myfreecams_tokens),
    whatsapp_usd: num(source.whatsapp_usd),
    telegram_usd: num(source.telegram_usd),
    snapchat_usd: num(source.snapchat_usd),
    viber_usd: num(source.viber_usd),
    onlyfans_usd: num(source.onlyfans_usd),
    total_streaming_usd: 0,
    total_tokens: 0,
    total_off_platform_usd: 0,
    total_subscription_usd: 0,
    sub_agency_split_usd: num(source.sub_agency_split_usd),
    sub_model_split_usd: num(source.sub_model_split_usd),
    total_gross_usd: num(source.total_gross_usd),
    agency_split_usd: num(source.agency_split_usd),
    net_model_payout_usd: num(source.net_model_payout_usd),
    streaming_day_worked: false,
    updated_at: safeTrim(source.updated_at),
  };
  return recomputeDayRowTotals(base);
}

/* Newest-date-first read; optional model filter (case-insensitive). */
export function loadEarningsDayRows(modelName?: string): EarningsDayRow[] {
  const target = safeTrim(modelName).toLowerCase();
  return readTable<Record<string, unknown>>(EARNINGS_DAY_TABLE)
    .map((row) => normalizeDayRow(row))
    .filter((row): row is EarningsDayRow => row !== null)
    .filter((row) => !target || row.model_name.toLowerCase() === target)
    .sort((a, b) => b.earning_date.localeCompare(a.earning_date) || a.model_name.localeCompare(b.model_name));
}

export function findEarningsDayRow(modelName: string, earningDate: string): EarningsDayRow | null {
  const key = dayKeyOf(modelName, earningDate);
  return loadEarningsDayRows().find((row) => dayKeyOf(row.model_name, row.earning_date) === key) ?? null;
}

/* Batch upsert keyed on (model_name, earning_date). An incoming row whose
   key already exists REPLACES that row in place (fresh updated_at); keys
   not yet stored are appended. One snapshot write per call. Returns the
   full persisted list (newest first). */
export function upsertEarningsDayRows(inputs: EarningsDayInput[]): EarningsDayRow[] {
  const rows = loadEarningsDayRows();
  const now = new Date().toISOString();
  for (const input of inputs) {
    const incoming = normalizeDayRow({ ...input, row_type: EARNINGS_ROW_TYPE });
    if (!incoming) continue;
    const key = dayKeyOf(incoming.model_name, incoming.earning_date);
    const index = rows.findIndex((row) => dayKeyOf(row.model_name, row.earning_date) === key);
    const stamped: EarningsDayRow = { ...incoming, updated_at: now };
    if (index >= 0) rows[index] = stamped;
    else rows.unshift(stamped);
  }
  const sorted = rows.sort(
    (a, b) => b.earning_date.localeCompare(a.earning_date) || a.model_name.localeCompare(b.model_name)
  );
  writeTable(
    EARNINGS_DAY_TABLE,
    sorted.map((row) => ({ ...row, row_type: EARNINGS_ROW_TYPE }))
  );
  return sorted;
}

export function deleteEarningsDayRow(modelName: string, earningDate: string): boolean {
  const key = dayKeyOf(modelName, earningDate);
  const rows = loadEarningsDayRows();
  const kept = rows.filter((row) => dayKeyOf(row.model_name, row.earning_date) !== key);
  if (kept.length === rows.length) return false;
  writeTable(EARNINGS_DAY_TABLE, kept.map((row) => ({ ...row, row_type: EARNINGS_ROW_TYPE })));
  return true;
}

/* Strict dd/mm/yyyy display for the A column. */
export function fmtEarningsDateDdMmYyyy(dateIso: string): string {
  const [y, m, d] = safeTrim(dateIso).split('-').map(Number);
  if (!y || !m || !d) return safeTrim(dateIso);
  return String(d).padStart(2, '0') + '/' + String(m).padStart(2, '0') + '/' + y;
}

/* ---------- CSV draft aggregation (data-layer helper) ----------
   Folds narrow per-entry drafts (the shape parseCsv produces) into A–W day
   rows BEFORE the upsert, so overlapping uploads collapse onto the same
   (model, date) key. Streaming gross/tokens land in the matching platform
   columns; any other streaming platform folds into the streaming totals.
   Off-platform entries land in WhatsApp/Telegram/Snapchat/Viber by name,
   other apps fold into the off-platform total. Subscription entries land
   in OnlyFans with their agency/model split in columns S/T. The overall
   V Agency Split is the sum of every entry's agency share. */

export interface EarningsCsvDraftLike {
  entry_date: string;
  model_name: string;
  source: string;
  platform: string;
  tokens?: number;
  gross_usd?: number;
  agency_pct?: number;
  hours?: number;
}

interface DayBucket {
  stripchat_usd: number;
  stripchat_tokens: number;
  chaturbate_usd: number;
  chaturbate_tokens: number;
  myfreecams_usd: number;
  myfreecams_tokens: number;
  whatsapp_usd: number;
  telegram_usd: number;
  snapchat_usd: number;
  viber_usd: number;
  onlyfans_usd: number;
  extraStreamingUsd: number;
  extraOffPlatformUsd: number;
  subAgency: number;
  subModel: number;
  agencySplit: number;
}

function emptyBucket(): DayBucket {
  return {
    stripchat_usd: 0, stripchat_tokens: 0,
    chaturbate_usd: 0, chaturbate_tokens: 0,
    myfreecams_usd: 0, myfreecams_tokens: 0,
    whatsapp_usd: 0, telegram_usd: 0, snapchat_usd: 0, viber_usd: 0,
    onlyfans_usd: 0,
    extraStreamingUsd: 0, extraOffPlatformUsd: 0,
    subAgency: 0, subModel: 0, agencySplit: 0,
  };
}

function matches(value: string, target: string): boolean {
  return safeTrim(value).toLowerCase() === target;
}

export function dayRowsFromCsvDrafts(drafts: EarningsCsvDraftLike[]): EarningsDayInput[] {
  const buckets = new Map<string, { modelName: string; date: string; bucket: DayBucket }>();
  for (const draft of drafts) {
    const modelName = safeTrim(draft.model_name);
    const date = safeTrim(draft.entry_date);
    if (!modelName || !/^\d{4}-\d{2}-\d{2}$/.test(date)) continue;
    const key = dayKeyOf(modelName, date);
    const entry = buckets.get(key) ?? { modelName, date, bucket: emptyBucket() };
    buckets.set(key, entry);

    const gross = num(draft.gross_usd);
    const tokens = num(draft.tokens);
    const pct = num(draft.agency_pct);
    const source = safeTrim(draft.source).toLowerCase();
    const platform = safeTrim(draft.platform).toLowerCase();

    if (source === 'streaming' || (!source && ['stripchat', 'chaturbate', 'myfreecams'].includes(platform))) {
      if (matches(platform, 'stripchat')) {
        entry.bucket.stripchat_usd += gross;
        entry.bucket.stripchat_tokens += tokens;
      } else if (matches(platform, 'chaturbate')) {
        entry.bucket.chaturbate_usd += gross;
        entry.bucket.chaturbate_tokens += tokens;
      } else if (matches(platform, 'myfreecams')) {
        entry.bucket.myfreecams_usd += gross;
        entry.bucket.myfreecams_tokens += tokens;
      } else {
        entry.bucket.extraStreamingUsd += gross;
      }
      entry.bucket.agencySplit += gross * (pct / 100);
    } else if (source === 'subscription') {
      entry.bucket.onlyfans_usd += gross;
      entry.bucket.subAgency += gross * (pct / 100);
      entry.bucket.agencySplit += gross * (pct / 100);
    } else {
      if (matches(platform, 'whatsapp')) entry.bucket.whatsapp_usd += gross;
      else if (matches(platform, 'telegram')) entry.bucket.telegram_usd += gross;
      else if (matches(platform, 'snapchat')) entry.bucket.snapchat_usd += gross;
      else if (matches(platform, 'viber')) entry.bucket.viber_usd += gross;
      else entry.bucket.extraOffPlatformUsd += gross;
      entry.bucket.agencySplit += gross * (pct / 100);
    }
  }

  const inputs: EarningsDayInput[] = [];
  for (const { modelName, date, bucket } of buckets.values()) {
    const totalStreaming = round2(bucket.stripchat_usd + bucket.chaturbate_usd + bucket.myfreecams_usd + bucket.extraStreamingUsd);
    const totalOffPlatform = round2(bucket.whatsapp_usd + bucket.telegram_usd + bucket.snapchat_usd + bucket.viber_usd + bucket.extraOffPlatformUsd);
    const totalSubscription = round2(bucket.onlyfans_usd);
    const totalGross = round2(totalStreaming + totalOffPlatform + totalSubscription);
    const agencySplit = round2(bucket.agencySplit);
    const subAgency = round2(bucket.subAgency);
    inputs.push({
      earning_date: date,
      model_name: modelName,
      stripchat_usd: round2(bucket.stripchat_usd),
      stripchat_tokens: bucket.stripchat_tokens,
      chaturbate_usd: round2(bucket.chaturbate_usd),
      chaturbate_tokens: bucket.chaturbate_tokens,
      myfreecams_usd: round2(bucket.myfreecams_usd),
      myfreecams_tokens: bucket.myfreecams_tokens,
      whatsapp_usd: round2(bucket.whatsapp_usd),
      telegram_usd: round2(bucket.telegram_usd),
      snapchat_usd: round2(bucket.snapchat_usd),
      viber_usd: round2(bucket.viber_usd),
      onlyfans_usd: totalSubscription,
      /* extraStreaming/extraOffPlatform fold into the totals (no dedicated
         column in the sheet) while total_gross keeps every dollar. */
      total_streaming_usd: totalStreaming,
      total_tokens: bucket.stripchat_tokens + bucket.chaturbate_tokens + bucket.myfreecams_tokens,
      total_off_platform_usd: totalOffPlatform,
      total_subscription_usd: totalSubscription,
      sub_agency_split_usd: subAgency,
      sub_model_split_usd: round2(totalSubscription - subAgency),
      total_gross_usd: totalGross,
      agency_split_usd: agencySplit,
      net_model_payout_usd: round2(totalGross - agencySplit),
      streaming_day_worked: totalStreaming > 0,
    });
  }
  return inputs;
}
