/* Daily Input CSV importer — parses the exact A–W column layout of
   Mini_Cookies_2026_2027_Single_Sheet.xlsx and folds each 'Day' row into
   the local earnings day store (upsert keyed on model + date).

   Rules:
   - Rows whose Row Type is not 'Day' (Week Total, Month Total, Grand Total)
     are skipped and counted, never imported.
   - Money cells are stripped of $, commas and whitespace; empty cells are 0,
     so a streaming day off keeps its 0 streaming values while off-platform
     and subscription earnings still land.
   - Splits are recomputed from the totals: Streaming 50/50, Off-Platform
     75/25, Subscription 50/50.
   - Commit upserts by (model_name, earning_date), so re-uploading the same
     day replaces in place instead of doubling totals. */

import { dayKeyOf, upsertEarningsDayRows, type EarningsDayInput } from '@/lib/earningsSheet';

export const EARNINGS_SHEET_SPLITS = {
  streamingAgencyPct: 50,
  offPlatformAgencyPct: 25,
  subscriptionAgencyPct: 50,
} as const;

export interface EarningsSheetPreview {
  isDailyInput: boolean;
  dayInputs: EarningsDayInput[];
  skippedSubtotalRows: number;
  invalidRows: number;
  error: string | null;
}

export interface EarningsSheetImportResult {
  importedCount: number;
  skippedSubtotalRows: number;
}

interface SheetHeaderMap {
  date: number;
  model: number;
  rowType: number;
  stripchatUsd: number;
  stripchatTokens: number;
  chaturbateUsd: number;
  chaturbateTokens: number;
  myfreecamsUsd: number;
  myfreecamsTokens: number;
  whatsapp: number;
  telegram: number;
  snapchat: number;
  viber: number;
  onlyfans: number;
}

const MONTHS: Record<string, number> = {
  jan: 1, feb: 2, mar: 3, apr: 4, may: 5, jun: 6,
  jul: 7, aug: 8, sep: 9, oct: 10, nov: 11, dec: 12,
};

const round2 = (value: number): number => Math.round(value * 100) / 100;

const normHeader = (h: string): string => h.trim().toLowerCase().replace(/[_\s]+/g, ' ');

/* Quote-aware CSV cell split (money values like "$1,234.50" may be quoted). */
function splitCsvLine(line: string): string[] {
  const cells: string[] = [];
  let current = '';
  let inQuotes = false;
  for (let i = 0; i < line.length; i++) {
    const ch = line[i];
    if (inQuotes) {
      if (ch === '"') {
        if (line[i + 1] === '"') {
          current += '"';
          i++;
        } else {
          inQuotes = false;
        }
      } else {
        current += ch;
      }
    } else if (ch === '"') {
      inQuotes = true;
    } else if (ch === ',') {
      cells.push(current);
      current = '';
    } else {
      current += ch;
    }
  }
  cells.push(current);
  return cells;
}

function mapSheetHeaders(headers: string[]): SheetHeaderMap | null {
  const find = (test: (h: string) => boolean): number => headers.findIndex(test);
  const map: SheetHeaderMap = {
    date: find((h) => h === 'date' || h === 'earning date' || h === 'day date'),
    model: find((h) => h === 'model' || h === 'model name' || h === 'model_name'),
    rowType: find((h) => h === 'row type' || h === 'rowtype'),
    stripchatUsd: find((h) => h.includes('stripchat') && !h.includes('token')),
    stripchatTokens: find((h) => h.includes('stripchat') && h.includes('token')),
    chaturbateUsd: find((h) => h.includes('chaturbate') && !h.includes('token')),
    chaturbateTokens: find((h) => h.includes('chaturbate') && h.includes('token')),
    myfreecamsUsd: find(
      (h) => (h.includes('myfreecams') || h.includes('my free cams') || h === 'mfc') && !h.includes('token')
    ),
    myfreecamsTokens: find(
      (h) => (h.includes('myfreecams') || h.includes('my free cams') || h === 'mfc') && h.includes('token')
    ),
    whatsapp: find((h) => h.includes('whatsapp')),
    telegram: find((h) => h.includes('telegram')),
    snapchat: find((h) => h.includes('snapchat')),
    viber: find((h) => h.includes('viber')),
    onlyfans: find((h) => h.includes('onlyfans') || h.includes('only fans')),
  };
  if (map.date < 0 || map.model < 0 || map.rowType < 0) return null;
  return map;
}

function money(value: string): number {
  const cleaned = value.replace(/[$,\s]/g, '');
  if (!cleaned || cleaned === '-') return 0;
  const parsed = Number.parseFloat(cleaned);
  return Number.isFinite(parsed) ? round2(parsed) : 0;
}

function tokenCount(value: string): number {
  const cleaned = value.replace(/[,\s]/g, '');
  if (!cleaned) return 0;
  const parsed = Number.parseFloat(cleaned);
  return Number.isFinite(parsed) && parsed > 0 ? Math.round(parsed) : 0;
}

function isoDate(value: string): string | null {
  const t = value.trim();
  if (!t) return null;
  if (/^\d{4}-\d{2}-\d{2}/.test(t)) return t.slice(0, 10);
  const dmy = t.match(/^(\d{1,2})[/. -](\d{1,2})[/. -](\d{4})$/);
  if (dmy) return dmy[3] + '-' + dmy[2].padStart(2, '0') + '-' + dmy[1].padStart(2, '0');
  const dMonY = t.match(/^(\d{1,2})[ -]([A-Za-z]{3,})[ -](\d{4})$/);
  if (dMonY) {
    const month = MONTHS[dMonY[2].slice(0, 3).toLowerCase()];
    if (month) return dMonY[3] + '-' + String(month).padStart(2, '0') + '-' + dMonY[1].padStart(2, '0');
  }
  return null;
}

/* Dry run: parses a Daily Input export without writing anything. */
export function previewEarningsSheetCsv(content: string): EarningsSheetPreview {
  const notSheet: EarningsSheetPreview = {
    isDailyInput: false,
    dayInputs: [],
    skippedSubtotalRows: 0,
    invalidRows: 0,
    error: null,
  };
  const lines = content.split(/\r?\n/).filter((line) => line.trim() !== '');
  if (lines.length < 2) return notSheet;
  const map = mapSheetHeaders(splitCsvLine(lines[0]).map(normHeader));
  if (!map) return notSheet;

  const dayInputs: EarningsDayInput[] = [];
  let skippedSubtotalRows = 0;
  let invalidRows = 0;
  for (let i = 1; i < lines.length; i++) {
    const cells = splitCsvLine(lines[i]);
    const pick = (index: number): string => (index >= 0 && index < cells.length ? cells[index].trim() : '');

    const rowType = pick(map.rowType).toLowerCase();
    if (rowType && rowType !== 'day') {
      skippedSubtotalRows++;
      continue;
    }
    const modelName = pick(map.model);
    const date = isoDate(pick(map.date));
    if (!modelName || !date) {
      invalidRows++;
      continue;
    }

    const stripchatUsd = money(pick(map.stripchatUsd));
    const chaturbateUsd = money(pick(map.chaturbateUsd));
    const myfreecamsUsd = money(pick(map.myfreecamsUsd));
    const whatsappUsd = money(pick(map.whatsapp));
    const telegramUsd = money(pick(map.telegram));
    const snapchatUsd = money(pick(map.snapchat));
    const viberUsd = money(pick(map.viber));
    const onlyfansUsd = money(pick(map.onlyfans));

    const totalStreaming = round2(stripchatUsd + chaturbateUsd + myfreecamsUsd);
    const totalTokens =
      tokenCount(pick(map.stripchatTokens)) +
      tokenCount(pick(map.chaturbateTokens)) +
      tokenCount(pick(map.myfreecamsTokens));
    const totalOffPlatform = round2(whatsappUsd + telegramUsd + snapchatUsd + viberUsd);
    const totalSubscription = round2(onlyfansUsd);
    const totalGross = round2(totalStreaming + totalOffPlatform + totalSubscription);
    const subAgency = round2((totalSubscription * EARNINGS_SHEET_SPLITS.subscriptionAgencyPct) / 100);
    const agencySplit = round2(
      (totalStreaming * EARNINGS_SHEET_SPLITS.streamingAgencyPct) / 100 +
        (totalOffPlatform * EARNINGS_SHEET_SPLITS.offPlatformAgencyPct) / 100 +
        (totalSubscription * EARNINGS_SHEET_SPLITS.subscriptionAgencyPct) / 100
    );

    dayInputs.push({
      earning_date: date,
      model_name: modelName,
      stripchat_usd: stripchatUsd,
      stripchat_tokens: tokenCount(pick(map.stripchatTokens)),
      chaturbate_usd: chaturbateUsd,
      chaturbate_tokens: tokenCount(pick(map.chaturbateTokens)),
      myfreecams_usd: myfreecamsUsd,
      myfreecams_tokens: tokenCount(pick(map.myfreecamsTokens)),
      whatsapp_usd: whatsappUsd,
      telegram_usd: telegramUsd,
      snapchat_usd: snapchatUsd,
      viber_usd: viberUsd,
      onlyfans_usd: totalSubscription,
      total_streaming_usd: totalStreaming,
      total_tokens: totalTokens,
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

  return {
    isDailyInput: true,
    dayInputs,
    skippedSubtotalRows,
    invalidRows,
    error:
      dayInputs.length === 0 && invalidRows > 0
        ? 'No readable Day rows found — check the Date and Model columns.'
        : null,
  };
}

/* Commit: upserts the Day rows into the local earnings store. Re-uploading
   the same (model, date) replaces the existing row in place. */
export function importEarningsSheetCsv(content: string): EarningsSheetImportResult {
  const preview = previewEarningsSheetCsv(content);
  if (!preview.isDailyInput || preview.dayInputs.length === 0) {
    return { importedCount: 0, skippedSubtotalRows: preview.skippedSubtotalRows };
  }
  const unique = new Map<string, EarningsDayInput>();
  for (const input of preview.dayInputs) {
    unique.set(dayKeyOf(input.model_name, input.earning_date), input);
  }
  upsertEarningsDayRows(Array.from(unique.values()));
  return { importedCount: unique.size, skippedSubtotalRows: preview.skippedSubtotalRows };
}
