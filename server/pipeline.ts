import fs from 'fs';
import path from 'path';
import readline from 'readline';
import XLSX from 'xlsx';
import { ZipArchive } from 'archiver';
import { streamXlsbFast, streamXlsxFast, writeFastXlsxAtomic } from './fastXlsx.ts';
import type {
  ExtraLookupSpec,
  ExtractNewConfig,
  GeneratedArtifact,
  MonthlySummaryRow,
  PipelineConfig,
  PipelineMetrics,
  PreviewRow,
  SplitCounts,
  StatusCounts,
  SummaryRow,
} from './types.ts';

export const BOOK6_TEMPLATE_HEADERS: string[] = [
  'Zpart', 'ZSupplier', 'Z Company Latest', 'Product Line', 'DataSheet', 'PartID', 'Lifecycle', 'Pri', '&& ', 'Flag',
  'rep', 'XX', 'XX', 'LW-Status', 'Status', 'Tool', 'Side', 'Mapping', 'Module Name', 'Final Status',
  'Final Comment', 'Final Status', 'Comment', 'URLs', 'PartID', 'ZPartNumber', 'ZCompanyName', 'LatestCompany', 'CompanyLC', 'ZLC',
  'LastTimeBuyDate', 'LastShipDate', 'EndOfSupportDate', 'Obsolescence date', 'LC-change-Date', 'SourceType', 'ZURLSource', 'OnlineSource', 'OnlineSource', 'RevisionID',
  'ProccessingDate', 'LastCheckDate', 'Comment', 'Reason', 'FamilyBasePart', 'OtherSource', 'OfflineSource', 'OtherRevisionID', 'WebExtractorPart', 'SourceName',
  'Distributer', 'SourceTypeDetail', 'MaskID', 'LCCode', 'LCCodeNew', 'LastKnown-date', 'Cs Status', 'LcCustomer', 'CSCount', 'WorkedBy',
  'HistoryStatus', 'Family-ZLC', 'Mask LC', 'CreatedBy', 'CreatedDate', 'ModifiedBy', 'ModifiedDate', 'FamilyName', 'OnlineURL', 'LocalURL',
  'ProductName', 'Part Mask', 'PartCategory', 'PartStatus', 'PartCreatedDate', 'Common Signature', 'Part Signature', 'DatasheetOnline', 'DatasheetLocal', 'Status',
];

export const TARGET_LEN = BOOK6_TEMPLATE_HEADERS.length; // 80 columns (A..CB)
export const MASTER_START_IDX = 24; // Column Y (PartID)
export const PART_ID_COL_IDX = 5;   // Column F (PartID)
export const PRI_COL_IDX = 7;       // Column H (Pri)
export const FLAG_IDX = 9;          // Column J (Flag)
export const STATUS_COL_IDX = 14;   // Column O (Status)
export const TOOL_COL_IDX = 15;     // Column P (Tool)
export const SIDE_COL_IDX = 16;     // Column Q (Side)
export const MAPPING_COL_IDX = 17;  // Column R (Mapping)
export const MODULE_COL_IDX = 18;   // Column S (Module Name)
export const FINAL_STATUS_1_IDX = 19;  // Column T
export const FINAL_COMMENT_1_IDX = 20; // Column U
export const FINAL_STATUS_2_IDX = 21;  // Column V
export const FINAL_COMMENT_2_IDX = 22; // Column W
export const ZCOMP_COL_IDX = 26;    // Column AA (ZCompanyName)
export const LATEST_COMP_IDX = 27;  // Column AB (LatestCompany)
export const ZLC_COL_IDX = 29;      // Column AD (ZLC)
export const SOURCE_TYPE_IDX = 35;  // Column AJ (SourceType)
export const BOOK6_ONLINE_IDX_1 = 37; // Column AL
export const BOOK6_ONLINE_IDX_2 = 38; // Column AM
export const LAST_CHECK_IDX = 41;   // Column AP (LastCheckDate)

const DATE_COLUMNS_NORMALIZED = new Set([
  'lasttimebuydate',
  'lastshipdate',
  'endofsupportdate',
  'obsolescence date',
  'lc-change-date',
  'proccessingdate',
  'lastcheckdate',
  'lastknown-date',
  'createddate',
  'modifieddate',
  'partcreateddate',
]);

export const DATE_COL_INDICES = new Set<number>(
  BOOK6_TEMPLATE_HEADERS.map((h, i) => (DATE_COLUMNS_NORMALIZED.has(h.trim().toLowerCase()) ? i : -1)).filter((i) => i >= 0)
);

const INT_DOT_ZERO_RE = /^(-?\d+)\.0$/;
const EXCEL_EPOCH_MS = Date.UTC(1899, 11, 30);
const MS_PER_DAY = 86400000;

const MONTH_NAMES = ['', 'Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
const MONTH_LOOKUP: Record<string, number> = {
  jan: 1, january: 1, '1': 1, '01': 1,
  feb: 2, february: 2, '2': 2, '02': 2,
  mar: 3, march: 3, '3': 3, '03': 3,
  apr: 4, april: 4, '4': 4, '04': 4,
  may: 5, '5': 5, '05': 5,
  jun: 6, june: 6, '6': 6, '06': 6,
  jul: 7, july: 7, '7': 7, '07': 7,
  aug: 8, august: 8, '8': 8, '08': 8,
  sep: 9, sept: 9, september: 9, '9': 9, '09': 9,
  oct: 10, october: 10, '10': 10,
  nov: 11, november: 11, '11': 11,
  dec: 12, december: 12, '12': 12,
};

export interface CalendarDate {
  y: number;
  m: number;
  d: number;
  hh: number;
  mm: number;
  ss: number;
  dayNum: number;
}

export type CellValue = string | number | boolean | Date;

function getReferenceToday(clientDate?: string): CalendarDate {
  if (clientDate) {
    const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(clientDate.trim());
    if (m) {
      const y = Number(m[1]);
      const mo = Number(m[2]);
      const d = Number(m[3]);
      if (mo >= 1 && mo <= 12 && d >= 1 && d <= 31) {
        return { y, m: mo, d, hh: 0, mm: 0, ss: 0, dayNum: Math.floor(Date.UTC(y, mo - 1, d) / MS_PER_DAY) };
      }
    }
  }
  const now = new Date();
  const y = now.getFullYear();
  const m = now.getMonth() + 1;
  const d = now.getDate();
  return { y, m, d, hh: 0, mm: 0, ss: 0, dayNum: Math.floor(Date.UTC(y, m - 1, d) / MS_PER_DAY) };
}

function makeCalDate(y: number, m: number, d: number, hh = 0, mm = 0, ss = 0): CalendarDate | null {
  if (m < 1 || m > 12 || d < 1 || d > 31 || y < 1900 || y > 2100) return null;
  const dt = new Date(Date.UTC(y, m - 1, d));
  if (dt.getUTCFullYear() !== y || dt.getUTCMonth() + 1 !== m || dt.getUTCDate() !== d) return null;
  return { y, m, d, hh, mm, ss, dayNum: Math.floor(dt.getTime() / MS_PER_DAY) };
}

export function parseExcelSerialDate(num: number): CalendarDate | null {
  if (!Number.isFinite(num) || num < 20000 || num > 60000) return null;
  const days = Math.floor(num);
  const ms = EXCEL_EPOCH_MS + days * MS_PER_DAY;
  const dt = new Date(ms);
  const y = dt.getUTCFullYear();
  const m = dt.getUTCMonth() + 1;
  const d = dt.getUTCDate();
  const frac = num - days;
  let hh = 0;
  let mm = 0;
  let ss = 0;
  if (frac > 0) {
    const sec = Math.round(frac * 86400);
    hh = Math.floor(sec / 3600);
    const rem = sec % 3600;
    mm = Math.floor(rem / 60);
    ss = rem % 60;
    if (hh >= 24) {
      hh = 0;
      mm = 0;
      ss = 0;
    }
  }
  return { y, m, d, hh, mm, ss, dayNum: Math.floor(Date.UTC(y, m - 1, d) / MS_PER_DAY) };
}

export function parseDateValue(val: unknown): CalendarDate | null {
  if (val === null || val === undefined || val === '') return null;
  if (val instanceof Date) {
    if (Number.isNaN(val.getTime())) return null;
    return makeCalDate(val.getUTCFullYear(), val.getUTCMonth() + 1, val.getUTCDate(), val.getUTCHours(), val.getUTCMinutes(), val.getUTCSeconds());
  }
  if (typeof val === 'number') {
    return parseExcelSerialDate(val);
  }
  if (typeof val === 'boolean') return null;

  const s = String(val).trim();
  if (!s) return null;

  // Numeric string representing Excel serial
  if (/^\d{5}(\.\d+)?$/.test(s)) {
    const num = Number(s);
    const serial = parseExcelSerialDate(num);
    if (serial) return serial;
  }

  // YYYY-MM-DD or YYYY/MM/DD with optional time
  let m = /^(\d{4})[-/](\d{1,2})[-/](\d{1,2})(?:[T\s](\d{1,2}):(\d{1,2})(?::(\d{1,2}))?)?/.exec(s);
  if (m) {
    return makeCalDate(Number(m[1]), Number(m[2]), Number(m[3]), Number(m[4] || 0), Number(m[5] || 0), Number(m[6] || 0));
  }

  // MM/DD/YYYY or DD/MM/YYYY with optional time
  m = /^(\d{1,2})[-/](\d{1,2})[-/](\d{4})(?:\s+(\d{1,2}):(\d{1,2})(?::(\d{1,2}))?)?/.exec(s);
  if (m) {
    const p1 = Number(m[1]);
    const p2 = Number(m[2]);
    const y = Number(m[3]);
    const hh = Number(m[4] || 0);
    const mm = Number(m[5] || 0);
    const ss = Number(m[6] || 0);
    // Match Python order: %m/%d/%Y first, then %d/%m/%Y fallback
    if (p1 <= 12 && p2 <= 31) {
      return makeCalDate(y, p1, p2, hh, mm, ss);
    }
    if (p2 <= 12 && p1 <= 31) {
      return makeCalDate(y, p2, p1, hh, mm, ss);
    }
    return null;
  }

  // DD-Mon-YYYY
  m = /^(\d{1,2})-([A-Za-z]{3,9})-(\d{4})$/.exec(s);
  if (m) {
    const d = Number(m[1]);
    const mo = MONTH_LOOKUP[m[2].toLowerCase()];
    const y = Number(m[3]);
    if (mo) return makeCalDate(y, mo, d);
  }

  return null;
}

function calDateToExcelUtcDate(cd: CalendarDate): Date {
  return new Date(Date.UTC(cd.y, cd.m - 1, cd.d, cd.hh, cd.mm, cd.ss));
}

function formatCalDate(cd: CalendarDate): string {
  const y = String(cd.y).padStart(4, '0');
  const m = String(cd.m).padStart(2, '0');
  const d = String(cd.d).padStart(2, '0');
  if (cd.hh || cd.mm || cd.ss) {
    const hh = String(cd.hh).padStart(2, '0');
    const mm = String(cd.mm).padStart(2, '0');
    const ss = String(cd.ss).padStart(2, '0');
    return `${y}-${m}-${d} ${hh}:${mm}:${ss}`;
  }
  return `${y}-${m}-${d}`;
}

export function preserveRawValue(val: unknown, isDateCol = false): CellValue {
  if (val === null || val === undefined) return '';
  if (isDateCol) {
    const cd = parseDateValue(val);
    if (cd !== null) return calDateToExcelUtcDate(cd);
  }
  if (val instanceof Date) return Number.isNaN(val.getTime()) ? '' : val;
  if (typeof val === 'boolean') return val;
  if (typeof val === 'number') {
    if (!Number.isFinite(val)) return '';
    return Number.isInteger(val) ? val : val;
  }
  return String(val);
}

export function normKey(val: unknown): string {
  if (val === null || val === undefined || val === '') return '';
  if (typeof val === 'number') {
    if (!Number.isFinite(val)) return '';
    return Number.isInteger(val) ? String(val) : String(val).trim();
  }
  const s = String(val).trim();
  const m = INT_DOT_ZERO_RE.exec(s);
  return m ? m[1] : s;
}

function normCompanyKey(val: unknown): string {
  if (val === null || val === undefined) return '';
  const s = String(val).trim();
  if (!s) return '';
  return s.replace(/\s+/g, ' ').toLowerCase();
}

function cellToTextRaw(val: unknown, isDateCol = false): string {
  const v = preserveRawValue(val, isDateCol);
  if (v === '') return '';
  if (v instanceof Date) {
    const cd = parseDateValue(v);
    return cd ? formatCalDate(cd) : '';
  }
  if (typeof v === 'string') {
    const trimmed = v.trim();
    const m = INT_DOT_ZERO_RE.exec(trimmed);
    return m ? m[1] : v;
  }
  return String(v);
}

function parseCsvLine(line: string): string[] {
  const out: string[] = [];
  let cur = '';
  let inQuotes = false;
  for (let i = 0; i < line.length; i++) {
    const ch = line[i];
    if (inQuotes) {
      if (ch === '"') {
        if (i + 1 < line.length && line[i + 1] === '"') {
          cur += '"';
          i++;
        } else {
          inQuotes = false;
        }
      } else {
        cur += ch;
      }
    } else {
      if (ch === '"') {
        inQuotes = true;
      } else if (ch === ',') {
        out.push(cur);
        cur = '';
      } else {
        cur += ch;
      }
    }
  }
  out.push(cur);
  return out;
}

function unwrapExcelJsCell(val: unknown): unknown {
  if (val === null || val === undefined) return '';
  if (val instanceof Date) return val;
  if (typeof val === 'object') {
    const obj = val as Record<string, unknown>;
    if ('error' in obj) return '';
    if ('result' in obj) return unwrapExcelJsCell(obj.result);
    if (Array.isArray(obj.richText)) {
      return obj.richText.map((part) => (part && typeof part === 'object' ? String((part as { text?: unknown }).text ?? '') : '')).join('');
    }
    if ('text' in obj) return obj.text ?? '';
    if ('hyperlink' in obj) return obj.hyperlink ?? '';
    return '';
  }
  return val;
}

function extractDenseRow(srcRow: unknown): unknown[] {
  if (!Array.isArray(srcRow)) return [];
  const rowOut = new Array(srcRow.length);
  for (let c = 0; c < srcRow.length; c++) {
    const cell = srcRow[c] as { v?: unknown } | undefined | null;
    rowOut[c] = cell !== undefined && cell !== null && cell.v !== undefined ? cell.v : '';
  }
  return rowOut;
}

export async function streamSheetRowsFast(
  filePath: string,
  options: {
    sheetName?: string;
    label?: string;
    logCb?: (msg: string) => void;
    onReset?: () => void;
    onHeader: (header: string[]) => void;
    onRow: (row: unknown[], rowIdx: number) => void;
  }
): Promise<number> {
  const { sheetName, label = '', logCb, onReset, onHeader, onRow } = options;
  const t0 = performance.now();
  const ext = path.extname(filePath).toLowerCase();

  if (ext === '.txt' || ext === '.tsv' || ext === '.csv') {
    const isCsv = ext === '.csv';
    const rl = readline.createInterface({
      input: fs.createReadStream(filePath, { encoding: 'utf8' }),
      crlfDelay: Infinity,
    });
    let rowIdx = 0;
    for await (let line of rl) {
      if (rowIdx === 0 && line.charCodeAt(0) === 0xfeff) {
        line = line.slice(1);
      }
      if (rowIdx > 0 && line === '') continue;
      const cells = isCsv ? (line.includes('"') ? parseCsvLine(line) : line.split(',')) : line.split('\t');
      if (rowIdx === 0) {
        onHeader(cells.map((h) => String(h ?? '').trim()));
      } else {
        onRow(cells, rowIdx);
        if (logCb && rowIdx % 50000 === 0) {
          logCb(`${label}: Scanned ${rowIdx.toLocaleString()} rows (${((performance.now() - t0) / 1000).toFixed(1)}s)...`);
        }
      }
      rowIdx++;
    }
    if (logCb) {
      logCb(`${label}: Loaded ${rowIdx.toLocaleString()} rows in ${((performance.now() - t0) / 1000).toFixed(2)}s (${isCsv ? 'CSV' : 'TSV'}).`);
    }
    return rowIdx;
  }

  if ((ext === '.xlsx' || ext === '.xlsm') && !sheetName) {
    if (logCb) logCb(`${label}: Streaming XLSX worksheet...`);
    try {
      return await streamXlsxFast(filePath, {
        sheetName,
        label,
        logCb,
        onHeader,
        onRow,
      });
    } catch (streamErr) {
      const msg = streamErr instanceof Error ? streamErr.message : String(streamErr);
      if (logCb) {
        logCb(`${label}: Fast stream fallback (${msg}) — switching to standard XLSX parser...`);
      }
      if (onReset) onReset();
    }
  }

  if (ext === '.xlsb' && !sheetName) {
    if (logCb) logCb(`${label}: Decoding binary XLSB stream...`);
    try {
      return await streamXlsbFast(filePath, {
        sheetName,
        label,
        logCb,
        onHeader,
        onRow,
      });
    } catch (xlsbErr) {
      const msg = xlsbErr instanceof Error ? xlsbErr.message : String(xlsbErr);
      if (logCb) {
        logCb(`${label}: Fast XLSB fallback (${msg}) — switching to standard XLSB parser...`);
      }
      if (onReset) onReset();
    }
  }

  // .xls, explicit sheetName, or fallback parser
  if (logCb && (ext === '.xlsb' || ext === '.xls')) {
    logCb(`${label}: Reading binary workbook (${ext})...`);
  }
  const wb = XLSX.readFile(filePath, {
    dense: true,
    sheets: sheetName ? [sheetName] : 0,
    cellDates: false,
    cellNF: false,
    cellStyles: false,
    cellHTML: false,
    cellFormula: false,
  });

  let targetSheet = wb.SheetNames[0];
  if (sheetName) {
    const exact = wb.SheetNames.find((n) => n === sheetName);
    const ci = exact ?? wb.SheetNames.find((n) => n.trim().toLowerCase() === sheetName.trim().toLowerCase());
    if (ci) targetSheet = ci;
  }

  const ws = wb.Sheets[targetSheet] as unknown as Record<string, unknown> & { '!ref'?: string; '!data'?: unknown[][] };
  if (!ws) return 0;

  let rowCount = 0;
  if (Array.isArray(ws['!data'])) {
    const denseData = ws['!data'];
    for (let r = 0; r < denseData.length; r++) {
      const cells = extractDenseRow(denseData[r]);
      if (r === 0) onHeader(cells.map((h) => (h !== null && h !== undefined ? String(h).trim() : '')));
      else onRow(cells, r);
      rowCount++;
    }
  } else if (ws['!ref']) {
    const range = XLSX.utils.decode_range(ws['!ref']);
    for (let r = range.s.r; r <= range.e.r; r++) {
      const cells = extractDenseRow(ws[String(r)]);
      if (rowCount === 0) {
        onHeader(cells.map((h) => (h !== null && h !== undefined ? String(h).trim() : '')));
      } else {
        onRow(cells, rowCount);
        if (logCb && rowCount % 50000 === 0) {
          logCb(`${label}: Indexed ${rowCount.toLocaleString()} rows (${((performance.now() - t0) / 1000).toFixed(1)}s)...`);
        }
      }
      rowCount++;
    }
  } else {
    const aoa = XLSX.utils.sheet_to_json<unknown[]>(ws as unknown as XLSX.WorkSheet, { header: 1, raw: true, defval: '' });
    for (let r = 0; r < aoa.length; r++) {
      const cells = aoa[r] ?? [];
      if (r === 0) onHeader(cells.map((h) => (h !== null && h !== undefined ? String(h).trim() : '')));
      else onRow(cells, r);
      rowCount++;
    }
  }

  if (logCb) {
    logCb(`${label}: Loaded ${rowCount.toLocaleString()} rows from '${targetSheet}' in ${((performance.now() - t0) / 1000).toFixed(2)}s.`);
  }
  return rowCount;
}

export function readSheetRowsFast(
  filePath: string,
  sheetName?: string,
  logCb?: (msg: string) => void,
  label = ''
): unknown[][] {
  const t0 = performance.now();
  const ext = path.extname(filePath).toLowerCase();

  if (ext === '.txt' || ext === '.tsv') {
    let content = fs.readFileSync(filePath, 'utf8');
    if (content.charCodeAt(0) === 0xfeff) content = content.slice(1);
    const lines = content.split(/\r?\n/);
    if (lines.length > 0 && lines[lines.length - 1] === '') lines.pop();
    const rows = lines.map((line) => line.split('\t'));
    if (logCb) {
      logCb(`${label}: Loaded ${rows.length.toLocaleString()} rows in ${((performance.now() - t0) / 1000).toFixed(2)}s (TSV).`);
    }
    return rows;
  }

  if (ext === '.csv') {
    let content = fs.readFileSync(filePath, 'utf8');
    if (content.charCodeAt(0) === 0xfeff) content = content.slice(1);
    const lines = content.split(/\r?\n/);
    if (lines.length > 0 && lines[lines.length - 1] === '') lines.pop();
    const rows = lines.map((line) => (line.includes('"') ? parseCsvLine(line) : line.split(',')));
    if (logCb) {
      logCb(`${label}: Loaded ${rows.length.toLocaleString()} rows in ${((performance.now() - t0) / 1000).toFixed(2)}s (CSV).`);
    }
    return rows;
  }

  const wb = XLSX.readFile(filePath, {
    dense: true,
    sheets: sheetName ? [sheetName] : 0,
    cellDates: false,
    cellNF: false,
    cellStyles: false,
    cellHTML: false,
    cellFormula: false,
  });

  let targetSheet = wb.SheetNames[0];
  if (sheetName) {
    const exact = wb.SheetNames.find((n) => n === sheetName);
    const ci = exact ?? wb.SheetNames.find((n) => n.trim().toLowerCase() === sheetName.trim().toLowerCase());
    if (ci) targetSheet = ci;
  }

  const ws = wb.Sheets[targetSheet] as unknown as Record<string, unknown> & { '!ref'?: string; '!data'?: unknown[][] };
  if (!ws) return [];

  let rows: unknown[][] = [];
  if (Array.isArray(ws['!data'])) {
    rows = ws['!data'].map(extractDenseRow);
  } else if (ws['!ref']) {
    const range = XLSX.utils.decode_range(ws['!ref']);
    rows = new Array(range.e.r - range.s.r + 1);
    let idx = 0;
    for (let r = range.s.r; r <= range.e.r; r++) {
      rows[idx++] = extractDenseRow(ws[String(r)]);
    }
  } else {
    rows = XLSX.utils.sheet_to_json<unknown[]>(ws as unknown as XLSX.WorkSheet, { header: 1, raw: true, defval: '' });
  }

  if (logCb) {
    logCb(`${label}: Loaded ${rows.length.toLocaleString()} rows from '${targetSheet}' in ${((performance.now() - t0) / 1000).toFixed(2)}s.`);
  }
  return rows;
}

function findHeaderIdx(headers: string[], name: string): number {
  const exact = headers.indexOf(name);
  if (exact >= 0) return exact;
  const target = name.trim().toLowerCase();
  return headers.findIndex((h) => h.trim().toLowerCase() === target);
}

function buildBackRow(prevRow: unknown[]): CellValue[] {
  const out: CellValue[] = new Array(TARGET_LEN).fill('');
  const n = Math.min(prevRow.length, TARGET_LEN);
  for (let i = 0; i < n; i++) {
    out[i] = preserveRawValue(prevRow[i], DATE_COL_INDICES.has(i));
  }
  out[FLAG_IDX] = 'Back';
  return out;
}

function buildNewRowExact(currRow: unknown[], masterRowDup: unknown[] | null): CellValue[] {
  const out: CellValue[] = new Array(TARGET_LEN).fill('');
  const lc = Math.min(currRow.length, MASTER_START_IDX);
  for (let i = 0; i < lc; i++) {
    out[i] = preserveRawValue(currRow[i], DATE_COL_INDICES.has(i));
  }
  out[FLAG_IDX] = 'New';

  if (masterRowDup !== null) {
    const maxCopy = Math.min(masterRowDup.length, TARGET_LEN - MASTER_START_IDX);
    for (let j = 0; j < maxCopy; j++) {
      const tIdx = MASTER_START_IDX + j;
      out[tIdx] = preserveRawValue(masterRowDup[j], DATE_COL_INDICES.has(tIdx));
    }
    if (out[BOOK6_ONLINE_IDX_1] !== '' && out[BOOK6_ONLINE_IDX_2] === '') {
      out[BOOK6_ONLINE_IDX_2] = out[BOOK6_ONLINE_IDX_1];
    } else if (out[BOOK6_ONLINE_IDX_2] !== '' && out[BOOK6_ONLINE_IDX_1] === '') {
      out[BOOK6_ONLINE_IDX_1] = out[BOOK6_ONLINE_IDX_2];
    }
  }
  return out;
}

function applyToolMappingWorkbook(
  rows: CellValue[][],
  toolMappingPath: string,
  mode: 'fill_blanks' | 'overwrite',
  logCb?: (msg: string) => void
): CellValue[][] {
  if (!toolMappingPath) return rows;
  const t0 = performance.now();

  const wbSheets = (() => {
    try {
      return XLSX.readFile(toolMappingPath, { bookSheets: true }).SheetNames;
    } catch {
      return [] as string[];
    }
  })();

  const toolMap = new Map<string, CellValue>();
  try {
    // Support both 'Tool Falg' (original typo in template) and 'Tool Flag'
    const toolSheetName = wbSheets.find((s) => {
      const lc = s.trim().toLowerCase();
      return lc === 'tool falg' || lc === 'tool flag';
    }) ?? 'Tool Falg';

    const tRows = readSheetRowsFast(toolMappingPath, toolSheetName, logCb, 'Tool Falg');
    if (tRows.length > 0) {
      const th = tRows[0].map((h) => (h !== null && h !== undefined ? String(h).trim() : ''));
      const lcIdx = findHeaderIdx(th, 'LatestCompany');
      const keyIdx = lcIdx >= 0 ? lcIdx : 0;
      const tfIdx = findHeaderIdx(th, 'Tool_Flag');
      const valIdx = tfIdx >= 0 ? tfIdx : 1;

      for (let i = 1; i < tRows.length; i++) {
        const r = tRows[i];
        if (!r || keyIdx >= r.length || valIdx >= r.length) continue;
        const k = normCompanyKey(r[keyIdx]);
        const v = preserveRawValue(r[valIdx]);
        if (k && v !== '' && !toolMap.has(k)) {
          toolMap.set(k, v);
        }
      }
    }
  } catch (err) {
    if (logCb) logCb(`Tool Falg warning: ${(err as Error).message}`);
  }

  const mapDict = new Map<string, [CellValue, CellValue]>();
  try {
    const mappingSheetName = wbSheets.find((s) => s.trim().toLowerCase() === 'mapping') ?? 'Mapping';
    const mRows = readSheetRowsFast(toolMappingPath, mappingSheetName, logCb, 'Mapping');
    if (mRows.length > 0) {
      const mh = mRows[0].map((h) => (h !== null && h !== undefined ? String(h).trim() : ''));
      const zcIdx = findHeaderIdx(mh, 'ZCompanyName');
      const keyIdx = zcIdx >= 0 ? zcIdx : 0;
      const mpFound = findHeaderIdx(mh, 'Mapping');
      const mpIdx = mpFound >= 0 ? mpFound : 1;
      const modFound = findHeaderIdx(mh, 'Module Name');
      const modIdx = modFound >= 0 ? modFound : 2;

      for (let i = 1; i < mRows.length; i++) {
        const r = mRows[i];
        if (!r || keyIdx >= r.length) continue;
        const k = normCompanyKey(r[keyIdx]);
        const mpV = mpIdx < r.length ? preserveRawValue(r[mpIdx]) : '';
        const modV = modIdx < r.length ? preserveRawValue(r[modIdx]) : '';
        if (k && !mapDict.has(k)) {
          mapDict.set(k, [mpV, modV]);
        }
      }
    }
  } catch (err) {
    if (logCb) logCb(`Mapping sheet warning: ${(err as Error).message}`);
  }

  let toolHits = 0;
  let mapHits = 0;
  for (let i = 0; i < rows.length; i++) {
    const r = rows[i];
    const latestK = normCompanyKey(r[LATEST_COMP_IDX]);
    const zcompK = normCompanyKey(r[ZCOMP_COL_IDX]);

    const tVal = toolMap.get(latestK);
    if (tVal !== undefined && tVal !== '') {
      if (mode === 'overwrite' || r[TOOL_COL_IDX] === '') {
        if (r[TOOL_COL_IDX] !== tVal) {
          r[TOOL_COL_IDX] = tVal;
          toolHits++;
        }
      }
    }

    const mEntry = mapDict.get(zcompK);
    if (mEntry !== undefined) {
      const [mpV, modV] = mEntry;
      let updated = false;
      if (mpV !== '' && (mode === 'overwrite' || r[MAPPING_COL_IDX] === '')) {
        r[MAPPING_COL_IDX] = mpV;
        updated = true;
      }
      if (modV !== '' && (mode === 'overwrite' || r[MODULE_COL_IDX] === '')) {
        r[MODULE_COL_IDX] = modV;
        updated = true;
      }
      if (updated) mapHits++;
    }
  }

  if (logCb) {
    logCb(
      `Tool Mapping applied (${mode}): Tool(P) updated=${toolHits.toLocaleString()}, ` +
      `Mapping/Module(R,S) updated=${mapHits.toLocaleString()} in ${((performance.now() - t0) / 1000).toFixed(2)}s.`
    );
  }
  return rows;
}

async function applySourcingStatusWorkbook(
  rows: CellValue[][],
  sourcingPath: string | undefined,
  mode: 'replace_all' | 'fill_blanks',
  neededPids: Set<string>,
  logCb?: (msg: string) => void
): Promise<CellValue[][]> {
  if (rows.length === 0) return rows;

  // Step 1: Shift V, W -> T, U
  let shifted = 0;
  for (let i = 0; i < rows.length; i++) {
    const r = rows[i];
    const vVal = r[FINAL_STATUS_2_IDX];
    const wVal = r[FINAL_COMMENT_2_IDX];
    if (vVal !== '' || wVal !== '') {
      r[FINAL_STATUS_1_IDX] = vVal;
      r[FINAL_COMMENT_1_IDX] = wVal;
      shifted++;
    }
  }
  if (logCb) logCb(`Shifted V,W -> T,U on ${shifted.toLocaleString()} rows.`);

  if (!sourcingPath) {
    if (mode === 'replace_all') {
      let cleared = 0;
      for (let i = 0; i < rows.length; i++) {
        const r = rows[i];
        if (r[FINAL_STATUS_2_IDX] !== '' || r[FINAL_COMMENT_2_IDX] !== '') {
          r[FINAL_STATUS_2_IDX] = '';
          r[FINAL_COMMENT_2_IDX] = '';
          cleared++;
        }
      }
      if (logCb) logCb(`Sourcing Status (replace_all, no file): cleared V,W on ${cleared.toLocaleString()} rows.`);
    }
    return rows;
  }

  const t0 = performance.now();
  let sHeader: string[] = [];
  let pidIdx = 0;
  let valCol1 = -1;
  let valCol2 = -1;
  const sMap = new Map<string, [CellValue, CellValue]>();

  await streamSheetRowsFast(sourcingPath, {
    label: 'Sourcing Status',
    logCb,
    onReset: () => {
      sHeader = [];
      pidIdx = 0;
      valCol1 = -1;
      valCol2 = -1;
      sMap.clear();
    },
    onHeader: (hdr) => {
      sHeader = hdr;
      const foundPid = findHeaderIdx(sHeader, 'PartID');
      pidIdx = foundPid >= 0 ? foundPid : 0;
      if (sHeader.length >= 2) {
        valCol1 = sHeader.length - 2;
        valCol2 = sHeader.length - 1;
      }
    },
    onRow: (r) => {
      if (valCol1 < 0 || !r || pidIdx >= r.length) return;
      const k = normKey(r[pidIdx]);
      if (k && neededPids.has(k) && !sMap.has(k)) {
        const c1 = valCol1 < r.length ? preserveRawValue(r[valCol1]) : '';
        const c2 = valCol2 < r.length ? preserveRawValue(r[valCol2]) : '';
        sMap.set(k, [c1, c2]);
      }
    },
  });

  if (sHeader.length === 0) return rows;
  if (sHeader.length < 2) {
    if (logCb) logCb('Sourcing Status warning: fewer than 2 columns found.');
    return rows;
  }

  let hits = 0;
  let clearedMissing = 0;
  for (let i = 0; i < rows.length; i++) {
    const r = rows[i];
    const pid = normKey(r[PART_ID_COL_IDX]);
    const entry = sMap.get(pid);
    if (entry === undefined) {
      if (mode === 'replace_all' && (r[FINAL_STATUS_2_IDX] !== '' || r[FINAL_COMMENT_2_IDX] !== '')) {
        r[FINAL_STATUS_2_IDX] = '';
        r[FINAL_COMMENT_2_IDX] = '';
        clearedMissing++;
      }
      continue;
    }
    const [c1, c2] = entry;
    if (mode === 'replace_all') {
      if (r[FINAL_STATUS_2_IDX] !== c1 || r[FINAL_COMMENT_2_IDX] !== c2) {
        r[FINAL_STATUS_2_IDX] = c1;
        r[FINAL_COMMENT_2_IDX] = c2;
        hits++;
      }
    } else {
      let changed = false;
      if (r[FINAL_STATUS_2_IDX] === '' && c1 !== '') {
        r[FINAL_STATUS_2_IDX] = c1;
        changed = true;
      }
      if (r[FINAL_COMMENT_2_IDX] === '' && c2 !== '') {
        r[FINAL_COMMENT_2_IDX] = c2;
        changed = true;
      }
      if (changed) hits++;
    }
  }

  if (logCb) {
    logCb(
      `Sourcing Status applied (${mode}) from cols '${sHeader[valCol1]}', '${sHeader[valCol2]}' -> V,W: ` +
      `updated=${hits.toLocaleString()}, cleared_missing=${clearedMissing.toLocaleString()} in ${((performance.now() - t0) / 1000).toFixed(2)}s.`
    );
  }
  return rows;
}

function applySideFromFinalStatus(
  rows: CellValue[][],
  today: CalendarDate,
  logCb?: (msg: string) => void
): CellValue[][] {
  const t0 = performance.now();
  const ddmm = `${String(today.d).padStart(2, '0')}${String(today.m).padStart(2, '0')}`;
  const lcVal = `LC${ddmm}`;
  const srcVal = `SRC${ddmm}`;

  const statusSideMap: Record<string, string> = {
    'found': 'LC',
    'erorr & output pattern': 'Sourcing & LC',
    'error & output pattern': 'Sourcing & LC',
    'in progress': 'Sourcing',
    'failed block': 'Sourcing',
    'broken & notfound': 'LC',
    'failed many times': 'Sourcing & LC',
    "don't meet configuration": 'LC',
    'wrong module name': 'Sourcing',
    'need module name': 'Sourcing',
    'wrong file type': 'Sourcing',
    'need file type': 'Sourcing',
    'pdf': 'LC',
  };

  const lcMappingMarkers = ['website (no config)', 'website (manual)'];
  const emptyModuleMarkers = new Set(['', '0', '0.0', '#n/a', 'n/a', 'na', 'none', 'null', 'nan']);

  let obsCount = 0;
  let lcCount = 0;
  let srcCount = 0;
  let fbLcCount = 0;
  let fbSrcCount = 0;
  let unchanged = 0;

  for (let i = 0; i < rows.length; i++) {
    const r = rows[i];

    // Step A: ZLC == Obsolete -> Side = Obs
    const zlcCf = r[ZLC_COL_IDX] !== '' ? String(r[ZLC_COL_IDX]).trim().toLowerCase() : '';
    if (zlcCf === 'obsolete') {
      r[SIDE_COL_IDX] = 'Obs';
      obsCount++;
      continue;
    }

    let handled = false;
    const fsRaw = r[FINAL_STATUS_2_IDX] !== '' ? String(r[FINAL_STATUS_2_IDX]).trim() : '';
    if (fsRaw) {
      const sideLabel = statusSideMap[fsRaw.toLowerCase()];
      if (sideLabel) {
        const slCf = sideLabel.toLowerCase();
        if (slCf.includes('sourcing')) {
          r[SIDE_COL_IDX] = srcVal;
          srcCount++;
          handled = true;
        } else if (slCf === 'lc') {
          r[SIDE_COL_IDX] = lcVal;
          lcCount++;
          handled = true;
        }
      }
    }

    if (!handled) {
      const curSide = r[SIDE_COL_IDX] !== '' ? String(r[SIDE_COL_IDX]).trim().toLowerCase() : '';
      if (curSide.startsWith('src')) {
        r[SIDE_COL_IDX] = srcVal;
        srcCount++;
        handled = true;
      } else if (curSide.startsWith('lc')) {
        r[SIDE_COL_IDX] = lcVal;
        lcCount++;
        handled = true;
      }
    }

    if (handled) continue;

    // Step C: Fallback for rows where Side (Col Q) is still empty
    const sideStillEmpty = String(r[SIDE_COL_IDX] ?? '').trim() === '';
    if (!sideStillEmpty) {
      unchanged++;
      continue;
    }

    const modCf = String(r[MODULE_COL_IDX] ?? '').trim().toLowerCase();
    const mapRaw = String(r[MAPPING_COL_IDX] ?? '').trim();
    const mapCf = mapRaw.toLowerCase();

    if (emptyModuleMarkers.has(modCf)) {
      r[SIDE_COL_IDX] = lcVal;
      fbLcCount++;
    } else if (lcMappingMarkers.some((marker) => mapCf.includes(marker))) {
      r[SIDE_COL_IDX] = lcVal;
      fbLcCount++;
    } else if (mapRaw !== '') {
      r[SIDE_COL_IDX] = srcVal;
      fbSrcCount++;
    } else {
      unchanged++;
    }
  }

  if (logCb) {
    logCb(
      `Side rules applied (Col Q) in ${((performance.now() - t0) / 1000).toFixed(2)}s: ` +
      `Obs=${obsCount.toLocaleString()}, ${lcVal}=${lcCount.toLocaleString()}, ${srcVal}=${srcCount.toLocaleString()}, ` +
      `FallbackLC=${fbLcCount.toLocaleString()}, FallbackSRC=${fbSrcCount.toLocaleString()}, Unchanged=${unchanged.toLocaleString()}.`
    );
  }
  return rows;
}

async function applyExtraLookups(
  header: string[],
  rows: CellValue[][],
  extraSpecs: ExtraLookupSpec[],
  logCb?: (msg: string) => void
): Promise<CellValue[][]> {
  if (!extraSpecs || extraSpecs.length === 0) return rows;

  const ordered = [...extraSpecs].sort((a, b) => a.priority - b.priority);
  const headerNorm = header.map((h) => h.trim());
  const colIndicesByName = new Map<string, number[]>();
  for (let idx = 0; idx < headerNorm.length; idx++) {
    const name = headerNorm[idx];
    const list = colIndicesByName.get(name);
    if (list) list.push(idx);
    else colIndicesByName.set(name, [idx]);
  }

  const pidFound = headerNorm.indexOf('PartID');
  const pidColPrimary = pidFound >= 0 ? pidFound : PART_ID_COL_IDX;
  const rowLookup = new Map<string, number[]>();
  for (let rIdx = 0; rIdx < rows.length; rIdx++) {
    const pid = normKey(rows[rIdx][pidColPrimary]);
    if (pid) {
      const list = rowLookup.get(pid);
      if (list) list.push(rIdx);
      else rowLookup.set(pid, [rIdx]);
    }
  }

  for (const spec of ordered) {
    const keyCol = (spec.keyCol || 'PartID').trim() || 'PartID';
    const mode = spec.mode || 'fill_blanks';
    const t0 = performance.now();

    let extHeader: string[] = [];
    let extKeyIdx = -1;
    let mappings: Array<[number, number]> = [];
    const extMap = new Map<string, unknown[]>();

    await streamSheetRowsFast(spec.filePath, {
      label: `Extra(${spec.fileName})`,
      logCb,
      onReset: () => {
        extHeader = [];
        extKeyIdx = -1;
        mappings = [];
        extMap.clear();
      },
      onHeader: (hdr) => {
        extHeader = hdr;
        extKeyIdx = findHeaderIdx(extHeader, keyCol);
        if (extKeyIdx >= 0) {
          for (let eIdx = 0; eIdx < extHeader.length; eIdx++) {
            const eName = extHeader[eIdx];
            if (eIdx === extKeyIdx || !eName) continue;
            const tIndices = colIndicesByName.get(eName);
            if (tIndices) {
              for (const tIdx of tIndices) mappings.push([eIdx, tIdx]);
            }
          }
        }
      },
      onRow: (r) => {
        if (extKeyIdx < 0 || !r || extKeyIdx >= r.length) return;
        const k = normKey(r[extKeyIdx]);
        if (k && rowLookup.has(k) && !extMap.has(k)) {
          extMap.set(k, r);
        }
      },
    });

    if (extHeader.length === 0) continue;
    if (extKeyIdx < 0) {
      if (logCb) logCb(`Extra skipped (${spec.fileName}): key '${keyCol}' not found.`);
      continue;
    }

    let appliedCells = 0;
    let matchedRows = 0;
    for (const [pid, rIndices] of rowLookup.entries()) {
      const extR = extMap.get(pid);
      if (!extR) continue;
      for (const rIdx of rIndices) {
        matchedRows++;
        const targetR = rows[rIdx];
        for (const [eIdx, tIdx] of mappings) {
          if (eIdx >= extR.length) continue;
          const val = preserveRawValue(extR[eIdx], DATE_COL_INDICES.has(tIdx));
          if (val === '') continue;
          if (mode === 'overwrite' || targetR[tIdx] === '') {
            if (targetR[tIdx] !== val) {
              targetR[tIdx] = val;
              appliedCells++;
            }
          }
        }
      }
    }

    if (logCb) {
      logCb(
        `Extra applied (${spec.fileName} | ${mode}): ` +
        `${matchedRows.toLocaleString()} rows matched, ${appliedCells.toLocaleString()} cells updated in ${((performance.now() - t0) / 1000).toFixed(2)}s.`
      );
    }
  }
  return rows;
}

function applyStatusRules(
  rows: CellValue[][],
  today: CalendarDate,
  logCb?: (msg: string) => void
): { rows: CellValue[][]; counts: StatusCounts } {
  const t0 = performance.now();
  const outscopeTypes = new Set(['contact', 'pcn', 'pdn']);
  const otherTypes = new Set(['datasheet', 'other document', 'part list', 'direct feed']);

  const counts: StatusCounts = {
    done: 0,
    obs: 0,
    outScope: 0,
    notDoneOther: 0,
    notDoneSite: 0,
    unchanged: 0,
  };

  for (let i = 0; i < rows.length; i++) {
    const r = rows[i];

    // 1. Check LastCheckDate (Col AP)
    const lcDt = parseDateValue(r[LAST_CHECK_IDX]);
    if (lcDt !== null) {
      const diffDays = today.dayNum - lcDt.dayNum;
      if (diffDays >= 0 && diffDays <= 14) {
        r[STATUS_COL_IDX] = 'Done';
        counts.done++;
        continue;
      }
    }

    // 2. Check ZLC (Col AD)
    const zlcVal = r[ZLC_COL_IDX] !== '' ? String(r[ZLC_COL_IDX]).trim().toLowerCase() : '';
    if (zlcVal === 'obsolete') {
      r[STATUS_COL_IDX] = 'Obs';
      counts.obs++;
      continue;
    }

    // 3. Check SourceType (Col AJ)
    const stVal = r[SOURCE_TYPE_IDX] !== '' ? String(r[SOURCE_TYPE_IDX]).trim().toLowerCase() : '';
    if (!stVal) {
      counts.unchanged++;
      continue;
    }
    if (outscopeTypes.has(stVal)) {
      r[STATUS_COL_IDX] = 'OutScope';
      counts.outScope++;
    } else if (otherTypes.has(stVal)) {
      r[STATUS_COL_IDX] = 'NotDone|Other';
      counts.notDoneOther++;
    } else if (stVal === 'website') {
      r[STATUS_COL_IDX] = 'NotDone|Site';
      counts.notDoneSite++;
    } else {
      counts.unchanged++;
    }
  }

  if (logCb) {
    logCb(
      `Status rules applied (Col O) in ${((performance.now() - t0) / 1000).toFixed(2)}s: ` +
      `Done=${counts.done.toLocaleString()}, Obs=${counts.obs.toLocaleString()}, OutScope=${counts.outScope.toLocaleString()}, ` +
      `NotDone|Other=${counts.notDoneOther.toLocaleString()}, NotDone|Site=${counts.notDoneSite.toLocaleString()}, ` +
      `Unchanged=${counts.unchanged.toLocaleString()}.`
    );
  }

  return { rows, counts };
}

function formatMdy(today: CalendarDate): string {
  return `${String(today.m).padStart(2, '0')}/${String(today.d).padStart(2, '0')}/${today.y}`;
}

export function computeSummaryRows(rows: CellValue[][], today: CalendarDate): { summaryRows: SummaryRow[]; excludedDone: number } {
  const reportDate = formatMdy(today);
  const buckets = ['Datasheet', 'Website', 'Part List', 'Others'] as const;
  const stats: Record<string, { tBack: number; tNew: number; pBack: number; pNew: number }> = {
    Datasheet: { tBack: 0, tNew: 0, pBack: 0, pNew: 0 },
    Website: { tBack: 0, tNew: 0, pBack: 0, pNew: 0 },
    'Part List': { tBack: 0, tNew: 0, pBack: 0, pNew: 0 },
    Others: { tBack: 0, tNew: 0, pBack: 0, pNew: 0 },
  };

  let excludedDone = 0;
  for (let i = 0; i < rows.length; i++) {
    const r = rows[i];
    const statusCf = String(r[STATUS_COL_IDX] ?? '').trim().toLowerCase();
    if (statusCf === 'done') {
      excludedDone++;
      continue;
    }

    const stCf = String(r[SOURCE_TYPE_IDX] ?? '').trim().toLowerCase();
    let bucket: string = 'Others';
    if (stCf === 'datasheet') bucket = 'Datasheet';
    else if (stCf === 'website') bucket = 'Website';
    else if (stCf === 'part list') bucket = 'Part List';

    const flagCf = String(r[FLAG_IDX] ?? '').trim().toLowerCase();
    const isBack = flagCf === 'back';
    const isNew = flagCf === 'new';

    const priRaw = r[PRI_COL_IDX];
    let isPri = false;
    if (typeof priRaw === 'boolean') {
      isPri = priRaw;
    } else if (typeof priRaw === 'number') {
      isPri = priRaw !== 0;
    } else {
      const pStr = String(priRaw ?? '').trim().toLowerCase();
      isPri = pStr !== '' && pStr !== '0' && pStr !== '0.0' && pStr !== 'false' && pStr !== 'no' && pStr !== 'none' && pStr !== 'nan';
    }

    if (isBack) {
      stats[bucket].tBack++;
      if (isPri) stats[bucket].pBack++;
    } else if (isNew) {
      stats[bucket].tNew++;
      if (isPri) stats[bucket].pNew++;
    }
  }

  const summaryRows: SummaryRow[] = [];
  let gtTb = 0;
  let gtTn = 0;
  let gtPb = 0;
  let gtPn = 0;

  for (const b of buckets) {
    const s = stats[b];
    summaryRows.push({
      date: reportDate,
      sourceType: b,
      totalGrand: s.tBack + s.tNew,
      totalBack: s.tBack,
      totalNew: s.tNew,
      priGrand: s.pBack + s.pNew,
      priBack: s.pBack,
      priNew: s.pNew,
    });
    gtTb += s.tBack;
    gtTn += s.tNew;
    gtPb += s.pBack;
    gtPn += s.pNew;
  }

  summaryRows.push({
    date: reportDate,
    sourceType: 'Grand Total',
    totalGrand: gtTb + gtTn,
    totalBack: gtTb,
    totalNew: gtTn,
    priGrand: gtPb + gtPn,
    priBack: gtPb,
    priNew: gtPn,
  });

  return { summaryRows, excludedDone };
}

function parseYmToken(token: string): [number, number, number | null] | null {
  if (!token) return null;
  const t = token.trim();
  let m = /^(\d{4})[-/](\d{1,2})[-/](\d{1,2})$/.exec(t);
  if (m) {
    const y = Number(m[1]), mo = Number(m[2]), d = Number(m[3]);
    if (mo >= 1 && mo <= 12 && d >= 1 && d <= 31) return [y, mo, d];
  }
  m = /^(\d{4})[-/](\d{1,2})$/.exec(t);
  if (m) {
    const y = Number(m[1]), mo = Number(m[2]);
    if (mo >= 1 && mo <= 12) return [y, mo, null];
  }
  m = /^(\d{1,2})[-/](\d{4})$/.exec(t);
  if (m) {
    const mo = Number(m[1]), y = Number(m[2]);
    if (mo >= 1 && mo <= 12) return [y, mo, null];
  }
  m = /^([A-Za-z]+)\s+(\d{4})$/.exec(t);
  if (m) {
    const mo = MONTH_LOOKUP[m[1].toLowerCase()];
    const y = Number(m[2]);
    if (mo) return [y, mo, null];
  }
  return null;
}

function parseSelectedMonths(spec: string): Set<number> | null {
  if (!spec || !spec.trim()) return null;
  const selected = new Set<number>();
  const parts = spec.trim().split(/[,;\s]+/);
  for (const p of parts) {
    if (!p) continue;
    if (p.includes('-')) {
      const [aRaw, bRaw] = p.split('-', 2);
      const a = MONTH_LOOKUP[aRaw.trim().toLowerCase()];
      const b = MONTH_LOOKUP[bRaw.trim().toLowerCase()];
      if (a && b) {
        if (a <= b) {
          for (let i = a; i <= b; i++) selected.add(i);
        } else {
          for (let i = a; i <= 12; i++) selected.add(i);
          for (let i = 1; i <= b; i++) selected.add(i);
        }
      }
    } else {
      const m = MONTH_LOOKUP[p.trim().toLowerCase()];
      if (m) selected.add(m);
    }
  }
  return selected.size > 0 ? selected : null;
}

type ParsedRange =
  | { kind: 'none' }
  | { kind: 'ym_range'; start: number; end: number; startTuple: [number, number]; endTuple: [number, number] }
  | { kind: 'date_range'; startDay: number; endDay: number; startStr: string; endStr: string }
  | { kind: 'legacy_months'; months: Set<number> };

function parseDateMonthRange(rangeFrom = '', rangeTo = '', legacySpec = ''): ParsedRange {
  let rf = rangeFrom.trim();
  let rt = rangeTo.trim();
  const leg = legacySpec.trim();

  if (!rf && !rt && leg) {
    const parts = leg.split(/\s*(?:to|\.\.|~)\s*/i);
    if (parts.length === 2 && (parseYmToken(parts[0]) || parseYmToken(parts[1]))) {
      rf = parts[0];
      rt = parts[1];
    } else {
      const months = parseSelectedMonths(leg);
      if (months) return { kind: 'legacy_months', months };
      return { kind: 'none' };
    }
  }

  if (!rf && !rt) return { kind: 'none' };

  const tokA = rf ? parseYmToken(rf) : null;
  const tokB = rt ? parseYmToken(rt) : null;
  if (!tokA && !tokB) return { kind: 'none' };

  const hasDay = (tokA && tokA[2] !== null) || (tokB && tokB[2] !== null);
  if (hasDay) {
    const startCal = tokA && tokA[2] !== null
      ? makeCalDate(tokA[0], tokA[1], tokA[2])
      : tokA
      ? makeCalDate(tokA[0], tokA[1], 1)
      : makeCalDate(1900, 1, 1);

    let endCal: CalendarDate | null = null;
    if (tokB && tokB[2] !== null) {
      endCal = makeCalDate(tokB[0], tokB[1], tokB[2]);
    } else if (tokB) {
      const lastDay = new Date(Date.UTC(tokB[0], tokB[1], 0)).getUTCDate();
      endCal = makeCalDate(tokB[0], tokB[1], lastDay);
    } else {
      endCal = makeCalDate(2099, 12, 31);
    }

    if (!startCal || !endCal) return { kind: 'none' };
    let sDay = startCal.dayNum;
    let eDay = endCal.dayNum;
    let sStr = formatCalDate(startCal).slice(0, 10);
    let eStr = formatCalDate(endCal).slice(0, 10);
    if (sDay > eDay) {
      [sDay, eDay] = [eDay, sDay];
      [sStr, eStr] = [eStr, sStr];
    }
    return { kind: 'date_range', startDay: sDay, endDay: eDay, startStr: sStr, endStr: eStr };
  }

  let sTuple: [number, number] = tokA ? [tokA[0], tokA[1]] : [0, 0];
  let eTuple: [number, number] = tokB ? [tokB[0], tokB[1]] : [9999, 12];
  let sNum = sTuple[0] * 100 + sTuple[1];
  let eNum = eTuple[0] * 100 + eTuple[1];
  if (sNum > eNum) {
    [sNum, eNum] = [eNum, sNum];
    [sTuple, eTuple] = [eTuple, sTuple];
  }
  return { kind: 'ym_range', start: sNum, end: eNum, startTuple: sTuple, endTuple: eTuple };
}

export function computeMonthlySideSummary(
  rows: CellValue[][],
  today: CalendarDate,
  selectedMonthsSpec = '',
  rangeFrom = '',
  rangeTo = ''
): { monthlyRows: MonthlySummaryRow[]; matched: number; skippedNoDate: number; rangeLabel: string } {
  const reportDate = formatMdy(today);
  const rng = parseDateMonthRange(rangeFrom, rangeTo, selectedMonthsSpec);

  const buckets = new Map<number, { y: number; m: number; bLc: number; bSrc: number; nLc: number; nSrc: number }>();
  let matched = 0;
  let skippedNoDate = 0;

  for (let i = 0; i < rows.length; i++) {
    const r = rows[i];
    const statusCf = String(r[STATUS_COL_IDX] ?? '').trim().toLowerCase();
    if (statusCf !== 'notdone|site') continue;

    const lcDt = parseDateValue(r[LAST_CHECK_IDX]);
    if (lcDt === null) {
      skippedNoDate++;
      continue;
    }

    const ymKey = lcDt.y * 100 + lcDt.m;
    if (rng.kind === 'date_range') {
      if (lcDt.dayNum < rng.startDay || lcDt.dayNum > rng.endDay) continue;
    } else if (rng.kind === 'ym_range') {
      if (ymKey < rng.start || ymKey > rng.end) continue;
    } else if (rng.kind === 'legacy_months') {
      if (!rng.months.has(lcDt.m)) continue;
    }

    const flagCf = String(r[FLAG_IDX] ?? '').trim().toLowerCase();
    const sideCf = String(r[SIDE_COL_IDX] ?? '').trim().toLowerCase();
    const isLc = sideCf.startsWith('lc');
    const isSrc = sideCf.startsWith('src');

    if (flagCf === 'back' || flagCf === 'new') {
      let b = buckets.get(ymKey);
      if (!b) {
        b = { y: lcDt.y, m: lcDt.m, bLc: 0, bSrc: 0, nLc: 0, nSrc: 0 };
        buckets.set(ymKey, b);
      }
      if (flagCf === 'back') {
        if (isLc) b.bLc++;
        else if (isSrc) b.bSrc++;
      } else {
        if (isLc) b.nLc++;
        else if (isSrc) b.nSrc++;
      }
      matched++;
    }
  }

  const orderedKeys = Array.from(buckets.keys()).sort((a, b) => a - b);
  const monthlyRows: MonthlySummaryRow[] = [];
  let gtBLc = 0;
  let gtBSrc = 0;
  let gtNLc = 0;
  let gtNSrc = 0;

  for (const k of orderedKeys) {
    const s = buckets.get(k)!;
    const rowTot = s.bLc + s.bSrc + s.nLc + s.nSrc;
    monthlyRows.push({
      date: reportDate,
      month: `${s.y}-${MONTH_NAMES[s.m]}`,
      total: rowTot,
      backlogLc: s.bLc,
      backlogSrc: s.bSrc,
      newAddLc: s.nLc,
      newAddSrc: s.nSrc,
    });
    gtBLc += s.bLc;
    gtBSrc += s.bSrc;
    gtNLc += s.nLc;
    gtNSrc += s.nSrc;
  }

  monthlyRows.push({
    date: reportDate,
    month: 'Grand Total',
    total: gtBLc + gtBSrc + gtNLc + gtNSrc,
    backlogLc: gtBLc,
    backlogSrc: gtBSrc,
    newAddLc: gtNLc,
    newAddSrc: gtNSrc,
  });

  let rangeLabel = 'ALL';
  if (rng.kind === 'date_range') rangeLabel = `${rng.startStr} .. ${rng.endStr}`;
  else if (rng.kind === 'ym_range') {
    const sa = rng.startTuple[0] > 0 ? `${String(rng.startTuple[0]).padStart(4, '0')}-${String(rng.startTuple[1]).padStart(2, '0')}` : 'START';
    const sb = rng.endTuple[0] < 9999 ? `${String(rng.endTuple[0]).padStart(4, '0')}-${String(rng.endTuple[1]).padStart(2, '0')}` : 'END';
    rangeLabel = `${sa} .. ${sb}`;
  } else if (rng.kind === 'legacy_months') {
    rangeLabel = `LEGACY_MONTHS(${selectedMonthsSpec})`;
  }

  return { monthlyRows, matched, skippedNoDate, rangeLabel };
}

function sanitizeSheetName(name: string, fallback = 'Sheet1'): string {
  const cleaned = String(name || fallback).replace(/[\\/*?:\[\]]/g, '_').trim();
  return (cleaned || fallback).slice(0, 31);
}

function buildSplitDatasets(rows: CellValue[][], today: CalendarDate) {
  const dmy = `${String(today.d).padStart(2, '0')}-${String(today.m).padStart(2, '0')}-${today.y}`;
  const ddMmm = `${String(today.d).padStart(2, '0')}_${MONTH_NAMES[today.m].toUpperCase()}`;

  const dsPlRows: CellValue[][] = [];
  const needRunRows: CellValue[][] = [];
  const csRunRows: CellValue[][] = [];

  for (let i = 0; i < rows.length; i++) {
    const r = rows[i];
    const statusCf = String(r[STATUS_COL_IDX] ?? '').trim().toLowerCase();
    const stCf = String(r[SOURCE_TYPE_IDX] ?? '').trim().toLowerCase();
    const toolCf = String(r[TOOL_COL_IDX] ?? '').trim().toLowerCase();
    const sideCf = String(r[SIDE_COL_IDX] ?? '').trim().toLowerCase();

    if ((stCf === 'datasheet' || stCf === 'part list') && statusCf !== 'done') {
      dsPlRows.push(r);
    }
    if (statusCf === 'notdone|site') {
      if (toolCf === 'tool') needRunRows.push(r);
      if (sideCf.startsWith('src')) csRunRows.push(r);
    }
  }

  return {
    datasets: {
      ds_pl: { fileName: `DS&PL Not Done ${dmy}.xlsx`, sheetName: sanitizeSheetName(`DS_PL_NotDone_${dmy}`), rows: dsPlRows },
      need_run: { fileName: `Need Run ${dmy}.xlsx`, sheetName: sanitizeSheetName(`Need_Run_${dmy}`), rows: needRunRows },
      cs_run: { fileName: `CS_Run_${ddMmm}.xlsx`, sheetName: sanitizeSheetName(`CS_Run_${ddMmm}`), rows: csRunRows },
    },
    counts: {
      dsPl: dsPlRows.length,
      needRun: needRunRows.length,
      csRun: csRunRows.length,
    } satisfies SplitCounts,
  };
}

async function writeXlsxStreamAtomic(options: {
  outPath: string;
  header: string[];
  rows: unknown[][];
  sheetName: string;
  dateColIndices?: Set<number>;
  summaryRows?: SummaryRow[];
  monthlySummaryRows?: MonthlySummaryRow[];
  logCb?: (msg: string) => void;
  progCb?: (p: number) => void;
  progStart?: number;
  progEnd?: number;
}) {
  await writeFastXlsxAtomic({
    outPath: options.outPath,
    sheets: [
      {
        name: options.sheetName,
        header: options.header,
        rows: options.rows,
        dateColIndices: options.dateColIndices ?? DATE_COL_INDICES,
      },
    ],
    preserveFn: preserveRawValue,
    summaryRows: options.summaryRows,
    monthlySummaryRows: options.monthlySummaryRows,
    logCb: options.logCb,
    progCb: options.progCb,
    progStart: options.progStart ?? 75,
    progEnd: options.progEnd ?? 94,
  });
}

async function writeSplitWorkbookSheets(
  companionPath: string,
  header: string[],
  datasets: ReturnType<typeof buildSplitDatasets>['datasets'],
  counts: SplitCounts,
  logCb?: (msg: string) => void
) {
  await writeFastXlsxAtomic({
    outPath: companionPath,
    sheets: (['ds_pl', 'need_run', 'cs_run'] as const).map((k) => ({
      name: datasets[k].sheetName,
      header,
      rows: datasets[k].rows,
      dateColIndices: DATE_COL_INDICES,
    })),
    preserveFn: preserveRawValue,
  });
  if (logCb) {
    logCb(
      `Split workbook saved: ${path.basename(companionPath)} ` +
      `(DS&PL=${counts.dsPl.toLocaleString()}, NeedRun=${counts.needRun.toLocaleString()}, CS_Run=${counts.csRun.toLocaleString()}).`
    );
  }
}

function writeTextRowsAtomic(outPath: string, header: string[], rows: unknown[][], sep: string, logCb?: (msg: string) => void) {
  const t0 = performance.now();
  const tmpPath = `${outPath}.tmp`;
  const fd = fs.openSync(tmpPath, 'w');
  try {
    fs.writeSync(fd, '\uFEFF' + header.map((v) => (v == null ? '' : String(v))).join(sep) + '\n');
    const chunk: string[] = [];
    for (let i = 0; i < rows.length; i++) {
      const r = rows[i] ?? [];
      const lineVals = new Array<string>(header.length);
      for (let c = 0; c < header.length; c++) {
        let s = cellToTextRaw(c < r.length ? r[c] : '', false);
        if (sep === ',' && (s.includes(',') || s.includes('"') || s.includes('\n'))) {
          s = '"' + s.replace(/"/g, '""') + '"';
        }
        lineVals[c] = s;
      }
      chunk.push(lineVals.join(sep) + '\n');
      if (chunk.length >= 4000) {
        fs.writeSync(fd, chunk.join(''));
        chunk.length = 0;
      }
    }
    if (chunk.length > 0) fs.writeSync(fd, chunk.join(''));
  } finally {
    fs.closeSync(fd);
  }
  fs.renameSync(tmpPath, outPath);
  if (logCb) logCb(`Saved text file (${rows.length.toLocaleString()} rows) in ${((performance.now() - t0) / 1000).toFixed(2)}s.`);
}

async function createZipBundle(zipPath: string, files: Array<{ filePath: string; fileName: string }>): Promise<void> {
  await new Promise<void>((resolve, reject) => {
    const output = fs.createWriteStream(zipPath);
    const archive = new ZipArchive({ store: true });
    output.on('close', () => resolve());
    archive.on('error', (err: Error) => reject(err));
    archive.pipe(output);
    for (const f of files) {
      if (fs.existsSync(f.filePath)) {
        archive.file(f.filePath, { name: f.fileName });
      }
    }
    archive.finalize();
  });
}

function buildPreviewRow(r: CellValue[], rowIndex: number): PreviewRow {
  const lcDt = parseDateValue(r[LAST_CHECK_IDX]);
  return {
    rowIndex,
    partId: normKey(r[PART_ID_COL_IDX]),
    zPart: String(r[0] ?? ''),
    zCompany: String(r[ZCOMP_COL_IDX] ?? ''),
    latestCompany: String(r[LATEST_COMP_IDX] ?? ''),
    flag: String(r[FLAG_IDX] ?? ''),
    status: String(r[STATUS_COL_IDX] ?? ''),
    tool: String(r[TOOL_COL_IDX] ?? ''),
    side: String(r[SIDE_COL_IDX] ?? ''),
    mapping: String(r[MAPPING_COL_IDX] ?? ''),
    moduleName: String(r[MODULE_COL_IDX] ?? ''),
    finalStatusPrev: String(r[FINAL_STATUS_1_IDX] ?? ''),
    finalStatusCurr: String(r[FINAL_STATUS_2_IDX] ?? ''),
    zlc: String(r[ZLC_COL_IDX] ?? ''),
    sourceType: String(r[SOURCE_TYPE_IDX] ?? ''),
    lastCheckDate: lcDt ? formatCalDate(lcDt).slice(0, 10) : String(r[LAST_CHECK_IDX] ?? ''),
    pri: String(r[PRI_COL_IDX] ?? ''),
  };
}

export async function runExtractNew(
  config: ExtractNewConfig,
  outDir: string,
  logCb: (msg: string) => void = () => {},
  progCb: (p: number) => void = () => {}
): Promise<PipelineMetrics> {
  const tAll = performance.now();
  fs.mkdirSync(outDir, { recursive: true });

  let prevHeader: string[] = [];
  let prevPidIdx = -1;
  const prevPids = new Set<string>();

  await streamSheetRowsFast(config.prevPath, {
    label: 'Last Week',
    logCb,
    onReset: () => {
      prevHeader = [];
      prevPidIdx = -1;
      prevPids.clear();
    },
    onHeader: (hdr) => {
      prevHeader = hdr;
      prevPidIdx = findHeaderIdx(prevHeader, 'PartID');
    },
    onRow: (r) => {
      if (prevPidIdx >= 0 && prevPidIdx < r.length) {
        const pid = normKey(r[prevPidIdx]);
        if (pid) prevPids.add(pid);
      }
    },
  });
  if (prevHeader.length === 0) throw new Error('Last Week file is empty.');
  if (prevPidIdx < 0) throw new Error("Column 'PartID' not found in Last Week file.");
  progCb(35);

  let currHeader: string[] = [];
  let currPidIdx = -1;
  let totalCurr = 0;
  const newRows: unknown[][] = [];
  const newPids: string[] = [];
  const seenNewPids = new Set<string>();
  let backCount = 0;

  await streamSheetRowsFast(config.currPath, {
    label: 'Current Week',
    logCb,
    onReset: () => {
      currHeader = [];
      currPidIdx = -1;
      totalCurr = 0;
      newRows.length = 0;
      newPids.length = 0;
      seenNewPids.clear();
      backCount = 0;
    },
    onHeader: (hdr) => {
      currHeader = hdr;
      currPidIdx = findHeaderIdx(currHeader, 'PartID');
    },
    onRow: (r) => {
      if (!r || r.length === 0) return;
      totalCurr++;
      const pid = currPidIdx >= 0 && currPidIdx < r.length ? normKey(r[currPidIdx]) : '';
      if (pid && prevPids.has(pid)) {
        backCount++;
      } else {
        newRows.push(r);
        if (pid && !seenNewPids.has(pid)) {
          seenNewPids.add(pid);
          newPids.push(pid);
        }
      }
    },
  });
  if (currHeader.length === 0) throw new Error('Current Week file is empty.');
  if (currPidIdx < 0) throw new Error("Column 'PartID' not found in Current Week file.");
  progCb(70);

  const safeBase = config.outputBaseName.replace(/[^a-zA-Z0-9._-]/g, '_') || 'New_Only';
  const ext = config.outputFormat === 'csv' ? '.csv' : config.outputFormat === 'txt' ? '.txt' : '.xlsx';
  const mainFileName = `${safeBase}${ext}`;
  const mainOutPath = path.join(outDir, mainFileName);

  if (ext === '.txt') {
    writeTextRowsAtomic(mainOutPath, currHeader, newRows, '\t', logCb);
  } else if (ext === '.csv') {
    writeTextRowsAtomic(mainOutPath, currHeader, newRows, ',', logCb);
  } else {
    await writeXlsxStreamAtomic({
      outPath: mainOutPath,
      header: currHeader,
      rows: newRows,
      sheetName: 'New_Rows',
      dateColIndices: new Set<number>(),
      logCb,
      progCb,
      progStart: 75,
      progEnd: 95,
    });
  }

  const idsFileName = `${safeBase}_PartIDs.txt`;
  const idsOutPath = path.join(outDir, idsFileName);
  fs.writeFileSync(idsOutPath, newPids.join('\n'), 'utf8');

  const artifacts: GeneratedArtifact[] = [
    {
      id: 'main',
      label: `New Rows (${config.outputFormat.toUpperCase()})`,
      fileName: mainFileName,
      filePath: mainOutPath,
      sizeBytes: fs.statSync(mainOutPath).size,
      rowCount: newRows.length,
      kind: 'main',
    },
    {
      id: 'part_ids',
      label: 'Unique New PartIDs',
      fileName: idsFileName,
      filePath: idsOutPath,
      sizeBytes: fs.statSync(idsOutPath).size,
      rowCount: newPids.length,
      kind: 'text',
    },
  ];

  const zipName = `${safeBase}_Bundle.zip`;
  const zipPath = path.join(outDir, zipName);
  await createZipBundle(zipPath, artifacts.map((a) => ({ filePath: a.filePath, fileName: a.fileName })));
  artifacts.push({
    id: 'zip',
    label: 'All Outputs Bundle (ZIP)',
    fileName: zipName,
    filePath: zipPath,
    sizeBytes: fs.statSync(zipPath).size,
    kind: 'zip',
  });

  progCb(100);
  const elapsedSeconds = Number(((performance.now() - tAll) / 1000).toFixed(2));
  logCb(
    `Export New Complete in ${elapsedSeconds.toFixed(2)}s! Current: ${totalCurr.toLocaleString()} | ` +
    `Back: ${backCount.toLocaleString()} | New: ${newRows.length.toLocaleString()} | Unique New PartIDs: ${newPids.length.toLocaleString()}`
  );

  // Build preview rows from first 250 new rows
  const previewRows: PreviewRow[] = [];
  const limit = Math.min(250, newRows.length);
  for (let i = 0; i < limit; i++) {
    const r = newRows[i];
    previewRows.push({
      rowIndex: i + 1,
      partId: currPidIdx < r.length ? normKey(r[currPidIdx]) : '',
      zPart: String(r[0] ?? ''),
      zCompany: String(r[2] ?? r[1] ?? ''),
      latestCompany: String(r[2] ?? ''),
      flag: 'New',
      status: String(r[14] ?? ''),
      tool: String(r[15] ?? ''),
      side: String(r[16] ?? ''),
      mapping: String(r[17] ?? ''),
      moduleName: String(r[18] ?? ''),
      finalStatusPrev: '',
      finalStatusCurr: '',
      zlc: String(r[6] ?? ''),
      sourceType: '',
      lastCheckDate: '',
      pri: String(r[7] ?? ''),
    });
  }

  return {
    mode: 'extract_new',
    elapsedSeconds,
    totalRows: totalCurr,
    backCount,
    newCount: newRows.length,
    uniqueNewPartIds: newPids.length,
    masterMatched: 0,
    missingInMasterCount: 0,
    excludedDoneInSummary: 0,
    monthlyMatched: 0,
    monthlyNoDate: 0,
    rangeLabel: 'N/A',
    statusCounts: { done: 0, obs: 0, outScope: 0, notDoneOther: 0, notDoneSite: 0, unchanged: 0 },
    splitCounts: { dsPl: 0, needRun: 0, csRun: 0 },
    summaryRows: [],
    monthlySummaryRows: [],
    artifacts,
    previewRows,
  };
}

export async function runPipeline(
  config: PipelineConfig,
  outDir: string,
  logCb: (msg: string) => void = () => {},
  progCb: (p: number) => void = () => {}
): Promise<{ metrics: PipelineMetrics; outRows: CellValue[][]; today: CalendarDate }> {
  const tAll = performance.now();
  fs.mkdirSync(outDir, { recursive: true });
  const today = getReferenceToday(config.clientDate);

  // 1. Stream Current Week (keep only first 24 columns + needed PartIDs)
  let currHeader: string[] = [];
  let currPidIdx = -1;
  const currData: unknown[][] = [];
  const neededPids = new Set<string>();
  const currPidsList: string[] = [];

  await streamSheetRowsFast(config.currPath, {
    label: 'Current Week',
    logCb,
    onReset: () => {
      currHeader = [];
      currPidIdx = -1;
      currData.length = 0;
      neededPids.clear();
      currPidsList.length = 0;
    },
    onHeader: (hdr) => {
      currHeader = hdr;
      currPidIdx = findHeaderIdx(currHeader, 'PartID');
    },
    onRow: (r) => {
      const pid = currPidIdx >= 0 && currPidIdx < r.length ? normKey(r[currPidIdx]) : '';
      currData.push(r.length > MASTER_START_IDX ? r.slice(0, MASTER_START_IDX) : r);
      currPidsList.push(pid);
      if (pid) neededPids.add(pid);
    },
  });
  if (currHeader.length === 0) throw new Error('Current Week file is empty.');
  if (currPidIdx < 0) throw new Error("Column 'PartID' not found in Current Week file.");
  progCb(35);

  // 2. Stream Last Week & keep ONLY matching PartIDs (up to 80 cols)
  let prevHeader: string[] = [];
  let prevPidIdx = -1;
  const prevMap = new Map<string, unknown[]>();

  await streamSheetRowsFast(config.prevPath, {
    label: 'Last Week',
    logCb,
    onReset: () => {
      prevHeader = [];
      prevPidIdx = -1;
      prevMap.clear();
    },
    onHeader: (hdr) => {
      prevHeader = hdr;
      prevPidIdx = findHeaderIdx(prevHeader, 'PartID');
    },
    onRow: (r) => {
      if (prevPidIdx >= 0 && prevPidIdx < r.length) {
        const pid = normKey(r[prevPidIdx]);
        if (pid && neededPids.has(pid) && !prevMap.has(pid)) {
          prevMap.set(pid, r.length > TARGET_LEN ? r.slice(0, TARGET_LEN) : r);
        }
      }
    },
  });
  if (prevHeader.length === 0) throw new Error('Last Week file is empty.');
  if (prevPidIdx < 0) throw new Error("Column 'PartID' not found in Last Week file.");
  logCb(`Indexed ${prevMap.size.toLocaleString()} matching PartIDs from Last Week.`);
  progCb(48);

  // 3. Stream Master ONLY for New PartIDs & duplicate OnlineSource only on matched rows
  const newNeededPids = new Set<string>();
  for (const pid of neededPids) {
    if (!prevMap.has(pid)) newNeededPids.add(pid);
  }

  const masterMap = new Map<string, unknown[]>();
  if (config.masterPath && newNeededPids.size > 0) {
    let masterHeader: string[] = [];
    let mPidIdxOrig = -1;
    let onlineIdx = -1;

    await streamSheetRowsFast(config.masterPath, {
      label: 'Master',
      logCb,
      onReset: () => {
        masterHeader = [];
        mPidIdxOrig = -1;
        onlineIdx = -1;
        masterMap.clear();
      },
      onHeader: (hdr) => {
        masterHeader = hdr;
        mPidIdxOrig = findHeaderIdx(masterHeader, 'PartID');
        onlineIdx = findHeaderIdx(masterHeader, 'OnlineSource');
      },
      onRow: (r) => {
        if (mPidIdxOrig < 0 || mPidIdxOrig >= r.length) return;
        const pid = normKey(r[mPidIdxOrig]);
        if (pid && newNeededPids.has(pid) && !masterMap.has(pid)) {
          if (onlineIdx >= 0) {
            const copy = r.slice();
            while (copy.length <= onlineIdx) copy.push('');
            copy.splice(onlineIdx + 1, 0, copy[onlineIdx]);
            masterMap.set(pid, copy);
          } else {
            masterMap.set(pid, r);
          }
        }
      },
    });
    if (masterHeader.length === 0) throw new Error('Master file is empty.');
    if (mPidIdxOrig < 0) throw new Error("Column 'PartID' not found in Master file.");
    logCb(`Indexed ${masterMap.size.toLocaleString()} matching New PartIDs from Master.`);
  }
  progCb(56);

  // 4. Merge rows & immediately release input maps
  const tMerge = performance.now();
  let outRows: CellValue[][] = new Array(currData.length);
  let backCount = 0;
  let newCount = 0;
  let masterMatched = 0;
  const missingMasterPids: string[] = [];
  const seenMissing = new Set<string>();

  for (let i = 0; i < currData.length; i++) {
    const r = currData[i];
    const pid = currPidsList[i];
    const prevR = pid ? prevMap.get(pid) : undefined;
    if (prevR !== undefined) {
      backCount++;
      outRows[i] = buildBackRow(prevR);
    } else {
      newCount++;
      const mRow = config.masterPath && pid ? masterMap.get(pid) ?? null : null;
      if (mRow !== null) {
        masterMatched++;
      } else if (config.masterPath && pid && !seenMissing.has(pid)) {
        seenMissing.add(pid);
        missingMasterPids.push(pid);
      }
      outRows[i] = buildNewRowExact(r, mRow);
    }
  }
  prevMap.clear();
  masterMap.clear();
  currData.length = 0;
  currPidsList.length = 0;

  logCb(`Merged ${outRows.length.toLocaleString()} rows in ${((performance.now() - tMerge) / 1000).toFixed(2)}s.`);
  progCb(62);

  // 5. Tool Mapping
  if (config.toolMappingPath) {
    outRows = applyToolMappingWorkbook(outRows, config.toolMappingPath, config.toolMappingMode, logCb);
  }
  progCb(65);

  // 6. Sourcing Status + Side
  outRows = await applySourcingStatusWorkbook(outRows, config.sourcingPath, config.sourcingMode, neededPids, logCb);
  outRows = applySideFromFinalStatus(outRows, today, logCb);
  progCb(69);

  // 7. Extra Lookup files
  if (config.extraSpecs.length > 0) {
    outRows = await applyExtraLookups(BOOK6_TEMPLATE_HEADERS, outRows, config.extraSpecs, logCb);
  }
  progCb(72);

  // 8. Status Rules
  const statusRes = applyStatusRules(outRows, today, logCb);
  outRows = statusRes.rows;
  progCb(73);

  // 9. Summaries
  const { summaryRows, excludedDone } = computeSummaryRows(outRows, today);
  const gt = summaryRows[summaryRows.length - 1];
  logCb(
    `Summary (excl. Done=${excludedDone.toLocaleString()}) -> Total=${gt.totalGrand.toLocaleString()} ` +
    `(BACK=${gt.totalBack.toLocaleString()}, New=${gt.totalNew.toLocaleString()}) | ` +
    `Pri=${gt.priGrand.toLocaleString()} (BACK=${gt.priBack.toLocaleString()}, New=${gt.priNew.toLocaleString()})`
  );

  const { monthlyRows, matched: mMatched, skippedNoDate: mNoDate, rangeLabel } = computeMonthlySideSummary(
    outRows,
    today,
    config.legacyMonthsSpec,
    config.rangeFrom,
    config.rangeTo
  );
  const mGt = monthlyRows[monthlyRows.length - 1];
  logCb(
    `Monthly_Summary (NotDone|Site=${mMatched.toLocaleString()}, NoDate=${mNoDate.toLocaleString()}, Range='${rangeLabel}') -> ` +
    `Total=${mGt.total.toLocaleString()} | Back(LC=${mGt.backlogLc.toLocaleString()}, SRC=${mGt.backlogSrc.toLocaleString()}) | ` +
    `New(LC=${mGt.newAddLc.toLocaleString()}, SRC=${mGt.newAddSrc.toLocaleString()})`
  );

  // 10. Write main XLSX
  const safeBase = config.outputBaseName.replace(/[^a-zA-Z0-9._-]/g, '_') || 'Weekly_Report_Merged';
  const mainFileName = safeBase.toLowerCase().endsWith('.xlsx') ? safeBase : `${safeBase}.xlsx`;
  const mainOutPath = path.join(outDir, mainFileName);
  const baseNoExt = mainFileName.replace(/\.xlsx$/i, '');

  await writeXlsxStreamAtomic({
    outPath: mainOutPath,
    header: BOOK6_TEMPLATE_HEADERS,
    rows: outRows,
    sheetName: 'Sheet1',
    dateColIndices: DATE_COL_INDICES,
    summaryRows,
    monthlySummaryRows: monthlyRows,
    logCb,
    progCb,
    progStart: 75,
    progEnd: 94,
  });

  const artifacts: GeneratedArtifact[] = [
    {
      id: 'main',
      label: 'Merged Weekly Report (Sheet1 + Summary + Monthly_Summary)',
      fileName: mainFileName,
      filePath: mainOutPath,
      sizeBytes: fs.statSync(mainOutPath).size,
      rowCount: outRows.length,
      kind: 'main',
    },
  ];

  // Missing in Master
  if (missingMasterPids.length > 0) {
    const missName = `${baseNoExt}_Missing_In_Master.txt`;
    const missPath = path.join(outDir, missName);
    fs.writeFileSync(missPath, missingMasterPids.join('\n'), 'utf8');
    logCb(`Missing in Master: ${missingMasterPids.length.toLocaleString()} (saved: ${missName})`);
    artifacts.push({
      id: 'missing_master',
      label: 'Missing in Master PartIDs',
      fileName: missName,
      filePath: missPath,
      sizeBytes: fs.statSync(missPath).size,
      rowCount: missingMasterPids.length,
      kind: 'text',
    });
  }

  // 11. Export Split Reports
  const { datasets, counts: splitCounts } = buildSplitDatasets(outRows, today);
  if (config.exportSplits) {
    progCb(95);
    if (config.splitMode === 'sheets_in_workbook') {
      const compName = `${baseNoExt}_Operational_Splits.xlsx`;
      const compPath = path.join(outDir, compName);
      await writeSplitWorkbookSheets(compPath, BOOK6_TEMPLATE_HEADERS, datasets, splitCounts, logCb);
      artifacts.push({
        id: 'splits_wb',
        label: 'Operational Splits Workbook (3 Tabs)',
        fileName: compName,
        filePath: compPath,
        sizeBytes: fs.statSync(compPath).size,
        rowCount: splitCounts.dsPl + splitCounts.needRun + splitCounts.csRun,
        kind: 'split',
      });
    } else {
      const splitLabels: Record<'ds_pl' | 'need_run' | 'cs_run', string> = {
        ds_pl: 'DS & PL Not Done',
        need_run: 'Need Run (Tool)',
        cs_run: 'CS Run (Sourcing Side)',
      };
      await Promise.all(
        (['ds_pl', 'need_run', 'cs_run'] as const).map(async (key) => {
          const ds = datasets[key];
          const fPath = path.join(outDir, ds.fileName);
          await writeXlsxStreamAtomic({
            outPath: fPath,
            header: BOOK6_TEMPLATE_HEADERS,
            rows: ds.rows,
            sheetName: ds.sheetName,
            dateColIndices: DATE_COL_INDICES,
          });
          logCb(`Split file saved: ${ds.fileName} (${ds.rows.length.toLocaleString()} rows).`);
          artifacts.push({
            id: `split_${key}`,
            label: splitLabels[key],
            fileName: ds.fileName,
            filePath: fPath,
            sizeBytes: fs.statSync(fPath).size,
            rowCount: ds.rows.length,
            kind: 'split',
          });
        })
      );
    }

    const manifestName = `${baseNoExt}_Split_Manifest.txt`;
    const manifestPath = path.join(outDir, manifestName);
    const lines = [
      `Generated At: ${new Date().toISOString()}`,
      `Source Workbook: ${mainFileName}`,
      `Export Mode: ${config.splitMode}`,
      `DS&PL Not Done rows: ${splitCounts.dsPl.toLocaleString()}`,
      `Need Run rows: ${splitCounts.needRun.toLocaleString()}`,
      `CS_Run rows: ${splitCounts.csRun.toLocaleString()}`,
      'Files:',
      ...artifacts.filter((a) => a.kind === 'split').map((a) => `  - ${a.fileName}`),
    ];
    fs.writeFileSync(manifestPath, lines.join('\n') + '\n', 'utf8');
    artifacts.push({
      id: 'manifest',
      label: 'Split Manifest',
      fileName: manifestName,
      filePath: manifestPath,
      sizeBytes: fs.statSync(manifestPath).size,
      kind: 'text',
    });
  }

  // Bundle ZIP for one-click download
  progCb(98);
  const zipName = `${baseNoExt}_All_Outputs.zip`;
  const zipPath = path.join(outDir, zipName);
  await createZipBundle(zipPath, artifacts.map((a) => ({ filePath: a.filePath, fileName: a.fileName })));
  artifacts.push({
    id: 'zip',
    label: 'All Outputs Bundle (ZIP)',
    fileName: zipName,
    filePath: zipPath,
    sizeBytes: fs.statSync(zipPath).size,
    kind: 'zip',
  });

  progCb(100);
  const elapsedSeconds = Number(((performance.now() - tAll) / 1000).toFixed(2));
  logCb(
    `Completed in ${elapsedSeconds.toFixed(2)}s! Total Rows: ${(backCount + newCount).toLocaleString()} | ` +
    `Back: ${backCount.toLocaleString()} | New: ${newCount.toLocaleString()} | ` +
    `Master Matched: ${masterMatched.toLocaleString()}`
  );

  // Build preview sample (first 300 rows)
  const previewLimit = Math.min(300, outRows.length);
  const previewRows: PreviewRow[] = new Array(previewLimit);
  for (let i = 0; i < previewLimit; i++) {
    previewRows[i] = buildPreviewRow(outRows[i], i + 1);
  }

  const metrics: PipelineMetrics = {
    mode: 'merge',
    elapsedSeconds,
    totalRows: backCount + newCount,
    backCount,
    newCount,
    masterMatched,
    missingInMasterCount: missingMasterPids.length,
    excludedDoneInSummary: excludedDone,
    monthlyMatched: mMatched,
    monthlyNoDate: mNoDate,
    rangeLabel,
    statusCounts: statusRes.counts,
    splitCounts,
    summaryRows,
    monthlySummaryRows: monthlyRows,
    artifacts,
    previewRows,
  };

  return { metrics, outRows, today };
}
