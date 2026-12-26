/**
 * BẢNG ĐỐI CHIẾU Excel mẫu ↔ chữ PDF mẫu, tính bằng code (không AI) để model yếu chỉ còn việc dễ:
 * với mỗi sheet của Excel mẫu tìm dòng tiêu đề cột, các dòng dữ liệu ứng với PDF mẫu, rồi với từng cột
 * chỉ ra giá trị ô nằm ở dòng chữ nào của PDF (D1, D2… = số thứ tự dòng trong chữ PDF, đếm từ 1).
 * Chữ PDF được lập chỉ mục một lần (4-gram, từ, số, ngày) nên Excel lớn + PDF dài vẫn nhanh.
 */

import type { WorkBook } from 'xlsx';
import { readExcelBook } from './stock-issue.doc';

export type MatchKind = 'verbatim' | 'combined' | 'formula' | 'stt' | 'fixed' | 'empty' | 'missing' | 'nomatch';
export type HitHow = 'exact' | 'piece' | 'word' | 'contains' | 'loose' | 'number' | 'percent' | 'date' | 'day' | 'datepart';

/** Một chỗ trong chữ PDF chứa giá trị: line = số dòng (1 = D1), lines > 1 khi giá trị vắt qua 2 dòng liền nhau. */
export interface LineHit { line: number; lines: number; text: string; found: string; how: HitHow }
export interface CellPart { value: string; hits: LineHit[] }
export interface CellMatch {
  /** Số dòng trong Excel (1 = dòng 1). */
  row: number;
  value: string;
  hits: LineHit[];
  /** Ô ghép từ nhiều chỗ: từng phần + chữ nối giữa các phần. */
  parts?: CellPart[];
  separators?: string[];
  isDate?: boolean;
  hasTime?: boolean;
}
export interface ColumnMatch {
  letter: string;
  index: number;
  header: string;
  width?: number;
  numFmt?: string;
  kind: MatchKind;
  /** Công thức Excel mẫu (ô đầu) và dạng {row} để chép vào value. */
  formula?: string;
  template?: string;
  sum: boolean;
  /** Mọi dòng của PDF mẫu cùng một giá trị. */
  same: boolean;
  /** "doc" = thông tin chung của giấy tờ (f.<key>), "item" = của dòng lặp (i.<key>); không rõ thì bỏ trống. */
  scope?: 'doc' | 'item';
  /** scope "item" mà mọi dòng cùng giá trị: dòng chữ PDF của từng dòng lặp. */
  itemLines?: number[];
  cells: CellMatch[];
}
export interface SubtitleHit { text: string; line: number; how: 'words' | 'date' }
export interface SheetMatch {
  name: string;
  title: string;
  /** Dòng phụ đề (giữa tiêu đề và dòng tiêu đề cột) + các đoạn thấy trong PDF. */
  subtitle: string;
  subtitleHits: SubtitleHit[];
  /** Số dòng Excel của dòng tiêu đề cột (-1 = không tìm thấy). */
  headerRow: number;
  /** Số dòng Excel ứng với PDF mẫu. */
  rows: number[];
  /** true = Excel mẫu không có dòng nào của PDF mẫu (không so được từng ô). */
  guessed: boolean;
  /** PDF mẫu chỉ ứng với 1 dòng Excel nhưng sheet là danh sách dòng hàng (phiếu khác có nhiều dòng / cột kiểu mặt hàng) → rows "item". */
  rowsHint?: 'item';
  /** Excel mẫu làm từ phiếu khác: số chứng từ (cột mọi dòng cùng giá trị, hoặc ghi ở phần đầu sheet) không có trong PDF mẫu. */
  otherDoc?: string;
  dataRows: number;
  columns: ColumnMatch[];
}

type RawCell = { v: string | number | boolean | null; t: string; f?: string; z?: string; w?: string };
type SimpleDate = { y: number; m: number; d: number; h?: number; mi?: number };
type Ssf = { is_date(format: string): boolean } | undefined;

/** Giới hạn để không chặn máy chủ lâu: số dòng Excel / cột xét, số dòng Excel phân tích từng ô. */
const MAX_EXCEL_ROWS = 400;
const MAX_EXCEL_COLS = 40;
const MAX_DETAIL_ROWS = 60;

// ---------- chuẩn hóa ----------

const norm = (text: string) => text.normalize('NFC').toLowerCase().replace(/\s+/g, ' ').trim();
/** Chỉ giữ chữ + số (bỏ dấu cách, dấu câu) — người gõ tay Excel hay sửa những thứ này. */
const loose = (text: string) => text.normalize('NFC').toLowerCase().replace(/[^\p{L}\p{N}]+/gu, '');
const pad = (value: number) => String(value).padStart(2, '0');
const cut = (text: string, max = 110) => (text.length > max ? `${text.slice(0, max)}…` : text);
const numberKey = (value: number) => Math.round(value * 1e6) / 1e6;

const columnLetter = (index: number) => {
  let text = '';
  for (let rest = index + 1; rest > 0; rest = Math.floor((rest - 1) / 26)) text = String.fromCharCode(65 + ((rest - 1) % 26)) + text;
  return text;
};

// ---------- ngày ----------

interface FoundDate extends SimpleDate { start: number; end: number; text: string }

const MONTHS: Record<string, number> = { jan: 1, feb: 2, mar: 3, apr: 4, may: 5, jun: 6, jul: 7, aug: 8, sep: 9, oct: 10, nov: 11, dec: 12 };

/** Mọi ngày (giờ) trong một đoạn chữ: "07:23 29 tháng 12, 2025", "29/12/2025 07:23", "2025-12-29 07:23", "ngày 5 tháng 1 năm 2026", "Dec 29, 2025"… */
export function datesIn(text: string): FoundDate[] {
  // Mọi dạng ngày đều có năm 4 chữ số — lọc nhanh trước khi chạy các biểu thức.
  if (!/\d{4}/.test(text)) return [];
  const found: FoundDate[] = [];
  const add = (match: RegExpExecArray, y: string, m: string, d: string, h?: string, mi?: string) => {
    const date: FoundDate = { y: Number(y), m: Number(m), d: Number(d), start: match.index, end: match.index + match[0].length, text: match[0] };
    if (h !== undefined && mi !== undefined) { date.h = Number(h); date.mi = Number(mi); }
    if (date.m >= 1 && date.m <= 12 && date.d >= 1 && date.d <= 31 && date.y >= 1900 && date.y <= 2100) found.push(date);
  };
  const scan = (pattern: RegExp, pick: (match: RegExpExecArray) => void) => {
    for (let match = pattern.exec(text); match; match = pattern.exec(text)) pick(match);
  };
  const T = '(\\d{1,2}):(\\d{2})(?::\\d{2})?';
  const VN = '(\\d{1,2})\\s*tháng\\s*(\\d{1,2})\\s*(?:,|năm)?\\s*(\\d{4})';
  scan(new RegExp(`(?<!\\d)${T}\\s+${VN}`, 'giu'), (m) => add(m, m[5], m[4], m[3], m[1], m[2]));
  scan(new RegExp(`(?<!\\d)${VN}(?:,?\\s+(?:lúc\\s+)?${T})?`, 'giu'), (m) => add(m, m[3], m[2], m[1], m[4], m[5]));
  scan(new RegExp(`(?<!\\d)${T}\\s+(\\d{1,2})[/.-](\\d{1,2})[/.-](\\d{4})(?!\\d)`, 'gu'), (m) => add(m, m[5], m[4], m[3], m[1], m[2]));
  scan(new RegExp(`(?<!\\d)(\\d{1,2})[/.-](\\d{1,2})[/.-](\\d{4})(?!\\d)(?:,?\\s+${T})?`, 'gu'), (m) => add(m, m[3], m[2], m[1], m[4], m[5]));
  scan(new RegExp(`(?<!\\d)(\\d{4})-(\\d{1,2})-(\\d{1,2})(?!\\d)(?:[ T]${T})?`, 'gu'), (m) => add(m, m[1], m[2], m[3], m[4], m[5]));
  scan(/\b(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*\.?\s+(\d{1,2}),?\s+(\d{4})(?:,?\s+(\d{1,2}):(\d{2}))?/giu, (m) => add(m, m[3], String(MONTHS[m[1].toLowerCase()]), m[2], m[4], m[5]));
  // Trùng chỗ nhau thì giữ đoạn dài hơn.
  found.sort((a, b) => a.start - b.start || b.end - a.end);
  const kept: FoundDate[] = [];
  for (const date of found) {
    const last = kept[kept.length - 1];
    if (last && date.start < last.end) {
      if (date.end - date.start > last.end - last.start) kept[kept.length - 1] = date;
      continue;
    }
    kept.push(date);
  }
  return kept;
}

const showDate = (date: SimpleDate) => `${pad(date.d)}/${pad(date.m)}/${date.y}${date.h !== undefined ? ` ${pad(date.h)}:${pad(date.mi ?? 0)}` : ''}`;
const dayKey = (date: SimpleDate) => `${date.y}-${date.m}-${date.d}`;

/** Số ngày Excel → ngày giờ. */
function serialDate(serial: number, withTime: boolean): SimpleDate {
  const date = new Date(Math.round((serial - 25569) * 86400000));
  const value: SimpleDate = { y: date.getUTCFullYear(), m: date.getUTCMonth() + 1, d: date.getUTCDate() };
  if (withTime) { value.h = date.getUTCHours(); value.mi = date.getUTCMinutes(); }
  return value;
}

// ---------- số ----------

// Số đứng riêng: không dính chữ cái hai bên, không là một khúc của mã nối "-" (mã "VT02", "M3", "FBADS-053", "29-0123456-9"
// không phải số 2, 3, 53…). Số âm "-38.067" (trước dấu "-" là khoảng trắng / đầu dòng) vẫn là số.
const NUMBER = /(?<![\p{L}\d.,])(?<![\p{L}\d]-)\d[\d.,]*(?<=\d)(?![\p{L}\d]|-[\p{L}\d])(\s*%)?/gu;

/**
 * Dấu thập phân của giấy tờ, suy từ các số in trên đó: "694.124", "1.762.694", "0,5" → "," (kiểu VN: "." ngăn nghìn);
 * "1,200,000", "0.5" → ".". Không đủ dấu hiệu thì coi là kiểu VN.
 */
export function guessDecimal(lines: string[]): '.' | ',' {
  let vn = 0;
  let en = 0;
  for (const line of lines) {
    for (const match of line.matchAll(NUMBER)) {
      const raw = match[0].replace(/\s*%$/, '');
      if (/^\d{1,3}(\.\d{3})+(,\d+)?$/.test(raw) || /^\d+,\d{1,2}$/.test(raw)) vn += 1;
      else if (/^\d{1,3}(,\d{3})+(\.\d+)?$/.test(raw) || /^\d+\.\d{1,2}$/.test(raw)) en += 1;
    }
  }
  return en > vn ? '.' : ',';
}

/** Các số in trong một dòng, đọc theo dấu thập phân của giấy tờ ("5.000" kiểu VN = 5000, không phải 5). */
function numbersIn(text: string, decimal: '.' | ',') {
  const out: { raw: string; value: number; percent: boolean; start: number }[] = [];
  for (const match of text.matchAll(NUMBER)) {
    const raw = match[0].replace(/\s*%$/, '');
    const plain = decimal === ',' ? raw.replace(/\./g, '').replace(',', '.') : raw.replace(/,/g, '');
    if (!/^\d+(\.\d+)?$/.test(plain)) continue;
    // Số âm "-1.200.000": dấu "-" đứng ngay trước, và trước nó không phải chữ / số (không phải mã "A-12").
    const at = match.index!;
    const negative = at > 0 && text[at - 1] === '-' && (at < 2 || !/[\p{L}\p{N}]/u.test(text[at - 2]));
    out.push({ raw: negative ? `-${match[0]}` : match[0], value: negative ? -Number(plain) : Number(plain), percent: !!match[1], start: negative ? at - 1 : at });
  }
  return out;
}

// ---------- chỉ mục chữ PDF ----------

interface PdfLine { number: number; text: string; plain: string; norm: string; loose: string; pieces: string[]; words: Set<string> }
interface PdfIndex {
  lines: PdfLine[];
  decimal: '.' | ',';
  /** 4-gram (của chữ "loose" từng dòng) → các dòng có nó. */
  grams: Map<string, number[]>;
  /** Từ / mẩu (loose) → các dòng có nó (cho giá trị ngắn: chỉ khớp nguyên từ / nguyên mẩu). */
  words: Map<string, number[]>;
  numbers: Map<number, { line: number; raw: string }[]>;
  percents: Map<number, { line: number; raw: string }[]>;
  dates: Map<string, { line: number; date: FoundDate }[]>;
}

const pushTo = <T>(map: Map<string | number, T[]>, key: string | number, value: T) => {
  const list = map.get(key);
  if (list) list.push(value); else map.set(key, [value]);
};

function buildIndex(texts: string[]): PdfIndex {
  const decimal = guessDecimal(texts);
  const index: PdfIndex = { lines: [], decimal, grams: new Map(), words: new Map(), numbers: new Map(), percents: new Map(), dates: new Map() };
  const strip = (text: string) => text.replace(/[^\p{L}\p{N}]+/gu, '');
  texts.forEach((text, i) => {
    const plain = text.split(' | ').join(' ');
    const lower = norm(plain);
    const pieces = text.split(' | ').map(norm);
    const words = new Set([...lower.split(' ').map(strip), ...pieces.map(strip)].filter(Boolean));
    const line: PdfLine = { number: i + 1, text, plain, norm: lower, loose: strip(lower), pieces, words };
    index.lines.push(line);
    const grams = new Set<string>();
    for (let at = 0; at + 4 <= line.loose.length; at += 1) grams.add(line.loose.slice(at, at + 4));
    for (const gram of grams) pushTo(index.grams as Map<string, number[]>, gram, i);
    for (const word of words) pushTo(index.words as Map<string, number[]>, word, i);
    const dates = datesIn(plain);
    for (const number of numbersIn(plain, decimal)) {
      // Số nằm trong một ngày ("tháng 11", "30/11/2026", "09:19") không phải số đứng riêng — không để "11" / "12" của ngày
      // khớp số phiếu 11 / 12 hay số lượng.
      if (dates.some((date) => number.start >= date.start && number.start < date.end)) continue;
      pushTo(index.numbers as Map<number, { line: number; raw: string }[]>, numberKey(number.value), { line: i, raw: number.raw });
      if (number.percent) pushTo(index.percents as Map<number, { line: number; raw: string }[]>, numberKey(number.value / 100), { line: i, raw: number.raw });
    }
    for (const date of dates) pushTo(index.dates as Map<string, { line: number; date: FoundDate }[]>, dayKey(date), { line: i, date });
  });
  return index;
}

/** Các dòng có thể chứa chuỗi loose q (q dài ≥ 4): giao các dòng có 3 gram HIẾM NHẤT của q (gram hay gặp không lọc được gì). */
function gramLines(index: PdfIndex, q: string): number[] {
  const lists: number[][] = [];
  // Lấy mẫu tối đa 8 gram rải đều (chuỗi dài không cần xét hết từng gram).
  const count = q.length - 3;
  const step = Math.max(1, Math.floor(count / 8));
  for (let at = 0; at < count; at += step) {
    const list = index.grams.get(q.slice(at, at + 4));
    if (!list) return [];
    lists.push(list);
  }
  lists.sort((a, b) => a.length - b.length);
  const [shortest, ...rest] = lists.slice(0, 3);
  if (!shortest) return [];
  // Danh sách dòng của mỗi gram đã tăng dần (thêm theo thứ tự dòng) → giao bằng hai con trỏ, không dựng Set.
  let result = shortest;
  for (const list of rest) {
    const next: number[] = [];
    let j = 0;
    for (const line of result) {
      while (j < list.length && list[j] < line) j += 1;
      if (j < list.length && list[j] === line) next.push(line);
    }
    result = next;
  }
  return result;
}

const HOW_RANK: Record<HitHow, number> = { exact: 0, piece: 1, date: 2, number: 2, percent: 2, word: 3, contains: 3, loose: 4, day: 5, datepart: 2 };

/** Chỗ khớp tốt nhất lên trước: khớp chặt hơn, rồi giá trị chiếm phần lớn dòng hơn (vd "07:23 29 tháng 12, 2025" đứng riêng một dòng). */
function rank(hits: LineHit[]) {
  if (hits.length < 2) return hits;
  // Độ phủ tính một lần cho mỗi chỗ khớp (không tính lại ở mỗi lần so khi sắp xếp).
  const cover = new Map(hits.map((hit) => [hit, loose(hit.found).length / Math.max(1, loose(hit.text).length)]));
  return hits.sort((a, b) => HOW_RANK[a.how] - HOW_RANK[b.how] || cover.get(b)! - cover.get(a)! || a.line - b.line);
}

const hitAt = (line: PdfLine, found: string, how: HitHow): LineHit => ({ line: line.number, lines: 1, text: line.text, found, how });

/**
 * Giá trị chữ: nguyên cả dòng / một mẩu / nằm trong dòng / gần đúng (khác dấu cách, dấu câu) / vắt qua 2 dòng.
 * Giá trị ngắn (dưới 4 chữ cái/số, vd "PX1", "Cái") chỉ nhận khi khớp NGUYÊN TỪ hoặc nguyên mẩu, tránh khớp bừa.
 */
function textHits(value: string, index: PdfIndex): LineHit[] {
  const wanted = norm(value);
  const wantedLoose = loose(value);
  if (!wantedLoose) return [];
  const hits: LineHit[] = [];
  if (wantedLoose.length < 4) {
    for (const i of index.words.get(wantedLoose) ?? []) {
      const line = index.lines[i];
      hits.push(hitAt(line, value, line.norm === wanted ? 'exact' : line.pieces.includes(wanted) ? 'piece' : 'word'));
    }
    return rank(hits);
  }
  for (const i of gramLines(index, wantedLoose)) {
    const line = index.lines[i];
    if (line.norm === wanted) hits.push(hitAt(line, value, 'exact'));
    else if (line.pieces.includes(wanted)) hits.push(hitAt(line, value, 'piece'));
    else if (line.norm.includes(wanted)) hits.push(hitAt(line, value, 'contains'));
    else if (line.loose === wantedLoose || (line.loose.includes(wantedLoose) && wantedLoose.length >= Math.min(8, line.loose.length))) hits.push(hitAt(line, value, 'loose'));
  }
  // Mã ngắn khác dấu câu ("PX-12" ↔ "PX12", "TS1.292" ↔ "TS1292"): nhận gần đúng khi khớp NGUYÊN một từ / mẩu của dòng.
  if (!hits.length && /\d/.test(wantedLoose) && /\p{L}/u.test(wantedLoose)) {
    for (const i of index.words.get(wantedLoose) ?? []) hits.push(hitAt(index.lines[i], value, 'loose'));
  }
  if (hits.length || wantedLoose.length < 8) return rank(hits);
  // Giá trị dài bị ngắt sang dòng dưới: dòng chứa 4 chữ đầu + dòng kế chứa 4 chữ cuối.
  const starts = new Set(index.grams.get(wantedLoose.slice(0, 4)) ?? []);
  for (const i of starts) {
    const next = index.lines[i + 1];
    if (!next) continue;
    const joined = index.lines[i].loose + next.loose;
    if (joined.includes(wantedLoose) && !index.lines[i].loose.includes(wantedLoose) && !next.loose.includes(wantedLoose)) {
      hits.push({ line: index.lines[i].number, lines: 2, text: `${index.lines[i].text} ⏎ ${next.text}`, found: value, how: 'loose' });
    }
  }
  return rank(hits);
}

function numberHits(value: number, index: PdfIndex, percentToo: boolean): LineHit[] {
  const seen = new Set<number>();
  const hits: LineHit[] = [];
  for (const found of index.numbers.get(numberKey(value)) ?? []) {
    if (!seen.has(found.line)) { seen.add(found.line); hits.push(hitAt(index.lines[found.line], found.raw, 'number')); }
  }
  if (percentToo) {
    for (const found of index.percents.get(numberKey(value)) ?? []) {
      if (!seen.has(found.line)) { seen.add(found.line); hits.push(hitAt(index.lines[found.line], found.raw, 'percent')); }
    }
  }
  return rank(hits);
}

/** Cột chỉ ghi một phần của ngày: tiêu đề "Năm" / "Tháng" / "Ngày" (hoặc tiếng Anh) mà ô là số. */
function datePartOf(header: string): 'y' | 'm' | 'd' | null {
  if (/^\s*(năm|year)(?![\p{L}])/iu.test(header)) return 'y';
  if (/^\s*(tháng|month)(?![\p{L}])/iu.test(header)) return 'm';
  if (/^\s*(ngày|day)\s*$/iu.test(header)) return 'd';
  return null;
}

/** Số năm / tháng / ngày ↔ các ngày in trong PDF có phần đó bằng nó (số trong ngày không nằm trong chỉ mục số đứng riêng). */
function datePartHits(value: number, part: 'y' | 'm' | 'd', index: PdfIndex): LineHit[] {
  if (!Number.isInteger(value)) return [];
  const hits: LineHit[] = [];
  const seen = new Set<number>();
  for (const list of index.dates.values()) {
    for (const { line, date } of list) {
      if (date[part] !== value || seen.has(line)) continue;
      seen.add(line);
      hits.push(hitAt(index.lines[line], date.text, 'datepart'));
    }
  }
  return hits.sort((a, b) => a.line - b.line);
}

function dateHits(date: SimpleDate, index: PdfIndex): LineHit[] {
  const full: LineHit[] = [];
  const dayOnly: LineHit[] = [];
  const seen = new Set<number>();
  for (const { line, date: found } of index.dates.get(dayKey(date)) ?? []) {
    if (date.h === undefined || (found.h === date.h && found.mi === date.mi)) {
      if (!seen.has(line)) { seen.add(line); full.push(hitAt(index.lines[line], found.text, 'date')); }
    } else dayOnly.push(hitAt(index.lines[line], found.text, 'day'));
  }
  return rank(full.length ? full : dayOnly);
}

/** Ô Excel là ngày? (số ngày Excel có định dạng ngày, hoặc chữ đúng một ngày) */
function cellDate(cell: RawCell, SSF: Ssf): SimpleDate | null {
  if (cell.t === 'n' && typeof cell.v === 'number' && cell.z && SSF?.is_date(cell.z)) {
    return serialDate(cell.v, /h/i.test(cell.z) || cell.v % 1 !== 0);
  }
  if (typeof cell.v === 'string') {
    const dates = datesIn(cell.v);
    if (dates.length === 1 && loose(cell.v).length <= loose(dates[0].text).length + 2) return dates[0];
  }
  return null;
}

/** Ô chữ là số viết tay kiểu "12.345" / "1,5"? → số theo dấu thập phân của giấy tờ. */
function textNumber(value: string, decimal: '.' | ','): number | null {
  if (!/^\s*-?\d[\d.,]*\s*%?\s*$/.test(value)) return null;
  // Mã có số 0 đứng đầu ("0011", "00012") là mã, phải khớp nguyên văn — không đọc thành số 11 / 12.
  if (/^\s*-?0\d/.test(value)) return null;
  const found = numbersIn(value, decimal)[0];
  return found ? found.value : null;
}

const SEPARATOR = / +(?:-|–|~|\||\/|đến|to) +/u;

function matchCell(cell: RawCell, index: PdfIndex, SSF: Ssf, row: number): CellMatch {
  const result: CellMatch = { row, value: String(cell.v ?? ''), hits: [] };
  const date = cellDate(cell, SSF);
  if (date) {
    result.isDate = true;
    result.hasTime = date.h !== undefined;
    result.value = typeof cell.v === 'number' ? showDate(date) : String(cell.v);
    result.hits = dateHits(date, index);
    return result;
  }
  if (typeof cell.v === 'number') {
    result.hits = numberHits(cell.v, index, (cell.v > 0 && cell.v < 1) || /%/.test(cell.z || ''));
    return result;
  }
  if (typeof cell.v !== 'string' || !cell.v.trim()) return result;
  const value = cell.v.trim();
  // Chữ chứa từ 2 ngày trở lên → ghép từ nhiều chỗ.
  const dates = datesIn(value);
  if (dates.length < 2) {
    result.hits = textHits(value, index);
    if (!result.hits.length) {
      const number = textNumber(value, index.decimal);
      if (number !== null) result.hits = numberHits(number, index, false);
    }
    if (result.hits.length) return result;
  }
  let parts: string[] = [];
  let separators: string[] = [];
  if (dates.length >= 2) {
    parts = dates.map((item) => item.text);
    separators = dates.slice(1).map((item, i) => value.slice(dates[i].end, item.start));
    if (loose(value.slice(0, dates[0].start) + value.slice(dates[dates.length - 1].end))) return result; // còn chữ khác ngoài các ngày
  } else {
    const split = value.split(new RegExp(`(${SEPARATOR.source})`, 'u'));
    parts = split.filter((_, i) => i % 2 === 0).map((item) => item.trim());
    separators = split.filter((_, i) => i % 2 === 1);
  }
  if (parts.length < 2 || parts.some((part) => !loose(part))) return result;
  const found = parts.map((part) => {
    const asDate = datesIn(part);
    return { value: part, hits: asDate.length === 1 ? dateHits(asDate[0], index) : textHits(part, index) };
  });
  if (found.every((part) => part.hits.length)) {
    // Có dòng chứa đủ mọi phần (vd "Từ … đến …") thì trỏ dòng đó trước.
    const common = found[0].hits.map((hit) => hit.line).find((line) => found.every((part) => part.hits.some((hit) => hit.line === line)));
    if (common !== undefined) for (const part of found) part.hits.sort((a, b) => Number(b.line === common) - Number(a.line === common));
    result.parts = found;
    result.separators = separators;
    if (dates.length >= 2) { result.isDate = true; result.hasTime = dates.some((item) => item.h !== undefined); }
  }
  return result;
}

/**
 * Dòng PDF chứa `key` (đã loose) mà không cắt ngang một dãy chữ số viết liền: "px12" không khớp
 * "Số: PX121" / "PX-121" (mã PX-12 ≠ PX121), nhưng vẫn khớp "PX12 | 5" hay "PX-12" (có dấu cách / dấu câu ngăn).
 */
const lineGaps = new WeakMap<PdfLine, { text: string; gapBefore: boolean[] }>();
function containsBounded(line: PdfLine, key: string): boolean {
  const digitStart = /^\d/.test(key);
  const digitEnd = /\d$/.test(key);
  if (!digitStart && !digitEnd) return line.loose.includes(key);
  let cached = lineGaps.get(line);
  if (!cached) {
    const chars: string[] = [];
    const gaps: boolean[] = [];
    let gap = true;
    for (const ch of line.plain.normalize('NFC').toLowerCase()) {
      if (/[\p{L}\p{N}]/u.test(ch)) { chars.push(ch); gaps.push(gap); gap = false; } else gap = true;
    }
    cached = { text: chars.join(''), gapBefore: gaps };
    lineGaps.set(line, cached);
  }
  const { text, gapBefore } = cached;
  for (let at = text.indexOf(key); at >= 0; at = text.indexOf(key, at + 1)) {
    if (digitStart && at > 0 && !gapBefore[at] && /\d/.test(text[at - 1])) continue;
    const end = at + key.length;
    if (digitEnd && end < text.length && !gapBefore[end] && /\d/.test(text[end])) continue;
    return true;
  }
  return false;
}

/** Ô có mặt trong chữ PDF không (nhanh, dùng để chấm điểm dòng Excel) — giá trị ngắn phải khớp nguyên từ / nguyên mẩu. */
function cellSeen(cell: RawCell, index: PdfIndex, SSF: Ssf): boolean {
  const date = cellDate(cell, SSF);
  if (date) return (index.dates.get(dayKey(date)) ?? []).some(({ date: found }) => date.h === undefined || (found.h === date.h && found.mi === date.mi));
  if (typeof cell.v === 'number') return index.numbers.has(numberKey(cell.v)) || index.percents.has(numberKey(cell.v));
  if (typeof cell.v !== 'string') return false;
  const value = cell.v.trim();
  const dates = datesIn(value);
  if (dates.length >= 2) return dates.every((item) => (index.dates.get(dayKey(item)) ?? []).some(({ date: found }) => item.h === undefined || (found.h === item.h && found.mi === item.mi)));
  const key = loose(value);
  if (!key) return false;
  if (key.length < 4) {
    if (index.words.has(key)) return true;
    const number = textNumber(value, index.decimal);
    return number !== null && index.numbers.has(numberKey(number));
  }
  if (gramLines(index, key).some((i) => index.lines[i].loose.includes(key) && containsBounded(index.lines[i], key))) return true;
  const number = textNumber(value, index.decimal);
  return number !== null && index.numbers.has(numberKey(number));
}

// ---------- phụ đề ----------

/** Các đoạn của dòng phụ đề thấy trong chữ PDF (chuỗi từ liền nhau, hoặc ngày). */
function subtitleHits(subtitle: string, index: PdfIndex): SubtitleHit[] {
  const inner = (word: string) => word.match(/[\p{L}\p{N}][\s\S]*[\p{L}\p{N}]|[\p{L}\p{N}]/u)?.[0] ?? '';
  const tokens = [...subtitle.slice(0, 1000).matchAll(/\S+/g)].map((match) => {
    const core = inner(match[0]);
    const start = match.index! + (core ? match[0].indexOf(core) : 0);
    return { key: loose(core), start, end: start + (core ? core.length : match[0].length) };
  });
  const tokenKeys = new Set(tokens.map((token) => token.key).filter(Boolean));
  const runs: { start: number; end: number; size: number; line: number }[] = [];
  // Chỉ xét những dòng có chung ít nhất một từ với phụ đề.
  const lines = new Set<number>();
  for (const key of tokenKeys) for (const i of index.words.get(key) ?? []) lines.add(i);
  for (const i of [...lines].sort((a, b) => a - b)) {
    const line = index.lines[i];
    const words = line.plain.split(/\s+/).map((word) => { const core = inner(word); return { key: loose(core), capital: /^\p{Lu}/u.test(core) }; });
    for (let w = 0; w < words.length; w += 1) {
      for (let j = 0; j < tokens.length; j += 1) {
        if (!words[w].key || words[w].key !== tokens[j].key) continue;
        if (w > 0 && j > 0 && words[w - 1].key && words[w - 1].key === tokens[j - 1].key) continue; // không phải đầu chuỗi
        let size = 0;
        while (w + size < words.length && j + size < tokens.length && words[w + size].key && words[w + size].key === tokens[j + size].key) size += 1;
        const slice = words.slice(w, w + size);
        const digit = slice.some((word) => /\d/.test(word.key) && word.key.length >= 4);
        const named = size >= 3 && slice.filter((word) => word.capital).length >= 2;
        if (digit || named || (size >= 3 && slice.some((word) => /\d/.test(word.key)))) runs.push({ start: tokens[j].start, end: tokens[j + size - 1].end, size, line: line.number });
      }
    }
  }
  const hits: (SubtitleHit & { start: number; end: number })[] = [];
  for (const run of runs.sort((a, b) => b.size - a.size || a.line - b.line)) {
    if (hits.some((hit) => run.start < hit.end && hit.start < run.end)) continue;
    hits.push({ text: subtitle.slice(run.start, run.end), line: run.line, how: 'words', start: run.start, end: run.end });
  }
  for (const date of datesIn(subtitle)) {
    if (hits.some((hit) => date.start < hit.end && hit.start < date.end)) continue;
    const found = dateHits(date, index)[0];
    if (found) hits.push({ text: date.text, line: found.line, how: 'date', start: date.start, end: date.end });
  }
  return hits.sort((a, b) => a.start - b.start).map(({ text, line, how }) => ({ text, line, how }));
}

// ---------- dựng bảng ----------

/** Ô có thấy trong chữ PDF: true = thấy, false = không thấy, null = không dùng làm bằng chứng. */
type Mark = boolean | null;

/** Tiêu đề cột kiểu số / mã chứng từ (không phải số lượng, số lần, số tiền). */
const ID_HEADER = /(^|[^\p{L}])(số|mã|id|no\.?|code|ref)($|[^\p{L}])/iu;
const NOT_ID_HEADER = /lượng|lần|tiền|qty|quantity|amount/iu;
/** Tiêu đề cột kiểu dòng hàng (mỗi mặt hàng một dòng). */
const ITEM_HEADER = /số lượng|\bsl\b|đvt|đơn vị tính|đơn giá|thành tiền|mã hàng|mã hiệu|mã vật tư|tên hàng|tên vật tư|mặt hàng|qty|quantity|unit price|amount|description/iu;
/** Tiêu đề cột số chứng từ (số phiếu / hóa đơn / chứng từ) — giá trị phân biệt phiếu này với phiếu khác. */
const DOC_NUMBER_HEADER = /^\s*(số|no\.?)\s*:?\s*$|số\s*(phiếu|chứng từ|ct|hóa đơn|hoá đơn|hđ|đơn hàng)|chứng từ|voucher|invoice\s*(no|number)|document\s*(no|number)|doc\.?\s*no/iu;
const docNumberHeader = (header: string) => DOC_NUMBER_HEADER.test(header) && !/ngày|date/iu.test(header) && !NOT_ID_HEADER.test(header) && !ITEM_HEADER.test(header);
/** Tiêu đề cột tên / mã đối tượng (khách hàng, người nhận, nhà cung cấp…). */
const OBJECT_HEADER = /khách|người nhận|người mua|người giao|đối tượng|nhà cung cấp|\bncc\b|bên mua|bên nhận|họ và tên|họ tên|customer|supplier|vendor|buyer/iu;
/** Cột mỗi phiếu một giá trị: số / mã chứng từ, ngày, đối tượng (không phải cột dòng hàng). */
const docLikeHeader = (header: string) => !ITEM_HEADER.test(header)
  && ((ID_HEADER.test(header) && !NOT_ID_HEADER.test(header)) || docNumberHeader(header) || OBJECT_HEADER.test(header) || /(^|[^\p{L}])(ngày|date)($|[^\p{L}])/iu.test(header));

/**
 * Số chứng từ ghi ở phần đầu sheet (sheet mỗi phiếu một sheet): "SỐ: PX2611000114", "Số phiếu: X12", "No.: 0012".
 * Bỏ "Mẫu số: 02-VT", "TT số: 133/2016/TT-BTC", "Mã số: …" (mẫu biểu, văn bản pháp quy, mã khách / mã số thuế).
 */
function docNumbersIn(text: string): string[] {
  const out: string[] = [];
  for (const match of text.matchAll(/(?<![\p{L}\d])(?:số|no\.?|number)(?:\s+(?:phiếu|chứng\s+từ|ct|hóa\s+đơn|hoá\s+đơn|hđ))?\s*[:：#]\s*([^\s|,;()]+)/giu)) {
    if (/(mẫu|tt|thông tư|quyết định|qđ|nghị định|nđ|mã|văn bản)\s*$/iu.test(text.slice(0, match.index))) continue;
    const token = match[1].replace(/[.:]+$/u, '');
    if (!/\d/.test(token) || /\/(19|20)\d\d(\/|$)/.test(token)) continue;
    out.push(token);
  }
  return out;
}

/**
 * Các dòng Excel (chỉ số dòng 0-based) ứng với PDF mẫu.
 * 1. Điểm = số ô thấy trong chữ PDF (mark: bỏ ô công thức, cột mọi dòng cùng giá trị, số nhỏ có ở nhiều dòng PDF);
 *    nhận dòng có điểm ≥ nửa điểm cao nhất. Dòng tốt nhất chỉ có 1 ô thấy và ô đó là chữ ngắn / số nhỏ (vd "Hộp")
 *    thì coi là KHÔNG có dòng nào của PDF này (Excel làm từ phiếu khác).
 * 2. Khóa phân biệt phiếu: cột mà mọi dòng nhận được có ô thấy trong PDF đều CÙNG một giá trị, gồm các dòng điểm cao nhất —
 *    vd số phiếu "X2". Cần ≥ 2 dòng thấy, HOẶC giá trị là mã / số chứng từ (chữ có chữ số, hoặc tiêu đề cột kiểu "Số", "Mã")
 *    thì 1 dòng cũng đủ (PDF mẫu chỉ có 1 dòng hàng). Dòng có ô ở cột đó KHÁC giá trị này và không thấy trong PDF
 *    (phiếu "X1") thì loại, dù trùng mặt hàng / đơn giá.
 * 3. Trừ điểm: ô không thấy trong PDF ở cột mà phần lớn các dòng nhận được đều thấy → mỗi ô trừ 1, rồi lọc lại theo ngưỡng.
 */
function pickRows(
  data: number[],
  cols: number[],
  headers: string[],
  cellAt: (r: number, c: number) => RawCell | null,
  textOf: (cell: RawCell | null) => string,
  mark: (cell: RawCell, c: number) => Mark,
  strong: (cell: RawCell) => boolean,
  codeLike: (cell: RawCell) => boolean,
): number[] {
  const marks = data.map((r) => cols.map((c) => {
    const cell = cellAt(r, c);
    return cell && textOf(cell) ? mark(cell, c) : null;
  }));
  const scores = marks.map((row) => row.filter((item) => item === true).length);
  const top1 = Math.max(0, ...scores);
  if (top1 <= 0) return [];
  const threshold = Math.max(top1 >= 3 ? 2 : 1, Math.ceil(top1 / 2));
  let picked = data.map((_, i) => i).filter((i) => scores[i] >= threshold);
  const best = picked.filter((i) => scores[i] === top1);
  if (top1 < 2 && !best.some((i) => cols.some((c, j) => marks[i][j] === true && strong(cellAt(data[i], c)!)))) return [];

  cols.forEach((c, j) => {
    const value = (i: number) => textOf(cellAt(data[i], c));
    const seenRows = picked.filter((i) => marks[i][j] === true);
    const seenValues = new Set(seenRows.map(value));
    if (seenValues.size !== 1) return;
    const [key] = [...seenValues];
    const cell = cellAt(data[seenRows[0]], c)!;
    const identifying = codeLike(cell) || (ID_HEADER.test(headers[j]) && !NOT_ID_HEADER.test(headers[j]));
    if (seenRows.length < 2 && !identifying) return;
    // Dòng mang khóa phải có ít nhất một dòng điểm cao nhất, và điểm không kém các dòng sắp loại (dòng phiếu khác trùng hết
    // mặt hàng / khách / ngày có thể bằng điểm nhờ một ô tình cờ khớp).
    const drop = picked.filter((i) => marks[i][j] === false && value(i) && value(i) !== key);
    if (!drop.length || !seenRows.some((i) => best.includes(i))) return;
    if (Math.max(...seenRows.map((i) => scores[i])) < Math.max(...drop.map((i) => scores[i]))) return;
    picked = picked.filter((i) => !drop.includes(i));
  });

  // Cột số / mã chứng từ chia Excel thành nhóm (một giá trị lặp nhiều dòng, vd số phiếu, mã khách) mà KHÔNG dòng nào nhận được
  // có giá trị thấy trong PDF → Excel không có phiếu này (các dòng chỉ trùng mặt hàng / đơn vị tính với phiếu khác).
  // Tiêu đề rõ là số / mã chứng từ ("Số phiếu", "Số hóa đơn") thì không cần giá trị lặp (mỗi phiếu có thể chỉ 1 dòng).
  for (let j = 0; j < cols.length && picked.length; j += 1) {
    const values = data.map((r) => textOf(cellAt(r, cols[j]))).filter(Boolean);
    const sample = data.map((r) => cellAt(r, cols[j])).find((cell) => cell && textOf(cell));
    const idHeader = ID_HEADER.test(headers[j]) && !NOT_ID_HEADER.test(headers[j]) && !ITEM_HEADER.test(headers[j]);
    if (!sample || !(idHeader || (codeLike(sample) && new Set(values).size < values.length))) continue;
    if (picked.every((i) => marks[i][j] === false)) picked = [];
  }

  const adjusted = new Map(picked.map((i) => [i, scores[i]]));
  cols.forEach((_, j) => {
    const seenCount = picked.filter((i) => marks[i][j] === true).length;
    if (seenCount < 2 || seenCount * 2 <= picked.length) return;
    for (const i of picked) if (marks[i][j] === false) adjusted.set(i, adjusted.get(i)! - 1);
  });
  return picked.filter((i) => adjusted.get(i)! >= threshold).map((i) => data[i]);
}

/** Excel mẫu (buffer hoặc workbook đã đọc bằng readExcelBook) + chữ PDF mẫu (mỗi phần tử một dòng, như docLines) → bảng đối chiếu từng sheet. */
export function docMatchTable(source: Buffer | WorkBook, pdfLines: string[]): SheetMatch[] {
  // eslint-disable-next-line @typescript-eslint/no-require-imports
  const XLSX = require('xlsx') as typeof import('xlsx');
  const book = Buffer.isBuffer(source) ? readExcelBook(source) : source;
  const SSF = XLSX.SSF as Ssf;
  const index = buildIndex(pdfLines);
  const out: SheetMatch[] = [];
  for (const name of book.SheetNames.slice(0, 8)) {
    const sheet = book.Sheets[name];
    const ref = sheet['!ref'];
    if (!ref) { out.push({ name, title: '', subtitle: '', subtitleHits: [], headerRow: -1, rows: [], guessed: false, dataRows: 0, columns: [] }); continue; }
    const range = XLSX.utils.decode_range(ref);
    const lastRow = Math.min(range.e.r, range.s.r + MAX_EXCEL_ROWS);
    const lastCol = Math.min(range.e.c, range.s.c + MAX_EXCEL_COLS - 1);
    // Lưới ô dựng một lần (khỏi tạo địa chỉ "A1" lặp lại cho mỗi lần đọc ô).
    const grid: (RawCell | null)[][] = [];
    for (let r = range.s.r; r <= lastRow; r += 1) {
      const row: (RawCell | null)[] = [];
      for (let c = range.s.c; c <= lastCol; c += 1) row.push((sheet[XLSX.utils.encode_cell({ r, c })] as RawCell | undefined) ?? null);
      grid.push(row);
    }
    const cellAt = (r: number, c: number) => grid[r - range.s.r]?.[c - range.s.c] ?? null;
    // Ô kiểu mã / số chứng từ: một chữ liền (không khoảng trắng) có chữ số ("X2", "PX2612000001", "TS1.292", "0012"), không
    // phải ngày, không phải số viết bằng chữ ("1.200.000"), không phải ô ghép nhiều phần ("X-1 ~ Y-2").
    const codeLike = (cell: RawCell) => {
      if (typeof cell.v !== 'string' || !/^\s*\S+\s*$/.test(cell.v) || !/\d/.test(cell.v) || cellDate(cell, SSF)) return false;
      return !(/^\s*-?\d[\d.,]*\s*%?\s*$/.test(cell.v) && !/^\s*-?0\d/.test(cell.v));
    };
    const textOf = (cell: RawCell | null) => (cell && cell.v !== null && cell.v !== undefined ? String(cell.v).trim() : '');
    // Dòng tiêu đề cột: trong 30 dòng đầu, dòng có nhiều ô chữ nhất (≥ 2). Ô gộp: chỉ ô đầu có giá trị — đủ dùng.
    let headerRow = -1;
    let best = 1;
    for (let r = range.s.r; r <= Math.min(lastRow, range.s.r + 29); r += 1) {
      let count = 0;
      for (let c = range.s.c; c <= lastCol; c += 1) { const cell = cellAt(r, c); if (cell && cell.t === 's' && textOf(cell)) count += 1; }
      if (count > best) { best = count; headerRow = r; }
    }
    const widths = sheet['!cols'] || [];
    const top: string[] = [];
    for (let r = range.s.r; r < (headerRow >= 0 ? headerRow : Math.min(lastRow + 1, range.s.r + 3)); r += 1) {
      for (let c = range.s.c; c <= lastCol; c += 1) { const text = textOf(cellAt(r, c)); if (text) top.push(text); }
    }
    const subtitle = top.slice(1).join(' / ');
    const result: SheetMatch = { name, title: top[0] || '', subtitle, subtitleHits: subtitle ? subtitleHits(subtitle, index) : [], headerRow: headerRow >= 0 ? headerRow + 1 : -1, rows: [], guessed: false, dataRows: 0, columns: [] };
    out.push(result);
    if (headerRow < 0) continue;
    const headerCols: number[] = [];
    for (let c = range.s.c; c <= lastCol; c += 1) if (textOf(cellAt(headerRow, c))) headerCols.push(c);

    // Dòng dữ liệu: sau tiêu đề cột, bỏ dòng trống và dòng TỔNG CỘNG (có =SUM hoặc chữ "Tổng cộng" / "Cộng").
    const data: number[] = [];
    const totals: number[] = [];
    for (let r = headerRow + 1; r <= lastRow; r += 1) {
      const cells = headerCols.map((c) => cellAt(r, c));
      if (!cells.some((cell) => textOf(cell) || cell?.f)) continue;
      const isTotal = cells.some((cell) => /^\s*SUM\(/i.test(cell?.f || '')) || cells.some((cell) => cell?.t === 's' && /^(tổng cộng|tổng|cộng)\b/iu.test(textOf(cell)));
      (isTotal ? totals : data).push(r);
    }
    // Dòng SAU dòng tổng cuối cùng mà giống chân phiếu in sẵn ("Người lập", "(Ký, họ tên)", "Nghệ An, ngày …": không có ô số,
    // không có ô mã) thì không phải dòng dữ liệu. Dòng có số / mã (phiếu mới dán dưới dòng "Tổng cộng") vẫn là dữ liệu.
    if (totals.length) {
      const lastTotal = totals[totals.length - 1];
      const footer = (r: number) => !headerCols.some((c) => {
        const cell = cellAt(r, c);
        return !!cell && ((typeof cell.v === 'number' && !cellDate(cell, SSF)) || codeLike(cell));
      });
      for (let i = data.length - 1; i >= 0; i -= 1) if (data[i] > lastTotal && footer(data[i])) data.splice(i, 1);
    }
    result.dataRows = data.length;

    // Dòng ứng với PDF mẫu (xem pickRows): cột mọi dòng cùng giá trị không phân biệt được dòng nào của PDF nào → không tính.
    const shared = new Set<number>();
    if (data.length > 1) {
      for (const c of headerCols) {
        const first = textOf(cellAt(data[0], c));
        if (data.every((r) => textOf(cellAt(r, c)) === first)) shared.add(c);
      }
    }
    const seen = new Map<string, boolean>();
    const seenCached = (cell: RawCell) => {
      const key = `${cell.t}|${cell.z ?? ''}|${String(cell.v)}`;
      let value = seen.get(key);
      if (value === undefined) { value = cellSeen(cell, index, SSF); seen.set(key, value); }
      return value;
    };
    // Số nguyên nhỏ (1, 2, 12…) chỉ là bằng chứng khi đứng riêng ở ĐÚNG MỘT dòng PDF (vd "Số: 12"); có ở nhiều dòng (STT, số
    // lượng, "Page 1/2") thì không tính; không có ở đâu thì là bằng chứng "không thấy".
    const smallInt = (cell: RawCell, text: string) => {
      if (cellDate(cell, SSF)) return null;
      const value = typeof cell.v === 'number' ? cell.v : /^\s*-?[1-9]\d?\s*$/.test(text) ? Number(text) : null;
      return value !== null && Number.isInteger(value) && Math.abs(value) < 100 ? value : null;
    };
    // Cột số thứ tự (1, 2, 3… chạy suốt sheet) không nói gì về phiếu nào — không làm bằng chứng.
    const sequence = new Set(headerCols.filter((c) => data.length >= 2 && data.every((r, i) => Number(textOf(cellAt(r, c))) === i + 1)));
    const partOf = new Map(headerCols.map((c) => [c, datePartOf(textOf(cellAt(headerRow, c)))]));
    const markCell = (cell: RawCell, c: number): Mark => {
      if (cell.f || sequence.has(c)) return null;
      const part = partOf.get(c);
      if (part && typeof cell.v === 'number' && !cellDate(cell, SSF)) return datePartHits(cell.v, part, index).length > 0;
      const text = textOf(cell);
      const small = smallInt(cell, text);
      if (small === null) return seenCached(cell);
      const lines = new Set((index.numbers.get(numberKey(small)) ?? []).map((found) => found.line));
      return lines.size === 0 ? false : lines.size === 1 ? true : null;
    };
    const mark = (cell: RawCell, c: number): Mark => (shared.has(c) ? null : markCell(cell, c));
    // Ô "nặng ký": ngày, số lớn / số lẻ, chữ dài ≥ 5 ký tự — một mình nó cũng đủ nhận dòng.
    const strong = (cell: RawCell) => {
      if (cellDate(cell, SSF)) return true;
      if (typeof cell.v === 'number') return Math.abs(cell.v) >= 1000 || !Number.isInteger(cell.v);
      return loose(textOf(cell)).length >= 5;
    };
    const headers = headerCols.map((c) => textOf(cellAt(headerRow, c)));
    // Excel mẫu chỉ chứa MỘT phiếu (cột số phiếu mọi dòng cùng giá trị) hoặc mỗi phiếu một sheet (số phiếu ở phần đầu sheet):
    // số phiếu đó không có trong PDF mẫu → Excel làm từ phiếu khác, dù trùng mặt hàng → không nhận dòng nào.
    // Excel chỉ 1 dòng dữ liệu: mọi cột coi như "chung" của phiếu đó.
    const otherDoc = ((): string | null => {
      const keys: { c: number; header: string; cell: RawCell }[] = [];
      for (const c of headerCols) {
        const cell = data.length ? cellAt(data[0], c) : null;
        if ((shared.has(c) || data.length === 1) && cell && textOf(cell) && !cell.f) keys.push({ c, header: textOf(cellAt(headerRow, c)), cell });
      }
      const show = (key: { header: string; cell: RawCell }) => `${key.header} "${cut(textOf(key.cell), 40)}"`;
      const numbers = keys.filter((key) => docNumberHeader(key.header));
      if (numbers.length) {
        const missing = numbers.find((key) => markCell(key.cell, key.c) === false);
        if (missing) return show(missing);
      } else {
        // Không có cột tiêu đề kiểu số phiếu: các cột ngày / cột tiêu đề kiểu mã ("Mã KH", "Chứng từ") chung của cả sheet đều
        // không có trong PDF. Ô kiểu mã ở cột tiêu đề không rõ ("Cột 0") không tính — có thể là chữ cố định gõ tay.
        const others = keys.filter((key) => !ITEM_HEADER.test(key.header) && (!!cellDate(key.cell, SSF) || (ID_HEADER.test(key.header) && !NOT_ID_HEADER.test(key.header))));
        if (others.length && others.every((key) => markCell(key.cell, key.c) === false)) return others.map(show).join(', ');
      }
      for (const token of top.flatMap(docNumbersIn)) {
        if (!seenCached({ t: 's', v: token })) return `số chứng từ "${cut(token, 40)}" ở phần đầu sheet`;
      }
      return null;
    })();
    if (otherDoc) result.otherDoc = otherDoc;
    result.rows = otherDoc ? [] : pickRows(data, headerCols, headers, cellAt, textOf, mark, strong, codeLike).map((r) => r + 1);
    if (!result.rows.length && data.length) { result.rows = [data[0] + 1]; result.guessed = true; }
    const rows = result.rows.slice(0, MAX_DETAIL_ROWS).map((r) => r - 1);

    for (const c of headerCols) {
      const header = textOf(cellAt(headerRow, c));
      const width = widths[c]?.wch ? Math.round(widths[c]!.wch!) : undefined;
      const column: ColumnMatch = { letter: columnLetter(c), index: c, header, kind: 'missing', sum: totals.some((r) => /^\s*SUM\(/i.test(cellAt(r, c)?.f || '')), same: true, cells: [] };
      if (width) column.width = width;
      const firstData = data.length ? cellAt(data[0], c) : null;
      if (firstData?.z && firstData.z !== 'General' && !firstData.f) column.numFmt = firstData.z;
      result.columns.push(column);
      const formulaCell = [...rows, ...data].map((r) => ({ r, cell: cellAt(r, c) })).find((item) => item.cell?.f);
      if (formulaCell) {
        column.kind = 'formula';
        column.formula = `=${formulaCell.cell!.f}`;
        const rowNumber = String(formulaCell.r + 1);
        column.template = column.formula.replace(/(\$?[A-Z]{1,3}\$?)(\d+)(?![\d(])/g, (all, letters: string, digits: string) => (digits === rowNumber ? `${letters}{row}` : all));
        continue;
      }
      // Số thứ tự 1, 2, 3… chạy suốt các dòng dữ liệu. Chỉ 1 dòng dữ liệu (ô "1") thì phải có tiêu đề kiểu STT —
      // không thì cột "Số lượng" = 1 cũng thành số thứ tự.
      const numbers = data.map((r) => cellAt(r, c)?.v);
      const sttHeader = /^\s*(stt|tt|no\.?|#|số thứ tự|thứ tự)\s*$/iu.test(header);
      if ((data.length >= 2 || (data.length === 1 && sttHeader)) && numbers.every((value, i) => Number(value) === i + 1 || (typeof value === 'string' && value.trim() === String(i + 1)))) {
        column.kind = 'stt';
        continue;
      }
      if (result.guessed) {
        // Excel mẫu không có dòng nào của PDF mẫu: không so được từng ô, không suy ra "chữ cố định".
        column.kind = 'nomatch';
        column.cells = rows.map((r) => ({ row: r + 1, value: textOf(cellAt(r, c)), hits: [] }));
        continue;
      }
      column.cells = rows.map((r) => {
        const cell = cellAt(r, c);
        if (!cell || !textOf(cell)) return { row: r + 1, value: '', hits: [] };
        const part = partOf.get(c);
        if (part && typeof cell.v === 'number' && !cellDate(cell, SSF)) return { row: r + 1, value: textOf(cell), hits: datePartHits(cell.v, part, index) };
        return matchCell(cell, index, SSF, r + 1);
      });
      const filled = column.cells.filter((cell) => cell.value);
      column.same = filled.every((cell) => cell.value === filled[0]?.value);
      if (!filled.length) column.kind = 'empty';
      else if (filled.filter((cell) => cell.hits.length).length * 2 >= filled.length) column.kind = 'verbatim';
      else if (filled.filter((cell) => cell.parts).length * 2 >= filled.length) column.kind = 'combined';
      else {
        // Chữ cố định: từ 2 dòng dữ liệu trở lên cùng một chữ, và chữ đó không có trong PDF. Cột số chứng từ / mã / ngày /
        // đối tượng thì mỗi phiếu một giá trị — không bao giờ là chữ cố định.
        const all = data.map((r) => textOf(cellAt(r, c))).filter(Boolean);
        const sample = cellAt(data[0], c);
        const perDoc = docLikeHeader(header) || (!!sample && (!!cellDate(sample, SSF) || codeLike(sample) || datesIn(textOf(sample)).length > 0));
        column.kind = !perDoc && all.length >= 2 && all.every((value) => value === all[0]) && typeof sample?.v === 'string' ? 'fixed' : 'missing';
      }
    }
    if (result.guessed) continue;
    if (rows.length === 1) {
      const scopes = singleRowScopes(result.columns, rows[0], data, headerCols, cellAt, textOf, mark, codeLike);
      if (scopes) result.rowsHint = 'item';
      for (const column of result.columns) if (column.kind === 'verbatim' || column.kind === 'combined') column.scope = scopes?.get(column.index) ?? 'doc';
      if (scopes) orderSingleRow(result.columns);
    } else if (rows.length > 1) assignScope(result.columns, rows.length);
  }
  return out;
}

/**
 * PDF mẫu chỉ ứng với 1 dòng Excel: sheet là "mỗi PDF một dòng" hay "mỗi dòng hàng một dòng" (PDF mẫu tình cờ chỉ có 1 hàng)?
 * - Có cột mã / số chứng từ (ô của dòng này thấy trong PDF) mà ở Excel mẫu một giá trị khác lặp ≥ 2 dòng (phiếu khác nhiều hàng)
 *   → rows "item"; cột nào không đổi trong từng nhóm cùng mã → f., đổi trong nhóm → i.
 * - Không có nhóm như vậy nhưng có cột kiểu mặt hàng (SL, ĐVT, đơn giá, tên hàng…) → rows "item"; cột kiểu mặt hàng → i., còn lại f.
 * Trả null nếu đúng là "mỗi PDF một dòng".
 */
function singleRowScopes(
  columns: ColumnMatch[],
  row: number,
  data: number[],
  cols: number[],
  cellAt: (r: number, c: number) => RawCell | null,
  textOf: (cell: RawCell | null) => string,
  mark: (cell: RawCell, c: number) => Mark,
  codeLike: (cell: RawCell) => boolean,
): Map<number, 'doc' | 'item'> | null {
  const scopes = new Map<number, 'doc' | 'item'>();
  for (const c of cols) {
    const cell = cellAt(row, c);
    const header = columns.find((column) => column.index === c)?.header ?? '';
    if (!cell || !textOf(cell) || mark(cell, c) !== true) continue;
    const identifying = codeLike(cell) || (ID_HEADER.test(header) && !NOT_ID_HEADER.test(header) && !ITEM_HEADER.test(header));
    if (!identifying) continue;
    const groups = new Map<string, number[]>();
    for (const r of data) { const value = textOf(cellAt(r, c)); if (value) groups.set(value, [...(groups.get(value) ?? []), r]); }
    const multi = [...groups.values()].filter((rows) => rows.length >= 2);
    if (!multi.length) continue;
    for (const column of columns) {
      const constant = multi.every((rows) => rows.every((r) => textOf(cellAt(r, column.index)) === textOf(cellAt(rows[0], column.index))));
      scopes.set(column.index, constant ? 'doc' : 'item');
    }
    return scopes;
  }
  if (!columns.some((column) => ITEM_HEADER.test(column.header))) return null;
  for (const column of columns) scopes.set(column.index, ITEM_HEADER.test(column.header) ? 'item' : 'doc');
  return scopes;
}

/** Chỗ khớp chặt (nguyên dòng / nguyên mẩu / số / ngày) bầu nặng hơn chỗ khớp lỏng (mã "Lignospan" nằm trong tên hàng). */
const VOTE_WEIGHT: Record<HitHow, number> = { exact: 1, piece: 1, number: 1, percent: 1, date: 1, word: 0.75, contains: 0.5, loose: 0.4, day: 0.4, datepart: 1 };

/** Phiếu bầu theo dòng PDF cho từng dòng Excel k: mỗi ô bầu cho các dòng PDF chứa nó, chia đều theo số dòng PDF chứa nó. */
function rowVotes(columns: ColumnMatch[], count: number) {
  const votes = Array.from({ length: count }, () => new Map<number, number>());
  for (const column of columns) {
    column.cells.forEach((cell, k) => {
      if (k >= count) return;
      const best = new Map<number, number>();
      for (const hit of cell.hits) best.set(hit.line, Math.max(best.get(hit.line) ?? 0, VOTE_WEIGHT[hit.how]));
      for (const [line, weight] of best) votes[k].set(line, (votes[k].get(line) ?? 0) + weight / best.size);
    });
  }
  return votes;
}

/**
 * PDF mẫu chỉ có 1 dòng hàng (rows "item" gợi ý): ô của các cột dòng hàng trỏ về dòng PDF được nhiều ô trỏ tới nhất
 * (vd SL "1" ở dòng "MTNA3 | Cái | 0 | 1 …", không phải dòng "Cộng | x | x | x | 1" hay "Mẫu số 02").
 */
function orderSingleRow(columns: ColumnMatch[]) {
  const items = columns.filter((column) => column.kind === 'verbatim' && column.scope === 'item');
  const [votes] = rowVotes(items, 1);
  let center = -1;
  for (const [line, vote] of votes) if (center < 0 || vote > votes.get(center)! || (vote === votes.get(center)! && line < center)) center = line;
  if (center < 0) return;
  for (const column of items) for (const cell of column.cells) cell.hits.sort((a, b) => Number(b.line === center) - Number(a.line === center));
}

/**
 * Dòng PDF "tâm" của từng dòng Excel: dòng PDF được nhiều ô của CÙNG dòng Excel trỏ tới nhất, và tâm tăng dần theo dòng Excel
 * (quy hoạch động — dòng Excel sau nằm sau dòng Excel trước trong PDF). Ô trỏ được nhiều dòng PDF (vd "Cái", "1") chia nhỏ phiếu
 * bầu nên mã hàng / thành tiền (chỉ ở 1 dòng) quyết định. Không chọn được dãy tăng dần → null.
 */
function increasingCenters(votes: Map<number, number>[]): number[] | null {
  const candidates = votes.map((map) => [...map.entries()].sort((a, b) => b[1] - a[1]).slice(0, 60).sort((a, b) => a[0] - b[0]));
  if (!candidates.length || candidates.some((list) => !list.length)) return null;
  const table: { line: number; score: number; from: number }[][] = [candidates[0].map(([line, vote]) => ({ line, score: vote, from: -1 }))];
  for (let k = 1; k < candidates.length; k += 1) {
    table.push(candidates[k].map(([line, vote]) => {
      let top = -Infinity;
      let from = -1;
      table[k - 1].forEach((previous, j) => { if (previous.line < line && previous.score > top) { top = previous.score; from = j; } });
      return { line, score: from < 0 ? -Infinity : top + vote, from };
    }));
  }
  const last = table[table.length - 1];
  let j = -1;
  last.forEach((item, i) => { if (Number.isFinite(item.score) && (j < 0 || item.score > last[j].score)) j = i; });
  if (j < 0) return null;
  const centers: number[] = [];
  for (let k = table.length - 1; k >= 0; k -= 1) { centers.unshift(table[k][j].line); j = table[k][j].from; }
  return centers;
}

/** Tâm không cần tăng dần (Excel xếp lại thứ tự, vd theo mã hàng): lần lượt ghép cặp (dòng Excel, dòng PDF) nhiều phiếu nhất, mỗi dòng PDF một lần. */
function distinctCenters(votes: Map<number, number>[]): number[] | null {
  const pairs = votes.flatMap((map, k) => [...map].map(([line, vote]) => ({ k, line, vote }))).sort((a, b) => b.vote - a.vote || a.line - b.line);
  const centers: number[] = votes.map(() => -1);
  const used = new Set<number>();
  for (const pair of pairs) if (centers[pair.k] < 0 && !used.has(pair.line)) { centers[pair.k] = pair.line; used.add(pair.line); }
  return centers.some((line) => line < 0) ? null : centers;
}

/**
 * Dòng PDF "tâm" của từng dòng Excel. Mặc định tâm tăng dần theo dòng Excel (increasingCenters — Excel cùng thứ tự với PDF);
 * nếu Excel xếp khác thứ tự PDF (vd sắp theo mã hàng) thì cách ghép cặp tự do (distinctCenters) được nhiều phiếu bầu hơn hẳn
 * (> 1,2 lần) → dùng cách đó.
 */
function chooseCenters(votes: Map<number, number>[]): number[] | null {
  const increasing = increasingCenters(votes);
  const distinct = distinctCenters(votes);
  const total = (centers: number[] | null) => (centers ? centers.reduce((sum, line, k) => sum + (votes[k].get(line) ?? 0), 0) : -Infinity);
  if (!distinct) return increasing;
  if (!increasing) return distinct;
  return total(distinct) > total(increasing) * 1.2 ? distinct : increasing;
}

/**
 * Sheet nhiều dòng cho một PDF: cột nào là thông tin chung của giấy tờ (f.<key>), cột nào là của dòng lặp (i.<key>),
 * và mỗi ô của dòng lặp trỏ dòng PDF nào.
 * - Phiếu bầu: mỗi ô (cột có chỗ khớp) bầu cho các dòng PDF chứa nó, chia đều (1 / số dòng PDF chứa nó).
 * - Tâm của dòng Excel k = dòng PDF nhiều phiếu nhất, tăng dần theo k (chooseCenters). Khối của dòng k = từ giữa tâm k-1 và tâm k
 *   tới giữa tâm k và tâm k+1 — khối liên tiếp, không chồng nhau, bền với tên hàng vắt nhiều dòng PDF.
 * - Ô của dòng lặp: ưu tiên chỗ khớp ở ĐÚNG dòng tâm (vd SL "1" ở dòng "VTTHTAM | Cái | 0 | 1 …", không phải dòng chỉ có STT "1";
 *   ĐVT "Cái" ở dòng mã hàng, không phải "(100 cái /Lọ)" ở dòng tên vắt), rồi trong khối, rồi gần tâm.
 * - Cột cùng giá trị ở mọi dòng: thấy ở ngoài mọi khối → f; mỗi khối có một chỗ → i.
 */
function assignScope(columns: ColumnMatch[], count: number) {
  for (const column of columns) if (column.kind === 'verbatim' && !column.same) column.scope = 'item';
  // Cột cùng giá trị ở mọi dòng (số phiếu, ngày, khách hàng…) bầu cùng một chỗ cho MỌI dòng — không giúp phân biệt dòng.
  const votes = rowVotes(columns.filter((column) => column.kind === 'verbatim' && !column.same), count);
  const centers = chooseCenters(votes);
  // Hướng của khối: các ô khác của dòng (tên chiến dịch, tên hàng vắt dòng…) nằm TRƯỚC tâm (tâm là dòng cuối của mỗi hàng,
  // vd dòng mã hàng / dòng chi phí) hay SAU tâm (tâm là dòng đầu). Không rõ thì chia đôi khoảng giữa hai tâm.
  // Tâm liền trước / liền sau theo thứ tự trong PDF (Excel có thể xếp khác thứ tự PDF).
  const sorted = centers ? [...centers].sort((a, b) => a - b) : [];
  const before = (center: number) => { const at = sorted.indexOf(center); return at > 0 ? sorted[at - 1] : undefined; };
  const after = (center: number) => { const at = sorted.indexOf(center); return at >= 0 && at + 1 < sorted.length ? sorted[at + 1] : undefined; };
  let direction = 0;
  if (centers) {
    for (const column of columns) {
      if (column.kind !== 'verbatim' || column.same) continue;
      column.cells.forEach((cell, k) => {
        if (k >= count) return;
        const center = centers[k];
        const near = cell.hits.map((hit) => hit.line).filter((line) => line !== center).sort((a, b) => Math.abs(a - center) - Math.abs(b - center))[0];
        if (near === undefined || cell.hits.some((hit) => hit.line === center)) return;
        const previous = before(center);
        const next = after(center);
        const gap = near < center ? (previous === undefined ? Infinity : center - previous) : (next === undefined ? Infinity : next - center);
        if (Math.abs(near - center) < gap) direction += near < center ? -1 : 1;
      });
    }
  }
  const blocks: (readonly [number, number])[] = !centers ? [] : centers.map((center) => {
    const step = sorted.length > 1 ? (sorted[sorted.length - 1] - sorted[0]) / (sorted.length - 1) : 1;
    const previous = before(center) ?? Math.round(center - step);
    const next = after(center) ?? Math.round(center + step);
    if (direction < 0) return [previous + 1, center] as const;
    if (direction > 0) return [center, next - 1] as const;
    return [Math.floor((previous + center) / 2) + 1, Math.floor((center + next) / 2)] as const;
  });
  const inBlock = (line: number, k: number) => !!blocks[k] && line >= blocks[k][0] && line <= blocks[k][1];
  const inside = (line: number) => blocks.some((_, k) => inBlock(line, k));
  const itemOrder = (column: ColumnMatch) => column.cells.forEach((cell, k) => {
    if (k >= count) return;
    const center = centers?.[k];
    const key = (hit: LineHit) => [
      hit.line === center ? 1 : 0,
      inBlock(hit.line, k) ? 1 : 0,
      votes[k].get(hit.line) ?? 0,
      center === undefined ? 0 : -Math.abs(hit.line - center),
    ];
    const compare = (a: LineHit, b: LineHit) => {
      const [x, y] = [key(a), key(b)];
      for (let i = 0; i < x.length; i += 1) if (x[i] !== y[i]) return y[i] - x[i];
      return 0;
    };
    cell.hits.sort(compare);
    for (const part of cell.parts ?? []) part.hits.sort(compare);
  });
  if (!blocks.length) {
    // Không dựng được tâm tăng dần: vẫn xếp chỗ khớp của cột dòng lặp theo phiếu bầu của từng dòng Excel.
    for (const column of columns) if (column.kind === 'verbatim' && !column.same) itemOrder(column);
    return;
  }
  for (const column of columns) {
    if (!column.cells.length || (column.kind !== 'verbatim' && column.kind !== 'combined')) continue;
    if (column.kind === 'verbatim' && !column.same) { itemOrder(column); continue; }
    const first = column.cells.find((cell) => cell.value);
    if (!first) continue;
    let positions: number[];
    if (column.kind === 'combined' && first.parts) {
      const lines = first.parts[0].hits.map((hit) => hit.line);
      const common = lines.filter((line) => first.parts!.every((part) => part.hits.some((hit) => hit.line === line)));
      positions = common.length ? common : lines;
    } else positions = first.hits.map((hit) => hit.line);
    if (!positions.length) continue;
    if (positions.some((line) => !inside(line))) {
      column.scope = 'doc';
      for (const cell of column.cells) {
        cell.hits.sort((a, b) => Number(!inside(b.line)) - Number(!inside(a.line)));
        for (const part of cell.parts ?? []) part.hits.sort((a, b) => Number(!inside(b.line)) - Number(!inside(a.line)));
      }
    } else if (blocks.every((_, k) => positions.some((line) => inBlock(line, k)))) {
      column.scope = 'item';
      column.itemLines = blocks.map((_, k) => positions.find((line) => inBlock(line, k))!);
      itemOrder(column);
    }
  }
}

// ---------- viết bảng thành chữ cho AI ----------

const KIND_LABEL: Record<MatchKind, string> = {
  verbatim: 'THẤY Ở PDF',
  combined: 'GHÉP 2 CHỖ',
  formula: 'CÔNG THỨC',
  stt: 'SỐ THỨ TỰ',
  fixed: 'CHỮ CỐ ĐỊNH',
  empty: 'TRỐNG',
  missing: 'KHÔNG THẤY TRONG PDF',
  nomatch: 'KHÔNG SO ĐƯỢC',
};

const HOW: Record<HitHow, string> = {
  exact: 'nguyên cả dòng',
  piece: 'nguyên một mẩu',
  word: 'nguyên từ trong dòng',
  contains: 'nằm trong dòng',
  loose: 'gần đúng, khác dấu cách / dấu câu',
  number: 'số',
  percent: 'phần trăm',
  date: 'ngày',
  day: 'chỉ trùng NGÀY, dòng này không có giờ',
  datepart: 'là phần năm / tháng / ngày của ngày in ở dòng này — đọc cả ngày rồi lấy phần đó',
};

const lineRef = (hit: LineHit) => (hit.lines > 1 ? `D${hit.line}+D${hit.line + 1}` : `D${hit.line}`);

function showHit(hit: LineHit) {
  const found = hit.how === 'number' || hit.how === 'percent' || hit.how === 'date' || hit.how === 'day' || hit.how === 'datepart' ? `= "${hit.found}" ` : '';
  return `${found}ở ${lineRef(hit)}: ${cut(hit.text)} (${HOW[hit.how]})`;
}

function showHits(hits: LineHit[], max = 2) {
  if (!hits.length) return 'không thấy trong PDF';
  const extra = hits.length > max ? ` (còn ${hits.length - max} dòng khác: ${hits.slice(max, max + 6).map(lineRef).join(', ')})` : '';
  return hits.slice(0, max).map(showHit).join('; ') + extra;
}

function showParts(cell: CellMatch) {
  const pieces: string[] = [];
  cell.parts!.forEach((part, i) => {
    if (i) pieces.push(`nối "${cell.separators![i - 1]}"`);
    pieces.push(`"${part.value}" ${part.hits[0] ? `ở ${lineRef(part.hits[0])}` : '(không thấy)'}`);
  });
  return pieces.join(' + ');
}

/** Gợi ý theo tiêu đề cột khi không so được với PDF. */
function headerHint(header: string) {
  if (/ngày|thời gian|date/iu.test(header)) return ' — tiêu đề gợi ý là NGÀY → type "date"';
  if (/tiền|giá|tổng|thuế|vat|phí|cộng|amount|số lượng|\bsl\b/iu.test(header)) return ' — tiêu đề gợi ý là SỐ → type "number"';
  if (/số|mã|id|mst|tham chiếu/iu.test(header)) return ' — tiêu đề gợi ý là mã / số chứng từ → type "text"';
  return '';
}

/** Một cột của bảng đối chiếu thành 1 dòng chữ. */
export function describeColumn(column: ColumnMatch, itemSheet: boolean): string {
  const width = column.width ? `, rộng ${column.width}` : '';
  const format = column.numFmt ? `, numFmt "${column.numFmt}"` : '';
  const sum = column.sum ? ' · dòng TỔNG CỘNG cộng cột này → sum: true' : '';
  const head = `- Cột ${column.letter} "${column.header}"${width}${format} [${KIND_LABEL[column.kind]}]`;
  if (column.kind === 'formula') return `${head}: Excel mẫu ghi ${column.formula} → value "${column.template}"${sum}`;
  if (column.kind === 'stt') return `${head}: 1, 2, 3… → value "stt"${sum}`;
  if (column.kind === 'empty') return `${head}: ô trống → value ""${sum}`;
  const filled = column.cells.filter((cell) => cell.value);
  const first = filled[0];
  if (column.kind === 'nomatch') {
    return `${head}: Excel mẫu không có dòng của PDF này (ô mẫu "${cut(first?.value ?? '', 60)}") — tự tìm trong chữ PDF theo tiêu đề cột${headerHint(column.header)}${sum}`;
  }
  if (column.kind === 'fixed') return `${head}: mọi dòng ghi "${first?.value ?? ''}", không có trong PDF → value "text:${first?.value ?? ''}"${sum}`;
  const braces = column.kind === 'combined';
  const ref = (kind: 'f' | 'i') => (braces ? `"{${kind}.<key>}"` : `"${kind}.<key>"`);
  let scope = '';
  if (column.scope === 'doc') scope = itemSheet ? ` — giống nhau ở mọi dòng, nằm ở phần chung của giấy tờ → thông tin giấy tờ ${ref('f')}` : ` → thông tin giấy tờ ${ref('f')}`;
  else if (column.scope === 'item' && column.same && column.itemLines) scope = ` — mọi dòng trùng giá trị nhưng mỗi dòng lặp có một chỗ riêng (${column.itemLines.map((line) => `D${line}`).join(', ')}) → dòng lặp ${ref('i')}`;
  else if (column.scope === 'item') scope = ` — mỗi dòng một giá trị → dòng lặp ${ref('i')}`;
  else if (itemSheet && column.same && filled.length > 1) scope = ' — giống nhau ở mọi dòng của PDF này';
  const dateNote = first?.isDate ? (first.hasTime ? ' · là NGÀY CÓ GIỜ → type "date", nhóm bắt lấy cả giờ' : ' · là NGÀY → type "date"') : '';
  if (column.kind === 'missing') {
    const sample = filled.slice(0, 2).map((cell) => `"${cut(cell.value, 60)}"`).join(', ');
    const perDoc = docLikeHeader(column.header) ? ' · cột kiểu số chứng từ / ngày / đối tượng: mỗi phiếu một giá trị, KHÔNG ghi cứng "text:…" — tự tìm trong chữ PDF theo tiêu đề cột' : '';
    return `${head}: Excel mẫu ghi ${sample} — không tìm thấy trong chữ PDF (có thể gõ tay / lấy chỗ khác) → value "" nếu không chắc${perDoc}${sum}`;
  }
  if (column.kind === 'combined') {
    const examples = filled.filter((cell) => cell.parts).slice(0, itemSheet ? 2 : 1).map((cell) => `dòng Excel ${cell.row} "${cut(cell.value, 70)}" = ${showParts(cell)}`).join('; ');
    const sep = first?.separators?.[0] ?? ' - ';
    return `${head}: ${examples} → mỗi phần một nhóm bắt riêng, cột ghép bằng "tpl:{x}${sep}{y}" (dấu nối chép đúng như ô Excel)${dateNote}${scope}${sum}`;
  }
  // verbatim
  if (itemSheet && filled.length > 1 && !column.same) {
    const rows = filled.slice(0, 3).map((cell) => `dòng Excel ${cell.row} "${cut(cell.value, 60)}" ${showHits(cell.hits, 1)}`).join('; ');
    const where = filled.map((cell) => (cell.hits[0] ? lineRef(cell.hits[0]) : '?')).join(', ');
    return `${head}: ${rows}${filled.length > 3 ? ` … (${filled.length} dòng ở ${where})` : ''}${dateNote}${scope}${sum}`;
  }
  return `${head}: "${cut(first.value, 80)}" ${column.itemLines && first.hits[0] ? showHit(first.hits[0]) : showHits(first.hits)}${dateNote}${scope}${sum}`;
}

const showRows = (rows: number[]) => (rows.length > 12 ? `${rows.slice(0, 10).join(', ')}, …, ${rows[rows.length - 1]}` : rows.join(', '));

/** Bảng đối chiếu thành chữ đưa vào lời nhắc. */
export function formatMatchTable(sheets: SheetMatch[]): string {
  const out: string[] = [];
  for (const sheet of sheets) {
    out.push(`Sheet "${sheet.name}":`);
    if (sheet.title) out.push(`  title (dòng 1): "${cut(sheet.title, 150)}"`);
    if (sheet.subtitle) {
      const hits = sheet.subtitleHits.map((hit) => `"${cut(hit.text, 60)}" ở D${hit.line}${hit.how === 'date' ? ' (ngày)' : ''}`).join('; ');
      out.push(`  subtitle: "${cut(sheet.subtitle, 200)}"${hits ? ` — đoạn thấy trong PDF: ${hits} → thay các đoạn này bằng {f.<key>}, phần còn lại giữ nguyên chữ` : ' — không thấy đoạn nào trong PDF'}`);
    }
    if (sheet.headerRow < 0) { out.push(sheet.title ? '  (không tìm thấy dòng tiêu đề cột)' : '  (sheet trống)'); continue; }
    const itemSheet = sheet.rows.length > 1 || sheet.rowsHint === 'item';
    const rowsNote = sheet.rows.length > 1
      ? ' → rows "item": mỗi dòng lặp một dòng Excel'
      : itemSheet
        ? ' — PDF mẫu chỉ có 1 dòng hàng, nhưng sheet là danh sách dòng hàng (phiếu khác có nhiều dòng / cột kiểu mặt hàng) → rows "item": mỗi dòng hàng một dòng Excel'
        : ' → rows "doc": mỗi PDF một dòng';
    if (sheet.otherDoc) out.push(`  CHÚ Ý: Excel mẫu có vẻ làm từ phiếu khác (${sheet.otherDoc} không có trong PDF mẫu) — nên chọn PDF đúng phiếu đã làm Excel mẫu`);
    const rowText = sheet.guessed
      ? `Excel mẫu KHÔNG có dòng nào của PDF mẫu này (có thể làm từ PDF khác) → không so được từng ô; tự xác định cột theo tiêu đề và chữ PDF`
      : `dòng Excel ứng với PDF mẫu: ${showRows(sheet.rows)} (${sheet.rows.length} dòng${rowsNote})`;
    out.push(`  tiêu đề cột ở dòng Excel ${sheet.headerRow}; ${rowText}`);
    for (const column of sheet.columns) out.push(`  ${describeColumn(column, itemSheet)}`);
  }
  return out.join('\n');
}

/** Tìm cột theo tên sheet + tiêu đề cột (so lỏng) — để gắn bảng đối chiếu vào từng lỗi khi gửi AI sửa. */
export function findColumn(sheets: SheetMatch[], sheetName: string, header: string): { sheet: SheetMatch; column: ColumnMatch } | null {
  const sheet = sheets.find((item) => loose(item.name) === loose(sheetName));
  const column = sheet?.columns.find((item) => loose(item.header) === loose(header));
  return sheet && column ? { sheet, column } : null;
}
