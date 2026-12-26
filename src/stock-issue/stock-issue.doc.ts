import ExcelJS from 'exceljs';
import type { WorkBook } from 'xlsx';

/**
 * Mẫu đọc TỔNG QUÁT (kind = 'doc') — khớp frontend/src/lib/stock/docRule.ts.
 * Dùng cho giấy tờ không phải bảng hàng kiểu phiếu kho (vd hóa đơn quảng cáo Meta), AI lập một lần từ PDF mẫu + Excel mẫu.
 */

export type DocValueType = 'text' | 'number' | 'percent' | 'date';
const DOC_VALUE_TYPES: DocValueType[] = ['text', 'number', 'percent', 'date'];
export interface DocField { key: string; label: string; regex: string; type: DocValueType }
export interface DocItemField { key: string; label: string; type: DocValueType }
export interface DocItems { regex: string; fields: DocItemField[]; emit?: string }
export interface DocSkip { regex: string; reason: string }
export interface DocCheck { item: string; field: string; tolerance: number }
export interface DocColumn { header: string; value: string; width?: number; numFmt?: string; sum?: boolean }
export interface DocSheet { name: string; title: string; subtitle: string; rows: 'doc' | 'item'; columns: DocColumn[] }
export interface DocRule {
  kind: 'doc';
  version: 1;
  name: string;
  decimal: '.' | ',';
  ignore: string[];
  fields: DocField[];
  items: DocItems | null;
  skip: DocSkip[];
  checks: DocCheck[];
  sheets: DocSheet[];
  required: string[];
  /** Tách Excel theo nhóm: "folder" (thư mục con), "f.<key>" (thông tin đọc từ giấy tờ), "none" (không tách); bỏ trống = theo thư mục con. */
  groupBy?: string;
}

export const isDocRule = (rule: unknown): boolean => !!rule && typeof rule === 'object' && (rule as { kind?: unknown }).kind === 'doc';

const KEY = /^[A-Za-z][A-Za-z0-9_]{0,40}$/;
const regexOk = (source: string, flags: string) => {
  try { new RegExp(source, flags); return true; } catch { return false; }
};

export function cleanDocRule(raw: unknown): DocRule {
  const source = (raw && typeof raw === 'object' ? raw : {}) as Record<string, unknown>;
  const text = (value: unknown, max = 300) => (typeof value === 'string' ? value.slice(0, max) : '');
  const type = (value: unknown): DocValueType => (DOC_VALUE_TYPES.includes(value as DocValueType) ? (value as DocValueType) : 'text');
  const list = (value: unknown) => (Array.isArray(value) ? value : []).map((item) => (item && typeof item === 'object' ? item : {}) as Record<string, unknown>);
  const seen = new Set<string>();
  const fields: DocField[] = list(source.fields)
    .map((field) => ({ key: text(field.key, 41).trim(), label: text(field.label, 100).trim(), regex: text(field.regex, 1000), type: type(field.type) }))
    .filter((field) => KEY.test(field.key) && field.regex && regexOk(field.regex, 'mu') && !seen.has(field.key) && seen.add(field.key))
    .map((field) => ({ ...field, label: field.label || field.key }))
    .slice(0, 60);
  const rawItems = source.items && typeof source.items === 'object' ? (source.items as Record<string, unknown>) : null;
  const itemRegex = text(rawItems?.regex, 2000);
  const itemFields: DocItemField[] = list(rawItems?.fields)
    .map((field) => ({ key: text(field.key, 41).trim(), label: text(field.label, 100).trim(), type: type(field.type) }))
    .filter((field) => KEY.test(field.key))
    .map((field) => ({ ...field, label: field.label || field.key }))
    .slice(0, 40);
  const emit = text(rawItems?.emit, 41).trim();
  const items: DocItems | null = itemRegex && regexOk(itemRegex, 'gmu') && itemFields.length
    ? { regex: itemRegex, fields: itemFields, ...(itemFields.some((field) => field.key === emit) ? { emit } : {}) }
    : null;
  const skip = list(source.skip)
    .map((item) => ({ regex: text(item.regex, 500), reason: text(item.reason, 200).trim() }))
    .filter((item) => item.regex && regexOk(item.regex, 'mu'))
    .slice(0, 20);
  const checks = list(source.checks)
    .map((check) => ({ item: text(check.item, 41), field: text(check.field, 41), tolerance: Math.max(0, Number(check.tolerance) || 0) }))
    .filter((check) => items?.fields.some((field) => field.key === check.item) && fields.some((field) => field.key === check.field))
    .slice(0, 10);
  const sheets: DocSheet[] = list(source.sheets)
    .map((sheet) => ({
      name: text(sheet.name, 31).replace(/[\\/*?:[\]]/g, '-').trim() || 'Sheet',
      title: text(sheet.title, 200).trim(),
      subtitle: text(sheet.subtitle, 400).trim(),
      rows: sheet.rows === 'item' && items ? ('item' as const) : ('doc' as const),
      columns: list(sheet.columns)
        .map((column) => {
          const width = Number(column.width);
          const item: DocColumn = { header: text(column.header, 100).trim(), value: text(column.value, 300).trim() };
          if (Number.isFinite(width) && width >= 3 && width <= 120) item.width = Math.round(width);
          const numFmt = text(column.numFmt, 40).trim();
          if (numFmt) item.numFmt = numFmt;
          if (column.sum === true) item.sum = true;
          return item;
        })
        .filter((column) => column.header || column.value)
        .slice(0, 40),
    }))
    .filter((sheet) => sheet.columns.length)
    .slice(0, 10);
  const required = (Array.isArray(source.required) ? source.required : []).map((key) => text(key, 41)).filter((key) => fields.some((field) => field.key === key));
  return {
    kind: 'doc',
    version: 1,
    name: text(source.name, 100).trim(),
    decimal: source.decimal === '.' ? '.' : ',',
    ignore: (Array.isArray(source.ignore) ? source.ignore : []).map((item) => text(item, 200).trim()).filter(Boolean).slice(0, 20),
    fields,
    items,
    skip,
    checks,
    sheets,
    required,
    ...(groupByOk(source.groupBy, fields) ? { groupBy: source.groupBy as string } : {}),
  };
}

const groupByOk = (value: unknown, fields: DocField[]) =>
  value === 'folder' || value === 'none' || (typeof value === 'string' && value.startsWith('f.') && fields.some((field) => field.key === value.slice(2)));

/** Dữ liệu Excel mẫu gửi về web để so với kết quả đọc PDF mẫu: mỗi sheet tối đa 300 dòng × 40 cột, giá trị đã tính (ô công thức lấy kết quả lưu sẵn). */
export interface ExcelSample { name: string; rows: (string | number | null)[][] }

/**
 * Đọc file Excel mẫu MỘT lần (giữ công thức, độ rộng cột, định dạng số) — dùng chung cho excelSample, excelForAi
 * và bảng đối chiếu, khỏi đọc lại file nhiều lần. SheetJS đọc được cả file có hình vẽ / định dạng lạ mà ExcelJS báo lỗi.
 */
export function readExcelBook(buffer: Buffer): WorkBook {
  // eslint-disable-next-line @typescript-eslint/no-require-imports
  const XLSX = require('xlsx') as typeof import('xlsx');
  return XLSX.read(buffer, { type: 'buffer', cellFormula: true, cellStyles: true, cellDates: false });
}

const bookOf = (source: Buffer | WorkBook) => (Buffer.isBuffer(source) ? readExcelBook(source) : source);

/** Ô dài trong phần "nội dung Excel" gửi AI: tối đa bao nhiêu ký tự (dòng tiêu đề / phụ đề thường dài). */
const MAX_CELL_TEXT = 400;

export function excelSample(source: Buffer | WorkBook): ExcelSample[] {
  // eslint-disable-next-line @typescript-eslint/no-require-imports
  const XLSX = require('xlsx') as typeof import('xlsx');
  const book = bookOf(source);
  return book.SheetNames.slice(0, 8).map((name) => {
    const rows = XLSX.utils.sheet_to_json<unknown[]>(book.Sheets[name], { header: 1, raw: true, defval: null, blankrows: true }).slice(0, 300);
    return {
      name,
      rows: rows.map((row) => (Array.isArray(row) ? row : []).slice(0, 40).map((cell) => (typeof cell === 'number' || typeof cell === 'string' ? cell : cell === null || cell === undefined ? null : String(cell)))),
    };
  });
}

/** File Excel mẫu → chữ cho AI: mỗi sheet tên, độ rộng cột, ô gộp, maxRows dòng đầu (ô công thức ghi "=..."). */
export function excelForAi(source: Buffer | WorkBook, maxRows = 30): string {
  // eslint-disable-next-line @typescript-eslint/no-require-imports
  const XLSX = require('xlsx') as typeof import('xlsx');
  const book = bookOf(source);
  const out: string[] = [];
  for (const name of book.SheetNames.slice(0, 8)) {
    const sheet = book.Sheets[name];
    const ref = sheet['!ref'];
    out.push(`=== Sheet "${name}" (vùng ${ref || 'trống'})`);
    const widths = (sheet['!cols'] || []).map((col, index) => `${XLSX.utils.encode_col(index)}=${col?.wch ? Math.round(col.wch) : '?'}`);
    if (widths.length) out.push(`Độ rộng cột: ${widths.join(', ')}`);
    const merges = (sheet['!merges'] || []).map((merge) => XLSX.utils.encode_range(merge));
    if (merges.length) out.push(`Ô gộp: ${merges.slice(0, 30).join(' ')}`);
    if (!ref) continue;
    const range = XLSX.utils.decode_range(ref);
    for (let row = range.s.r; row <= Math.min(range.e.r, range.s.r + maxRows - 1); row += 1) {
      const cells: string[] = [];
      for (let col = range.s.c; col <= Math.min(range.e.c, 40); col += 1) {
        const address = XLSX.utils.encode_cell({ r: row, c: col });
        const cell = sheet[address];
        if (!cell) continue;
        const value = cell.f ? `=${cell.f}` : String(cell.w ?? cell.v ?? '');
        const shown = value.length > MAX_CELL_TEXT ? `${value.slice(0, MAX_CELL_TEXT)}…(cắt, ô dài ${value.length} ký tự)` : value;
        if (value.trim()) cells.push(`${address}: ${shown}${cell.z && cell.z !== 'General' && !cell.f ? ` [${cell.z}]` : ''}`);
      }
      if (cells.length) out.push(cells.join(' | '));
    }
    if (range.e.r > range.s.r + maxRows - 1) out.push(`… còn ${range.e.r - range.s.r - maxRows + 1} dòng nữa`);
  }
  return out.join('\n').slice(0, 30000);
}

// ---------- dựng file Excel ----------

export interface DocDateValue { date: string }
export type DocCell = string | number | null | DocDateValue | { formula: string };
export interface DocSheetData { name: string; title: string; subtitle: string; columns: Omit<DocColumn, 'value'>[]; rows: DocCell[][] }

const FONT = 'Times New Roman';
const BLUE = 'FF1F4E78';
const GRID = 'FFBFBFBF';
const STRIPE = 'FFF4F7FA';
const TOTAL_FILL = 'FFD9E1F2';
const thin = { style: 'thin' as const, color: { argb: GRID } };
const medium = { style: 'medium' as const, color: { argb: BLUE } };

/** Làm sạch dữ liệu sheet web gửi lên. */
export function cleanSheets(raw: unknown): DocSheetData[] {
  const text = (value: unknown, max: number) => (typeof value === 'string' ? value.slice(0, max) : '');
  return (Array.isArray(raw) ? raw : []).slice(0, 10).map((item) => {
    const sheet = (item && typeof item === 'object' ? item : {}) as Record<string, unknown>;
    const columns = (Array.isArray(sheet.columns) ? sheet.columns : []).slice(0, 40).map((value) => {
      const column = (value && typeof value === 'object' ? value : {}) as Record<string, unknown>;
      const width = Number(column.width);
      return {
        header: text(column.header, 100),
        ...(Number.isFinite(width) && width >= 3 && width <= 120 ? { width } : {}),
        ...(text(column.numFmt, 40) ? { numFmt: text(column.numFmt, 40) } : {}),
        ...(column.sum === true ? { sum: true } : {}),
      };
    });
    const rows = (Array.isArray(sheet.rows) ? sheet.rows : []).slice(0, 60000).map((row) =>
      columns.map((_, index) => {
        const cell = Array.isArray(row) ? (row as unknown[])[index] : null;
        if (typeof cell === 'number') return Number.isFinite(cell) ? cell : null;
        if (typeof cell === 'string') return cell.slice(0, 2000);
        if (cell && typeof cell === 'object') {
          const object = cell as Record<string, unknown>;
          if (typeof object.formula === 'string') return { formula: object.formula.slice(0, 500) };
          if (typeof object.date === 'string' && /^\d{4}-\d{2}-\d{2}(T\d{2}:\d{2})?$/.test(object.date)) return { date: object.date };
        }
        return null;
      }),
    );
    return { name: text(sheet.name, 31), title: text(sheet.title, 200), subtitle: text(sheet.subtitle, 400), columns, rows };
  }).filter((sheet) => sheet.columns.length);
}

const columnLetter = (index: number) => {
  let text = '';
  for (let rest = index; rest > 0; rest = Math.floor((rest - 1) / 26)) text = String.fromCharCode(65 + ((rest - 1) % 26)) + text;
  return text;
};

function style(cell: ExcelJS.Cell, options: { size?: number; bold?: boolean; italic?: boolean; color?: string; align?: 'left' | 'center' | 'right' }) {
  cell.font = { name: FONT, size: options.size ?? 11, bold: options.bold || undefined, italic: options.italic || undefined, color: options.color ? { argb: options.color } : undefined };
  cell.alignment = { horizontal: options.align, vertical: 'middle', wrapText: true };
}

/** Mỗi sheet: dòng 1 tiêu đề, dòng 2 phụ đề, dòng 4 tiêu đề cột, dữ liệu từ dòng 5, dòng TỔNG CỘNG nếu có cột cộng. */
export async function buildDocWorkbook(sheets: DocSheetData[]): Promise<Buffer> {
  const workbook = new ExcelJS.Workbook();
  workbook.creator = 'Dịch vụ kế toán';
  // Công thức không kèm kết quả: Excel tính lại khi mở file.
  workbook.calcProperties = { fullCalcOnLoad: true };
  const used = new Set<string>();
  for (const data of sheets) {
    let name = (data.name.replace(/[\\/*?:[\]]/g, '-').trim() || 'Sheet').slice(0, 31);
    for (let index = 2; used.has(name.toLowerCase()); index += 1) name = `${name.slice(0, 26)} (${index})`;
    used.add(name.toLowerCase());
    const sheet = workbook.addWorksheet(name, { views: [{ state: 'frozen', ySplit: 4 }] });
    const count = data.columns.length;
    const last = columnLetter(count);
    sheet.columns = data.columns.map((column) => ({ width: column.width ?? 16 }));
    sheet.mergeCells(`A1:${last}1`);
    sheet.getCell('A1').value = data.title;
    style(sheet.getCell('A1'), { size: 15, bold: true, color: BLUE, align: 'center' });
    sheet.getRow(1).height = 28;
    if (data.subtitle) {
      sheet.mergeCells(`A2:${last}2`);
      sheet.getCell('A2').value = data.subtitle;
      style(sheet.getCell('A2'), { italic: true, color: BLUE, align: 'center' });
      sheet.getRow(2).height = 20;
    }
    const header = sheet.getRow(4);
    header.values = data.columns.map((column) => column.header);
    header.height = 30;
    header.eachCell((cell) => {
      style(cell, { bold: true, color: 'FFFFFFFF', align: 'center' });
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: BLUE } };
      cell.border = { top: thin, left: thin, bottom: thin, right: thin };
    });

    data.rows.forEach((values, index) => {
      const rowNumber = 5 + index;
      const row = sheet.getRow(rowNumber);
      values.forEach((value, column) => {
        const cell = row.getCell(column + 1);
        const format = data.columns[column].numFmt;
        if (value && typeof value === 'object' && 'formula' in value) {
          cell.value = { formula: value.formula.replace(/^=/, '').replace(/\{row\}/g, String(rowNumber)) };
          cell.numFmt = format || '#,##0';
          style(cell, { align: 'right' });
        } else if (value && typeof value === 'object' && 'date' in value) {
          const [date, time] = value.date.split('T');
          const [year, month, day] = date.split('-').map(Number);
          const [hour, minute] = (time || '00:00').split(':').map(Number);
          cell.value = new Date(Date.UTC(year, month - 1, day, hour, minute));
          cell.numFmt = format || (time ? 'dd/mm/yyyy hh:mm' : 'dd/mm/yyyy');
          style(cell, { align: 'center' });
        } else if (typeof value === 'number') {
          cell.value = value;
          cell.numFmt = format || (Number.isInteger(value) ? '#,##0' : '#,##0.####');
          style(cell, { align: 'right' });
        } else {
          cell.value = value ?? '';
          if (format) cell.numFmt = format;
          style(cell, { align: column === 0 ? 'center' : 'left' });
        }
        cell.border = { top: thin, left: thin, bottom: thin, right: thin };
        if (index % 2 === 1) cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: STRIPE } };
      });
      const longest = Math.max(1, ...values.map((value, column) => (typeof value === 'string' ? Math.ceil(value.length / Math.max(4, (data.columns[column].width ?? 16) - 2)) : 1)));
      row.height = Math.max(20, 16 * longest);
    });

    const sums = data.columns.map((column, index) => (column.sum ? index : -1)).filter((index) => index >= 0);
    if (sums.length) {
      const totalNumber = 5 + data.rows.length;
      const total = sheet.getRow(totalNumber);
      if (sums[0] > 1) {
        sheet.mergeCells(`A${totalNumber}:${columnLetter(sums[0])}${totalNumber}`);
      }
      total.getCell(1).value = 'TỔNG CỘNG';
      for (const index of sums) {
        if (index === 0) continue;
        const letter = columnLetter(index + 1);
        total.getCell(index + 1).value = { formula: data.rows.length ? `SUM(${letter}5:${letter}${totalNumber - 1})` : '0' };
        total.getCell(index + 1).numFmt = data.columns[index].numFmt || '#,##0';
      }
      total.height = 24;
      for (let column = 1; column <= count; column += 1) {
        const cell = total.getCell(column);
        style(cell, { bold: true, color: BLUE, align: sums.includes(column - 1) ? 'right' : 'center' });
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: TOTAL_FILL } };
        cell.border = { top: medium, left: thin, bottom: medium, right: thin };
      }
    }
    if (data.rows.length) sheet.autoFilter = `A4:${last}${4 + data.rows.length}`;
  }
  return Buffer.from(await workbook.xlsx.writeBuffer());
}
