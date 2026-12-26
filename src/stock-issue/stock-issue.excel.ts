import ExcelJS from 'exceljs';
import { DEFAULT_EXCEL } from './stock-issue.types';
import type { ExcelColumn, ExcelLayout, ExcelValue, ExportLine, ExportSlip, FieldKey } from './stock-issue.types';

/**
 * File Excel theo mẫu "Phieu_Xuat_Kho_Nha_Khoa_Truong_Son.xlsx": mỗi phiếu một sheet (bố cục như phiếu in, Mẫu 02-VT)
 * + sheet "Tong_hop_xuat_kho" gom mọi dòng hàng. Màu, cỡ chữ, viền, định dạng số chép theo file mẫu.
 */

const FONT = 'Times New Roman';
const BLUE = 'FF1F4E78';
const GRID = 'FFBFBFBF';
const STRIPE = 'FFF4F7FA';
const TOTAL_FILL = 'FFD9E1F2';
const MONEY = '#,##0';
// Số lượng: số nguyên không có dấu chấm ở đuôi (định dạng #,##0.## của Excel hiện '1.'), số lẻ hiện đủ chữ số lẻ
const qty = (value: unknown) => {
  if (typeof value !== 'number' || Number.isInteger(value)) return MONEY;
  const digits = Math.min(4, (String(value).split('.')[1] || '').length);
  return digits ? '#,##0.' + '0'.repeat(digits) : MONEY;
};
export const SUMMARY_SHEET = 'Tong_hop_xuat_kho';

const DEFAULT_LABELS: Record<FieldKey, string> = {
  soPhieu: 'Số:',
  ngay: 'Ngày',
  maKhach: 'Mã số:',
  tenKhach: 'Họ và tên:',
  noiDung: 'Nội dung:',
  kho: 'Xuất tại kho:',
  donVi: 'Đơn vị:',
  diaChi: 'Địa chỉ:',
  dienThoai: 'Điện thoại:',
  tongTienChu: 'Tổng số tiền (viết bằng chữ):',
  chungTuGoc: 'Số chứng từ gốc kèm theo:',
};

type Align = 'left' | 'center' | 'right';
interface Style { size?: number; bold?: boolean; italic?: boolean; color?: string; align?: Align; wrap?: boolean }

const thin = { style: 'thin' as const, color: { argb: GRID } };
const medium = { style: 'medium' as const, color: { argb: BLUE } };

function styleCell(cell: ExcelJS.Cell, style: Style) {
  cell.font = { name: FONT, size: style.size ?? 11, bold: style.bold || undefined, italic: style.italic || undefined, color: style.color ? { argb: style.color } : undefined };
  if (style.align || style.wrap) cell.alignment = { horizontal: style.align, vertical: 'middle', wrapText: style.wrap ?? true };
}

function merged(sheet: ExcelJS.Worksheet, range: string, value: string, style: Style) {
  sheet.mergeCells(range);
  const cell = sheet.getCell(range.split(':')[0]);
  cell.value = value;
  styleCell(cell, style);
}

const value = (slip: ExportSlip, key: FieldKey) => slip.fields[key]?.value || '';
const line = (slip: ExportSlip, key: FieldKey) => `${slip.fields[key]?.label || DEFAULT_LABELS[key]} ${value(slip, key)}`.trim();

/** Chiều cao dòng theo độ dài chữ (Excel không tự giãn dòng khi mở file tạo bằng thư viện): 1 dòng 22, mỗi dòng 18. */
function rowHeight(texts: [string, number][]) {
  const lines = Math.max(1, ...texts.map(([text, width]) => text.split('\n').reduce((sum, part) => sum + Math.max(1, Math.ceil(part.length / width)), 0)));
  return Math.max(22, 18 * lines);
}

/** "28/11/2026" → Date (giờ UTC để Excel không lệch ngày). */
function toDate(text: string): Date | null {
  const match = text.match(/^(\d{2})\/(\d{2})\/(\d{4})$/);
  return match ? new Date(Date.UTC(Number(match[3]), Number(match[2]) - 1, Number(match[1]))) : null;
}

function longDate(text: string) {
  const match = text.match(/^(\d{2})\/(\d{2})\/(\d{4})$/);
  return match ? `Ngày ${match[1]} tháng ${match[2]} năm ${match[3]}` : '';
}

/** Tên sheet hợp lệ (≤ 31 ký tự, không có \ / * ? : [ ]) và không trùng. */
function sheetName(wanted: string, used: Set<string>) {
  const base = (wanted.replace(/[\\/*?:[\]]/g, '-').trim() || 'Phieu').slice(0, 31);
  let name = base;
  for (let index = 2; used.has(name.toLowerCase()); index += 1) name = `${base.slice(0, 31 - String(index).length - 3)} (${index})`;
  used.add(name.toLowerCase());
  return name;
}

const result = (amount: number) => Math.round(amount * 10000) / 10000;
const lineTotal = (item: ExportLine) => result((item.donGia || 0) * (item.soLuong || 0) - (item.chietKhau || 0));

function addSlipSheet(workbook: ExcelJS.Workbook, slip: ExportSlip, name: string) {
  const sheet = workbook.addWorksheet(name);
  sheet.columns = [6, 52, 16, 10, 13, 13, 12, 15].map((width) => ({ width }));

  merged(sheet, 'A1:E1', line(slip, 'donVi'), { bold: true, color: BLUE, align: 'left' });
  merged(sheet, 'F1:H1', slip.mauSo || 'Mẫu số 02 - VT', { size: 10, bold: true, align: 'center' });
  merged(sheet, 'A2:E2', line(slip, 'diaChi'), { size: 10, align: 'left' });
  merged(sheet, 'F2:H2', slip.banHanh, { size: 9, italic: true, align: 'center' });
  merged(sheet, 'A3:E3', line(slip, 'dienThoai'), { size: 10, align: 'left' });
  merged(sheet, 'F3:H3', slip.ngayIn ? `Ngày in: ${slip.ngayIn}` : '', { size: 9, italic: true, align: 'center' });
  sheet.getRow(1).height = 20;
  sheet.getRow(2).height = 24;
  sheet.getRow(3).height = 18;

  merged(sheet, 'A5:H5', 'PHIẾU XUẤT KHO', { size: 15, bold: true, color: BLUE, align: 'center' });
  merged(sheet, 'A6:H6', `${longDate(slip.ngay)}   |   SỐ: ${slip.soPhieu}`, { italic: true, align: 'center' });
  sheet.getRow(5).height = 26;
  sheet.getRow(6).height = 20;

  merged(sheet, 'A8:E8', line(slip, 'tenKhach'), { bold: true, align: 'left' });
  merged(sheet, 'F8:H8', line(slip, 'maKhach'), { align: 'left' });
  merged(sheet, 'A9:H9', line(slip, 'noiDung'), { align: 'left' });
  merged(sheet, 'A10:H10', line(slip, 'kho'), { align: 'left' });
  [8, 9, 10].forEach((row) => { sheet.getRow(row).height = 20; });

  const header = sheet.getRow(12);
  header.values = ['TT', 'Tên vật tư, hàng hóa', 'Mã hiệu', 'ĐVT', 'Đơn giá', 'Số lượng', 'K.Mại', 'Thành tiền'];
  header.height = 26;
  header.eachCell((cell) => {
    styleCell(cell, { bold: true, color: 'FFFFFFFF', align: 'center' });
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: BLUE } };
    cell.border = { top: thin, left: thin, bottom: thin, right: thin };
  });

  const first = 13;
  slip.lines.forEach((item, index) => {
    const rowNumber = first + index;
    const row = sheet.getRow(rowNumber);
    row.values = [item.stt ?? index + 1, item.ten, item.ma, item.dvt, item.donGia, item.soLuong, item.chietKhau, { formula: `E${rowNumber}*F${rowNumber}-G${rowNumber}`, result: lineTotal(item) }];
    row.height = rowHeight([[item.ten, 52], [item.ma, 16]]);
    const aligns: Align[] = ['center', 'left', 'center', 'center', 'right', 'right', 'right', 'right'];
    const formats = ['', '', '', '', MONEY, qty(item.soLuong), MONEY, MONEY];
    for (let column = 1; column <= 8; column += 1) {
      const cell = row.getCell(column);
      styleCell(cell, { align: aligns[column - 1] });
      if (formats[column - 1]) cell.numFmt = formats[column - 1];
      cell.border = { top: thin, left: thin, bottom: thin, right: thin };
      if (index % 2 === 1) cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: STRIPE } };
    }
  });

  const last = first + slip.lines.length - 1;
  const totalNumber = first + slip.lines.length;
  const total = sheet.getRow(totalNumber);
  const sum = (pick: (item: ExportLine) => number) => result(slip.lines.reduce((acc, item) => acc + pick(item), 0));
  const range = (column: string) => (slip.lines.length ? `SUM(${column}${first}:${column}${last})` : '0');
  total.values = ['', 'Cộng', 'x', 'x', 'x',
    { formula: range('F'), result: sum((item) => item.soLuong || 0) },
    { formula: range('G'), result: sum((item) => item.chietKhau || 0) },
    { formula: range('H'), result: sum(lineTotal) }];
  total.height = 24;
  for (let column = 1; column <= 8; column += 1) {
    const cell = total.getCell(column);
    styleCell(cell, { bold: true, color: BLUE, align: column >= 6 ? 'right' : 'center' });
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: TOTAL_FILL } };
    cell.border = { top: medium, left: thin, bottom: medium, right: thin };
    if (column === 6) cell.numFmt = qty(sum((item) => item.soLuong || 0));
    if (column >= 7) cell.numFmt = MONEY;
  }

  const words = totalNumber + 2;
  merged(sheet, `A${words}:H${words}`, line(slip, 'tongTienChu'), { bold: true });
  merged(sheet, `A${words + 1}:H${words + 1}`, line(slip, 'chungTuGoc'), {});
  // Phiếu không in dòng "Nghệ An, ngày …" thì ghi ngày phiếu.
  merged(sheet, `F${words + 2}:H${words + 2}`, slip.noiKy || longDate(slip.ngay), { italic: true, align: 'center' });
  const signers: [string, string][] = [['A', 'B'], ['C', 'D'], ['E', 'F'], ['G', 'H']];
  ['Người lập', 'Người nhận', 'Thủ kho', 'Kế toán'].forEach((title, index) => {
    const [from, to] = signers[index];
    merged(sheet, `${from}${words + 3}:${to}${words + 3}`, title, { bold: true, align: 'center' });
    merged(sheet, `${from}${words + 4}:${to}${words + 4}`, '(Ký, họ tên)', { size: 9, italic: true, align: 'center' });
  });
  [0, 1, 2, 3].forEach((offset) => { sheet.getRow(words + offset).height = 20; });
  sheet.getRow(words + 4).height = 18;
}

const CENTER_VALUES = new Set<ExcelValue>(['stt', 'soPhieu', 'ngay', 'maKhach', 'sttDong', 'ma', 'dvt']);
const MONEY_VALUES = new Set<ExcelValue>(['donGia', 'chietKhau', 'thanhTien', 'tinhTien']);
/** Cột có dòng cộng cuối bảng. */
const SUM_VALUES = new Set<ExcelValue>(['soLuong', 'chietKhau', 'thanhTien', 'tinhTien']);
const DEFAULT_WIDTH: Partial<Record<ExcelValue, number>> = { stt: 6, sttDong: 6, soPhieu: 16, ngay: 13, maKhach: 11, ma: 15, dvt: 9, donGia: 12, soLuong: 12, chietKhau: 12, thanhTien: 14, tinhTien: 14, ten: 50, tenKhach: 20 };

/** Sheet tổng hợp: mỗi dòng hàng một dòng Excel, các cột theo bố cục của công ty (mặc định). */
function addSummarySheet(workbook: ExcelJS.Workbook, slips: ExportSlip[], unit: string, layout: ExcelLayout, name: string) {
  const columns = layout.columns;
  const count = columns.length;
  const letter = (index: number) => sheetColumn(index + 1);
  const lastLetter = letter(count - 1);
  const sheet = workbook.addWorksheet(name, { views: [{ state: 'frozen', ySplit: 4 }] });
  sheet.columns = columns.map((column) => ({ width: column.width ?? DEFAULT_WIDTH[column.value] ?? 16 }));
  merged(sheet, `A1:${lastLetter}1`, layout.title || DEFAULT_EXCEL.title, { size: 15, bold: true, color: BLUE, align: 'center' });
  merged(sheet, `A2:${lastLetter}2`, unit ? `Đơn vị: ${unit}` : '', { bold: true, color: BLUE, align: 'center' });
  sheet.getRow(1).height = 28;
  sheet.getRow(2).height = 20;

  const header = sheet.getRow(4);
  header.values = columns.map((column) => column.header);
  header.height = 26;
  header.eachCell((cell) => {
    styleCell(cell, { bold: true, color: 'FFFFFFFF', align: 'center' });
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: BLUE } };
    cell.border = { top: thin, left: thin, bottom: thin, right: thin };
  });

  const at = (wanted: ExcelValue) => columns.findIndex((column) => column.value === wanted);
  const [priceAt, qtyAt, discountAt] = [at('donGia'), at('soLuong'), at('chietKhau')];
  const align = (column: ExcelColumn): Align => (CENTER_VALUES.has(column.value) ? 'center' : MONEY_VALUES.has(column.value) || column.value === 'soLuong' ? 'right' : 'left');
  let rowNumber = 5;
  let stt = 0;
  for (const slip of slips) {
    for (const item of slip.lines) {
      stt += 1;
      const row = sheet.getRow(rowNumber);
      const computed = result((item.donGia || 0) * (item.soLuong || 0) - (discountAt >= 0 ? item.chietKhau || 0 : 0));
      const cellValue = (column: ExcelColumn): ExcelJS.CellValue => {
        switch (column.value) {
          case 'stt': return stt;
          case 'soPhieu': return slip.soPhieu;
          case 'ngay': return toDate(slip.ngay) ?? slip.ngay;
          case 'sttDong': return item.stt;
          case 'ten': case 'ma': case 'dvt': return item[column.value];
          case 'donGia': case 'soLuong': case 'chietKhau': case 'thanhTien': return item[column.value];
          case 'tinhTien': {
            if (priceAt < 0 || qtyAt < 0) return computed;
            const formula = `${letter(priceAt)}${rowNumber}*${letter(qtyAt)}${rowNumber}` + (discountAt >= 0 ? `-${letter(discountAt)}${rowNumber}` : '');
            return { formula, result: computed };
          }
          case 'trong': return null;
          default: return value(slip, column.value);
        }
      };
      row.values = columns.map(cellValue);
      row.height = rowHeight(columns.filter((column) => !MONEY_VALUES.has(column.value)).map((column) => [String(cellValue(column) ?? ''), (column.width ?? DEFAULT_WIDTH[column.value] ?? 16)] as [string, number]));
      columns.forEach((column, index) => {
        const cell = row.getCell(index + 1);
        styleCell(cell, { align: align(column) });
        const format = column.value === 'ngay' ? 'dd/mm/yyyy' : column.value === 'soLuong' ? qty(item.soLuong) : MONEY_VALUES.has(column.value) ? MONEY : '';
        if (format) cell.numFmt = format;
        cell.border = { top: thin, left: thin, bottom: thin, right: thin };
        if (stt % 2 === 0) cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: STRIPE } };
      });
      rowNumber += 1;
    }
  }
  const last = rowNumber - 1;
  const total = sheet.getRow(rowNumber);
  const firstSum = columns.findIndex((column) => SUM_VALUES.has(column.value));
  if (firstSum > 0) sheet.mergeCells(`A${rowNumber}:${letter(firstSum - 1)}${rowNumber}`);
  total.getCell(1).value = 'Tổng cộng';
  const all = slips.flatMap((slip) => slip.lines);
  const pick = (column: ExcelColumn, item: ExportLine) =>
    column.value === 'tinhTien' ? (item.donGia || 0) * (item.soLuong || 0) - (discountAt >= 0 ? item.chietKhau || 0 : 0) : (item[column.value as 'soLuong'] || 0);
  columns.forEach((column, index) => {
    if (!SUM_VALUES.has(column.value) || index === 0) return;
    const col = letter(index);
    total.getCell(index + 1).value = { formula: last >= 5 ? `SUM(${col}5:${col}${last})` : '0', result: result(all.reduce((acc, item) => acc + pick(column, item), 0)) };
  });
  total.height = 24;
  columns.forEach((column, index) => {
    const cell = total.getCell(index + 1);
    styleCell(cell, { bold: true, color: BLUE, align: index >= firstSum && firstSum >= 0 ? 'right' : 'center' });
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: TOTAL_FILL } };
    cell.border = { top: medium, left: thin, bottom: medium, right: thin };
    if (column.value === 'soLuong') cell.numFmt = qty(result(all.reduce((acc, item) => acc + (item.soLuong || 0), 0)));
    else if (MONEY_VALUES.has(column.value)) cell.numFmt = MONEY;
  });
  if (last >= 5) sheet.autoFilter = `A4:${lastLetter}${last}`;
}

/** Số cột → chữ cột Excel (1 → A, 27 → AA). */
function sheetColumn(index: number) {
  let text = '';
  for (let rest = index; rest > 0; rest = Math.floor((rest - 1) / 26)) text = String.fromCharCode(65 + ((rest - 1) % 26)) + text;
  return text;
}

/**
 * perSlipSheets: thêm mỗi phiếu một sheet (như file mẫu). Sheet tổng hợp luôn có, đứng cuối và được mở sẵn.
 * layout: bố cục sheet tổng hợp của công ty (không có = mặc định).
 */
export async function buildStockIssueWorkbook(slips: ExportSlip[], perSlipSheets: boolean, layout: ExcelLayout = DEFAULT_EXCEL): Promise<Buffer> {
  const workbook = new ExcelJS.Workbook();
  workbook.creator = 'Dịch vụ kế toán';
  const used = new Set<string>();
  const summaryName = sheetName(layout.sheetName || SUMMARY_SHEET, used);
  if (perSlipSheets) for (const slip of slips) addSlipSheet(workbook, slip, sheetName(slip.soPhieu, used));
  // Tên đơn vị: lấy tên xuất hiện nhiều nhất trong các phiếu.
  const counts = new Map<string, number>();
  for (const slip of slips) {
    const unit = value(slip, 'donVi');
    if (unit) counts.set(unit, (counts.get(unit) || 0) + 1);
  }
  const unit = [...counts].sort((a, b) => b[1] - a[1])[0]?.[0] || '';
  addSummarySheet(workbook, slips, unit, layout, summaryName);
  const summaryIndex = workbook.worksheets.length - 1;
  workbook.views = [{ x: 0, y: 0, width: 25000, height: 10000, firstSheet: 0, activeTab: summaryIndex, visibility: 'visible' }];
  return Buffer.from(await workbook.xlsx.writeBuffer());
}
