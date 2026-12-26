import type ExcelJS from 'exceljs';
import type { ExcelColumn, ExcelLayout, ExcelValue } from './stock-issue.types';

/**
 * Tự đoán bố cục Excel xuất ra từ file Excel tổng hợp mẫu của công ty (không dùng AI):
 * tìm sheet + dòng tiêu đề cột khớp nhiều nhất, nhận cột theo chữ tiêu đề, lấy độ rộng cột và dòng tiêu đề trên cùng.
 */

const plain = (text: string) =>
  text.normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/đ/g, 'd').replace(/Đ/g, 'D').toLowerCase().replace(/[^a-z0-9]+/g, ' ').trim();

/** Thứ tự quan trọng: mẫu cụ thể đứng trước mẫu chung (vd "mã khách" trước "mã"). */
const HEADER_RULES: [ExcelValue, RegExp][] = [
  ['stt', /^(stt|tt|so tt|so thu tu)$/],
  ['soPhieu', /^(so phieu|so ct|so chung tu|so px|so phieu xuat|ma phieu|chung tu)\b/],
  ['maKhach', /^(ma (kh|khach|khach hang|doi tuong|dt|nguoi nhan|bo phan))\b/],
  ['kho', /^(ma kho|kho|xuat tai kho|ten kho)\b/],
  ['soLuong', /^(so luong|sl|thuc xuat|luong)\b/],
  ['dvt', /^(dvt|don vi tinh|dv tinh|don vi)$/],
  ['donGia', /^(don gia|gia ban|gia von)\b|^gia$/],
  ['chietKhau', /^(chiet khau|ck|k mai|khuyen mai|giam gia)\b/],
  ['thanhTien', /^(thanh tien|tien hang|so tien|tien|gia tri|tong tien)\b/],
  ['ngay', /^(ngay|ngay phieu|ngay ct|ngay chung tu|ngay xuat|ngay hach toan)\b/],
  ['ma', /^(ma (hang|vt|vat tu|hieu|so|hh|hang hoa|san pham|sp)|ma)\b/],
  ['tenKhach', /^(khach hang|ten khach|ten kh|doi tuong|ten doi tuong|nguoi nhan|ho ten|ho va ten|bo phan)\b/],
  ['noiDung', /^(noi dung|dien giai|ly do)\b/],
  ['ten', /^(ten (hang|vat tu|vt|hang hoa|san pham|sp)|vat tu|hang hoa|ten)\b/],
  ['sttDong', /^(tt tren phieu|stt phieu)\b/],
];

function headerValue(header: string): ExcelValue | null {
  const text = plain(header);
  if (!text) return null;
  for (const [value, pattern] of HEADER_RULES) if (pattern.test(text)) return value;
  return null;
}

function cellText(cell: ExcelJS.Cell): string {
  const value = cell.value as unknown;
  if (value === null || value === undefined) return '';
  if (typeof value === 'object') {
    const rich = value as { richText?: { text: string }[]; text?: string; result?: unknown };
    if (rich.richText) return rich.richText.map((part) => part.text).join('').trim();
    if (typeof rich.text === 'string') return rich.text.trim();
    if (rich.result !== undefined && rich.result !== null) return String(rich.result).trim();
    if (value instanceof Date) return value.toISOString();
    return '';
  }
  return String(value).trim();
}

const hasFormula = (cell: ExcelJS.Cell) => !!cell.value && typeof cell.value === 'object' && ('formula' in (cell.value as object) || 'sharedFormula' in (cell.value as object));

export interface GuessedLayout {
  layout: ExcelLayout;
  /** Tiêu đề cột không nhận ra (để trống khi xuất) — người dùng chọn lại trong phần sửa. */
  unmatched: string[];
  /** Số sheet khác (có thể là sheet từng phiếu). */
  otherSheets: number;
}

export function guessExcelLayout(workbook: ExcelJS.Workbook): GuessedLayout | null {
  let best: { sheet: ExcelJS.Worksheet; row: number; score: number } | null = null;
  for (const sheet of workbook.worksheets) {
    const lastScan = Math.min(sheet.rowCount, 20);
    for (let rowNumber = 1; rowNumber <= lastScan; rowNumber += 1) {
      const row = sheet.getRow(rowNumber);
      const values = new Set<ExcelValue>();
      row.eachCell((cell) => { const value = headerValue(cellText(cell)); if (value) values.add(value); });
      // Dòng tiêu đề bảng hàng phải có ít nhất tên hàng hoặc mã hàng và số lượng.
      if (values.size < 3 || !values.has('soLuong') || !(values.has('ten') || values.has('ma'))) continue;
      const dataRows = Math.max(0, sheet.rowCount - rowNumber);
      // Sheet tổng hợp thường có số phiếu / ngày trên từng dòng và nhiều dòng nhất.
      const score = values.size * 10 + (values.has('soPhieu') ? 30 : 0) + (values.has('ngay') ? 10 : 0) + Math.min(dataRows, 5000) / 1000;
      if (!best || score > best.score) best = { sheet, row: rowNumber, score };
    }
  }
  if (!best) return null;

  const { sheet, row: headerRow } = best;
  const header = sheet.getRow(headerRow);
  // Tiêu đề in 2 dòng (dòng trên gộp ô): ghép chữ dòng trên nếu ô dòng tiêu đề trống.
  const lastColumn = Math.max(...Array.from({ length: header.cellCount }, (_, index) => (cellText(header.getCell(index + 1)) ? index + 1 : 0)));
  const columns: ExcelColumn[] = [];
  const unmatched: string[] = [];
  for (let column = 1; column <= lastColumn; column += 1) {
    const text = cellText(header.getCell(column)).replace(/\s+/g, ' ');
    let value = headerValue(text);
    // Thành tiền là công thức (vd =E5*F5) → để tool tự tính bằng công thức như mẫu.
    if (value === 'thanhTien' && hasFormula(sheet.getRow(headerRow + 1).getCell(column))) value = 'tinhTien';
    if (!value) { value = 'trong'; if (text) unmatched.push(text); }
    const item: ExcelColumn = { header: text || ' ', value };
    const width = sheet.getColumn(column).width;
    if (width && width >= 3 && width <= 120) item.width = Math.round(width);
    columns.push(item);
  }
  // Mỗi giá trị chỉ dùng một lần (trừ "để trống"): trùng thì cột sau để trống.
  const used = new Set<ExcelValue>();
  for (const column of columns) {
    if (column.value === 'trong') continue;
    if (used.has(column.value)) { unmatched.push(column.header); column.value = 'trong'; } else used.add(column.value);
  }

  let title = '';
  for (let rowNumber = 1; rowNumber < headerRow && !title; rowNumber += 1) {
    sheet.getRow(rowNumber).eachCell((cell) => { if (!title) { const text = cellText(cell); if (text && !/^(đơn vị|don vi)\s*:/i.test(text)) title = text; } });
  }
  return {
    layout: { title: title.slice(0, 200), sheetName: sheet.name.slice(0, 31), perSlipSheets: workbook.worksheets.length > 1, columns: columns.slice(0, 40) },
    unmatched,
    otherSheets: workbook.worksheets.length - 1,
  };
}
