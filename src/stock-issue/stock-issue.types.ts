import type { DocRule } from './stock-issue.doc';
/** Mẫu đọc phiếu xuất kho PDF của một công ty — khớp với frontend/src/lib/stock/stockIssue.ts (FormRule). */

export const FIELD_KEYS = ['soPhieu', 'ngay', 'maKhach', 'tenKhach', 'noiDung', 'kho', 'donVi', 'diaChi', 'dienThoai', 'tongTienChu', 'chungTuGoc'] as const;
export type FieldKey = (typeof FIELD_KEYS)[number];
export const COLUMN_KEYS = ['stt', 'ten', 'ma', 'dvt', 'donGia', 'soLuong', 'chietKhau', 'thanhTien', 'bo'] as const;
export type ColumnKey = (typeof COLUMN_KEYS)[number];

export interface FieldRule { label: string; until?: string; after?: string; pattern?: string }
export interface FormRule {
  version: 1;
  title: string;
  fields: Partial<Record<FieldKey, FieldRule>>;
  columns: { header: string; field: ColumnKey }[];
  tableEnd: string[];
  decimal: '.' | ',';
  ignore: string[];
  /** Bố cục file Excel xuất ra của công ty này (mỗi công ty một kiểu). Không có thì dùng bố cục mặc định. */
  excel?: ExcelLayout;
}

/**
 * Giá trị một cột của sheet tổng hợp (mỗi dòng hàng một dòng Excel):
 * stt = số thứ tự chạy; soPhieu, ngay và các trường đầu phiếu (maKhach, tenKhach…); sttDong = STT in trên phiếu;
 * ten, ma, dvt, donGia, soLuong, chietKhau, thanhTien = cột bảng hàng in trên phiếu;
 * tinhTien = công thức Đơn giá × Số lượng − Chiết khấu; trong = cột để trống.
 */
export const EXCEL_VALUES = ['stt', ...FIELD_KEYS, 'sttDong', 'ten', 'ma', 'dvt', 'donGia', 'soLuong', 'chietKhau', 'thanhTien', 'tinhTien', 'trong'] as const;
export type ExcelValue = (typeof EXCEL_VALUES)[number];
export interface ExcelColumn { header: string; value: ExcelValue; width?: number }
export interface ExcelLayout {
  /** Dòng tiêu đề trên cùng sheet tổng hợp. */
  title: string;
  sheetName: string;
  /** Kèm mỗi phiếu một sheet (bố cục như phiếu in). */
  perSlipSheets: boolean;
  columns: ExcelColumn[];
}

/** Bố cục mặc định = file mẫu Phieu_Xuat_Kho_Nha_Khoa_Truong_Son.xlsx. */
export const DEFAULT_EXCEL: ExcelLayout = {
  title: 'BẢNG TỔNG HỢP CHI TIẾT PHIẾU XUẤT KHO',
  sheetName: 'Tong_hop_xuat_kho',
  perSlipSheets: true,
  columns: [
    { header: 'STT', value: 'stt', width: 6 },
    { header: 'Số phiếu', value: 'soPhieu', width: 16 },
    { header: 'Ngày phiếu', value: 'ngay', width: 13 },
    { header: 'Mã KH', value: 'maKhach', width: 11 },
    { header: 'Khách hàng', value: 'tenKhach', width: 20 },
    { header: 'Mã hiệu', value: 'ma', width: 15 },
    { header: 'Tên vật tư, hàng hóa', value: 'ten', width: 50 },
    { header: 'ĐVT', value: 'dvt', width: 9 },
    { header: 'Đơn giá', value: 'donGia', width: 12 },
    { header: 'Số lượng', value: 'soLuong', width: 12 },
    { header: 'Thành tiền', value: 'tinhTien', width: 14 },
  ],
};

/** Làm sạch bố cục Excel nhận từ web / Gemini. Không có cột hợp lệ nào → undefined (dùng mặc định). */
export function cleanLayout(raw: unknown): ExcelLayout | undefined {
  if (!raw || typeof raw !== 'object') return undefined;
  const source = raw as Record<string, unknown>;
  const columns = (Array.isArray(source.columns) ? source.columns : [])
    .map((column) => (column && typeof column === 'object' ? column : {}) as Record<string, unknown>)
    .filter((column) => (EXCEL_VALUES as readonly string[]).includes(String(column.value)))
    .map((column) => {
      const width = Number(column.width);
      const item: ExcelColumn = { header: str(column.header, 100).trim() || String(column.value), value: column.value as ExcelValue };
      if (Number.isFinite(width) && width >= 3 && width <= 120) item.width = Math.round(width);
      return item;
    })
    .slice(0, 40);
  if (!columns.length) return undefined;
  return {
    title: str(source.title).trim(),
    sheetName: str(source.sheetName, 31).trim() || DEFAULT_EXCEL.sheetName,
    perSlipSheets: source.perSlipSheets !== false,
    columns,
  };
}

/** Mẫu đọc đã lưu của một công ty. source: auto = tự đoán, ai = AI đọc phiếu mẫu, manual = người sửa tay, copy = chép từ công ty khác. */
export interface StoredForm {
  companyId: string;
  /** Mẫu đọc bảng hàng (phiếu kho) hoặc mẫu tổng quát (kind = doc). */
  rule: FormRule | DocRule;
  sampleName: string;
  source: 'auto' | 'ai' | 'manual' | 'copy';
  updatedBy: string;
  updatedAt: string;
}

export interface ExportLine {
  stt: number | null;
  ten: string;
  ma: string;
  dvt: string;
  donGia: number | null;
  soLuong: number | null;
  chietKhau: number | null;
  thanhTien: number | null;
}
export interface ExportSlip {
  soPhieu: string;
  /** dd/mm/yyyy */
  ngay: string;
  fields: Partial<Record<FieldKey, { label: string; value: string }>>;
  mauSo: string;
  banHanh: string;
  ngayIn: string;
  noiKy: string;
  lines: ExportLine[];
}

const str = (value: unknown, max = 200) => (typeof value === 'string' ? value.slice(0, max) : '');

/** Làm sạch mẫu đọc nhận từ web / AI trước khi lưu: bỏ trường lạ, cắt chữ quá dài, biểu thức sai thì bỏ. */
export function cleanRule(raw: unknown): FormRule {
  const source = (raw && typeof raw === 'object' ? raw : {}) as Record<string, unknown>;
  const fields: FormRule['fields'] = {};
  const rawFields = (source.fields && typeof source.fields === 'object' ? source.fields : {}) as Record<string, unknown>;
  for (const key of FIELD_KEYS) {
    const field = rawFields[key] as Record<string, unknown> | undefined;
    const label = str(field?.label).trim();
    if (!label) continue;
    const rule: FieldRule = { label };
    for (const extra of ['until', 'after', 'pattern'] as const) {
      const value = str(field?.[extra]).trim();
      if (!value) continue;
      if (extra === 'pattern') {
        try { new RegExp(value, 'iu'); } catch { continue; }
      }
      rule[extra] = value;
    }
    fields[key] = rule;
  }
  const columns = (Array.isArray(source.columns) ? source.columns : [])
    .map((column) => (column && typeof column === 'object' ? column : {}) as Record<string, unknown>)
    .map((column) => ({ header: str(column.header).trim(), field: (COLUMN_KEYS as readonly string[]).includes(String(column.field)) ? (column.field as ColumnKey) : 'bo' }))
    .filter((column) => column.header)
    .slice(0, 30);
  const list = (value: unknown) => (Array.isArray(value) ? value.map((item) => str(item).trim()).filter(Boolean).slice(0, 20) : []);
  return {
    version: 1,
    title: str(source.title).trim(),
    fields,
    columns,
    tableEnd: list(source.tableEnd),
    decimal: source.decimal === '.' ? '.' : ',',
    ignore: list(source.ignore),
    ...(cleanLayout(source.excel) ? { excel: cleanLayout(source.excel) } : {}),
  };
}

const num = (value: unknown) => (typeof value === 'number' && Number.isFinite(value) ? value : null);

/** Phiếu web gửi lên để xuất Excel: chỉ giữ đúng các trường cần, chữ cắt ngắn. */
export function cleanSlip(raw: unknown): ExportSlip {
  const source = (raw && typeof raw === 'object' ? raw : {}) as Record<string, unknown>;
  const rawFields = (source.fields && typeof source.fields === 'object' ? source.fields : {}) as Record<string, unknown>;
  const fields: ExportSlip['fields'] = {};
  for (const key of FIELD_KEYS) {
    const field = rawFields[key] as Record<string, unknown> | undefined;
    if (field && typeof field === 'object') fields[key] = { label: str(field.label), value: str(field.value, 1000) };
  }
  const lines = (Array.isArray(source.lines) ? source.lines : []).slice(0, 2000).map((item) => {
    const line = (item && typeof item === 'object' ? item : {}) as Record<string, unknown>;
    return {
      stt: num(line.stt),
      ten: str(line.ten, 2000),
      ma: str(line.ma),
      dvt: str(line.dvt),
      donGia: num(line.donGia),
      soLuong: num(line.soLuong),
      chietKhau: num(line.chietKhau),
      thanhTien: num(line.thanhTien),
    };
  });
  return {
    soPhieu: str(source.soPhieu, 100),
    ngay: str(source.ngay, 20),
    fields,
    mauSo: str(source.mauSo),
    banHanh: str(source.banHanh, 300),
    ngayIn: str(source.ngayIn, 40),
    noiKy: str(source.noiKy),
    lines,
  };
}
