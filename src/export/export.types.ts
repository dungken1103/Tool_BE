export type CellValue = string | number | null | undefined;

export type ColumnType = 'date' | 'text' | 'number' | 'account';

export interface TemplateColumn {
  key: string;
  header: string;
  type: ColumnType;
  /** Giá trị cố định cho mọi dòng (bỏ qua dữ liệu dòng), vd mã lý do thu / chi của MISA SME. */
  value?: CellValue;
}

/** Cột của bảng tự do (không theo mẫu phần mềm): trình duyệt gửi lên cùng các dòng đang hiện. */
export interface SheetColumn {
  key: string;
  header: string;
  type?: ColumnType;
  width?: number;
  wrap?: boolean;
}

/** Dòng dữ liệu đã dựng sẵn ở frontend, key theo `TemplateColumn.key`. */
export type VoucherRow = Record<string, CellValue>;

export interface ObjectRow {
  code: string;
  name: string;
  address?: string;
  taxCode?: string;
  phone?: string;
  kind: 'CUSTOMER' | 'SUPPLIER';
}

export interface StatementReportTransaction {
  date: string;
  documentNo: string;
  category: string;
  debit: number | null;
  credit: number | null;
  description: string;
  /** Tên người thụ hưởng (từ file lệnh chuyển tiền); có ít nhất một dòng thì sao kê xuất thêm cột này. */
  beneficiary?: string;
}

/** Dữ liệu cho file "Sao kê tài khoản" theo mẫu Sao_ke_tai_khoan_do gemini chuyen sang.xlsx. */
export interface StatementReport {
  bankName: string;
  branch: string;
  accountName: string;
  address: string;
  accountNumber: string;
  cif: string;
  currency: string;
  statementDate: string;
  periodFrom: string;
  periodTo: string;
  openingBalance: number | null;
  /** Các nhóm "Phân loại GD", theo thứ tự hiển thị ở sheet tổng hợp. */
  categories: string[];
  /** Danh sách chọn riêng cho dòng thu / dòng chi (Excel giới hạn 255 ký tự cho cả danh sách). Thiếu → dùng `categories`. */
  receiptCategories?: string[];
  paymentCategories?: string[];
  transactions: StatementReportTransaction[];
}

export interface ExportBundle {
  /** Phần mềm nhận file import: ASP (mặc định), AMIS, SME. */
  format?: string;
  statement?: StatementReport;
  receipts?: VoucherRow[];
  payments?: VoucherRow[];
  cashReceipts?: VoucherRow[];
  cashPayments?: VoucherRow[];
  newObjects?: ObjectRow[];
}
