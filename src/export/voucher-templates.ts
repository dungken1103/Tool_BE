import { TemplateColumn } from './export.types';
import {
  CASH_PAYMENT_TEMPLATE,
  CASH_RECEIPT_TEMPLATE,
  PAYMENT_TEMPLATE,
  RECEIPT_EXTRA_COLUMNS,
  RECEIPT_TEMPLATE,
  TEMPLATE_HEADER_ROW,
} from './templates';

/** Phần mềm kế toán nhận file import: ASP (mẫu trong templates.ts), MISA AMIS, MISA SME. */
export type ExportFormat = 'ASP' | 'AMIS' | 'SME';
export const EXPORT_FORMATS: ExportFormat[] = ['ASP', 'AMIS', 'SME'];
export type VoucherKind = 'receipts' | 'payments' | 'cashReceipts' | 'cashPayments';

export interface VoucherTemplate {
  /** Đường dẫn trong thư mục backend/templates. */
  file: string;
  /** Dòng tiêu đề cột; dữ liệu ghi từ dòng ngay sau. */
  headerRow: number;
  columns: TemplateColumn[];
  extraColumns?: TemplateColumn[];
}

const text = (key: string, header: string): TemplateColumn => ({ key, header, type: 'text' });
const date = (key: string, header: string): TemplateColumn => ({ key, header, type: 'date' });
const money = (key: string, header: string): TemplateColumn => ({ key, header, type: 'number' });
const account = (key: string, header: string): TemplateColumn => ({ key, header, type: 'account' });
/** Cột mẫu có nhưng công cụ để trống. */
const blank = (header: string): TemplateColumn => ({ key: '', header, type: 'text' });
/**
 * Cột lý do của MISA SME nhận MÃ SỐ trong danh sách của phần mềm, không nhận chữ (user chốt 02/12/2026):
 * thu tiền gửi 34, chi tiền gửi 43, thu tiền mặt 10, chi tiền mặt 22. Ghi dạng số như khi chọn trong danh sách.
 */
const reasonCode = (header: string, code: number): TemplateColumn => ({ key: 'reasonCode', header, type: 'account', value: code });
const SME_REASON_CODES: Record<VoucherKind, number> = { receipts: 34, payments: 43, cashReceipts: 10, cashPayments: 22 };

/** Phần hóa đơn của phiếu chi tiền mặt AMIS (giống mẫu ASP). */
const AMIS_INVOICE_COLUMNS = [
  text('multiInvoice', 'Hạch toán gộp nhiều hóa đơn'), text('taxDescription', 'Diễn giải thuế'), text('hasInvoice', 'Có hóa đơn'),
  money('amountBeforeTax', 'Giá trị HHDV chưa thuế'), money('vatRate', '% thuế GTGT'), money('otherTaxRate', '% thuế suất KHAC'),
  money('vatAmount', 'Tiền thuế GTGT'), account('vatAccount', 'TK thuế GTGT'), date('invoiceDate', 'Ngày hóa đơn'), text('invoiceNo', 'Số hóa đơn'),
  account('purchaseGroup', 'Nhóm HHDV mua vào'), text('supplierCode', 'Mã NCC'), text('supplierName', 'Tên NCC'), text('supplierTaxCode', 'Mã số thuế NCC'),
];

/** Mẫu "FILE MẪU … ĐỂ NHẬP VÀO PHẦN MỀM AMIS ACCOUNTING" (Tài liệu tham khảo/3 Chứng từ mua bán (mẫu nhập phần mềm)/AMIS); tiêu đề ở dòng 8 như mẫu ASP. */
const AMIS: Partial<Record<VoucherKind, VoucherTemplate>> = {
  receipts: {
    file: 'AMIS/Phieu_thu_tien_gui.xlsx',
    headerRow: 8,
    columns: [
      date('postingDate', 'Ngày hạch toán (*)'), date('documentDate', 'Ngày chứng từ (*)'), text('voucherNo', 'Số chứng từ (*)'),
      text('objectCode', 'Mã đối tượng'), text('objectName', 'Tên đối tượng'), text('bankAccountNo', 'Nộp vào TK'), text('bankName', 'Mở tại ngân hàng'),
      text('reason', 'Lý do thu'), text('reasonDescription', 'Diễn giải lý do thu'), text('description', 'Diễn giải (hạch toán)'),
      account('debitAccount', 'TK Nợ (*)'), account('creditAccount', 'TK Có (*)'), money('amount', 'Số tiền'), text('lineObjectCode', 'Mã đối tượng (hạch toán)'),
    ],
    extraColumns: RECEIPT_EXTRA_COLUMNS,
  },
  payments: {
    file: 'AMIS/Phieu_chi_tien_gui.xlsx',
    headerRow: 8,
    columns: [
      text('paymentMethod', 'Phương thức thanh toán'),
      date('postingDate', 'Ngày hạch toán (*)'), date('documentDate', 'Ngày chứng từ (*)'), text('voucherNo', 'Số chứng từ (*)'),
      text('reason', 'Lý do chi'), blank('Là UNC chuyển tiền theo lô'), text('paymentContent', 'Nội dung thanh toán'),
      text('bankAccountNo', 'Số tài khoản chi'), text('bankName', 'Tên ngân hàng chi'),
      text('objectCode', 'Mã đối tượng'), text('objectName', 'Tên đối tượng'),
      text('receiverAccountNo', 'Số tài khoản nhận'), text('receiverBankName', 'Tên ngân hàng nhận'),
      text('description', 'Diễn giải (hạch toán)'), account('debitAccount', 'TK Nợ (*)'), account('creditAccount', 'TK Có (*)'), money('amount', 'Số tiền'),
      // Nhóm người thụ hưởng (UNC chuyển theo lô): dòng ví dụ của mẫu AMIS để trống → công cụ cũng để trống.
      blank('Tên người hưởng'), blank('TK hưởng'), blank('Tên NH thụ hưởng'), blank('Tên chi nhánh NH thụ hưởng'),
      text('lineObjectCode', 'Mã đối tượng (hạch toán)'),
      ...AMIS_INVOICE_COLUMNS,
    ],
  },
  cashReceipts: {
    file: 'AMIS/Phieu_thu_tien_mat.xlsx',
    headerRow: 8,
    columns: [
      date('postingDate', 'Ngày hạch toán (*)'), date('documentDate', 'Ngày chứng từ (*)'), text('voucherNo', 'Số chứng từ (*)'),
      text('objectCode', 'Mã đối tượng'), text('objectName', 'Tên đối tượng'), text('address', 'Địa chỉ'),
      text('reason', 'Lý do nộp'), text('reasonDescription', 'Diễn giải lý do nộp'), text('description', 'Diễn giải (hạch toán)'),
      account('debitAccount', 'TK Nợ (*)'), account('creditAccount', 'TK Có (*)'), money('amount', 'Số tiền'), text('lineObjectCode', 'Mã đối tượng (hạch toán)'),
      text('bankAccountNo', 'Số TK ngân hàng'), text('bankName', 'Tên ngân hàng'),
    ],
  },
  cashPayments: {
    file: 'AMIS/Phieu_chi_tien_mat.xlsx',
    headerRow: 8,
    columns: [
      date('documentDate', 'Ngày chứng từ (*)'), date('postingDate', 'Ngày hạch toán (*)'), text('voucherNo', 'Số chứng từ (*)'),
      text('objectCode', 'Mã đối tượng'), text('objectName', 'Tên đối tượng'), text('address', 'Địa chỉ'),
      text('reason', 'Lý do chi'), text('reasonDescription', 'Diễn giải lý do chi'), text('description', 'Diễn giải (hạch toán)'),
      account('debitAccount', 'TK Nợ (*)'), account('creditAccount', 'TK Có (*)'), money('amount', 'Số tiền'), text('lineObjectCode', 'Mã đối tượng (hạch toán)'),
      text('bankAccountNo', 'Số TK ngân hàng'), text('bankName', 'Tên ngân hàng'),
      ...AMIS_INVOICE_COLUMNS,
    ],
  },
};

/** "Hiển thị trên sổ", "Loại tiền", "Tỷ giá" để trống → MISA SME lấy mặc định. */
const SME_LINE = [
  blank('Loại tiền'), blank('Tỷ giá'), text('description', 'Diễn giải'),
  account('debitAccount', 'TK Nợ (*)'), account('creditAccount', 'TK Có (*)'), money('amount', 'Số tiền'),
];
const SME_TAX = [
  text('taxDescription', 'Diễn giải (Thuế)'), account('vatAccount', 'TK thuế GTGT'), money('vatAmount', 'Tiền thuế GTGT'),
  money('vatRate', '% thuế GTGT'), money('otherTaxRate', 'Tỷ lệ tính thuế (Thuế suất KHAC)'), money('amountBeforeTax', 'Giá trị HHDV chưa thuế'),
];

/** Mẫu MISA SME (Tài liệu tham khảo/3 Chứng từ mua bán (mẫu nhập phần mềm)/SME): tiêu đề ở dòng 1. */
const SME: Partial<Record<VoucherKind, VoucherTemplate>> = {
  receipts: {
    file: 'SME/Phieu_thu_tien_gui.xlsx',
    headerRow: 1,
    columns: [
      blank('Hiển thị trên sổ'), date('postingDate', 'Ngày hạch toán (*)'), date('documentDate', 'Ngày chứng từ (*)'), text('voucherNo', 'Số chứng từ (*)'),
      text('objectCode', 'Mã đối tượng'), text('objectName', 'Tên đối tượng'), text('address', 'Địa chỉ'),
      text('bankAccountNo', 'Nộp vào TK'), text('bankName', 'Mở tại NH'), reasonCode('Lý do thu', SME_REASON_CODES.receipts), text('reasonDescription', 'Diễn giải lý do thu'),
      blank('Nhân viên thu'), ...SME_LINE, blank('Số tiền quy đổi'), text('lineObjectCode', 'Đối tượng'),
      blank('Khoản mục CP'), blank('Đơn vị'), blank('Đối tượng THCP'), blank('Công trình'), blank('Đơn đặt hàng'),
      blank('Hợp đồng mua'), blank('Hợp đồng bán'), blank('Mã thống kê'),
    ],
    extraColumns: RECEIPT_EXTRA_COLUMNS,
  },
  payments: {
    file: 'SME/Phieu_chi_tien_gui.xlsx',
    headerRow: 1,
    columns: [
      blank('Hiển thị trên sổ'), text('paymentMethod', 'Phương thức thanh toán'),
      date('postingDate', 'Ngày hạch toán (*)'), date('documentDate', 'Ngày chứng từ (*)'), text('voucherNo', 'Số chứng từ (*)'),
      text('bankAccountNo', 'Tài khoản chi'), text('bankName', 'Mở tại NH'),
      // "Nội dung thanh toán" của SME là danh sách lý do (ghi mã); chữ tự do ở cột sau.
      reasonCode('Nội dung thanh toán', SME_REASON_CODES.payments), text('paymentContent', 'Diễn giải nội dung thanh toán'),
      text('objectCode', 'Mã đối tượng'), text('objectName', 'Tên đối tượng'), text('address', 'Địa chỉ'),
      text('receiverAccountNo', 'Tài khoản nhận'), text('receiverBankName', 'Tên NH nhận'),
      blank('Người lĩnh tiền'), blank('Số CMND'), blank('Ngày cấp CMND'), blank('Nơi cấp CMND'), blank('Nhân viên'),
      ...SME_LINE, blank('Số tiền quy đổi'), text('lineObjectCode', 'Mã đối tượng (Chi tiết)'),
      blank('Khoản mục chi phí'), blank('Đơn vị'), blank('ĐT tập hợp chi phí'), blank('Công trình'), blank('Đơn đặt hàng'),
      blank('Hợp đồng mua'), blank('Hợp đồng bán'), blank('Chi phí không hợp lý'), blank('Mã thống kê'),
      ...SME_TAX, blank('Mẫu số hóa đơn'), blank('Ký hiệu hóa đơn'), text('invoiceNo', 'Số hóa đơn'), date('invoiceDate', 'Ngày hóa đơn'),
      account('purchaseGroup', 'Nhóm HHDV mua vào'), text('supplierCode', 'Mã NCC'), text('supplierName', 'Tên NCC'), text('supplierTaxCode', 'Mã số thuế NCC'),
    ],
  },
  cashReceipts: {
    file: 'SME/Phieu_thu_tien_mat.xlsx',
    headerRow: 1,
    columns: [
      blank('Hiển thị trên sổ'), date('postingDate', 'Ngày hạch toán (*)'), date('documentDate', 'Ngày chứng từ (*)'), text('voucherNo', 'Số chứng từ (*)'),
      text('objectCode', 'Mã đối tượng'), text('objectName', 'Tên đối tượng'), text('address', 'Địa chỉ'),
      reasonCode('Lý do nộp', SME_REASON_CODES.cashReceipts), text('reasonDescription', 'Diễn giải lý do nộp'), blank('Người nộp'), blank('Nhân viên thu'), blank('Kèm theo'),
      ...SME_LINE, blank('Quy đổi'), text('lineObjectCode', 'Đối tượng'), text('bankAccountNo', 'TK ngân hàng'),
    ],
  },
  cashPayments: {
    file: 'SME/Phieu_chi_tien_mat.xlsx',
    headerRow: 1,
    columns: [
      blank('Hiển thị trên sổ'), date('postingDate', 'Ngày hạch toán (*)'), date('documentDate', 'Ngày chứng từ (*)'), text('voucherNo', 'Số chứng từ (*)'),
      text('objectCode', 'Mã đối tượng'), text('objectName', 'Tên đối tượng'), text('address', 'Địa chỉ'), blank('Nhân viên'), blank('Kèm theo'),
      reasonCode('Lý do chi', SME_REASON_CODES.cashPayments), text('reasonDescription', 'Diễn giải lý do chi'), blank('Người nhận'),
      ...SME_LINE, blank('Quy đổi'), text('lineObjectCode', 'Đối tượng'), text('bankAccountNo', 'TK ngân hàng'),
      ...SME_TAX, date('invoiceDate', 'Ngày hóa đơn'), text('invoiceNo', 'Số hóa đơn'), blank('Mẫu số hóa đơn'), blank('Ký hiệu hóa đơn'),
      account('purchaseGroup', 'Nhóm HHDV mua vào'), text('supplierCode', 'Mã nhà cung cấp'), text('supplierName', 'Tên nhà cung cấp'),
      text('supplierTaxCode', 'Mã số thuế nhà cung cấp'),
    ],
  },
};

const ASP: Record<VoucherKind, VoucherTemplate> = {
  receipts: { file: RECEIPT_TEMPLATE.file, headerRow: TEMPLATE_HEADER_ROW, columns: RECEIPT_TEMPLATE.columns, extraColumns: RECEIPT_EXTRA_COLUMNS },
  payments: { file: PAYMENT_TEMPLATE.file, headerRow: TEMPLATE_HEADER_ROW, columns: PAYMENT_TEMPLATE.columns },
  cashReceipts: { file: CASH_RECEIPT_TEMPLATE.file, headerRow: TEMPLATE_HEADER_ROW, columns: CASH_RECEIPT_TEMPLATE.columns },
  cashPayments: { file: CASH_PAYMENT_TEMPLATE.file, headerRow: TEMPLATE_HEADER_ROW, columns: CASH_PAYMENT_TEMPLATE.columns },
};

export const VOUCHER_TEMPLATES: Record<ExportFormat, Partial<Record<VoucherKind, VoucherTemplate>>> = { ASP, AMIS, SME };

const BASE_NAMES: Record<VoucherKind, string> = {
  receipts: 'Phieu_thu_tien_gui',
  payments: 'Phieu_chi_tien_gui',
  cashReceipts: 'Phieu_thu_tien_mat',
  cashPayments: 'Phieu_chi_tien_mat',
};
const LABELS: Record<VoucherKind, string> = {
  receipts: 'Phiếu thu tiền gửi',
  payments: 'Phiếu chi tiền gửi',
  cashReceipts: 'Phiếu thu tiền mặt',
  cashPayments: 'Phiếu chi tiền mặt',
};

/** Phần mềm gửi lên không hợp lệ / không có → mẫu ASP như trước. */
export const formatOf = (value: unknown): ExportFormat => (EXPORT_FORMATS.includes(value as ExportFormat) ? (value as ExportFormat) : 'ASP');

/** Tên file tải về: mẫu ASP giữ tên cũ, AMIS / SME thêm đuôi tên phần mềm cho khỏi lẫn. */
export const voucherFileName = (kind: VoucherKind, format: ExportFormat) => `${BASE_NAMES[kind]}${format === 'ASP' ? '' : `_${format}`}.xlsx`;

export const voucherLabel = (kind: VoucherKind) => LABELS[kind];
