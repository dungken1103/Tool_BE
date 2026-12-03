import type { TemplateColumn } from './export.types';

/** "Mẫu Mua hàng trong nước" (Tài liệu tham khảo/Mua_hang_trong_nuoc.xls) của phần mềm ASP; tiêu đề cột dòng 8. */
export const PURCHASE_FILE = 'Mua_hang_trong_nuoc.xlsx';
export const PURCHASE_HEADER_ROW = 8;

const text = (key: string, header: string): TemplateColumn => ({ key, header, type: 'text' });
const date = (key: string, header: string): TemplateColumn => ({ key, header, type: 'date' });
const money = (key: string, header: string): TemplateColumn => ({ key, header, type: 'number' });
const account = (key: string, header: string): TemplateColumn => ({ key, header, type: 'account' });

export const PURCHASE_COLUMNS: TemplateColumn[] = [
  text('purchaseType', 'Hình thức mua hàng'),
  text('paymentMethod', 'Phương thức thanh toán'),
  text('invoiceAttached', 'Nhận kèm hóa đơn'),
  date('postingDate', 'Ngày hạch toán (*)'),
  date('documentDate', 'Ngày chứng từ (*)'),
  text('receiptNo', 'Số phiếu nhập (*)'),
  text('voucherNo', 'Số chứng từ ghi nợ/Số chứng từ thanh toán'),
  text('invoiceNo', 'Số hóa đơn'),
  date('invoiceDate', 'Ngày hóa đơn'),
  text('supplierCode', 'Mã nhà cung cấp'),
  text('supplierName', 'Tên nhà cung cấp'),
  text('address', 'Địa chỉ'),
  text('taxCode', 'Mã số thuế'),
  text('deliverer', 'Người giao hàng'),
  text('paymentAccount', 'Số tài khoản chi'),
  text('description', 'Diễn giải'),
  text('itemCode', 'Mã hàng'),
  text('itemName', 'Tên hàng'),
  text('warehouse', 'Mã kho'),
  account('debitAccount', 'TK kho/TK chi phí (*)'),
  account('creditAccount', 'TK công nợ/TK tiền (*)'),
  text('unit', 'ĐVT'),
  money('quantity', 'Số lượng'),
  money('unitPrice', 'Đơn giá'),
  money('amount', 'Thành tiền'),
  money('discountRate', 'Tỷ lệ CK (%)'),
  money('discount', 'Tiền chiết khấu'),
  money('vatRate', '% thuế GTGT'),
  money('otherTaxRate', '% thuế suất KHAC'),
  money('vatAmount', 'Tiền thuế GTGT'),
  account('vatAccount', 'TK thuế GTGT'),
  money('fee', 'Phí hàng về kho/Chi phí mua hàng'),
  account('purchaseGroup', 'Nhóm HHDV mua vào'),
];
