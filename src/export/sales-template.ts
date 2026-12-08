import type { TemplateColumn } from './export.types';

/** "Chứng từ bán hàng đa tiền tệ" MISA AMIS (Tài liệu tham khảo/3 Chứng từ mua bán (mẫu nhập phần mềm)/Mau_ban_hang_da_tien_te.xls); tiêu đề cột dòng 8. */
export const SALES_FILE = 'Ban_hang_da_tien_te.xlsx';
export const SALES_HEADER_ROW = 8;

const text = (key: string, header: string): TemplateColumn => ({ key, header, type: 'text' });
const date = (key: string, header: string): TemplateColumn => ({ key, header, type: 'date' });
const money = (key: string, header: string): TemplateColumn => ({ key, header, type: 'number' });
const account = (key: string, header: string): TemplateColumn => ({ key, header, type: 'account' });

export const SALES_COLUMNS: TemplateColumn[] = [
  text('paymentMethod', 'Phương thức thanh toán'),
  text('withStockOut', 'Kiêm phiếu xuất kho'),
  text('withInvoice', 'Lập kèm hóa đơn'),
  text('invoiceMade', 'Đã lập hóa đơn'),
  date('postingDate', 'Ngày hạch toán (*)'),
  date('documentDate', 'Ngày chứng từ (*)'),
  text('voucherNo', 'Số chứng từ (*)'),
  text('stockOutNo', 'Số phiếu xuất'),
  text('invoiceTemplate', 'Mẫu số HĐ'),
  text('invoiceSeries', 'Ký hiệu HĐ'),
  text('invoiceNo', 'Số hóa đơn'),
  date('invoiceDate', 'Ngày hóa đơn'),
  text('customerCode', 'Khách hàng'),
  text('address', 'Địa chỉ'),
  text('taxCode', 'Mã số thuế'),
  text('receiveAccount', 'Nộp vào TK'),
  text('description', 'Diễn giải/Lý do nộp'),
  text('stockReason', 'Lý do xuất'),
  text('currency', 'Loại tiền'),
  money('exchangeRate', 'Tỷ giá'),
  text('itemCode', 'Mã hàng (*)'),
  text('itemName', 'Tên hàng'),
  text('promotion', 'Hàng khuyến mại'),
  text('tradeDiscount', 'Chiết khấu thương mại'),
  account('debitAccount', 'TK Tiền/Chi phí/Nợ (*)'),
  account('creditAccount', 'TK Doanh thu/Có (*)'),
  text('unit', 'ĐVT'),
  money('quantity', 'Số lượng'),
  money('unitPrice', 'Đơn giá'),
  money('amount', 'Thành tiền'),
  money('amountConverted', 'Thành tiền quy đổi'),
  money('discountRate', 'Tỷ lệ CK (%)'),
  money('discount', 'Tiền chiết khấu'),
  money('discountConverted', 'Tiền chiết khấu quy đổi'),
  account('discountAccount', 'TK chiết khấu'),
  money('vatRate', '% thuế GTGT'),
  money('vatAmount', 'Tiền thuế GTGT'),
  money('vatConverted', 'Tiền thuế GTGT quy đổi'),
  account('vatAccount', 'TK thuế GTGT'),
  text('warehouse', 'Mã kho'),
  account('costAccount', 'TK giá vốn'),
  account('stockAccount', 'TK Kho'),
  money('costPrice', 'Đơn giá vốn'),
  money('costAmount', 'Tiền vốn'),
];
