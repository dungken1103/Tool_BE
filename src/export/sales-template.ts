import type { CellValue, TemplateColumn, VoucherRow } from './export.types';
import type { ExportFormat } from './voucher-templates';

/**
 * Chứng từ bán hàng theo mẫu nhập của từng phần mềm (Tài liệu tham khảo/2 Hóa đơn điện tử/hóa đơn bán ra):
 * ASP "Mau_ban_hang.xls", MISA AMIS "Mau_ban_hang _AMIS.xls", MISA SME "Ban_hang_SME.xls" (đã đổi sang .xlsx).
 */
const text = (key: string, header: string): TemplateColumn => ({ key, header, type: 'text' });
const date = (key: string, header: string): TemplateColumn => ({ key, header, type: 'date' });
const money = (key: string, header: string): TemplateColumn => ({ key, header, type: 'number' });
const account = (key: string, header: string): TemplateColumn => ({ key, header, type: 'account' });
/** Cột mẫu có nhưng công cụ để trống. */
const blank = (header: string): TemplateColumn => ({ key: '', header, type: 'text' });

const VOUCHER_HEAD = [
  date('postingDate', 'Ngày hạch toán (*)'), date('documentDate', 'Ngày chứng từ (*)'), text('voucherNo', 'Số chứng từ (*)'), text('stockOutNo', 'Số phiếu xuất'),
];
const INVOICE_HEAD = [
  text('invoiceTemplate', 'Mẫu số HĐ'), text('invoiceSeries', 'Ký hiệu HĐ'), text('invoiceNo', 'Số hóa đơn'), date('invoiceDate', 'Ngày hóa đơn'),
  text('customerCode', 'Mã khách hàng'), text('customerName', 'Tên khách hàng'), text('address', 'Địa chỉ'), text('taxCode', 'Mã số thuế'),
];
const AMOUNTS = [
  account('debitAccount', 'TK Tiền/Chi phí/Nợ (*)'), account('creditAccount', 'TK Doanh thu/Có (*)'), text('unit', 'ĐVT'),
  money('quantity', 'Số lượng'), money('unitPrice', 'Đơn giá'), money('amount', 'Thành tiền'),
  money('discountRate', 'Tỷ lệ CK (%)'), money('discount', 'Tiền chiết khấu'), account('discountAccount', 'TK chiết khấu'),
  blank('Giá tính thuế XK'), blank('% thuế xuất khẩu'), blank('Tiền thuế xuất khẩu'), blank('TK thuế xuất khẩu'),
  money('vatRate', '% thuế GTGT'), money('otherTaxRate', '% thuế suất KHAC'), money('vatAmount', 'Tiền thuế GTGT'), account('vatAccount', 'TK thuế GTGT'),
];
const STOCK = [
  text('warehouse', 'Mã kho'), account('costAccount', 'TK giá vốn'), account('stockAccount', 'TK Kho'),
  money('costPrice', 'Đơn giá vốn'), money('costAmount', 'Tiền vốn'), blank('Hàng hóa giữ hộ/bán hộ'),
];

const ASP_COLUMNS: TemplateColumn[] = [
  text('saleType', 'Hình thức bán hàng'), text('paymentMethod', 'Phương thức thanh toán'), text('withStockOut', 'Kiêm phiếu xuất kho'),
  text('withInvoice', 'Lập kèm hóa đơn'), text('cashRegister', 'Hóa đơn từ máy tính tiền'), text('invoiceMade', 'Đã lập hóa đơn'),
  ...VOUCHER_HEAD, ...INVOICE_HEAD,
  blank('Đơn vị giao đại lý'), blank('Đơn vị ủy thác'), blank('Người nộp'), text('receiveAccount', 'Nộp vào TK'),
  text('description', 'Diễn giải/Lý do nộp'), text('stockReason', 'Lý do xuất'),
  text('itemCode', 'Mã hàng'), text('itemName', 'Tên hàng'), text('noteLine', 'Là dòng ghi chú'), text('promotion', 'Hàng khuyến mại'),
  text('tradeDiscount', 'Chiết khấu thương mại'),
  ...AMOUNTS, blank('Biển kiểm soát'), blank('HH không TH trên tờ khai thuế GTGT'), ...STOCK, blank('Không cập nhật giá xuất'),
];

const AMIS_COLUMNS: TemplateColumn[] = [
  text('saleType', 'Hình thức bán hàng'), text('paymentMethod', 'Phương thức thanh toán'), text('withStockOut', 'Kiêm phiếu xuất kho'),
  text('withInvoice', 'Lập kèm hóa đơn'), text('invoiceMade', 'Đã lập hóa đơn'),
  ...VOUCHER_HEAD, ...INVOICE_HEAD,
  blank('Đơn vị giao đại lý'), blank('Người nộp'), text('receiveAccount', 'Nộp vào TK'), blank('Tên ngân hàng'),
  text('description', 'Diễn giải/Lý do nộp'), text('stockReason', 'Lý do xuất'),
  text('itemCode', 'Mã hàng (*)'), text('itemName', 'Tên hàng'), text('noteLine', 'Là dòng ghi chú'), text('promotion', 'Hàng khuyến mại'),
  text('tradeDiscount', 'Chiết khấu thương mại'),
  ...AMOUNTS, blank('HH không TH trên tờ khai thuế GTGT'), ...STOCK,
];

/** MISA SME: các ô lựa chọn nhận MÃ SỐ (ghi trong lời nhắc của từng cột trên file mẫu). */
const SME_COLUMNS: TemplateColumn[] = [
  blank('Hiển thị trên sổ'), account('saleType', 'Hình thức bán hàng'), account('paymentMethod', 'Phương thức thanh toán'),
  account('withStockOut', 'Kiêm phiếu xuất kho'), blank('XK vào khu phi thuế quan và các TH được coi như XK'),
  account('withInvoice', 'Lập kèm hóa đơn'), account('invoiceMade', 'Đã lập hóa đơn'),
  ...VOUCHER_HEAD, text('stockReason', 'Lý do xuất'), ...INVOICE_HEAD,
  text('description', 'Diễn giải'), text('receiveAccount', 'Nộp vào TK'), blank('NV bán hàng'), text('currency', 'Loại tiền'), money('exchangeRate', 'Tỷ giá'),
  text('itemCode', 'Mã hàng (*)'), text('itemName', 'Tên hàng'), account('promotion', 'Hàng khuyến mại'),
  account('debitAccount', 'TK Tiền/Chi phí/Nợ (*)'), account('creditAccount', 'TK Doanh thu/Có (*)'), text('unit', 'ĐVT'),
  money('quantity', 'Số lượng'), blank('Đơn giá sau thuế'), money('unitPrice', 'Đơn giá'), money('amount', 'Thành tiền'), money('amountConverted', 'Thành tiền quy đổi'),
  money('discountRate', 'Tỷ lệ CK (%)'), money('discount', 'Tiền chiết khấu'), money('discountConverted', 'Tiền chiết khấu quy đổi'), account('discountAccount', 'TK chiết khấu'),
  blank('Giá tính thuế XK'), blank('% thuế XK'), blank('Tiền thuế XK'), blank('TK thuế XK'),
  money('vatRate', '% thuế GTGT'), money('otherTaxRate', 'Tỷ lệ tính thuế (Thuế suất KHAC)'), money('vatAmount', 'Tiền thuế GTGT'),
  money('vatConverted', 'Tiền thuế GTGT quy đổi'), account('vatAccount', 'TK thuế GTGT'), blank('HH không TH trên tờ khai thuế GTGT'),
  text('warehouse', 'Kho'), account('costAccount', 'TK giá vốn'), account('stockAccount', 'TK Kho'),
  money('costPrice', 'Đơn giá vốn'), money('costAmount', 'Tiền vốn'), blank('Hàng hóa giữ hộ/bán hộ'),
];

export const SALES_TEMPLATES: Record<ExportFormat, { file: string; headerRow: number; columns: TemplateColumn[] }> = {
  ASP: { file: 'ASP/Ban_hang.xlsx', headerRow: 8, columns: ASP_COLUMNS },
  AMIS: { file: 'AMIS/Ban_hang.xlsx', headerRow: 8, columns: AMIS_COLUMNS },
  SME: { file: 'SME/Ban_hang.xlsx', headerRow: 1, columns: SME_COLUMNS },
};

export const salesFileName = (format: ExportFormat) => `Ban_hang_${format}.xlsx`;

/** Phương thức thanh toán trên web → đúng chữ trong danh sách chọn của mẫu ASP / AMIS. */
const PAYMENT_TEXT: Record<string, string> = { 'Tiền mặt': 'Thu tiền ngay - Tiền mặt', 'Chuyển khoản': 'Thu tiền ngay - Chuyển khoản' };
const SALE_TYPE_CODES: Record<string, number> = { 'Bán hàng hóa trong nước': 0, 'Bán xuất khẩu': 1, 'Bán hàng đại lý bán đúng giá': 2, 'Bán hàng ủy thác xuất khẩu': 3 };
const yesNo = (value: CellValue) => (value === 'Có' || value === 'Đã lập' ? 1 : 0);

/** Đổi dòng trên web sang giá trị mà mẫu của từng phần mềm nhận. */
export function salesTemplateRows(rows: VoucherRow[], format: ExportFormat): VoucherRow[] {
  return rows.map((row) => {
    if (format === 'SME') {
      const method = String(row.paymentMethod || '');
      return {
        ...row,
        saleType: SALE_TYPE_CODES[String(row.saleType || '')] ?? 0,
        paymentMethod: /tiền mặt/i.test(method) ? 1 : /chuyển khoản/i.test(method) ? 2 : 0,
        withStockOut: yesNo(row.withStockOut),
        withInvoice: yesNo(row.withInvoice),
        invoiceMade: yesNo(row.invoiceMade),
        promotion: yesNo(row.promotion),
      };
    }
    const method = String(row.paymentMethod || '');
    const next: VoucherRow = { ...row, paymentMethod: PAYMENT_TEXT[method] || method, noteLine: 'Không' };
    // Mẫu ASP / AMIS không có cột loại tiền, tỷ giá: hóa đơn ngoại tệ ghi bằng số đã quy ra VND.
    const rate = Number(row.exchangeRate);
    if (row.currency && row.currency !== 'VND' && rate) {
      for (const key of ['unitPrice', 'amount', 'discount', 'vatAmount']) {
        const value = row[key];
        if (typeof value === 'number') next[key] = Math.round(value * rate);
      }
    }
    return next;
  });
}
