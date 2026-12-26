import type { VoucherRow } from '../../export/export.types';
import { byIssueDate, skipInvoice, vatRates } from './purchase-voucher';
import type { PortalInvoice, PortalLine } from './taxportal.service';

/** Giá trị áp cho mọi dòng — người dùng chọn trên web trước khi tải (công cụ không tự suy đoán). */
export interface SalesOptions {
  paymentMethod?: string;
  /** "Có" = kèm số phiếu xuất kho và phần giá vốn. */
  withStockOut?: string;
  creditAccount?: string;
  discountAccount?: string;
  warehouse?: string;
  costAccount?: string;
  stockAccount?: string;
  numberPrefix?: string;
  stockOutPrefix?: string;
  startNumber?: number;
  /** Mã khách hàng theo MST (chỉ chữ số) lấy từ danh mục công ty đã chọn. */
  customerCodes?: Record<string, string>;
}

/** TK Nợ cố định theo phương thức thanh toán. */
const DEBIT_ACCOUNTS: Record<string, string> = { 'Chưa thu tiền': '131', 'Tiền mặt': '1111', 'Chuyển khoản': '1121' };
const VAT_ACCOUNT = '33311';

/** Mỗi dòng hàng một dòng chứng từ; cùng một hóa đơn dùng chung số. Hóa đơn đã hủy / đã bị thay thế không xuất. */
export function salesRows(invoices: PortalInvoice[], options: SalesOptions): VoucherRow[] {
  const stockOut = options.withStockOut === 'Có';
  const prefix = options.numberPrefix ?? 'BH';
  const stockPrefix = options.stockOutPrefix ?? 'XK';
  let number = Math.max(1, Math.floor(Number(options.startNumber) || 1));
  const sorted = invoices
    .filter((invoice) => invoice.kind === 'sold' && !skipInvoice(invoice))
    .sort(byIssueDate);

  return sorted.flatMap((invoice) => {
    const sequence = String(number++).padStart(4, '0');
    const currency = invoice.currency || 'VND';
    const rate = currency === 'VND' ? 1 : invoice.extra?.exchangeRate ?? null;
    const converted = (value: number | null) => (value === null || rate === null ? null : Math.round(value * rate));
    const buyer = invoice.buyerName || invoice.extra?.buyerPerson || '';
    const buyerIdNumber = invoice.extra?.buyerCitizenId || invoice.extra?.buyerIdNumber || '';
    const header: VoucherRow = {
      paymentMethod: options.paymentMethod || 'Chưa thu tiền',
      withStockOut: stockOut ? 'Có' : 'Không',
      saleType: 'Bán hàng hóa trong nước',
      withInvoice: 'Có',
      // Ký tự thứ 4 của ký hiệu là "M" (vd C26M…) = hóa đơn khởi tạo từ máy tính tiền.
      cashRegister: invoice.khhdon?.charAt(3).toUpperCase() === 'M' ? 'Có' : 'Không',
      invoiceMade: 'Đã lập',
      postingDate: invoice.issueDate,
      documentDate: invoice.issueDate,
      voucherNo: `${prefix}${sequence}`,
      stockOutNo: stockOut ? `${stockPrefix}${sequence}` : '',
      invoiceTemplate: invoice.khmshdon,
      invoiceSeries: invoice.khhdon,
      invoiceNo: /^\d+$/.test(invoice.shdon) ? invoice.shdon.padStart(8, '0') : invoice.shdon,
      invoiceDate: invoice.issueDate,
      // Khách là cá nhân: hóa đơn để số CCCD ở ô riêng, không ở MST người mua → tra mã theo MST, không có thì theo CCCD.
      customerCode: options.customerCodes?.[(invoice.buyerTaxCode || '').replace(/\D/g, '')]
        || options.customerCodes?.[buyerIdNumber.replace(/\D/g, '')] || '',
      buyerIdNumber,
      invoiceBuyerCode: invoice.extra?.buyerCode || '',
      customerName: buyer,
      address: invoice.extra?.buyerAddress || '',
      taxCode: invoice.buyerTaxCode,
      description: `Bán hàng ${buyer}`.trim(),
      stockReason: stockOut ? `Xuất kho bán hàng cho ${buyer}`.trim() : '',
      currency,
      exchangeRate: rate,
      debitAccount: DEBIT_ACCOUNTS[options.paymentMethod || ''] || '131',
      creditAccount: options.creditAccount || '5111',
      warehouse: stockOut ? options.warehouse || '' : '',
      costAccount: stockOut ? options.costAccount || '632' : '',
      stockAccount: stockOut ? options.stockAccount || '1561' : '',
    };
    const lines: (PortalLine | null)[] = invoice.lines.filter((line) => !/ghi chú/i.test(line.nature || ''));
    // Không lấy được chi tiết (thiếu XML): một dòng theo tổng tiền của hóa đơn để kế toán bổ sung.
    if (!lines.length) lines.push(null);
    return lines.map((line): VoucherRow => {
      const discountLine = /chiết khấu/i.test(line?.nature || '');
      const sign = (value: number | null | undefined) => (value === null || value === undefined ? null : discountLine ? -Math.abs(value) : value);
      const amount = line ? sign(line.amount) : invoice.amountBeforeTax;
      const rates = line ? vatRates(line.vatRate) : { vatRate: null, otherTaxRate: null };
      const computed = rates.vatRate ?? rates.otherTaxRate;
      const vatAmount = !line
        ? invoice.vatAmount
        : sign(line.vatAmount) ?? (computed !== null && amount !== null ? Math.round((Number(amount) * computed) / 100) : null);
      const discount = line?.discount ?? null;
      return {
        ...header,
        itemCode: line?.code || '',
        itemName: line?.name || `Hóa đơn ${invoice.khhdon} số ${invoice.shdon} (chưa có chi tiết hàng)`,
        promotion: /khuyến mại/i.test(line?.nature || '') ? 'Có' : 'Không',
        unit: line?.unit || '',
        quantity: line?.quantity ?? null,
        unitPrice: line?.unitPrice ?? null,
        amount,
        amountConverted: converted(amount),
        discountRate: line?.discountRate ?? null,
        discount,
        discountConverted: converted(discount),
        discountAccount: discount ? options.discountAccount || '5211' : '',
        // KCT / KKKNT / KHAC ghi đúng chữ trong danh sách của mẫu; thuế suất khác nằm ở cột riêng.
        vatRate: rates.vatRate ?? (rates.otherTaxRate !== null ? 'KHAC' : /KCT/i.test(line?.vatRate || '') ? 'KCT' : /KKK?NT/i.test(line?.vatRate || '') ? 'KKKNT' : null),
        otherTaxRate: rates.otherTaxRate,
        tradeDiscount: 'Không',
        vatAmount,
        vatConverted: converted(vatAmount),
        vatAccount: vatAmount ? VAT_ACCOUNT : '',
      };
    });
  });
}
