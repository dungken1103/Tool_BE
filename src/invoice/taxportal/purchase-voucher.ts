import type { VoucherRow } from '../../export/export.types';
import type { PortalInvoice, PortalLine } from './taxportal.service';

/** Giá trị áp cho mọi dòng — người dùng chọn trên web trước khi tải (công cụ không tự suy đoán). */
export interface PurchaseOptions {
  /** "Mua hàng trong nước nhập kho" (số vào "Số phiếu nhập"), "… không qua kho" (số vào "Số chứng từ …") hoặc trống / "Tất cả" = tự xếp từng hóa đơn. */
  purchaseType?: string;
  /** TK Nợ của chứng từ không qua kho (chi phí / dịch vụ) — nhập kho thì TK cố định 156, không có ô cho người dùng chọn. */
  expenseAccount?: string;
  warehouse?: string;
  purchaseGroup?: string;
  /** Tiền tố phiếu nhập kho và chứng từ không qua kho (hai dãy số riêng). */
  numberPrefix?: string;
  noStockPrefix?: string;
  startNumber?: number;
  /** Mã nhà cung cấp theo MST (chỉ chữ số) lấy từ danh mục công ty đã chọn. */
  supplierCodes?: Record<string, string>;
}

export const STOCK = 'Mua hàng trong nước nhập kho';
export const NO_STOCK = 'Mua hàng trong nước không qua kho';
/** Mua hàng trong nước nhập kho luôn về TK 156 (Hàng hóa) — cố định, không cho chọn; không qua kho thì tùy hóa đơn (chi phí / dịch vụ) nên để người dùng nhập. */
const STOCK_ACCOUNT = '156';
/** Từ mức này (đã gồm thuế, quy ra VND) là "Chưa thanh toán" - TK Có 331; dưới mức là "Tiền mặt" - TK Có 1111. */
const CASH_LIMIT = 5_000_000;
const PAYABLE_ACCOUNT = '331';
const CASH_ACCOUNT = '1111';
const VAT_ACCOUNT = '1331';
const SERVICE_NAME = /dịch vụ|cước|(^|\s)phí(\s|$)|tiền điện|điện năng|tiền nước|nước sạch|(^|\s)thuê(\s|$)|tư vấn|bảo hiểm|vận chuyển|sửa chữa|lãi (vay|tiền)/i;

/** Hóa đơn có ít nhất một dòng là hàng hóa (đủ đơn vị tính, số lượng, tên không phải dịch vụ) → nhập kho. */
export const isStockInvoice = (invoice: PortalInvoice) => invoice.lines.some((line) =>
  !/ghi chú|chiết khấu/i.test(line.nature || '') && !!line.unit && !!line.quantity && !SERVICE_NAME.test((line.name || '').normalize('NFC')));

const isCash = (invoice: PortalInvoice) => {
  const rate = (invoice.currency || 'VND') === 'VND' ? 1 : invoice.extra?.exchangeRate;
  return !!rate && invoice.totalAmount !== null && invoice.totalAmount !== undefined && Math.abs(invoice.totalAmount * rate) < CASH_LIMIT;
};
export const dayValue = (value: string) => {
  const match = /^(\d{2})\/(\d{2})\/(\d{4})$/.exec(value || '');
  return match ? Number(match[3] + match[2] + match[1]) : 0;
};

/** Thứ tự chung cho bảng và mọi file xuất: ngày cũ → mới, cùng ngày theo ký hiệu rồi số hóa đơn. */
export const byIssueDate = (a: PortalInvoice, b: PortalInvoice) => dayValue(a.issueDate) - dayValue(b.issueDate)
  || (a.khhdon || '').localeCompare(b.khhdon || '') || (Number(a.shdon) || 0) - (Number(b.shdon) || 0);

/** "8%" → thuế suất 8; "8" / "0.08" (cổng trả số) → 8; "KHAC:5,26%" → thuế suất khác 5.26; KCT / KKKNT / trống → để trống. */
export function vatRates(text: string): { vatRate: number | null; otherTaxRate: number | null } {
  const value = (text || '').trim().replace(',', '.');
  const other = /^KHAC\s*:?\s*(\d+(?:\.\d+)?)\s*%?$/i.exec(value);
  if (other) return { vatRate: null, otherTaxRate: Number(other[1]) };
  const plain = /^(\d+(?:\.\d+)?)\s*%?$/.exec(value);
  if (!plain) return { vatRate: null, otherTaxRate: null };
  const number = Number(plain[1]);
  // Không có dấu % mà < 1 (0.08, 0.1) là dạng tỷ lệ → đổi ra phần trăm.
  return { vatRate: !value.includes('%') && number > 0 && number < 1 ? Math.round(number * 10000) / 100 : number, otherTaxRate: null };
}

/** Thuế suất suy từ tiền thuế / tiền chưa thuế khi hóa đơn không ghi thuế suất ở dòng (chỉ nhận các mức phổ biến). */
export function inferVatRate(amount: number | null | undefined, vat: number | null | undefined): number | null {
  if (!amount || vat === null || vat === undefined) return null;
  const percent = (vat / amount) * 100;
  return [0, 5, 8, 10].find((rate) => Math.abs(percent - rate) < 0.35) ?? null;
}

/** Hóa đơn đã bị thay thế (4) hoặc đã bị hủy (6): không đưa vào chứng từ. */
export const skipInvoice = (invoice: PortalInvoice) => invoice.status === 4 || invoice.status === 6 || /đã bị (hủy|thay thế)/i.test(invoice.statusText || '');

/** Mỗi dòng hàng một dòng chứng từ; cùng một hóa đơn dùng chung một số phiếu. Chiết khấu thương mại ghi số âm. */
export function purchaseRows(invoices: PortalInvoice[], options: PurchaseOptions): VoucherRow[] {
  const start = Math.max(1, Math.floor(Number(options.startNumber) || 1));
  const next = { stock: start, noStock: start };
  const sorted = invoices
    .filter((invoice) => invoice.kind === 'purchase' && !skipInvoice(invoice))
    .sort(byIssueDate);

  return sorted.flatMap((invoice) => {
    const stock = options.purchaseType === STOCK || (options.purchaseType !== NO_STOCK && isStockInvoice(invoice));
    const prefix = stock ? options.numberPrefix ?? 'NK' : options.noStockPrefix ?? 'MH';
    const voucherNo = `${prefix}${String(stock ? next.stock++ : next.noStock++).padStart(4, '0')}`;
    const cash = isCash(invoice);
    const taxDigits = (invoice.sellerTaxCode || '').replace(/\D/g, '');
    const creditAccount = cash ? CASH_ACCOUNT : PAYABLE_ACCOUNT;
    const currency = invoice.currency || 'VND';
    const rate = currency === 'VND' ? 1 : invoice.extra?.exchangeRate ?? null;
    const converted = (value: number | null) => (value === null || rate === null ? null : Math.round(value * rate));
    const header: VoucherRow = {
      purchaseType: stock ? STOCK : NO_STOCK,
      paymentMethod: cash ? 'Tiền mặt' : 'Chưa thanh toán',
      invoiceAttached: 'Nhận kèm hóa đơn',
      postingDate: invoice.issueDate,
      documentDate: invoice.issueDate,
      receiptNo: stock ? voucherNo : '',
      voucherNo: stock ? '' : voucherNo,
      invoiceTemplate: invoice.khmshdon,
      invoiceSeries: invoice.khhdon,
      invoiceNo: /^\d+$/.test(invoice.shdon) ? invoice.shdon.padStart(8, '0') : invoice.shdon,
      invoiceDate: invoice.issueDate,
      supplierCode: options.supplierCodes?.[taxDigits] || '',
      supplierName: invoice.sellerName,
      address: invoice.extra?.sellerAddress || '',
      taxCode: invoice.sellerTaxCode,
      description: `Mua hàng của ${invoice.sellerName}`,
      currency,
      exchangeRate: rate,
      creditAccount,
      debitAccount: stock ? STOCK_ACCOUNT : options.expenseAccount || '',
      warehouse: stock ? options.warehouse || '' : '',
      purchaseGroup: options.purchaseGroup || '',
      // "TKĐƯ thuế GTGT" của MISA SME: TK đối ứng của bút toán thuế, cùng TK với hàng (công nợ/tiền).
      taxCounterAccount: creditAccount,
    };
    const lines: (PortalLine | null)[] = invoice.lines.filter((line) => !/ghi chú/i.test(line.nature || ''));
    // Không lấy được chi tiết (thiếu XML): một dòng theo tổng tiền của hóa đơn để kế toán bổ sung.
    if (!lines.length) lines.push(null);
    return lines.map((line): VoucherRow => {
      const discountLine = /chiết khấu/i.test(line?.nature || '');
      const sign = (value: number | null | undefined) => (value === null || value === undefined ? null : discountLine ? -Math.abs(value) : value);
      const amount = line ? sign(line.amount) : invoice.amountBeforeTax;
      let rates = line ? vatRates(line.vatRate) : { vatRate: null, otherTaxRate: null };
      if (rates.vatRate === null && rates.otherTaxRate === null && !/KCT|KKKNT/i.test(line?.vatRate || '')) {
        // Dòng không ghi thuế suất: lấy theo tiền thuế của dòng, hoặc của cả hóa đơn khi chưa có chi tiết.
        const inferred = line ? inferVatRate(line.amount, line.vatAmount) : inferVatRate(invoice.amountBeforeTax, invoice.vatAmount);
        if (inferred !== null) rates = { vatRate: inferred, otherTaxRate: null };
      }
      const computed = rates.vatRate ?? rates.otherTaxRate;
      const vatAmount = !line
        ? invoice.vatAmount
        : sign(line.vatAmount) ?? (computed !== null && amount !== null ? Math.round((Number(amount) * computed) / 100) : null);
      const discount = line?.discount ?? null;
      return {
        ...header,
        itemCode: line?.code || '',
        itemName: line?.name || `Hóa đơn ${invoice.khhdon} số ${invoice.shdon} (chưa có chi tiết hàng)`,
        unit: line?.unit || '',
        quantity: line?.quantity ?? null,
        unitPrice: line?.unitPrice ?? null,
        amount,
        amountConverted: converted(amount),
        discountRate: line?.discountRate ?? null,
        discount,
        discountConverted: converted(discount),
        ...rates,
        vatAmount,
        vatConverted: converted(vatAmount),
        vatAccount: vatAmount ? VAT_ACCOUNT : '',
      };
    });
  });
}
