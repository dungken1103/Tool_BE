import type { VoucherRow } from '../export/export.types';
import type { PortalInvoice, PortalLine } from './taxportal.service';

/** Giá trị áp cho mọi dòng — người dùng chọn trên web trước khi tải (công cụ không tự suy đoán). */
export interface PurchaseOptions {
  /** "Mua hàng trong nước nhập kho" (số vào "Số phiếu nhập") hoặc "… không qua kho" (số vào "Số chứng từ …"). */
  purchaseType?: string;
  paymentMethod?: string;
  debitAccount?: string;
  creditAccount?: string;
  vatAccount?: string;
  warehouse?: string;
  purchaseGroup?: string;
  numberPrefix?: string;
  startNumber?: number;
  /** Mã nhà cung cấp theo MST (chỉ chữ số) lấy từ danh mục công ty đã chọn. */
  supplierCodes?: Record<string, string>;
}

const STOCK = 'Mua hàng trong nước nhập kho';
const dayValue = (value: string) => {
  const match = /^(\d{2})\/(\d{2})\/(\d{4})$/.exec(value || '');
  return match ? Number(match[3] + match[2] + match[1]) : 0;
};

/** "8%" → thuế suất 8; "KHAC:5,26%" → thuế suất khác 5.26; KCT / KKKNT / trống → để trống. */
function vatRates(text: string): { vatRate: number | null; otherTaxRate: number | null } {
  const value = (text || '').trim().replace(',', '.');
  const other = /^KHAC\s*:?\s*(\d+(?:\.\d+)?)\s*%?$/i.exec(value);
  if (other) return { vatRate: null, otherTaxRate: Number(other[1]) };
  const plain = /^(\d+(?:\.\d+)?)\s*%$/.exec(value);
  return { vatRate: plain ? Number(plain[1]) : null, otherTaxRate: null };
}

/** Mỗi dòng hàng một dòng chứng từ; cùng một hóa đơn dùng chung một số phiếu. Chiết khấu thương mại ghi số âm. */
export function purchaseRows(invoices: PortalInvoice[], options: PurchaseOptions): VoucherRow[] {
  const purchaseType = options.purchaseType || STOCK;
  const stock = purchaseType === STOCK;
  const prefix = options.numberPrefix ?? (stock ? 'NK' : 'MH');
  let number = Math.max(1, Math.floor(Number(options.startNumber) || 1));
  const sorted = invoices
    .filter((invoice) => invoice.kind === 'purchase')
    .sort((a, b) => dayValue(a.issueDate) - dayValue(b.issueDate) || (Number(a.shdon) || 0) - (Number(b.shdon) || 0));

  return sorted.flatMap((invoice) => {
    const voucherNo = `${prefix}${String(number++).padStart(4, '0')}`;
    const taxDigits = (invoice.sellerTaxCode || '').replace(/\D/g, '');
    const header: VoucherRow = {
      purchaseType,
      paymentMethod: options.paymentMethod || 'Chưa thanh toán',
      invoiceAttached: 'Nhận kèm hóa đơn',
      postingDate: invoice.issueDate,
      documentDate: invoice.issueDate,
      receiptNo: stock ? voucherNo : '',
      voucherNo: stock ? '' : voucherNo,
      invoiceNo: /^\d+$/.test(invoice.shdon) ? invoice.shdon.padStart(8, '0') : invoice.shdon,
      invoiceDate: invoice.issueDate,
      supplierCode: options.supplierCodes?.[taxDigits] || '',
      supplierName: invoice.sellerName,
      address: invoice.extra?.sellerAddress || '',
      taxCode: invoice.sellerTaxCode,
      description: `Mua hàng của ${invoice.sellerName}`,
      creditAccount: options.creditAccount || '331',
      debitAccount: options.debitAccount || '',
      warehouse: stock ? options.warehouse || '' : '',
      purchaseGroup: options.purchaseGroup || '',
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
      return {
        ...header,
        itemCode: line?.code || '',
        itemName: line?.name || `Hóa đơn ${invoice.khhdon} số ${invoice.shdon} (chưa có chi tiết hàng)`,
        unit: line?.unit || '',
        quantity: line?.quantity ?? null,
        unitPrice: line?.unitPrice ?? null,
        amount,
        discountRate: line?.discountRate ?? null,
        discount: line?.discount ?? null,
        ...rates,
        vatAmount,
        vatAccount: vatAmount ? options.vatAccount || '1331' : '',
      };
    });
  });
}
