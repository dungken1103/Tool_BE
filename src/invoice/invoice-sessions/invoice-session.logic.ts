/**
 * Logic thuần của phiên hóa đơn (gom nhiều tháng của một công ty trong một năm). Không phụ thuộc Nest / CSDL để test riêng.
 */

/** Phần hóa đơn mà phiên cần đọc; các trường khác giữ nguyên. */
export type SessionInvoice = {
  kind: 'purchase' | 'sold';
  sellerTaxCode: string;
  khmshdon: string;
  khhdon: string;
  shdon: string;
  issueDate: string;
} & Record<string, unknown>;

/** Phiên không sửa quá số ngày này thì tự xóa (admin đổi được, 1–365). */
export const DEFAULT_KEEP_DAYS = 5;

/** Khóa trùng: cùng loại mua/bán + MST người bán + mẫu số + ký hiệu + số (bỏ 0 đầu). */
export const sessionKey = (invoice: SessionInvoice) =>
  `${invoice.kind}|${invoice.sellerTaxCode}|${invoice.khmshdon}${invoice.khhdon.toUpperCase()}|${invoice.shdon.replace(/^0+(?=\d)/, '')}`;

/** Gộp lượt mới vào phiên: bản mới thay bản cũ cùng khóa (giữ vị trí cũ), hóa đơn mới thêm cuối. */
export function mergeInvoices<T extends SessionInvoice>(existing: T[], incoming: T[]): T[] {
  const result = [...existing];
  const position = new Map(result.map((invoice, index) => [sessionKey(invoice), index]));
  for (const invoice of incoming) {
    const key = sessionKey(invoice);
    const at = position.get(key);
    if (at === undefined) {
      position.set(key, result.length);
      result.push(invoice);
    } else {
      result[at] = invoice;
    }
  }
  return result;
}

/** Tháng / năm của ngày dd/mm/yyyy; sai định dạng → null. */
export function monthOf(issueDate: string): { month: number; year: number } | null {
  const match = /^(\d{1,2})\/(\d{1,2})\/(\d{4})$/.exec((issueDate || '').trim());
  if (!match) return null;
  const month = Number(match[2]);
  return month >= 1 && month <= 12 ? { month, year: Number(match[3]) } : null;
}

/** Số hóa đơn từng tháng của năm đã chọn (12 ô) + số hóa đơn khác năm / không rõ ngày. */
export function countByMonth(invoices: SessionInvoice[], year: number): { months: number[]; otherYears: number } {
  const months = new Array<number>(12).fill(0);
  let otherYears = 0;
  for (const invoice of invoices) {
    const at = monthOf(invoice.issueDate);
    if (at && at.year === year) months[at.month - 1] += 1;
    else otherYears += 1;
  }
  return { months, otherYears };
}

/** Bỏ hóa đơn của một tháng trong năm đã chọn (để lấy lại tháng đó). */
export const dropMonth = <T extends SessionInvoice>(invoices: T[], year: number, month: number): T[] =>
  invoices.filter((invoice) => {
    const at = monthOf(invoice.issueDate);
    return !(at && at.year === year && at.month === month);
  });

/** Giờ Việt Nam (UTC+7), không theo múi giờ máy chủ. */
const inVietnam = (now: Date) => new Date(now.getTime() + 7 * 3600_000);
const pad = (value: number) => String(value).padStart(2, '0');

/** Ngày Việt Nam dạng yyyy-mm-dd. */
export const vietnamDate = (now: Date) => {
  const local = inVietnam(now);
  return `${local.getUTCFullYear()}-${pad(local.getUTCMonth() + 1)}-${pad(local.getUTCDate())}`;
};

export const vietnamHour = (now: Date) => inVietnam(now).getUTCHours();

/**
 * Đến lúc dọn: từ 11:00 trưa giờ Việt Nam và hôm nay chưa dọn. Máy chủ bật sau 12:00 mà hôm đó chưa dọn → dọn bù ngay.
 */
export const cleanupDue = (now: Date, lastCleanupDate: string | null) => vietnamHour(now) >= 11 && vietnamDate(now) !== lastCleanupDate;

/** Số ngày giữ phiên: số nguyên 1–365; sai / thiếu → mặc định. */
export function clampKeepDays(value: unknown): number {
  if (value === undefined || value === null || value === '') return DEFAULT_KEEP_DAYS;
  const number = Math.floor(Number(value));
  if (!Number.isFinite(number)) return DEFAULT_KEEP_DAYS;
  return Math.min(365, Math.max(1, number));
}
