import { promises as fs } from 'fs';
import * as path from 'path';

/** Phần dữ liệu công ty mà nhật ký cần so trước / sau (đọc thẳng tệp JSON, không đi qua CompanyService). */
export interface CompanySnapshot {
  name?: string;
  rules?: { id?: string; keyword?: string; direction?: string; debitAccount?: string; creditAccount?: string; objectCode?: string; reason?: string; voucherType?: string; objectSource?: string }[];
  aliases?: { id?: string; keyword?: string; name?: string; direction?: string }[];
  settings?: Record<string, unknown>;
  customers?: unknown[];
  suppliers?: unknown[];
  employees?: unknown[];
  items?: unknown[];
  bankAccounts?: unknown[];
  sales?: unknown[];
  purchases?: unknown[];
}

export async function readCompany(dataDir: string, id: string | undefined): Promise<CompanySnapshot | null> {
  if (!id || !/^[\w-]+$/.test(id)) return null;
  try {
    return JSON.parse(await fs.readFile(path.join(dataDir, 'companies', `${id}.json`), 'utf8')) as CompanySnapshot;
  } catch {
    return null;
  }
}

/** Liệt kê tối đa vài mục, còn lại ghi "… và N mục khác". */
export function preview(items: string[], max = 5) {
  const shown = items.slice(0, max).map((item) => `"${item}"`).join(', ');
  return items.length > max ? `${shown} và ${items.length - max} mục khác` : shown;
}

/** So danh sách theo id: thêm / sửa / xóa mục nào (label = cách gọi tên một mục). */
export function diffById<T extends { id?: string }>(before: T[] = [], after: T[] = [], label: (item: T) => string) {
  const old = new Map(before.filter((item) => item.id).map((item) => [item.id, item]));
  const next = new Map(after.filter((item) => item.id).map((item) => [item.id, item]));
  const added = after.filter((item) => !item.id || !old.has(item.id)).map(label);
  const removed = before.filter((item) => item.id && !next.has(item.id)).map(label);
  const changed = after
    .filter((item) => item.id && old.has(item.id) && JSON.stringify(old.get(item.id)) !== JSON.stringify(item))
    .map(label);
  const parts = [
    added.length && `thêm ${added.length}: ${preview(added)}`,
    changed.length && `sửa ${changed.length}: ${preview(changed)}`,
    removed.length && `xóa ${removed.length}: ${preview(removed)}`,
  ].filter(Boolean);
  return parts.length ? parts.join('; ') : 'không thay đổi';
}

const DIRECTIONS: Record<string, string> = { IN: 'tiền vào', OUT: 'tiền ra', ANY: 'mọi chiều' };

export const ruleLabel = (rule: NonNullable<CompanySnapshot['rules']>[number]) =>
  `${rule.keyword || '(mặc định)'} · ${DIRECTIONS[rule.direction || 'ANY'] || rule.direction} · Nợ ${rule.debitAccount || '—'} / Có ${rule.creditAccount || '—'}`;

export const aliasLabel = (alias: NonNullable<CompanySnapshot['aliases']>[number]) => `${alias.keyword} → ${alias.name}${alias.direction ? ` (${DIRECTIONS[alias.direction]})` : ''}`;

const SETTING_LABELS: Record<string, string> = {
  bankAccountCode: 'TK ngân hàng',
  vatAccountCode: 'TK thuế GTGT',
  paymentMethod: 'Phương thức thanh toán',
  purchaseGroup: 'Nhóm HHDV mua vào',
  amountOnlyMatch: 'Khớp chỉ theo số tiền',
  sameDayAmountToleranceDays: 'Số ngày lệch cho phép (cột Khớp sổ bán hàng)',
  dayAmountColumnMode: 'Cách hiện cột Khớp sổ bán hàng',
  excludeKeywords: 'Từ khóa loại trừ',
  'numbering.startMode': 'Số chứng từ bắt đầu',
  'numbering.receiptStart': 'Số phiếu thu bắt đầu',
  'numbering.paymentStart': 'Số phiếu chi bắt đầu',
  'numbering.resetMode': 'Kiểu đánh số chứng từ',
};

const VALUE_LABELS: Record<string, string> = {
  SUGGEST: 'chỉ gợi ý',
  AUTO: 'tự điền',
  STRICT: 'đã lọc',
  ALL: 'tất cả',
  FROM_ONE: 'từ 0001',
  CUSTOM: 'số tự nhập',
  CONTINUOUS: 'liên tục',
  MONTHLY: 'đánh lại theo tháng',
};

const show = (value: unknown) => {
  const text = value === undefined || value === null || value === '' ? '(trống)' : String(value);
  const label = VALUE_LABELS[text] || text;
  return label.length > 60 ? `${label.slice(0, 57)}…` : label;
};

const flatten = (value: Record<string, unknown> = {}, prefix = ''): Record<string, unknown> =>
  Object.fromEntries(
    Object.entries(value).flatMap(([key, item]) =>
      item && typeof item === 'object' && !Array.isArray(item) ? Object.entries(flatten(item as Record<string, unknown>, `${prefix}${key}.`)) : [[`${prefix}${key}`, item]],
    ),
  );

/** Cài đặt nào đổi: "TK ngân hàng: 1121 → 1122". */
export function diffSettings(before: Record<string, unknown> = {}, after: Record<string, unknown> = {}) {
  const old = flatten(before);
  const next = flatten(after);
  const keys = [...new Set([...Object.keys(old), ...Object.keys(next)])];
  const changes = keys
    .filter((key) => JSON.stringify(old[key]) !== JSON.stringify(next[key]))
    .map((key) => `${SETTING_LABELS[key] || key}: ${show(old[key])} → ${show(next[key])}`);
  return changes.length ? changes.join('; ') : 'không thay đổi';
}

/** "515 → 520 dòng" khi số lượng đổi, "520 dòng" khi giữ nguyên. */
export function countChange(before: unknown[] | undefined, after: unknown[] | undefined, unit: string) {
  const from = before?.length ?? 0;
  const to = after?.length ?? 0;
  return from === to ? `${to} ${unit}` : `${from} → ${to} ${unit}`;
}
