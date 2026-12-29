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

/** Gộp lượt mới vào phiên (bỏ phần lịch sử thay đổi) — xem mergeWithChanges. */
export function mergeInvoices<T extends SessionInvoice>(existing: T[], incoming: T[]): T[] {
  return mergeWithChanges(existing, incoming).invoices;
}

// ---------- Theo dõi thay đổi hóa đơn giữa các lần đồng bộ ----------

/** Trạng thái hóa đơn (tthai) của cổng — bản riêng để file này không phụ thuộc TaxPortalService. */
export const STATUS_TEXT: Record<number, string> = {
  1: 'Hóa đơn mới', 2: 'Hóa đơn thay thế', 3: 'Hóa đơn điều chỉnh',
  4: 'Hóa đơn đã bị thay thế', 5: 'Hóa đơn đã bị điều chỉnh', 6: 'Hóa đơn đã bị hủy',
};
/** Kết quả kiểm tra (ttxly) thường gặp. */
export const PROCESS_TEXT: Record<number, string> = {
  5: 'Đã cấp mã hóa đơn', 6: 'Cục Thuế đã nhận không mã', 8: 'Cục Thuế đã nhận hóa đơn có mã khởi tạo từ máy tính tiền',
};

type FieldType = 'status' | 'check' | 'date' | 'taxCode' | 'name' | 'money';
/** Các trường so giữa bản cũ trong phiên và bản cổng mới (tên trường thật của PortalInvoice). */
export const COMPARED_FIELDS: { field: string; label: string; type: FieldType }[] = [
  { field: 'status', label: 'Trạng thái hóa đơn', type: 'status' },
  { field: 'processResult', label: 'Kết quả kiểm tra', type: 'check' },
  { field: 'issueDate', label: 'Ngày lập', type: 'date' },
  { field: 'sellerTaxCode', label: 'MST người bán', type: 'taxCode' },
  { field: 'sellerName', label: 'Tên người bán', type: 'name' },
  { field: 'buyerTaxCode', label: 'MST người mua', type: 'taxCode' },
  { field: 'buyerName', label: 'Tên người mua', type: 'name' },
  { field: 'amountBeforeTax', label: 'Tiền chưa thuế', type: 'money' },
  { field: 'vatAmount', label: 'Tiền thuế', type: 'money' },
  { field: 'feeTotal', label: 'Tổng tiền phí', type: 'money' },
  { field: 'totalAmount', label: 'Tổng tiền thanh toán', type: 'money' },
];

/** Một bản ghi lịch sử: một trường của một hóa đơn đổi giữa hai lần đồng bộ (hoặc hóa đơn được nối với hóa đơn thay thế / điều chỉnh). */
export interface InvoiceChange {
  /** sessionKey của hóa đơn bị đổi (bỏ tháng / xóa hóa đơn thì xóa lịch sử theo khóa này). */
  invoiceKey: string;
  kind: 'purchase' | 'sold';
  khmshdon: string;
  khhdon: string;
  shdon: string;
  issueDate: string;
  /** Đối tác: mua vào → người bán; bán ra → người mua. */
  partyTaxCode: string;
  partyName: string;
  /** Tên trường (status, totalAmount…) hoặc 'replacedBy' / 'adjustedBy' khi nối hóa đơn. */
  field: string;
  fieldLabel: string;
  oldValue: string;
  newValue: string;
  /** Chênh lệch tiền (mới − cũ); điều chỉnh: phần điều chỉnh. Không phải tiền → null. */
  difference: number | null;
  reason: string;
  /** Hóa đơn liên quan (thay thế / điều chỉnh), dạng "1C26TAA số 12 ngày 05/01/2026". */
  related: string;
  /** Cách ghi sổ. */
  booking: string;
  /** Bất thường: hóa đơn đã cấp mà tiền / ngày / MST đổi cùng số. */
  anomaly: boolean;
  /** Thời điểm phát hiện (ISO). */
  detectedAt: string;
  /** Giá trị sau điều chỉnh (gốc + phần điều chỉnh) — chỉ có ở bản ghi nối hóa đơn điều chỉnh. */
  adjusted?: { amountBeforeTax: number | null; vatAmount: number | null; totalAmount: number | null };
}

/** Thông tin hóa đơn gốc mà một hóa đơn thay thế (1) / điều chỉnh (2) trỏ tới. */
export interface Relation { type: 1 | 2; khmshdon: string; khhdon: string; shdon: string; date: string; note: string }

const text = (value: unknown) => (value === null || value === undefined ? '' : String(value).trim());
const isEmpty = (value: unknown) => value === null || value === undefined || (typeof value === 'string' && value.trim() === '');
const stripZeros = (value: string) => value.replace(/^0+(?=\d)/, '');
const normName = (value: unknown) => text(value).normalize('NFC').replace(/\s+/g, ' ').toLowerCase();
const extraOf = (invoice: SessionInvoice) => (invoice.extra && typeof invoice.extra === 'object' ? invoice.extra as Record<string, unknown> : {});
const money = (value: number | null) => (value === null ? '' : value.toLocaleString('vi-VN'));
const toNumber = (value: unknown): number | null => {
  if (isEmpty(value)) return null;
  const number = Number(value);
  return Number.isFinite(number) ? number : null;
};

/** Giá trị của trường so sánh (phí: theo danh sách cổng, không có thì theo XML — như bảng kê chi tiết). */
function fieldValue(invoice: SessionInvoice, field: string): unknown {
  if (field === 'feeTotal') return invoice.feeTotal ?? extraOf(invoice).feeTotal;
  return invoice[field];
}

function sameValue(a: unknown, b: unknown, type: FieldType) {
  if (type === 'money' || type === 'status' || type === 'check') {
    const x = toNumber(a), y = toNumber(b);
    if (x === null || y === null) return text(a) === text(b);
    return type === 'money' ? Math.abs(x - y) < 0.005 : x === y;
  }
  if (type === 'name') return normName(a) === normName(b);
  return text(a).toUpperCase() === text(b).toUpperCase();
}

function display(value: unknown, type: FieldType) {
  if (isEmpty(value)) return '';
  if (type === 'status') return STATUS_TEXT[Number(value)] || `Mã ${text(value)}`;
  if (type === 'check') return PROCESS_TEXT[Number(value)] || `Mã ${text(value)}`;
  if (type === 'money') return money(toNumber(value));
  return text(value);
}

/**
 * Hóa đơn gốc mà hóa đơn này thay thế / điều chỉnh. Ưu tiên các trường đã tách từ XML (extra.related*);
 * phiên cũ chưa có các trường đó thì đọc lại chuỗi extra.relatedRef ("1/C26TAA/12 ngày 05/01/2026 (thay thế)").
 * Loại quan hệ: theo XML (TCHDon), không có thì theo trạng thái cổng (2 thay thế, 3 điều chỉnh).
 */
export function relationOf(invoice: SessionInvoice): Relation | null {
  const extra = extraOf(invoice);
  const byStatus = invoice.status === 2 ? 1 : invoice.status === 3 ? 2 : 0;
  let khmshdon = text(extra.relatedKhmshdon), khhdon = text(extra.relatedKhhdon), shdon = text(extra.relatedShdon), date = text(extra.relatedDate);
  let type = Number(extra.relationType) || 0;
  if (!khhdon || !shdon) {
    const ref = /^(?:(\d)\/)?([^/\s]+)\/(\d+)(?: ngày (\d{1,2}\/\d{1,2}\/\d{4}))?(?: \((thay thế|điều chỉnh)\))?/.exec(text(extra.relatedRef));
    if (!ref) return null;
    khmshdon = ref[1] || '';
    khhdon = ref[2];
    shdon = ref[3];
    date = ref[4] || '';
    type ||= ref[5] === 'thay thế' ? 1 : ref[5] === 'điều chỉnh' ? 2 : 0;
  }
  type ||= byStatus;
  if (type !== 1 && type !== 2) return null;
  return { type, khmshdon, khhdon, shdon: stripZeros(shdon), date, note: text(extra.relatedNote) };
}

/** Hóa đơn `target` có đúng là hóa đơn gốc mà `relation` (của hóa đơn `from`) trỏ tới không: cùng loại, cùng MST bán, ký hiệu + số. */
function pointsTo(from: SessionInvoice, relation: Relation, target: SessionInvoice) {
  if (from === target || from.kind !== target.kind || text(from.sellerTaxCode) !== text(target.sellerTaxCode)) return false;
  if (relation.khhdon.toUpperCase() !== text(target.khhdon).toUpperCase() || relation.shdon !== stripZeros(text(target.shdon))) return false;
  return !relation.khmshdon || !text(target.khmshdon) || relation.khmshdon === text(target.khmshdon);
}

const label = (invoice: SessionInvoice) => `${invoice.khmshdon}${invoice.khhdon} số ${invoice.shdon}${invoice.issueDate ? ` ngày ${invoice.issueDate}` : ''}`;
/** Hóa đơn gốc → các hóa đơn (trong cùng danh sách) đã thay thế / điều chỉnh nó: "Bị thay thế bởi 1/C26TAA/115 ngày 10/01/2026". */
export function laterInvoices<T extends object>(invoices: T[]): Map<T, string[]> {
  const all = invoices as unknown as SessionInvoice[];
  const place = (kind: unknown, seller: unknown, series: unknown, number: unknown) => [kind, text(seller), text(series).toUpperCase(), stripZeros(text(number))].join('|');
  const byNumber = new Map<string, SessionInvoice[]>();
  for (const invoice of all) {
    const key = place(invoice.kind, invoice.sellerTaxCode, invoice.khhdon, invoice.shdon);
    byNumber.set(key, [...(byNumber.get(key) || []), invoice]);
  }
  const found = new Map<T, string[]>();
  for (const by of all) {
    const relation = relationOf(by);
    const original = relation && byNumber.get(place(by.kind, by.sellerTaxCode, relation.khhdon, relation.shdon))?.find((invoice) => pointsTo(by, relation, invoice));
    if (!relation || !original) continue;
    const key = original as unknown as T;
    found.set(key, [...(found.get(key) || []), `Bị ${relation.type === 1 ? 'thay thế' : 'điều chỉnh'} bởi ${[by.khmshdon, by.khhdon, by.shdon].filter(Boolean).join('/')}${by.issueDate ? ` ngày ${by.issueDate}` : ''}`]);
  }
  return found;
}
const noteOf = (invoice: SessionInvoice, relation: Relation) => relation.note || text(extraOf(invoice).xmlNote);

/** Ghi chú có chữ "giảm" mà phần điều chỉnh lại là số dương → có thể nhà cung cấp ghi số dương cho điều chỉnh giảm. */
function signWarning(adjustment: SessionInvoice, relation: Relation) {
  const total = toNumber(adjustment.totalAmount);
  const notes = `${relation.note} ${text(extraOf(adjustment).xmlNote)}`.toLowerCase();
  return total !== null && total > 0 && /giảm/.test(notes)
    ? ' Lưu ý: ghi chú có chữ "giảm" nhưng số tiền điều chỉnh là số dương — kiểm tra lại dấu trước khi ghi sổ.'
    : '';
}

/** Giá trị sau điều chỉnh = gốc + phần điều chỉnh (điều chỉnh giảm mang số âm trong XML / danh sách). */
function adjustedValues(original: SessionInvoice, adjustment: SessionInvoice) {
  const add = (a: unknown, b: unknown) => {
    const x = toNumber(a), y = toNumber(b);
    return x === null && y === null ? null : (x ?? 0) + (y ?? 0);
  };
  return {
    amountBeforeTax: add(original.amountBeforeTax, adjustment.amountBeforeTax),
    vatAmount: add(original.vatAmount, adjustment.vatAmount),
    totalAmount: add(original.totalAmount, adjustment.totalAmount),
  };
}

/** Có XML (hoặc chi tiết đã đọc) → bản đầy đủ; bản mới thiếu những thứ này thì không được đè bản cũ. */
// Có XML > có chi tiết (dòng hàng, hoặc đã xem chi tiết ở cổng dù không có dòng hàng) > chỉ dòng danh sách.
const richness = (invoice: SessionInvoice) => (invoice.hasXml ? 2 : (Array.isArray(invoice.lines) && invoice.lines.length) || invoice.detailFetched ? 1 : 0);

interface RawDiff { at: number; field: string; label: string; type: FieldType; before: unknown; after: unknown }

/**
 * Gộp lượt mới vào phiên và ghi lịch sử thay đổi.
 * - Hóa đơn chưa có → thêm cuối, không ghi lịch sử. Dòng listOnly (chỉ có dòng danh sách cổng) mà phiên chưa có → bỏ.
 * - Đã có: so các trường COMPARED_FIELDS; trường khác (cả hai đều có giá trị) → cập nhật theo bản mới + ghi lịch sử.
 *   Bản mới để trống trường nào thì giữ giá trị cũ; bản cũ trống mà bản mới có → điền vào, không coi là thay đổi.
 * - Bản mới đầy đủ hơn hoặc bằng (có XML; hoặc cả hai không XML mà bản mới có dòng hàng / bản cũ không có) → thay hẳn (giữ vị trí cũ).
 *   Ngược lại (listOnly, hoặc bản mới không XML mà bản cũ có XML / chi tiết) → CHỈ cập nhật các trường so sánh, giữ nguyên chi tiết cũ.
 * - Bản mới chỉ đọc từ XML (fromXmlOnly — không có dòng danh sách cổng): trạng thái / kết quả kiểm tra của nó là suy ra, không phải của cổng
 *   → không so, giữ trạng thái cũ.
 * - Hóa đơn thay thế / điều chỉnh mới về mà hóa đơn gốc đã có trong phiên từ trước → ghi một bản trên hóa đơn gốc nối hai hóa đơn.
 */
export function mergeWithChanges<T extends SessionInvoice>(existing: T[], incoming: T[], now = new Date()): { invoices: T[]; changes: InvoiceChange[] } {
  const result = [...existing];
  const position = new Map(result.map((invoice, index) => [sessionKey(invoice), index]));
  const before = new Set(position.keys()); // hóa đơn có trong phiên TRƯỚC lượt này
  const diffs: RawDiff[] = [];
  /** Hóa đơn của lượt này vừa có thông tin thay thế / điều chỉnh (trước đó chưa có) → nối với hóa đơn gốc. */
  const linked: number[] = [];

  for (const raw of incoming) {
    const { listOnly, ...rest } = raw as T & { listOnly?: boolean };
    const fresh = rest as unknown as T;
    const key = sessionKey(fresh);
    const at = position.get(key);
    if (at === undefined) {
      if (listOnly) continue; // dòng danh sách trần của hóa đơn phiên chưa có: không thêm như hóa đơn mới
      position.set(key, result.length);
      result.push(fresh);
      if (relationOf(fresh)) linked.push(result.length - 1);
      continue;
    }
    const old = result[at];
    const xmlOnly = !!fresh.fromXmlOnly;
    const replace = !listOnly && richness(fresh) >= richness(old);
    let next: T = replace ? { ...fresh } : { ...old };
    if (replace && xmlOnly) {
      // XML lẻ không mang trạng thái / kết quả kiểm tra thật của cổng → giữ của bản cũ.
      for (const field of ['status', 'processResult', 'statusText', 'checkText', 'fromXmlOnly'] as const) {
        if (old[field] === undefined) delete (next as Record<string, unknown>)[field];
        else (next as Record<string, unknown>)[field] = old[field];
      }
    }
    for (const spec of COMPARED_FIELDS) {
      if (xmlOnly && (spec.type === 'status' || spec.type === 'check')) continue;
      if (spec.type === 'check' && old.fromXmlOnly) {
        // Bản cũ chỉ đọc từ XML: kết quả kiểm tra là suy ra → nhận của cổng, không coi là thay đổi.
        if (!isEmpty(fresh.processResult)) next = { ...next, processResult: fresh.processResult, checkText: fresh.checkText };
        continue;
      }
      const a = fieldValue(old, spec.field), b = fieldValue(fresh, spec.field);
      if (isEmpty(b)) {
        // Bản mới không có trường này → giữ giá trị cũ (kể cả khi thay hẳn).
        if (replace && !isEmpty(a)) (next as Record<string, unknown>)[spec.field] = a;
        continue;
      }
      (next as Record<string, unknown>)[spec.field] = b;
      if (spec.type === 'status' && !sameValue(a, b, spec.type)) {
        // Nhãn nguyên văn cũ (file danh sách Excel) không còn đúng → theo bản mới, không có thì hiện theo mã.
        if (fresh.statusText !== undefined) next = { ...next, statusText: fresh.statusText };
        else delete (next as Record<string, unknown>).statusText;
      }
      if (spec.type === 'check' && !sameValue(a, b, spec.type)) {
        if (fresh.checkText !== undefined) next = { ...next, checkText: fresh.checkText };
        else delete (next as Record<string, unknown>).checkText;
      }
      if (isEmpty(a) || sameValue(a, b, spec.type)) continue;
      diffs.push({ at, field: spec.field, label: spec.label, type: spec.type, before: a, after: b });
    }
    if (old.fromXmlOnly && !xmlOnly) delete (next as Record<string, unknown>).fromXmlOnly; // đã có dòng danh sách cổng
    // Hóa đơn lấy từ trước chưa có số hóa đơn gốc (hoặc bản mới thiếu) → bổ sung, không cần tải lại chi tiết.
    if (!relationOf(next)) {
      const source = [fresh, old].find((invoice) => relationOf(invoice));
      if (source) {
        const related = Object.fromEntries(Object.entries(extraOf(source)).filter(([name]) => name.startsWith('related') || name === 'relationType'));
        next = { ...next, extra: { ...extraOf(next), ...related } };
      }
    }
    result[at] = next;
    if (!relationOf(old) && relationOf(next)) linked.push(at);
  }

  const detectedAt = now.toISOString();
  const record = (invoice: T, fields: Omit<InvoiceChange, 'invoiceKey' | 'kind' | 'khmshdon' | 'khhdon' | 'shdon' | 'issueDate' | 'partyTaxCode' | 'partyName' | 'detectedAt'>): InvoiceChange => ({
    invoiceKey: sessionKey(invoice),
    kind: invoice.kind,
    khmshdon: text(invoice.khmshdon),
    khhdon: text(invoice.khhdon),
    shdon: text(invoice.shdon),
    issueDate: text(invoice.issueDate),
    partyTaxCode: text(invoice.kind === 'sold' ? invoice.buyerTaxCode : invoice.sellerTaxCode),
    partyName: text(invoice.kind === 'sold' ? invoice.buyerName : invoice.sellerName),
    detectedAt,
    ...fields,
  });

  // Nối hóa đơn thay thế / điều chỉnh mới với hóa đơn gốc đã có trong phiên từ trước lượt này.
  const links: { original: number; by: T; relation: Relation; used: boolean }[] = [];
  for (const at of linked) {
    const by = result[at];
    const relation = relationOf(by)!;
    const original = result.findIndex((invoice) => pointsTo(by, relation, invoice));
    if (original >= 0 && before.has(sessionKey(result[original]))) links.push({ original, by, relation, used: false });
  }
  /** Hóa đơn trong phiên (sau khi gộp) thay thế / điều chỉnh hóa đơn ở vị trí `at`. */
  const replacementOf = (at: number, type: 1 | 2) => {
    for (const invoice of result) {
      const relation = relationOf(invoice);
      if (relation && relation.type === type && pointsTo(invoice, relation, result[at])) return { invoice, relation };
    }
    return null;
  };

  const changes: InvoiceChange[] = [];
  for (const diff of diffs) {
    const invoice = result[diff.at];
    let reason = '', booking = '', related = '', anomaly = false;
    if (diff.type === 'status') {
      const status = Number(diff.after);
      if (status === 4 || status === 5) {
        const type = status === 4 ? 1 : 2;
        const word = type === 1 ? 'Thay thế' : 'Điều chỉnh';
        const found = replacementOf(diff.at, type);
        if (found) {
          const note = noteOf(found.invoice, found.relation);
          related = label(found.invoice);
          reason = `${word} bởi HĐ ${found.invoice.khmshdon}${found.invoice.khhdon} số ${found.invoice.shdon}${found.invoice.issueDate ? ` ngày ${found.invoice.issueDate}` : ''}${note ? `. Ghi chú: ${note}` : ''}`;
          const link = links.find((item) => item.original === diff.at && item.by === found.invoice);
          if (link) link.used = true; // đã nêu trong lý do → không ghi thêm bản nối riêng
          if (type === 2) {
            const after = adjustedValues(invoice, found.invoice);
            reason += `. Sau điều chỉnh: tiền chưa thuế ${money(after.amountBeforeTax)}, thuế ${money(after.vatAmount)}, tổng thanh toán ${money(after.totalAmount)}.${signWarning(found.invoice, found.relation)}`;
          }
          booking = type === 1 ? `Chỉ ghi sổ HĐ thay thế ${related}, bỏ hóa đơn này` : `Ghi sổ cả hóa đơn này và HĐ điều chỉnh ${related}`;
        } else {
          reason = `Cổng ghi bị ${type === 1 ? 'thay thế' : 'điều chỉnh'}, chưa có hóa đơn mới trong phiên`;
          booking = type === 1 ? 'Chỉ ghi sổ hóa đơn thay thế (khi có), bỏ hóa đơn này' : 'Ghi sổ cả hóa đơn này và hóa đơn điều chỉnh (khi có)';
        }
      } else if (status === 6) {
        reason = 'Cổng ghi đã hủy, không ghi sổ hóa đơn này';
        booking = 'Bỏ, không ghi sổ';
      } else {
        reason = 'Cổng đổi trạng thái hóa đơn';
      }
    } else if (diff.type === 'check') {
      reason = 'Cục Thuế cập nhật kết quả kiểm tra';
    } else if (diff.type === 'name') {
      reason = 'Tên trên cổng khác lần đồng bộ trước, cần kiểm tra';
    } else {
      anomaly = true;
      reason = 'Bất thường: hóa đơn đã cấp không sửa được, cần kiểm tra';
      booking = 'Kiểm tra lại trước khi ghi sổ';
    }
    const difference = diff.type === 'money' ? (toNumber(diff.after) ?? 0) - (toNumber(diff.before) ?? 0) : null;
    changes.push(record(invoice, {
      field: diff.field, fieldLabel: diff.label, oldValue: display(diff.before, diff.type), newValue: display(diff.after, diff.type),
      difference, reason, related, booking, anomaly,
    }));
  }

  for (const link of links) {
    if (link.used) continue;
    const original = result[link.original];
    const related = label(link.by);
    const note = noteOf(link.by, link.relation);
    if (link.relation.type === 1) {
      changes.push(record(original, {
        field: 'replacedBy', fieldLabel: 'Hóa đơn thay thế', oldValue: '', newValue: `HĐ ${related}`, difference: null,
        reason: `Có HĐ thay thế ${related}${note ? `. Ghi chú: ${note}` : ''}`,
        related, booking: `Chỉ ghi sổ HĐ thay thế ${related}, bỏ hóa đơn này`, anomaly: false,
      }));
    } else {
      const after = adjustedValues(original, link.by);
      changes.push(record(original, {
        field: 'adjustedBy', fieldLabel: 'Tổng tiền thanh toán sau điều chỉnh',
        oldValue: money(toNumber(original.totalAmount)), newValue: money(after.totalAmount), difference: toNumber(link.by.totalAmount),
        reason: `Có HĐ điều chỉnh ${related}. Sau điều chỉnh: tiền chưa thuế ${money(after.amountBeforeTax)}, thuế ${money(after.vatAmount)}, tổng thanh toán ${money(after.totalAmount)}${note ? `. Ghi chú: ${note}` : ''}.${signWarning(link.by, link.relation)}`,
        related, booking: `Ghi sổ cả hóa đơn này và HĐ điều chỉnh ${related}`, anomaly: false, adjusted: after,
      }));
    }
  }
  return { invoices: result, changes };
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
