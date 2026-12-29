/**
 * So sánh hai BẢN của một phiên hóa đơn (mỗi lần lấy xong chụp lại cả bảng của phiên): hóa đơn nào chỉ có ở một bản,
 * hóa đơn nào đổi (trường, dòng hàng, XML), tổng tiền lệch bao nhiêu và lệch vì đâu, kèm lý do + cách kiểm tra.
 * Hàm thuần (không đọc CSDL) để thử tự động được.
 */
import { InvoiceChange, SessionInvoice, mergeWithChanges, monthOf, relationOf, sessionKey } from './invoice-session.logic';

type Kind = 'purchase' | 'sold';
/** Khóa hóa đơn (sessionKey) → sha256 của XML gốc. */
export type XmlHashes = Record<string, string>;

/** Tiền một loại hóa đơn của một bản: tổng thanh toán của hóa đơn được ghi sổ (bỏ hóa đơn đã hủy / đã bị thay thế). */
export interface KindTotals { count: number; booked: number }
/** Số liệu tóm tắt lưu kèm mỗi bản (hiện ở danh sách, không phải đọc cả bảng). */
export interface VersionStats {
  purchase: KindTotals;
  sold: KindTotals;
  /** So với bản liền trước (null = bản đầu tiên). */
  previous: { added: number; removed: number; changed: number; delta: Record<Kind, number> } | null;
}

/** Đối chiếu tổng tiền 1 loại: lệch = mới − cũ = phần của hóa đơn mới + phần hóa đơn mất + đổi trạng thái + đổi tiền. */
export interface KindReconcile {
  kind: Kind;
  countBefore: number;
  countAfter: number;
  bookedBefore: number;
  bookedAfter: number;
  delta: number;
  fromAdded: number;
  fromRemoved: number;
  fromStatus: number;
  fromAmount: number;
}

export interface DiffChange { label: string; before: string; after: string }
export interface DiffItem {
  key: string;
  kind: Kind;
  khmshdon: string;
  khhdon: string;
  shdon: string;
  issueDate: string;
  /** Mua vào: người bán; bán ra: người mua. */
  partyTaxCode: string;
  partyName: string;
  category: 'added' | 'removed' | 'changed';
  /** Tổng thanh toán được ghi sổ ở bản cũ / bản mới (hóa đơn hủy / bị thay thế = 0). */
  bookedBefore: number;
  bookedAfter: number;
  delta: number;
  changes: DiffChange[];
  /** Vì sao khác. */
  reason: string;
  /** Đề xuất cách kiểm tra. */
  check: string;
  /** Cách ghi sổ (hóa đơn đổi trạng thái / có hóa đơn thay thế, điều chỉnh). */
  booking: string;
  /** Bất thường: hóa đơn đã cấp mã mà tiền / ngày / MST đổi. */
  anomaly: boolean;
}

export interface VersionDiff {
  kinds: KindReconcile[];
  items: DiffItem[];
  added: number;
  removed: number;
  changed: number;
  /** Nhận xét chung cho cả hai bản (khoảng tháng khác nhau, cách lấy khác nhau…). */
  tips: string[];
}

/** Thông tin của một bản dùng khi so (để nêu lý do chung). */
export interface VersionMeta { label: string; fetchMode?: string; skipFetched?: boolean | null }

const text = (value: unknown) => (value === null || value === undefined ? '' : String(value).trim());
const num = (value: unknown) => {
  const number = Number(value);
  return value === null || value === undefined || value === '' || !Number.isFinite(number) ? 0 : number;
};
const money = (value: number) => Math.round(value).toLocaleString('vi-VN');
const kindOf = (invoice: SessionInvoice): Kind => (invoice.kind === 'sold' ? 'sold' : 'purchase');
/** Hóa đơn được ghi sổ: không phải đã hủy (6) / đã bị thay thế (4). */
export const isBooked = (invoice: SessionInvoice) => ![4, 6].includes(Number(invoice.status));
export const bookedAmount = (invoice: SessionInvoice | undefined) => (invoice && isBooked(invoice) ? num(invoice.totalAmount) : 0);
const label = (invoice: SessionInvoice) => `${text(invoice.khmshdon)}${text(invoice.khhdon)} số ${text(invoice.shdon)}`;
const monthKey = (invoice: SessionInvoice) => {
  const at = monthOf(text(invoice.issueDate));
  return at ? `${at.year}-${String(at.month).padStart(2, '0')}` : '';
};
const monthName = (key: string) => (key ? `tháng ${Number(key.slice(5))}/${key.slice(0, 4)}` : 'không rõ tháng');
const hasDetail = (invoice: SessionInvoice) => (Array.isArray(invoice.lines) && invoice.lines.length > 0) || !!invoice.detailFetched;

/** Dòng hàng rút gọn để so: tên + số lượng + đơn giá + thành tiền + thuế suất (bỏ dòng ghi chú). */
function linesOf(invoice: SessionInvoice): string[] {
  const lines = Array.isArray(invoice.lines) ? (invoice.lines as Record<string, unknown>[]) : [];
  return lines
    .filter((line) => !/ghi chú/i.test(text(line.nature)))
    .map((line) => [text(line.name).normalize('NFC').replace(/\s+/g, ' ').toLowerCase(), num(line.quantity), num(line.unitPrice), num(line.amount), text(line.vatRate)].join('|'));
}
const linesTotal = (invoice: SessionInvoice) => (Array.isArray(invoice.lines) ? (invoice.lines as Record<string, unknown>[]) : [])
  .filter((line) => !/ghi chú/i.test(text(line.nature)))
  .reduce((sum, line) => sum + num(line.amount), 0);
const sourceOf = (invoice: SessionInvoice, xml: XmlHashes) => (xml[sessionKey(invoice)] || invoice.hasXml ? 'XML' : hasDetail(invoice) ? 'màn xem chi tiết' : 'chỉ dòng danh sách cổng');

function partyOf(invoice: SessionInvoice) {
  return invoice.kind === 'sold'
    ? { partyTaxCode: text(invoice.buyerTaxCode), partyName: text(invoice.buyerName) }
    : { partyTaxCode: text(invoice.sellerTaxCode), partyName: text(invoice.sellerName) };
}

/** Tổng của một bản theo loại. */
export function totalsOf(invoices: SessionInvoice[]): Record<Kind, KindTotals> {
  const out: Record<Kind, KindTotals> = { purchase: { count: 0, booked: 0 }, sold: { count: 0, booked: 0 } };
  for (const invoice of invoices) {
    const totals = out[kindOf(invoice)];
    totals.count += 1;
    totals.booked += bookedAmount(invoice);
  }
  return out;
}

/** Tháng có hóa đơn + các kết quả kiểm tra đã gặp, theo loại (để đoán vì sao một bản thiếu hóa đơn). */
function coverage(invoices: SessionInvoice[]) {
  const months: Record<Kind, Set<string>> = { purchase: new Set(), sold: new Set() };
  const checks: Record<Kind, Set<string>> = { purchase: new Set(), sold: new Set() };
  for (const invoice of invoices) {
    months[kindOf(invoice)].add(monthKey(invoice));
    if (text(invoice.processResult)) checks[kindOf(invoice)].add(text(invoice.processResult));
  }
  return { months, checks };
}
const CHECK_NAMES: Record<string, string> = { 5: 'Đã cấp mã hóa đơn', 6: 'Cục Thuế đã nhận không mã', 8: 'máy tính tiền' };

/**
 * So bản cũ (a) với bản mới (b). Lệch tổng tiền ghi sổ của mỗi loại được chia đúng thành 4 phần (cộng lại bằng đúng mức lệch):
 * hóa đơn chỉ bản mới có, hóa đơn chỉ bản cũ có, hóa đơn đổi trạng thái ghi sổ (hủy / bị thay thế), hóa đơn đổi tiền.
 */
export function diffVersions(a: SessionInvoice[], aXml: XmlHashes, b: SessionInvoice[], bXml: XmlHashes, meta?: { before?: VersionMeta; after?: VersionMeta }): VersionDiff {
  const before = new Map(a.map((invoice) => [sessionKey(invoice), invoice]));
  const after = new Map(b.map((invoice) => [sessionKey(invoice), invoice]));
  const coverA = coverage(a);
  const coverB = coverage(b);
  // Trường đổi + lý do / cách ghi sổ: dùng lại đúng cách gộp phiên so bản cũ với bản cổng mới (cả nối hóa đơn thay thế / điều chỉnh).
  const merged = mergeWithChanges(a, b, new Date(0)).changes;
  const changesOf = new Map<string, InvoiceChange[]>();
  for (const change of merged) changesOf.set(change.invoiceKey, [...(changesOf.get(change.invoiceKey) || []), change]);

  const reconcile: Record<Kind, KindReconcile> = {
    purchase: { kind: 'purchase', countBefore: 0, countAfter: 0, bookedBefore: 0, bookedAfter: 0, delta: 0, fromAdded: 0, fromRemoved: 0, fromStatus: 0, fromAmount: 0 },
    sold: { kind: 'sold', countBefore: 0, countAfter: 0, bookedBefore: 0, bookedAfter: 0, delta: 0, fromAdded: 0, fromRemoved: 0, fromStatus: 0, fromAmount: 0 },
  };
  const items: DiffItem[] = [];
  const keys = new Set([...before.keys(), ...after.keys()]);
  for (const key of keys) {
    const old = before.get(key);
    const fresh = after.get(key);
    const invoice = (fresh || old)!;
    const kind = kindOf(invoice);
    const r = reconcile[kind];
    const bookedBefore = bookedAmount(old);
    const bookedAfter = bookedAmount(fresh);
    const delta = bookedAfter - bookedBefore;
    if (old) { r.countBefore += 1; r.bookedBefore += bookedBefore; }
    if (fresh) { r.countAfter += 1; r.bookedAfter += bookedAfter; }
    const base = { key, kind, khmshdon: text(invoice.khmshdon), khhdon: text(invoice.khhdon), shdon: text(invoice.shdon), issueDate: text(invoice.issueDate), ...partyOf(invoice), bookedBefore, bookedAfter, delta };

    if (!old && fresh) {
      r.fromAdded += delta;
      const month = monthKey(fresh);
      const check = text(fresh.processResult);
      const relation = relationOf(fresh);
      let reason: string;
      let how: string;
      if (!coverA.months[kind].has(month)) {
        reason = `Bản cũ chưa có hóa đơn ${kind === 'purchase' ? 'mua vào' : 'bán ra'} nào của ${monthName(month)} — lần lấy cũ chưa lấy tới tháng này (khoảng ngày khác).`;
        how = 'So khoảng ngày của hai lần lấy; muốn bản cũ đủ thì lấy lại tháng này.';
      } else if (kind === 'purchase' && check && coverA.checks.purchase.size && !coverA.checks.purchase.has(check)) {
        reason = `Hóa đơn thuộc loại kết quả kiểm tra "${CHECK_NAMES[check] || check}" mà bản cũ không có hóa đơn nào loại này — lần lấy cũ có thể chỉ lấy loại khác.`;
        how = 'Lấy mua vào với "Cả 3 loại" để không sót loại kết quả kiểm tra.';
      } else if (relation) {
        reason = `Hóa đơn ${relation.type === 1 ? 'thay thế' : 'điều chỉnh'} mới phát sinh (cho HĐ ${relation.khhdon} số ${relation.shdon}).`;
        how = 'Xem hóa đơn gốc: ghi sổ theo hướng dẫn thay thế / điều chỉnh.';
      } else {
        reason = 'Cổng có thêm hóa đơn này so với lần lấy cũ: người bán gửi / Cục Thuế cấp mã muộn, hoặc lần lấy cũ bị sót (dừng giữa chừng, lỗi tải).';
        how = `Tra cứu trên cổng hóa đơn ${label(fresh)}: xem ngày cấp mã / ngày Cục Thuế nhận có sau lần lấy cũ không; nếu không thì lần lấy cũ bị sót — xem lần đó có báo lỗi không.`;
      }
      items.push({ ...base, category: 'added', changes: [], reason, check: how, booking: isBooked(fresh) ? '' : 'Đã hủy / bị thay thế — không ghi sổ', anomaly: false });
      continue;
    }
    if (old && !fresh) {
      r.fromRemoved += delta;
      const month = monthKey(old);
      const reason = !coverB.months[kind].has(month)
        ? `Bản mới không còn hóa đơn ${kind === 'purchase' ? 'mua vào' : 'bán ra'} nào của ${monthName(month)} — tháng này đã bị bỏ hoặc bản mới là bản dùng lại / lấy khoảng ngày khác.`
        : 'Hóa đơn có ở bản cũ nhưng không còn ở bản mới (đã bỏ tháng rồi lấy lại thiếu, hoặc bản mới là bản dùng lại bản khác).';
      items.push({ ...base, category: 'removed', changes: [], reason, check: `Tra cứu hóa đơn ${label(old)} trên cổng: còn thì lấy lại tháng ${monthName(month).replace('tháng ', '')}; xem bản mới có bị dừng giữa chừng không.`, booking: '', anomaly: false });
      continue;
    }

    // Có ở cả hai bản: trường đổi (theo cách gộp phiên) + dòng hàng + XML.
    const found = changesOf.get(key) || [];
    const changes: DiffChange[] = found.map((change) => ({ label: change.fieldLabel, before: change.oldValue, after: change.newValue }));
    const reasons = found.map((change) => change.reason).filter(Boolean);
    const checks: string[] = [];
    const bookings = found.map((change) => change.booking).filter(Boolean);
    let anomaly = found.some((change) => change.anomaly);
    const srcBefore = sourceOf(old!, aXml);
    const srcAfter = sourceOf(fresh!, bXml);
    if (srcBefore !== srcAfter) {
      changes.push({ label: 'Nguồn dữ liệu', before: srcBefore, after: srcAfter });
      reasons.push(`Bản cũ lấy từ ${srcBefore}, bản mới từ ${srcAfter} — số liệu đọc từ hai nguồn có thể khác nhau.`);
      checks.push('Tin số liệu đọc từ XML (bản gốc có chữ ký); so lại với "Xem hóa đơn" trên cổng nếu còn nghi.');
    }
    const linesA = linesOf(old!);
    const linesB = linesOf(fresh!);
    if (linesA.length && linesB.length && linesA.join('\n') !== linesB.join('\n')) {
      changes.push({ label: 'Dòng hàng hóa', before: `${linesA.length} dòng, ${money(linesTotal(old!))}`, after: `${linesB.length} dòng, ${money(linesTotal(fresh!))}` });
      reasons.push('Dòng hàng hóa / dịch vụ của hai bản khác nhau.');
      checks.push('Mở "Xem" hóa đơn ở cả hai bản, so từng dòng (tên, số lượng, đơn giá, thành tiền, thuế suất) với XML / cổng.');
    }
    const hashA = aXml[key];
    const hashB = bXml[key];
    if (hashA && hashB && hashA !== hashB) {
      changes.push({ label: 'File XML', before: 'bản cũ', after: 'nội dung khác' });
      reasons.push('File XML tải về hai lần có nội dung khác nhau — hóa đơn đã cấp mã không sửa được, thường do cổng trả bản khác (ký lại, thêm thông tin) hoặc tải lỗi.');
      checks.push('Tải XML hai bản về so; kiểm tra chữ ký số và mã của cơ quan thuế.');
      anomaly = true;
    }
    if (!changes.length && !delta) continue;
    const statusMoved = isBooked(old!) !== isBooked(fresh!);
    if (delta && !statusMoved && !found.some((change) => change.field === 'totalAmount')) {
      // Tiền lệch mà cách gộp không ghi (một bản trống trường tiền) → vẫn nêu rõ.
      changes.push({ label: 'Tổng thanh toán', before: money(bookedBefore), after: money(bookedAfter) });
      reasons.push('Một trong hai bản không có tổng thanh toán (đọc thiếu) — số liệu bản đó chưa đủ.');
      checks.push(`Mở "Xem" hóa đơn ${label(fresh!)} để đọc lại tổng thanh toán; lấy lại hóa đơn nếu bản mới vẫn thiếu.`);
    }
    if (statusMoved) r.fromStatus += delta; else r.fromAmount += delta;
    if (statusMoved) checks.unshift(isBooked(fresh!) ? 'Hóa đơn được ghi sổ trở lại — xem trạng thái trên cổng.' : 'Hóa đơn đã hủy / bị thay thế nên không ghi sổ nữa — xem hóa đơn thay thế / lý do hủy trên cổng.');
    if (found.some((change) => change.anomaly)) checks.push(`Mở hóa đơn ${label(fresh!)} trên cổng ("Xem hóa đơn") và file XML, so tiền chưa thuế / thuế / tổng thanh toán; có hóa đơn điều chỉnh thì cộng cả phần điều chỉnh.`);
    if (!checks.length) checks.push(`Xem hóa đơn ${label(fresh!)} trên cổng để xác nhận giá trị mới.`);
    items.push({
      ...base, category: 'changed', changes,
      reason: [...new Set(reasons)].join(' ') || 'Có thay đổi giữa hai lần lấy.',
      check: [...new Set(checks)].join(' '),
      booking: [...new Set(bookings)].join('; '),
      anomaly,
    });
  }

  for (const r of Object.values(reconcile)) r.delta = r.bookedAfter - r.bookedBefore;
  // Lớn trước: lệch tiền nhiều nhất lên đầu, rồi bất thường, rồi theo ngày.
  items.sort((x, y) => Math.abs(y.delta) - Math.abs(x.delta) || Number(y.anomaly) - Number(x.anomaly) || x.issueDate.localeCompare(y.issueDate));

  const tips: string[] = [];
  for (const kind of ['purchase', 'sold'] as Kind[]) {
    const onlyA = [...coverA.months[kind]].filter((m) => m && !coverB.months[kind].has(m));
    const onlyB = [...coverB.months[kind]].filter((m) => m && !coverA.months[kind].has(m));
    const name = kind === 'purchase' ? 'mua vào' : 'bán ra';
    if (onlyB.length) tips.push(`Bản mới có ${name} của ${onlyB.sort().map(monthName).join(', ')} mà bản cũ không có — hai lần lấy khác khoảng ngày.`);
    if (onlyA.length) tips.push(`Bản cũ có ${name} của ${onlyA.sort().map(monthName).join(', ')} mà bản mới không có.`);
  }
  const modeText = (mode: string) => (mode === 'detail' ? '"chỉ xem chi tiết"' : mode === 'list' ? '"chỉ tải tổng hợp"' : '"tải XML"');
  const modeA = meta?.before?.fetchMode;
  const modeB = meta?.after?.fetchMode;
  if (modeA && modeB && modeA !== modeB) tips.push(`Hai lần lấy khác cách lấy: bản cũ ${modeText(modeA)}, bản mới ${modeText(modeB)} — số liệu từ XML đáng tin hơn.`);
  if (meta?.after?.skipFetched === true) tips.push('Lần lấy mới là "Chạy gộp phiên cũ": hóa đơn cũ chỉ cập nhật trạng thái / tiền theo danh sách cổng, dòng hàng và XML không lấy lại. Muốn đối chiếu kỹ thì bấm "Tải mới".');
  if (items.some((item) => item.anomaly)) tips.push('Có hóa đơn bất thường (đã cấp mã mà tiền / ngày / MST / XML đổi) — kiểm tra các dòng đánh dấu trước khi ghi sổ.');
  if (!items.length) tips.push('Hai bản giống nhau: cùng hóa đơn, cùng tiền, cùng trạng thái.');

  return {
    kinds: [reconcile.purchase, reconcile.sold].filter((r) => r.countBefore || r.countAfter),
    items,
    added: items.filter((item) => item.category === 'added').length,
    removed: items.filter((item) => item.category === 'removed').length,
    changed: items.filter((item) => item.category === 'changed').length,
    tips,
  };
}

/** Số liệu lưu kèm bản mới: tổng theo loại + khác bao nhiêu so với bản liền trước (nếu có). */
export function versionStats(invoices: SessionInvoice[], xml: XmlHashes, previous?: { invoices: SessionInvoice[]; xml: XmlHashes } | null): VersionStats {
  const totals = totalsOf(invoices);
  if (!previous) return { ...totals, previous: null };
  const diff = diffVersions(previous.invoices, previous.xml, invoices, xml);
  const delta = { purchase: 0, sold: 0 };
  for (const r of diff.kinds) delta[r.kind] = r.delta;
  return { ...totals, previous: { added: diff.added, removed: diff.removed, changed: diff.changed, delta } };
}
