// Gộp hóa đơn vào phiên + lịch sử thay đổi giữa các lần đồng bộ (logic thuần, bản build trong dist/). Chạy: npm test.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';

const require = createRequire(import.meta.url);
const { mergeWithChanges, mergeInvoices, relationOf } = require('../dist/invoice/invoice-sessions/invoice-session.logic.js');

const NOW = new Date('2026-12-17T03:00:00Z');
/** Hóa đơn mua vào đã có trong phiên: có XML, có dòng hàng, đủ tiền. */
const inv = (shdon, extra = {}) => ({
  kind: 'purchase', sellerTaxCode: '0101', sellerName: 'Công ty A', buyerTaxCode: '0202', buyerName: 'Công ty B',
  khmshdon: '1', khhdon: 'C26TAA', shdon, issueDate: '05/01/2026',
  amountBeforeTax: 1000000, vatAmount: 80000, totalAmount: 1080000, status: 1, processResult: 5,
  lines: [], ...extra,
});
const withXml = (shdon, extra = {}) => inv(shdon, {
  hasXml: true, lines: [{ name: 'Hàng hóa X', amount: 1000000 }], extra: { lookupCode: 'ABC', xmlNote: 'ghi chú XML' }, ...extra,
});
/** Dòng danh sách cổng gửi kèm (hóa đơn bị bỏ qua vì phiên đã có XML). */
const listRow = (shdon, extra = {}) => ({ ...inv(shdon, extra), listOnly: true });
/** Hóa đơn thay thế / điều chỉnh (đọc từ XML) trỏ về hóa đơn gốc. */
const related = (shdon, type, target, extra = {}) => withXml(shdon, {
  issueDate: '20/02/2026', status: type === 1 ? 2 : 3,
  extra: { relationType: type, relatedKhmshdon: '1', relatedKhhdon: 'C26TAA', relatedShdon: target, relatedDate: '05/01/2026', relatedNote: 'sai đơn giá' },
  ...extra,
});

test('đổi trạng thái sang bị thay thế, có hóa đơn thay thế trong phiên → lý do nêu HĐ mới, chỉ ghi sổ HĐ mới', () => {
  const session = [withXml('1'), related('9', 1, '1')];
  const { invoices, changes } = mergeWithChanges(session, [listRow('1', { status: 4 })], NOW);
  assert.equal(invoices[0].status, 4);
  assert.equal(changes.length, 1);
  const change = changes[0];
  assert.equal(change.field, 'status');
  assert.equal(change.oldValue, 'Hóa đơn mới');
  assert.equal(change.newValue, 'Hóa đơn đã bị thay thế');
  assert.match(change.reason, /^Thay thế bởi HĐ 1C26TAA số 9 ngày 20\/02\/2026\. Ghi chú: sai đơn giá$/);
  assert.equal(change.related, '1C26TAA số 9 ngày 20/02/2026');
  assert.match(change.booking, /Chỉ ghi sổ HĐ thay thế .*bỏ hóa đơn này/);
  assert.equal(change.anomaly, false);
  assert.equal(change.detectedAt, NOW.toISOString());
  assert.equal(change.partyTaxCode, '0101'); // mua vào → người bán
  assert.equal(change.invoiceKey, 'purchase|0101|1C26TAA|1');
});

test('đổi trạng thái sang bị thay thế, CHƯA có hóa đơn mới trong phiên', () => {
  const { changes } = mergeWithChanges([withXml('1')], [listRow('1', { status: 4 })], NOW);
  assert.equal(changes.length, 1);
  assert.equal(changes[0].reason, 'Cổng ghi bị thay thế, chưa có hóa đơn mới trong phiên');
  assert.equal(changes[0].related, '');
});

test('hóa đơn thay thế mới về → ghi một bản trên hóa đơn gốc nối hai hóa đơn', () => {
  const { invoices, changes } = mergeWithChanges([withXml('1'), withXml('2')], [related('9', 1, '1')], NOW);
  assert.equal(invoices.length, 3);
  assert.equal(changes.length, 1);
  assert.equal(changes[0].invoiceKey, 'purchase|0101|1C26TAA|1');
  assert.equal(changes[0].field, 'replacedBy');
  assert.equal(changes[0].related, '1C26TAA số 9 ngày 20/02/2026');
  assert.match(changes[0].reason, /Có HĐ thay thế 1C26TAA số 9/);
  assert.match(changes[0].booking, /Chỉ ghi sổ HĐ thay thế/);
});

test('cùng một lượt: gốc đổi sang bị thay thế + HĐ thay thế mới về → chỉ một bản (lý do đã nêu HĐ mới)', () => {
  const { changes } = mergeWithChanges([withXml('1')], [listRow('1', { status: 4 }), related('9', 1, '1')], NOW);
  assert.equal(changes.length, 1);
  assert.equal(changes[0].field, 'status');
  assert.match(changes[0].reason, /^Thay thế bởi HĐ 1C26TAA số 9/);
});

test('điều chỉnh giảm: bản nối kèm giá trị sau điều chỉnh = gốc + phần điều chỉnh (số âm)', () => {
  const adjust = related('10', 2, '1', { amountBeforeTax: -100000, vatAmount: -8000, totalAmount: -108000 });
  const { changes } = mergeWithChanges([withXml('1')], [adjust], NOW);
  assert.equal(changes.length, 1);
  const change = changes[0];
  assert.equal(change.field, 'adjustedBy');
  assert.deepEqual(change.adjusted, { amountBeforeTax: 900000, vatAmount: 72000, totalAmount: 972000 });
  assert.equal(change.difference, -108000);
  assert.equal(change.newValue, (972000).toLocaleString('vi-VN'));
  assert.match(change.booking, /Ghi sổ cả hóa đơn này và HĐ điều chỉnh/);
  assert.doesNotMatch(change.reason, /kiểm tra lại dấu/);
});

test('điều chỉnh: ghi chú "giảm" mà số tiền dương → cảnh báo kiểm tra dấu', () => {
  const adjust = related('10', 2, '1', { totalAmount: 108000 });
  adjust.extra.relatedNote = 'Điều chỉnh giảm đơn giá';
  const { changes } = mergeWithChanges([withXml('1')], [adjust], NOW);
  assert.match(changes[0].reason, /kiểm tra lại dấu/);
});

test('đổi sang bị điều chỉnh, HĐ điều chỉnh đã có trong phiên → lý do kèm giá trị sau điều chỉnh', () => {
  const adjust = related('10', 2, '1', { amountBeforeTax: 200000, vatAmount: 16000, totalAmount: 216000 });
  const { changes } = mergeWithChanges([withXml('1'), adjust], [listRow('1', { status: 5 })], NOW);
  assert.equal(changes.length, 1);
  assert.match(changes[0].reason, /^Điều chỉnh bởi HĐ 1C26TAA số 10/);
  assert.match(changes[0].reason, new RegExp(`tổng thanh toán ${(1296000).toLocaleString('vi-VN')}`));
  assert.match(changes[0].booking, /Ghi sổ cả hóa đơn này/);
});

test('hủy: lý do và cách ghi sổ', () => {
  const { invoices, changes } = mergeWithChanges([withXml('1')], [listRow('1', { status: 6 })], NOW);
  assert.equal(invoices[0].status, 6);
  assert.equal(changes.length, 1);
  assert.equal(changes[0].reason, 'Cổng ghi đã hủy, không ghi sổ hóa đơn này');
  assert.match(changes[0].booking, /không ghi sổ/i);
});

test('đổi kết quả kiểm tra (ttxly)', () => {
  const { invoices, changes } = mergeWithChanges([withXml('1', { processResult: 6 })], [listRow('1', { processResult: 5 })], NOW);
  assert.equal(invoices[0].processResult, 5);
  assert.equal(changes.length, 1);
  assert.equal(changes[0].field, 'processResult');
  assert.equal(changes[0].reason, 'Cục Thuế cập nhật kết quả kiểm tra');
  assert.equal(changes[0].oldValue, 'Cục Thuế đã nhận không mã');
  assert.equal(changes[0].newValue, 'Đã cấp mã hóa đơn');
});

test('tiền đổi mà số hóa đơn giữ nguyên → bất thường, có chênh lệch', () => {
  const { invoices, changes } = mergeWithChanges([withXml('1')], [listRow('1', { totalAmount: 1180000 })], NOW);
  assert.equal(invoices[0].totalAmount, 1180000);
  assert.equal(changes.length, 1);
  assert.equal(changes[0].field, 'totalAmount');
  assert.equal(changes[0].anomaly, true);
  assert.equal(changes[0].difference, 100000);
  assert.equal(changes[0].reason, 'Bất thường: hóa đơn đã cấp không sửa được, cần kiểm tra');
});

test('ngày lập đổi cùng số → bất thường', () => {
  const { changes } = mergeWithChanges([withXml('1')], [listRow('1', { issueDate: '06/01/2026' })], NOW);
  assert.equal(changes.length, 1);
  assert.equal(changes[0].field, 'issueDate');
  assert.equal(changes[0].anomaly, true);
  assert.equal(changes[0].difference, null);
});

test('dòng listOnly không xóa chi tiết XML (dòng hàng, extra, hasXml)', () => {
  const old = withXml('1');
  const { invoices } = mergeWithChanges([old], [listRow('1', { status: 4, lines: [], extra: undefined })], NOW);
  assert.equal(invoices[0].hasXml, true);
  assert.deepEqual(invoices[0].lines, old.lines);
  assert.deepEqual(invoices[0].extra, old.extra);
  assert.equal(invoices[0].listOnly, undefined); // cờ không lưu vào phiên
});

test('bản đầy đủ mà không có XML không đè bản có XML (lỗi cũ)', () => {
  const old = withXml('1');
  const noXml = inv('1', { detailError: 'Chưa có file XML', lines: [], processResult: 6 });
  const { invoices, changes } = mergeWithChanges([old], [noXml], NOW);
  assert.equal(invoices[0].hasXml, true);
  assert.deepEqual(invoices[0].lines, old.lines);
  assert.equal(invoices[0].detailError, undefined);
  assert.equal(invoices[0].processResult, 6); // trường so sánh vẫn cập nhật theo cổng
  assert.equal(changes.length, 1);
});

test('bản mới có XML thì thay hẳn bản cũ (như trước)', () => {
  const fresh = withXml('1', { lines: [{ name: 'Hàng mới', amount: 1 }] });
  const { invoices, changes } = mergeWithChanges([inv('1', { detailError: 'Chưa có file XML' })], [fresh], NOW);
  assert.deepEqual(invoices[0].lines, fresh.lines);
  assert.equal(invoices[0].detailError, undefined);
  assert.equal(changes.length, 0);
});

test('listOnly mà phiên không có → bỏ, không thêm như hóa đơn mới', () => {
  const { invoices, changes } = mergeWithChanges([withXml('1')], [listRow('77', { status: 4 })], NOW);
  assert.equal(invoices.length, 1);
  assert.equal(changes.length, 0);
});

test('không đổi gì → không ghi lịch sử', () => {
  const { invoices, changes } = mergeWithChanges([withXml('1')], [listRow('1'), listRow('1', { buyerName: '  công ty   b ' })], NOW);
  assert.equal(changes.length, 0);
  assert.equal(invoices.length, 1);
});

test('phiên trống lần đầu → thêm hết, không có lịch sử (kể cả HĐ thay thế cùng lượt với gốc)', () => {
  const { invoices, changes } = mergeWithChanges([], [withXml('1', { status: 4 }), related('9', 1, '1')], NOW);
  assert.equal(invoices.length, 2);
  assert.equal(changes.length, 0);
});

test('bản mới để trống trường → giữ giá trị cũ, không ghi thay đổi', () => {
  const { invoices, changes } = mergeWithChanges([withXml('1')], [listRow('1', { totalAmount: null, buyerName: '' })], NOW);
  assert.equal(invoices[0].totalAmount, 1080000);
  assert.equal(invoices[0].buyerName, 'Công ty B');
  assert.equal(changes.length, 0);
});

test('bản mới có XML thay hẳn bản cũ nhưng để trống trường → giữ giá trị cũ, không ghi lịch sử', () => {
  const fresh = withXml('1', { buyerName: '', totalAmount: null, lines: [{ name: 'Hàng mới', amount: 1 }] });
  const { invoices, changes } = mergeWithChanges([withXml('1')], [fresh], NOW);
  assert.deepEqual(invoices[0].lines, fresh.lines); // đã thay hẳn
  assert.equal(invoices[0].buyerName, 'Công ty B');
  assert.equal(invoices[0].totalAmount, 1080000);
  assert.equal(changes.length, 0);
});

test('đổi trạng thái thì bỏ nhãn nguyên văn cũ (statusText) không còn đúng', () => {
  const { invoices } = mergeWithChanges([withXml('1', { statusText: 'Hóa đơn mới' })], [listRow('1', { status: 6 })], NOW);
  assert.equal(invoices[0].statusText, undefined);
});

test('XML lẻ (không có dòng danh sách cổng) không đổi trạng thái / kết quả kiểm tra của cổng', () => {
  const { invoices, changes } = mergeWithChanges([withXml('1', { status: 4, processResult: 6 })], [withXml('1', { status: 1, processResult: 5, fromXmlOnly: true })], NOW);
  assert.equal(invoices[0].status, 4);
  assert.equal(invoices[0].processResult, 6);
  assert.equal(changes.length, 0);
});

test('relationOf đọc được chuỗi relatedRef của phiên cũ', () => {
  const relation = relationOf(inv('9', { status: 2, extra: { relatedRef: '1/C26TAA/0001 ngày 05/01/2026 (thay thế)' } }));
  assert.deepEqual(relation, { type: 1, khmshdon: '1', khhdon: 'C26TAA', shdon: '1', date: '05/01/2026', note: '' });
  assert.equal(relationOf(inv('9')), null);
});

test('mergeInvoices vẫn giữ hành vi cũ cho hóa đơn không XML', () => {
  const merged = mergeInvoices([inv('1', { v: 'a' })], [inv('1', { v: 'b' }), inv('2')]);
  assert.deepEqual(merged.map((x) => x.v ?? x.shdon), ['b', '2']);
});
