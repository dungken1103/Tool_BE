// Logic thuần của phiên hóa đơn (bản build trong dist/). Chạy: npm test (dev server / npm run build cập nhật dist trước).
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';

const require = createRequire(import.meta.url);
const logic = require('../dist/invoice/invoice-sessions/invoice-session.logic.js');
const { sessionKey, mergeInvoices, countByMonth, dropMonth, cleanupDue, vietnamDate, clampKeepDays, DEFAULT_KEEP_DAYS } = logic;

const inv = (shdon, issueDate, extra = {}) => ({ kind: 'purchase', sellerTaxCode: '0101', khmshdon: '1', khhdon: 'C26TAA', shdon, issueDate, ...extra });

test('sessionKey bỏ số 0 đầu, phân biệt mua / bán', () => {
  assert.equal(sessionKey(inv('00012', '01/01/2026')), sessionKey(inv('12', '01/01/2026')));
  assert.notEqual(sessionKey(inv('12', '01/01/2026')), sessionKey(inv('12', '01/01/2026', { kind: 'sold' })));
  assert.equal(sessionKey(inv('12', '01/01/2026', { khhdon: 'c26taa' })), sessionKey(inv('12', '01/01/2026')));
});

test('mergeInvoices: bản mới thay bản cũ tại vị trí cũ, hóa đơn mới thêm cuối', () => {
  const a1 = inv('1', '01/01/2026', { v: 'a1' });
  const b1 = inv('2', '01/01/2026', { v: 'b1' });
  const b2 = inv('2', '01/01/2026', { v: 'b2' });
  const c1 = inv('3', '01/02/2026', { v: 'c1' });
  assert.deepEqual(mergeInvoices([a1, b1], [b2, c1]).map((x) => x.v), ['a1', 'b2', 'c1']);
});

test('countByMonth đếm theo năm đã chọn, hóa đơn năm khác đếm riêng', () => {
  const result = countByMonth([inv('1', '05/01/2026'), inv('2', '28/02/2026'), inv('3', '31/12/2025')], 2026);
  assert.equal(result.months.length, 12);
  assert.equal(result.months[0], 1);
  assert.equal(result.months[1], 1);
  assert.equal(result.otherYears, 1);
});

test('dropMonth bỏ đúng tháng của năm đã chọn', () => {
  const list = [inv('1', '05/01/2026'), inv('2', '28/02/2026'), inv('3', '31/12/2025'), inv('4', '02/02/2025')];
  assert.deepEqual(dropMonth(list, 2026, 2).map((x) => x.shdon), ['1', '3', '4']);
});

test('cleanupDue theo giờ Việt Nam, khung 11–12 giờ trưa và dọn bù', () => {
  assert.equal(cleanupDue(new Date('2026-12-05T03:30:00Z'), null), false); // 10:30 VN
  assert.equal(cleanupDue(new Date('2026-12-05T04:10:00Z'), null), true); // 11:10 VN
  assert.equal(cleanupDue(new Date('2026-12-05T06:00:00Z'), '2026-12-05'), false); // đã dọn hôm nay
  assert.equal(cleanupDue(new Date('2026-12-05T06:00:00Z'), '2026-12-04'), true); // 13:00 VN, dọn bù
  assert.equal(vietnamDate(new Date('2026-12-04T17:30:00Z')), '2026-12-05');
});

test('clampKeepDays: 1–365, mặc định 5', () => {
  assert.equal(DEFAULT_KEEP_DAYS, 5);
  assert.equal(clampKeepDays('abc'), 5);
  assert.equal(clampKeepDays(undefined), 5);
  assert.equal(clampKeepDays(0), 1);
  assert.equal(clampKeepDays(999), 365);
  assert.equal(clampKeepDays(7.6), 7);
  assert.equal(clampKeepDays('12'), 12);
});

test('gộp phiên: bản đã xem chi tiết (không dòng hàng) thay bản chỉ có dòng danh sách', async () => {
  const { mergeWithChanges } = await import('../dist/invoice/invoice-sessions/invoice-session.logic.js').then((m) => m.default || m);
  const base = { kind: 'purchase', sellerTaxCode: '0101', khmshdon: '1', khhdon: 'K26TNA', shdon: '101', issueDate: '01/01/2026', lines: [] };
  const { invoices } = mergeWithChanges([{ ...base, detailError: 'Chưa có file XML' }], [{ ...base, detailFetched: true, detailError: 'Không có XML — chi tiết lấy từ màn xem hóa đơn', extra: { sellerAddress: 'X' } }]);
  assert.equal(invoices.length, 1);
  assert.equal(invoices[0].detailFetched, true);
  assert.equal(invoices[0].extra.sellerAddress, 'X');
});
