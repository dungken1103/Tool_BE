// Dòng chỉ-danh-sách (listOnly) khi đọc file đồng bộ: TaxPortalService.importFiles + rawJob (bản build dist/, không cần CSDL).
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';

const require = createRequire(import.meta.url);
require('reflect-metadata');
const { TaxPortalService } = require('../dist/invoice/taxportal/taxportal.service.js');

/** Dòng danh sách cổng (tên trường như cổng trả). */
const row = (shdon, extra = {}) => ({
  nbmst: '0101', nbten: 'A', nmmst: '0202', nmten: 'B', khmshdon: 1, khhdon: 'C26TAA', shdon, tdlap: '2026-01-05T00:00:00Z',
  tgtcthue: 100, tgtthue: 8, tgtttbso: 108, tthai: 1, ttxly: 5, ...extra,
});
/** File .json web gửi lên /tax-portal/import (giống InvoicePortalPage.postLists / RunnerPanel.send). */
const file = (items) => ({ name: 'dong_bo_purchase.json', kind: 'purchase', buffer: Buffer.from(JSON.stringify({ source: 'so-sach-extension', items })) });

test('lần lấy mới (có phiên): dòng listOnly để riêng, không vào invoices, không báo lỗi; rawJob trả listOnly', async () => {
  const service = new TaxPortalService({});
  const view = await service.importFiles(1, [file([
    { kind: 'purchase', row: row(2) },
    { kind: 'purchase', row: row(1, { tthai: 4 }), listOnly: true },
  ])]);
  assert.deepEqual(view.errors, []);
  assert.deepEqual(view.invoices.map((i) => i.shdon), ['2']); // bảng không hiện dòng listOnly như hóa đơn mới
  const raw = service.rawJob(1, view.id);
  assert.equal(raw.invoices.length, 1);
  assert.equal(raw.listOnly?.length, 1);
  assert.equal(raw.listOnly[0].shdon, '1');
  assert.equal(raw.listOnly[0].status, 4);
  assert.equal(raw.listOnly[0].kind, 'purchase');
});

test('chỉ có dòng listOnly: không báo "Không tìm thấy hóa đơn nào"', async () => {
  const service = new TaxPortalService({});
  const view = await service.importFiles(1, [file([{ kind: 'purchase', row: row(1, { tthai: 6 }), listOnly: true }])]);
  assert.deepEqual(view.errors, []);
  assert.equal(service.rawJob(1, view.id).listOnly.length, 1);
});

test('nối vào lần lấy đang có (không phiên): listOnly cập nhật trạng thái hóa đơn cũ, giữ XML / dòng hàng, bỏ dòng lạ', async () => {
  const service = new TaxPortalService({});
  const first = await service.importFiles(1, [file([{ kind: 'purchase', row: row(1), detail: { hdhhdvu: [{ ten: 'Hàng X', thtien: 100 }] } }])]);
  const base = service.rawJob(1, first.id);
  base.xml.set('0101_1C26TAA_1', Buffer.from('<x/>'));
  base.invoices[0].hasXml = true;
  const second = await service.importFiles(1, [file([
    { kind: 'purchase', row: row(1, { tthai: 6 }), listOnly: true },
    { kind: 'purchase', row: row(99), listOnly: true },
  ])], first.id);
  const raw = service.rawJob(1, second.id);
  assert.equal(raw.invoices.length, 1);
  assert.equal(raw.invoices[0].status, 6);
  assert.equal(raw.invoices[0].lines[0].name, 'Hàng X');
  assert.equal(raw.xml.get('0101_1C26TAA_1').toString(), '<x/>');
  assert.equal(raw.listOnly, undefined); // đã gộp thẳng vào lần lấy, không để riêng
});

test('chi tiết lấy ở màn "Xem hóa đơn" KHÔNG có dòng hàng (vd phí ngân hàng): vẫn là đã có chi tiết, không báo "Chưa có file XML"', async () => {
  const service = new TaxPortalService({});
  const view = await service.importFiles(1, [file([
    { kind: 'purchase', row: row(1), detail: { nbdchi: 'Số 1 Hà Nội', htttoan: 'Chuyển khoản', hdhhdvu: [] } },
    { kind: 'purchase', row: row(2) }, // không lấy được chi tiết
  ])]);
  const raw = service.rawJob(1, view.id);
  const [withDetail, bare] = ['1', '2'].map((n) => raw.invoices.find((i) => i.shdon === n));
  assert.equal(withDetail.detailFetched, true);
  assert.equal(withDetail.lines.length, 0);
  assert.equal(withDetail.extra.sellerAddress, 'Số 1 Hà Nội');
  assert.equal(withDetail.extra.paymentMethod, 'Chuyển khoản');
  assert.equal(withDetail.detailError, 'Không có XML — chi tiết lấy từ màn xem hóa đơn');
  assert.equal(bare.detailFetched, undefined);
  assert.equal(bare.detailError, 'Chưa có file XML');
});
