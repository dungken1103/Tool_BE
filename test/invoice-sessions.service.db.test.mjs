// InvoiceSessionsService trên PostgreSQL dev (backend/.env): đường web append và đường máy chủ chạy (saveJobToSession)
// phải mang dòng listOnly vào phiên. Mọi thứ trong MỘT transaction rồi ROLLBACK; transaction bên trong service được
// đổi thành SAVEPOINT nên COMMIT của service không lọt ra ngoài. Không có DATABASE_URL thì bỏ qua.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { createRequire } from 'node:module';
import { fileURLToPath } from 'node:url';

const require = createRequire(import.meta.url);
require('reflect-metadata');
const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const envFile = path.join(root, '.env');
const url = fs.existsSync(envFile)
  ? (/^DATABASE_URL=(.*)$/m.exec(fs.readFileSync(envFile, 'utf8'))?.[1] || '').trim().replace(/^"|"$/g, '')
  : '';
const sql = require('../dist/invoice/invoice-sessions/invoice-sessions.sql.js');
const { InvoiceSessionsService } = require('../dist/invoice/invoice-sessions/invoice-sessions.service.js');
const { TaxPortalService } = require('../dist/invoice/taxportal/taxportal.service.js');

const COMPANY = 'test-company-service'; // không phải công ty thật
const USER = { id: -971, role: 'admin' };
const row = (shdon, extra = {}) => ({
  nbmst: '0101', nbten: 'A', nmmst: '0202', nmten: 'B', khmshdon: 1, khhdon: 'C26TAA', shdon, tdlap: '2026-01-05T00:00:00Z',
  tgtcthue: 100, tgtthue: 8, tgtttbso: 108, tthai: 1, ttxly: 5, ...extra,
});
const file = (items) => ({ name: 'dong_bo_purchase.json', kind: 'purchase', buffer: Buffer.from(JSON.stringify({ source: 'so-sach-extension', items })) });

/** Pool giả bọc một client đang trong transaction: BEGIN/COMMIT/ROLLBACK của service → SAVEPOINT. */
function fakePool(client) {
  const map = { BEGIN: 'SAVEPOINT svc', COMMIT: 'RELEASE SAVEPOINT svc', ROLLBACK: 'ROLLBACK TO SAVEPOINT svc' };
  const wrapped = { query: (text, params) => client.query(map[text] || text, params), release: () => undefined };
  return { query: wrapped.query, connect: async () => wrapped };
}

async function inRollback(fn) {
  const { Client } = require('pg');
  const client = new Client({ connectionString: url });
  await client.connect();
  try {
    await client.query('BEGIN');
    await sql.ensureTables(client);
    const portal = new TaxPortalService({});
    const service = new InvoiceSessionsService({ pool: fakePool(client) }, portal, { companyIdsFor: async () => null }, { record: async () => undefined });
    await fn({ client, portal, service });
  } finally {
    await client.query('ROLLBACK');
    await client.end();
  }
}

test('web append: dòng listOnly cập nhật trạng thái, ghi lịch sử, giữ dòng hàng; mở phiên trả kèm lịch sử', { skip: !url && 'không có DATABASE_URL' }, () => inRollback(async ({ portal, service }) => {
  const first = await portal.importFiles(USER.id, [file([{ kind: 'purchase', row: row(1), detail: { hdhhdvu: [{ ten: 'Hàng X', thtien: 100 }] } }])]);
  const opened = await service.append(USER, COMPANY, 2026, first.id);
  assert.equal(opened.changes.length, 0); // lần đầu: không có lịch sử
  const second = await portal.importFiles(USER.id, [file([{ kind: 'purchase', row: row(1, { tthai: 4 }), listOnly: true }])]);
  const result = await service.append(USER, COMPANY, 2026, second.id);
  assert.equal(result.session.invoiceCount, 1);
  assert.equal(result.job.invoices[0].status, 4);
  assert.equal(result.job.invoices[0].lines[0].name, 'Hàng X');
  assert.equal(result.changes.length, 1);
  assert.equal(result.changes[0].field, 'status');
  assert.equal(result.changes[0].reason, 'Cổng ghi bị thay thế, chưa có hóa đơn mới trong phiên');
  const reopened = await service.open(USER, COMPANY, 2026);
  assert.equal(reopened.changes.length, 1);
}));

test('web append: listOnly mà phiên không có → không thêm hóa đơn', { skip: !url && 'không có DATABASE_URL' }, () => inRollback(async ({ portal, service }) => {
  const first = await portal.importFiles(USER.id, [file([{ kind: 'purchase', row: row(1) }])]);
  await service.append(USER, COMPANY, 2026, first.id);
  const second = await portal.importFiles(USER.id, [file([{ kind: 'purchase', row: row(77, { tthai: 6 }), listOnly: true }])]);
  const result = await service.append(USER, COMPANY, 2026, second.id);
  assert.equal(result.session.invoiceCount, 1);
  assert.equal(result.changes.length, 0);
}));

test('máy chủ chạy (saveJobToSession): lượt chỉ có dòng listOnly vẫn được lưu và ghi lịch sử', { skip: !url && 'không có DATABASE_URL' }, () => inRollback(async ({ portal, service }) => {
  const first = await portal.importFiles(USER.id, [file([{ kind: 'purchase', row: row(1, { ttxly: 6 }) }])]);
  await service.saveJobToSession({ ...portal.rawJob(USER.id, first.id), ownerId: USER.id, companyId: COMPANY, year: 2026 });
  const second = await portal.importFiles(USER.id, [file([{ kind: 'purchase', row: row(1, { ttxly: 5 }), listOnly: true }])]);
  const job = portal.rawJob(USER.id, second.id);
  assert.equal(job.invoices.length, 0);
  await service.saveJobToSession({ ...job, ownerId: USER.id, companyId: COMPANY, year: 2026 });
  const opened = await service.open(USER, COMPANY, 2026);
  assert.equal(opened.job.invoices[0].processResult, 5);
  assert.equal(opened.changes.length, 1);
  assert.equal(opened.changes[0].reason, 'Cục Thuế cập nhật kết quả kiểm tra');
}));
