// Lịch sử thay đổi hóa đơn trên PostgreSQL thật: mọi thứ trong transaction rồi ROLLBACK (không để lại dữ liệu).
// Không có backend/.env / DATABASE_URL thì bỏ qua.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { createRequire } from 'node:module';
import { fileURLToPath } from 'node:url';

const require = createRequire(import.meta.url);
const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const envFile = path.join(root, '.env');
const url = fs.existsSync(envFile)
  ? (/^DATABASE_URL=(.*)$/m.exec(fs.readFileSync(envFile, 'utf8'))?.[1] || '').trim().replace(/^"|"$/g, '')
  : '';
const sql = require('../dist/invoice/invoice-sessions/invoice-sessions.sql.js');

const COMPANY = 'test-company-changes'; // không phải công ty thật
const inv = (shdon, issueDate, extra = {}) => ({
  kind: 'purchase', sellerTaxCode: '0101', sellerName: 'A', buyerTaxCode: '0202', buyerName: 'B', khmshdon: '1', khhdon: 'C26TAA', shdon, issueDate,
  totalAmount: 100, status: 1, processResult: 5, lines: [{ name: 'X' }], hasXml: true, ...extra,
});

async function inRollback(fn) {
  const { Client } = require('pg');
  const client = new Client({ connectionString: url });
  await client.connect();
  try {
    await client.query('BEGIN');
    await sql.ensureTables(client);
    await fn(client);
  } finally {
    await client.query('ROLLBACK');
    await client.end();
  }
}

test('gộp lần hai có đổi trạng thái → lưu lịch sử, mở phiên trả kèm; dòng listOnly không xóa XML / dòng hàng', { skip: !url && 'không có DATABASE_URL' }, () => inRollback(async (client) => {
  const key = 'purchase|0101|1C26TAA|1';
  await sql.appendToSession(client, -981, COMPANY, 2026, [inv('1', '05/01/2026'), inv('2', '03/02/2026')], new Map([[key, Buffer.from('<x/>')]]));
  let loaded = await sql.loadSession(client, COMPANY, 2026);
  assert.equal(loaded.changes.length, 0); // lần đầu: không có lịch sử
  await sql.appendToSession(client, -981, COMPANY, 2026, [{ ...inv('1', '05/01/2026', { status: 6, lines: [], hasXml: undefined }), listOnly: true }], new Map());
  loaded = await sql.loadSession(client, COMPANY, 2026);
  assert.equal(loaded.changes.length, 1);
  assert.equal(loaded.changes[0].invoiceKey, key);
  assert.equal(loaded.changes[0].reason, 'Cổng ghi đã hủy, không ghi sổ hóa đơn này');
  assert.ok(loaded.changes[0].id);
  assert.equal(loaded.invoices[0].status, 6);
  assert.deepEqual(loaded.invoices[0].lines, [{ name: 'X' }]);
  assert.equal(loaded.xml.get(key)?.toString(), '<x/>');
  const keys = await sql.sessionXmlKeys(client, COMPANY, 2026);
  assert.deepEqual(keys.purchase, ['0101|C26TAA|1']);
}));

test('bỏ tháng xóa lịch sử của hóa đơn bị bỏ; xóa phiên xóa hết lịch sử', { skip: !url && 'không có DATABASE_URL' }, () => inRollback(async (client) => {
  const saved = await sql.appendToSession(client, -982, COMPANY, 2026, [inv('1', '05/01/2026'), inv('2', '03/02/2026')], new Map());
  await sql.appendToSession(client, -982, COMPANY, 2026, [inv('1', '05/01/2026', { processResult: 6 }), inv('2', '03/02/2026', { totalAmount: 200 })], new Map());
  let loaded = await sql.loadSession(client, COMPANY, 2026);
  assert.equal(loaded.changes.length, 2);
  await sql.removeMonth(client, saved.id, 2026, 1);
  loaded = await sql.loadSession(client, COMPANY, 2026);
  assert.deepEqual(loaded.changes.map((c) => c.shdon), ['2']);
  assert.equal(loaded.changes[0].anomaly, true);
  assert.equal(await sql.deleteSession(client, saved.id), true);
  const { rows } = await client.query('SELECT count(*)::int AS n FROM invoice_session_changes WHERE session_id = $1', [saved.id]);
  assert.equal(rows[0].n, 0);
}));
