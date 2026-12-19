// Lưu phiên hóa đơn trên PostgreSQL thật, mọi thay đổi nằm trong transaction rồi ROLLBACK (không để lại dữ liệu).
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

const inv = (shdon, issueDate, extra = {}) => ({ kind: 'purchase', sellerTaxCode: '0101', khmshdon: '1', khhdon: 'C26TAA', shdon, issueDate, ...extra });

/** Chạy trong một transaction rồi hoàn tác. */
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

test('gộp hai lượt: trùng khóa giữ bản mới, XML cũ không bị ghi đè bằng rỗng', { skip: !url && 'không có DATABASE_URL' }, () => inRollback(async (client) => {
  const owner = -991; // tài khoản không tồn tại → không đụng phiên thật
  const first = await sql.appendToSession(client, owner, 'test-company', 2026, [inv('1', '05/01/2026', { v: 'cũ' }), inv('2', '06/01/2026')],
    new Map([[ 'purchase|0101|1C26TAA|1', Buffer.from('<xml cu/>') ]]));
  assert.equal(first.invoices.length, 2);
  const second = await sql.appendToSession(client, owner, 'test-company', 2026, [inv('001', '05/01/2026', { v: 'mới' }), inv('3', '03/02/2026')], new Map());
  assert.equal(second.id, first.id);
  assert.equal(second.invoices.length, 3);
  assert.equal(second.invoices[0].v, 'mới');
  // Phiên dùng chung theo (công ty, năm): loadSession không còn tham số người dùng.
  const loaded = await sql.loadSession(client, 'test-company', 2026);
  assert.equal(loaded.xml.get('purchase|0101|1C26TAA|1')?.toString(), '<xml cu/>');
  assert.equal(loaded.invoices.length, 3);
}));

test('bỏ tháng xóa cả XML của hóa đơn bị bỏ', { skip: !url && 'không có DATABASE_URL' }, () => inRollback(async (client) => {
  const owner = -992;
  const saved = await sql.appendToSession(client, owner, 'test-company', 2026, [inv('1', '05/01/2026'), inv('2', '03/02/2026')],
    new Map([[ 'purchase|0101|1C26TAA|1', Buffer.from('a') ], [ 'purchase|0101|1C26TAA|2', Buffer.from('b') ]]));
  // Quyền theo công ty kiểm ở tầng service; removeMonth / loadSession không còn tham số người dùng.
  await sql.removeMonth(client, saved.id, 2026, 1);
  const loaded = await sql.loadSession(client, 'test-company', 2026);
  assert.deepEqual(loaded.invoices.map((x) => x.shdon), ['2']);
  assert.deepEqual([...loaded.xml.keys()], ['purchase|0101|1C26TAA|2']);
}));

test('dọn: xóa phiên không sửa quá N ngày, giữ phiên mới, XML đi theo', { skip: !url && 'không có DATABASE_URL' }, () => inRollback(async (client) => {
  // Phiên dùng chung theo (công ty, năm): hai phiên riêng phải khác công ty (trước đây khác người dùng cùng công ty).
  const old = await sql.appendToSession(client, -993, 'test-company', 2026, [inv('1', '05/01/2026')], new Map([[ 'purchase|0101|1C26TAA|1', Buffer.from('x') ]]));
  const fresh = await sql.appendToSession(client, -994, 'test-company-2', 2026, [inv('1', '05/01/2026')], new Map());
  assert.notEqual(fresh.id, old.id);
  await client.query(`UPDATE invoice_sessions SET updated_at = now() - interval '6 days' WHERE id = $1`, [old.id]);
  await client.query(`UPDATE invoice_sessions SET updated_at = now() - interval '4 days' WHERE id = $1`, [fresh.id]);
  // Chỉ đếm phiên thử (phiên thật cũ, nếu có, cũng sẽ bị xóa trong transaction này nhưng được ROLLBACK).
  await sql.deleteExpired(client, 5);
  const left = await client.query('SELECT id FROM invoice_sessions WHERE id = ANY($1)', [[old.id, fresh.id]]);
  assert.deepEqual(left.rows.map((row) => row.id), [fresh.id]);
  const xml = await client.query('SELECT 1 FROM invoice_session_xml WHERE session_id = $1', [old.id]);
  assert.equal(xml.rowCount, 0);
}));

test('hai người cùng công ty + năm dùng chung một phiên; owner_id là người cập nhật gần nhất', { skip: !url && 'không có DATABASE_URL' }, () => inRollback(async (client) => {
  const first = await sql.appendToSession(client, -995, 'test-company', 2026, [inv('1', '05/01/2026')], new Map());
  const second = await sql.appendToSession(client, -996, 'test-company', 2026, [inv('2', '06/01/2026')], new Map());
  assert.equal(second.id, first.id);
  assert.equal(second.ownerId, -996);
  assert.deepEqual(second.invoices.map((x) => x.shdon), ['1', '2']);
  const { rows } = await client.query('SELECT count(*)::int AS n FROM invoice_sessions WHERE company_id = $1 AND year = $2', ['test-company', 2026]);
  assert.equal(rows[0].n, 1);
}));

test('cài đặt: đọc / ghi số ngày giữ phiên', { skip: !url && 'không có DATABASE_URL' }, () => inRollback(async (client) => {
  await sql.setSetting(client, 'invoiceSessionKeepDays', '7');
  assert.equal(await sql.getSetting(client, 'invoiceSessionKeepDays'), '7');
  assert.equal(await sql.getSetting(client, 'khong-co-khoa-nay'), null);
}));
