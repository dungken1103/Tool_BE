import type { Pool, PoolClient } from 'pg';
import { SessionInvoice, dropMonth, mergeInvoices, sessionKey } from './invoice-session.logic';

/** Pool hoặc client đang trong transaction. */
type Db = Pick<Pool | PoolClient, 'query'>;

export interface StoredSession<T extends SessionInvoice = SessionInvoice> {
  id: string;
  ownerId: number;
  companyId: string;
  year: number;
  invoices: T[];
  updatedAt: Date;
}

/** Bảng phiên hóa đơn, XML gốc (xóa phiên → xóa XML) và cài đặt chung. */
export async function ensureTables(db: Db) {
  await db.query(`
    CREATE TABLE IF NOT EXISTS invoice_sessions (
      id UUID PRIMARY KEY DEFAULT gen_random_uuid(),
      owner_id INTEGER NOT NULL,
      company_id TEXT NOT NULL,
      year INTEGER NOT NULL,
      invoices JSONB NOT NULL DEFAULT '[]',
      created_at TIMESTAMPTZ NOT NULL DEFAULT now(),
      updated_at TIMESTAMPTZ NOT NULL DEFAULT now(),
      UNIQUE (owner_id, company_id, year)
    );
    CREATE INDEX IF NOT EXISTS invoice_sessions_updated ON invoice_sessions (updated_at);
    CREATE TABLE IF NOT EXISTS invoice_session_xml (
      session_id UUID NOT NULL REFERENCES invoice_sessions (id) ON DELETE CASCADE,
      invoice_key TEXT NOT NULL,
      data BYTEA NOT NULL,
      PRIMARY KEY (session_id, invoice_key)
    );
    CREATE TABLE IF NOT EXISTS app_settings (
      key TEXT PRIMARY KEY,
      value TEXT NOT NULL,
      updated_at TIMESTAMPTZ NOT NULL DEFAULT now()
    );
  `);
}

interface SessionRow { id: string; owner_id: number; company_id: string; year: number; invoices: SessionInvoice[]; updated_at: Date }
const toSession = <T extends SessionInvoice>(row: SessionRow): StoredSession<T> => ({
  id: row.id, ownerId: row.owner_id, companyId: row.company_id, year: row.year, invoices: row.invoices as T[], updatedAt: row.updated_at,
});

/**
 * Gộp hóa đơn vào phiên của (người dùng, công ty, năm); chưa có thì tạo. Khóa dòng phiên trong lúc gộp để hai lượt cùng lúc
 * không đè mất nhau — gọi trong transaction. xmlByKey theo sessionKey; khóa đã có XML mà lượt mới không có thì giữ XML cũ.
 */
export async function appendToSession<T extends SessionInvoice>(
  db: Db, ownerId: number, companyId: string, year: number, invoices: T[], xmlByKey: Map<string, Buffer>,
): Promise<StoredSession<T>> {
  await db.query(
    `INSERT INTO invoice_sessions (owner_id, company_id, year) VALUES ($1, $2, $3) ON CONFLICT (owner_id, company_id, year) DO NOTHING`,
    [ownerId, companyId, year],
  );
  const { rows } = await db.query<SessionRow>(
    `SELECT * FROM invoice_sessions WHERE owner_id = $1 AND company_id = $2 AND year = $3 FOR UPDATE`,
    [ownerId, companyId, year],
  );
  const merged = mergeInvoices(rows[0].invoices as T[], invoices);
  const updated = await db.query<SessionRow>(
    `UPDATE invoice_sessions SET invoices = $2, updated_at = now() WHERE id = $1 RETURNING *`,
    [rows[0].id, JSON.stringify(merged)],
  );
  for (const [key, data] of xmlByKey) {
    if (!data?.length) continue;
    await db.query(
      `INSERT INTO invoice_session_xml (session_id, invoice_key, data) VALUES ($1, $2, $3)
       ON CONFLICT (session_id, invoice_key) DO UPDATE SET data = EXCLUDED.data`,
      [rows[0].id, key, data],
    );
  }
  return toSession<T>(updated.rows[0]);
}

/** Phiên kèm XML gốc (theo sessionKey); không có → null. */
export async function loadSession<T extends SessionInvoice>(db: Db, ownerId: number, companyId: string, year: number) {
  const { rows } = await db.query<SessionRow>(
    `SELECT * FROM invoice_sessions WHERE owner_id = $1 AND company_id = $2 AND year = $3`,
    [ownerId, companyId, year],
  );
  if (!rows[0]) return null;
  const xmlRows = await db.query<{ invoice_key: string; data: Buffer }>(
    `SELECT invoice_key, data FROM invoice_session_xml WHERE session_id = $1`, [rows[0].id],
  );
  return { ...toSession<T>(rows[0]), xml: new Map(xmlRows.rows.map((row) => [row.invoice_key, row.data])) };
}

/** Phiên theo id, chỉ của chính người dùng. */
async function ownSession(db: Db, ownerId: number, id: string) {
  const { rows } = await db.query<SessionRow>(`SELECT * FROM invoice_sessions WHERE id = $1 AND owner_id = $2 FOR UPDATE`, [id, ownerId]);
  return rows[0] ? toSession(rows[0]) : null;
}

/** Bỏ hóa đơn của một tháng (cả XML của chúng). Trả phiên sau khi bỏ, hoặc null nếu không có phiên. */
export async function removeMonth(db: Db, ownerId: number, id: string, year: number, month: number) {
  const session = await ownSession(db, ownerId, id);
  if (!session) return null;
  const kept = dropMonth(session.invoices, year, month);
  await db.query(`UPDATE invoice_sessions SET invoices = $2, updated_at = now() WHERE id = $1`, [id, JSON.stringify(kept)]);
  await db.query(`DELETE FROM invoice_session_xml WHERE session_id = $1 AND NOT (invoice_key = ANY($2))`, [id, kept.map(sessionKey)]);
  return session;
}

/** Xóa phiên (XML xóa theo). Trả true nếu có xóa. */
export async function deleteSession(db: Db, ownerId: number, id: string) {
  const result = await db.query(`DELETE FROM invoice_sessions WHERE id = $1 AND owner_id = $2`, [id, ownerId]);
  return (result.rowCount || 0) > 0;
}

/** Xóa mọi phiên không sửa quá keepDays ngày. Trả số phiên đã xóa. */
export async function deleteExpired(db: Db, keepDays: number) {
  const result = await db.query(`DELETE FROM invoice_sessions WHERE updated_at < now() - make_interval(days => $1)`, [keepDays]);
  return result.rowCount || 0;
}

export async function getSetting(db: Db, key: string): Promise<string | null> {
  const { rows } = await db.query<{ value: string }>(`SELECT value FROM app_settings WHERE key = $1`, [key]);
  return rows[0]?.value ?? null;
}

export async function setSetting(db: Db, key: string, value: string) {
  await db.query(
    `INSERT INTO app_settings (key, value) VALUES ($1, $2) ON CONFLICT (key) DO UPDATE SET value = EXCLUDED.value, updated_at = now()`,
    [key, value],
  );
}
