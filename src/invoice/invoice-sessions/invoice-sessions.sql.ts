import type { Pool, PoolClient } from 'pg';
import { InvoiceChange, SessionInvoice, dropMonth, mergeInvoices, mergeWithChanges, sessionKey } from './invoice-session.logic';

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
      -- Phiên dùng CHUNG theo (công ty, năm): mọi nhân viên được phân công ty đó đều thấy cùng một phiên.
      -- owner_id chỉ còn là người cập nhật gần nhất (để hiển thị / ghi vết), không thuộc khóa.
      UNIQUE (company_id, year)
    );
    CREATE INDEX IF NOT EXISTS invoice_sessions_updated ON invoice_sessions (updated_at);
    CREATE TABLE IF NOT EXISTS invoice_session_xml (
      session_id UUID NOT NULL REFERENCES invoice_sessions (id) ON DELETE CASCADE,
      invoice_key TEXT NOT NULL,
      data BYTEA NOT NULL,
      PRIMARY KEY (session_id, invoice_key)
    );
    -- Lịch sử thay đổi hóa đơn giữa các lần đồng bộ: bảng riêng, chỉ thêm (không phải ghi lại cả cột invoices mỗi lần),
    -- xóa phiên → xóa theo (CASCADE); bỏ tháng → xóa lịch sử của các hóa đơn bị bỏ (theo invoice_key).
    CREATE TABLE IF NOT EXISTS invoice_session_changes (
      id BIGSERIAL PRIMARY KEY,
      session_id UUID NOT NULL REFERENCES invoice_sessions (id) ON DELETE CASCADE,
      invoice_key TEXT NOT NULL,
      detected_at TIMESTAMPTZ NOT NULL DEFAULT now(),
      data JSONB NOT NULL
    );
    CREATE INDEX IF NOT EXISTS invoice_session_changes_session ON invoice_session_changes (session_id, detected_at);
    CREATE TABLE IF NOT EXISTS app_settings (
      key TEXT PRIMARY KEY,
      value TEXT NOT NULL,
      updated_at TIMESTAMPTZ NOT NULL DEFAULT now()
    );
  `);
}

/**
 * Chuyển phiên cũ (khóa theo người tạo) sang phiên dùng chung (khóa theo công ty + năm).
 * Chạy một lần khi bật máy chủ nếu còn khóa cũ: gộp các phiên trùng (công ty, năm) của nhiều người thành một,
 * rồi đổi khóa. Làm trong một giao dịch — lỗi thì hoàn tác, giữ nguyên như cũ. An toàn chạy lại (đã đổi rồi thì bỏ qua).
 */
export async function migrateToSharedSessions(pool: Pool): Promise<{ migrated: boolean; mergedRows: number }> {
  const { rows: cons } = await pool.query<{ conname: string }>(
    `SELECT conname FROM pg_constraint WHERE conrelid = 'invoice_sessions'::regclass AND contype = 'u'`,
  );
  const ownerKeys = cons.filter((c) => /owner_id/.test(c.conname));
  if (!ownerKeys.length) return { migrated: false, mergedRows: 0 }; // đã đổi sang khóa dùng chung
  const client = await pool.connect();
  try {
    await client.query('BEGIN');
    // Khóa toàn bảng trong lúc đổi để không có lượt nào ghi xen vào.
    await client.query('LOCK TABLE invoice_sessions IN EXCLUSIVE MODE');
    const { rows: groups } = await client.query<{ ids: string[] }>(
      `SELECT array_agg(id ORDER BY updated_at) AS ids
       FROM invoice_sessions GROUP BY company_id, year HAVING count(*) > 1`,
    );
    let mergedRows = 0;
    for (const group of groups) {
      const keep = group.ids[group.ids.length - 1]; // dòng cập nhật gần nhất làm gốc
      const others = group.ids.slice(0, -1);
      const { rows } = await client.query<{ invoices: SessionInvoice[] }>(
        `SELECT invoices FROM invoice_sessions WHERE id = ANY($1) ORDER BY updated_at`, [group.ids],
      );
      let invoices: SessionInvoice[] = [];
      for (const row of rows) invoices = mergeInvoices(invoices, row.invoices); // cũ → mới, bản mới cùng khóa thắng
      await client.query(`UPDATE invoice_sessions SET invoices = $2 WHERE id = $1`, [keep, JSON.stringify(invoices)]);
      // Dời XML của các dòng thừa về dòng gốc (trùng khóa thì giữ bản của dòng gốc).
      await client.query(
        `INSERT INTO invoice_session_xml (session_id, invoice_key, data)
         SELECT $1, invoice_key, data FROM invoice_session_xml WHERE session_id = ANY($2)
         ON CONFLICT (session_id, invoice_key) DO NOTHING`, [keep, others],
      );
      // Lịch sử thay đổi của các dòng thừa (nếu có) cũng dời về dòng gốc.
      await client.query(`UPDATE invoice_session_changes SET session_id = $1 WHERE session_id = ANY($2)`, [keep, others]);
      await client.query(`DELETE FROM invoice_sessions WHERE id = ANY($1)`, [others]); // XML của chúng xóa theo (CASCADE)
      mergedRows += others.length;
    }
    for (const con of ownerKeys) await client.query(`ALTER TABLE invoice_sessions DROP CONSTRAINT "${con.conname}"`);
    await client.query(
      `ALTER TABLE invoice_sessions ADD CONSTRAINT invoice_sessions_company_id_year_key UNIQUE (company_id, year)`,
    );
    await client.query('COMMIT');
    return { migrated: true, mergedRows };
  } catch (error) {
    await client.query('ROLLBACK');
    throw error;
  } finally {
    client.release();
  }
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
  // Phiên dùng chung theo (công ty, năm); owner_id ghi người cập nhật gần nhất.
  await db.query(
    `INSERT INTO invoice_sessions (owner_id, company_id, year) VALUES ($1, $2, $3) ON CONFLICT (company_id, year) DO NOTHING`,
    [ownerId, companyId, year],
  );
  const { rows } = await db.query<SessionRow>(
    `SELECT * FROM invoice_sessions WHERE company_id = $1 AND year = $2 FOR UPDATE`,
    [companyId, year],
  );
  // Gộp + so với bản đã có: trường nào cổng đổi thì cập nhật và ghi lịch sử (logic thuần trong invoice-session.logic).
  const { invoices: merged, changes } = mergeWithChanges(rows[0].invoices as T[], invoices);
  await insertChanges(db, rows[0].id, changes);
  const updated = await db.query<SessionRow>(
    `UPDATE invoice_sessions SET invoices = $2, updated_at = now(), owner_id = $3 WHERE id = $1 RETURNING *`,
    [rows[0].id, JSON.stringify(merged), ownerId],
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

/** Ghi các bản lịch sử thay đổi của một lượt gộp (cùng transaction với lượt gộp). */
export async function insertChanges(db: Db, sessionId: string, changes: InvoiceChange[]) {
  if (!changes.length) return;
  await db.query(
    `INSERT INTO invoice_session_changes (session_id, invoice_key, detected_at, data)
     SELECT $1, item->>'invoiceKey', (item->>'detectedAt')::timestamptz, item FROM jsonb_array_elements($2::jsonb) AS item`,
    [sessionId, JSON.stringify(changes)],
  );
}

/** Lịch sử thay đổi của phiên, mới nhất trước. */
export async function loadChanges(db: Db, sessionId: string): Promise<(InvoiceChange & { id: string })[]> {
  const { rows } = await db.query<{ id: string; data: InvoiceChange }>(
    `SELECT id::text AS id, data FROM invoice_session_changes WHERE session_id = $1 ORDER BY detected_at DESC, id`, [sessionId],
  );
  return rows.map((row) => ({ ...row.data, id: row.id }));
}

/** Phiên dùng chung của (công ty, năm) kèm XML gốc (theo sessionKey); không có → null. */
export async function loadSession<T extends SessionInvoice>(db: Db, companyId: string, year: number) {
  const { rows } = await db.query<SessionRow>(
    `SELECT * FROM invoice_sessions WHERE company_id = $1 AND year = $2`,
    [companyId, year],
  );
  if (!rows[0]) return null;
  const xmlRows = await db.query<{ invoice_key: string; data: Buffer }>(
    `SELECT invoice_key, data FROM invoice_session_xml WHERE session_id = $1`, [rows[0].id],
  );
  const changes = await loadChanges(db, rows[0].id);
  return { ...toSession<T>(rows[0]), xml: new Map(xmlRows.rows.map((row) => [row.invoice_key, row.data])), changes };
}

/**
 * Khóa "MST bán|ký hiệu|số" theo loại của các hóa đơn ĐÃ có XML trong phiên (công ty, năm) — máy chạy bỏ qua, không tải lại.
 * Chỉ đọc danh sách khóa, không đọc nội dung XML.
 */
export async function sessionXmlKeys(db: Db, companyId: string, year: number) {
  const out = { purchase: [] as string[], sold: [] as string[] };
  const { rows } = await db.query<{ id: string; invoices: SessionInvoice[] }>(
    `SELECT id, invoices FROM invoice_sessions WHERE company_id = $1 AND year = $2`, [companyId, year],
  );
  if (!rows[0]) return out;
  const xml = await db.query<{ invoice_key: string }>(`SELECT invoice_key FROM invoice_session_xml WHERE session_id = $1`, [rows[0].id]);
  const has = new Set(xml.rows.map((row) => row.invoice_key));
  for (const invoice of rows[0].invoices || []) {
    if (has.has(sessionKey(invoice)) && (invoice.kind === 'purchase' || invoice.kind === 'sold')) {
      out[invoice.kind].push(`${invoice.sellerTaxCode}|${invoice.khhdon}|${invoice.shdon}`);
    }
  }
  return out;
}

/** Phiên theo id (dùng chung — quyền đã kiểm theo công ty ở tầng service). */
export async function sessionById(db: Db, id: string) {
  const { rows } = await db.query<SessionRow>(`SELECT * FROM invoice_sessions WHERE id = $1 FOR UPDATE`, [id]);
  return rows[0] ? toSession(rows[0]) : null;
}

/** Bỏ hóa đơn của một tháng (cả XML của chúng). Trả phiên sau khi bỏ, hoặc null nếu không có phiên. */
export async function removeMonth(db: Db, id: string, year: number, month: number) {
  const session = await sessionById(db, id);
  if (!session) return null;
  const kept = dropMonth(session.invoices, year, month);
  await db.query(`UPDATE invoice_sessions SET invoices = $2, updated_at = now() WHERE id = $1`, [id, JSON.stringify(kept)]);
  await db.query(`DELETE FROM invoice_session_xml WHERE session_id = $1 AND NOT (invoice_key = ANY($2))`, [id, kept.map(sessionKey)]);
  // Lịch sử của hóa đơn bị bỏ cũng bỏ theo (lấy lại tháng đó thì so lại từ đầu với bản mới).
  await db.query(`DELETE FROM invoice_session_changes WHERE session_id = $1 AND NOT (invoice_key = ANY($2))`, [id, kept.map(sessionKey)]);
  return session;
}

/** Xóa phiên (XML và lịch sử thay đổi xóa theo — CASCADE). Trả true nếu có xóa. Quyền đã kiểm theo công ty ở tầng service. */
export async function deleteSession(db: Db, id: string) {
  const result = await db.query(`DELETE FROM invoice_sessions WHERE id = $1`, [id]);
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
