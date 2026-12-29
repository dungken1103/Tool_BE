import { createHash } from 'node:crypto';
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
    -- Thông báo lượt máy chạy đã kết thúc, chờ tài khoản đẩy lượt bấm OK (xem rồi thì xóa).
    CREATE TABLE IF NOT EXISTS invoice_run_notices (
      id TEXT PRIMARY KEY,
      user_id INTEGER NOT NULL,
      payload JSONB NOT NULL,
      created_at TIMESTAMPTZ NOT NULL DEFAULT now()
    );
    CREATE INDEX IF NOT EXISTS invoice_run_notices_user_idx ON invoice_run_notices (user_id, created_at);
    CREATE TABLE IF NOT EXISTS app_settings (
      key TEXT PRIMARY KEY,
      value TEXT NOT NULL,
      updated_at TIMESTAMPTZ NOT NULL DEFAULT now()
    );
    -- BẢN của phiên: mỗi lần lấy xong chụp lại cả bảng phiên (để so giữa các lần, ghi chú, gắn sao, dùng lại).
    -- XML không chép theo từng bản: chỉ lưu sha256 → nội dung ở invoice_xml_blobs (mỗi nội dung 1 lần, nhiều bản dùng chung).
    CREATE TABLE IF NOT EXISTS invoice_session_versions (
      id UUID PRIMARY KEY DEFAULT gen_random_uuid(),
      session_id UUID NOT NULL REFERENCES invoice_sessions (id) ON DELETE CASCADE,
      created_at TIMESTAMPTZ NOT NULL DEFAULT now(),
      created_by TEXT NOT NULL DEFAULT '',
      source TEXT NOT NULL DEFAULT '',
      summary TEXT NOT NULL DEFAULT '',
      ok BOOLEAN NOT NULL DEFAULT true,
      fetch_mode TEXT NOT NULL DEFAULT '',
      skip_fetched BOOLEAN,
      note TEXT NOT NULL DEFAULT '',
      starred BOOLEAN NOT NULL DEFAULT false,
      invoice_count INTEGER NOT NULL DEFAULT 0,
      xml_count INTEGER NOT NULL DEFAULT 0,
      stats JSONB NOT NULL DEFAULT '{}',
      invoices JSONB NOT NULL DEFAULT '[]',
      xml_hashes JSONB NOT NULL DEFAULT '{}'
    );
    CREATE INDEX IF NOT EXISTS invoice_session_versions_session ON invoice_session_versions (session_id, created_at);
    -- Nhật ký của lượt lấy tạo ra bản (máy chạy / trang Đồng bộ) — xem lại sau khi lượt xong.
    ALTER TABLE invoice_session_versions ADD COLUMN IF NOT EXISTS log TEXT NOT NULL DEFAULT '';
    CREATE TABLE IF NOT EXISTS invoice_xml_blobs (
      hash TEXT PRIMARY KEY,
      data BYTEA NOT NULL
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
 * Khóa "MST bán|ký hiệu|số" theo loại của các hóa đơn ĐÃ lấy trong phiên (công ty, năm) — máy chạy bỏ qua, không lấy lại.
 * Đã lấy = có XML; detail (máy chạy lấy bằng "chỉ xem chi tiết") thì cả hóa đơn đã xem được chi tiết.
 * Chỉ đọc danh sách khóa, không đọc nội dung XML.
 */
export async function sessionXmlKeys(db: Db, companyId: string, year: number, detail = false) {
  const out = { purchase: [] as string[], sold: [] as string[] };
  const { rows } = await db.query<{ id: string; invoices: SessionInvoice[] }>(
    `SELECT id, invoices FROM invoice_sessions WHERE company_id = $1 AND year = $2`, [companyId, year],
  );
  if (!rows[0]) return out;
  const xml = await db.query<{ invoice_key: string }>(`SELECT invoice_key FROM invoice_session_xml WHERE session_id = $1`, [rows[0].id]);
  const has = new Set(xml.rows.map((row) => row.invoice_key));
  const viewed = (invoice: SessionInvoice) => (Array.isArray(invoice.lines) && invoice.lines.length > 0) || !!invoice.detailFetched;
  for (const invoice of rows[0].invoices || []) {
    if ((has.has(sessionKey(invoice)) || (detail && viewed(invoice))) && (invoice.kind === 'purchase' || invoice.kind === 'sold')) {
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

/** Xóa mọi phiên không sửa quá keepDays ngày — TRỪ phiên có bản gắn sao (miễn tự xóa). Trả số phiên đã xóa. */
export async function deleteExpired(db: Db, keepDays: number) {
  const result = await db.query(
    `DELETE FROM invoice_sessions s WHERE s.updated_at < now() - make_interval(days => $1)
       AND NOT EXISTS (SELECT 1 FROM invoice_session_versions v WHERE v.session_id = s.id AND v.starred)`,
    [keepDays],
  );
  return result.rowCount || 0;
}

// ---------- Bản của phiên (mỗi lần lấy xong) ----------

export interface VersionMetaInput {
  createdBy: string;
  /** 'sync' (trang Đồng bộ), 'runner' (máy chạy), 'restore' (dùng lại bản cũ). */
  source: string;
  summary: string;
  ok: boolean;
  fetchMode?: string;
  skipFetched?: boolean | null;
  /** Nhật ký của lượt lấy (mỗi dòng 1 việc) — tối đa VERSION_LOG_MAX ký tự cuối. */
  log?: string;
}
/** Nhật ký lưu kèm bản tối đa chừng này ký tự (giữ phần cuối — chỗ lỗi thường ở cuối). */
const VERSION_LOG_MAX = 2_000_000;
export interface VersionRow {
  id: string;
  sessionId: string;
  createdAt: string;
  createdBy: string;
  source: string;
  summary: string;
  ok: boolean;
  fetchMode: string;
  skipFetched: boolean | null;
  note: string;
  starred: boolean;
  invoiceCount: number;
  xmlCount: number;
  stats: Record<string, unknown>;
  /** Bản có lưu nhật ký của lượt lấy (xem bằng GET versions/:id/log). */
  hasLog: boolean;
}
interface VersionDbRow {
  id: string; session_id: string; created_at: Date; created_by: string; source: string; summary: string; ok: boolean; fetch_mode: string;
  skip_fetched: boolean | null; note: string; starred: boolean; invoice_count: number; xml_count: number; stats: Record<string, unknown>; has_log: boolean;
}
const VERSION_COLUMNS = "id, session_id, created_at, created_by, source, summary, ok, fetch_mode, skip_fetched, note, starred, invoice_count, xml_count, stats, (log <> '') AS has_log";
const toVersion = (row: VersionDbRow): VersionRow => ({
  id: row.id, sessionId: row.session_id, createdAt: row.created_at.toISOString(), createdBy: row.created_by, source: row.source, summary: row.summary,
  ok: row.ok, fetchMode: row.fetch_mode, skipFetched: row.skip_fetched, note: row.note, starred: row.starred, invoiceCount: row.invoice_count,
  xmlCount: row.xml_count, stats: row.stats, hasLog: !!row.has_log,
});

/** Lưu XML vào kho dùng chung theo sha256 (đã có thì thôi). Trả khóa hóa đơn → sha256. */
async function storeBlobs(db: Db, rows: { invoice_key: string; data: Buffer }[]) {
  const hashes: Record<string, string> = {};
  const byHash = new Map<string, Buffer>();
  for (const row of rows) {
    const hash = createHash('sha256').update(row.data).digest('hex');
    hashes[row.invoice_key] = hash;
    byHash.set(hash, row.data);
  }
  if (!byHash.size) return hashes;
  const { rows: existing } = await db.query<{ hash: string }>(`SELECT hash FROM invoice_xml_blobs WHERE hash = ANY($1)`, [[...byHash.keys()]]);
  for (const { hash } of existing) byHash.delete(hash);
  for (const [hash, data] of byHash) {
    await db.query(`INSERT INTO invoice_xml_blobs (hash, data) VALUES ($1, $2) ON CONFLICT (hash) DO NOTHING`, [hash, data]);
  }
  return hashes;
}

/** Bản mới nhất của phiên (kèm cả bảng + XML hash) — để tính "khác bao nhiêu so với lần trước". */
export async function latestVersion(db: Db, sessionId: string) {
  const { rows } = await db.query<{ id: string; invoices: SessionInvoice[]; xml_hashes: Record<string, string> }>(
    `SELECT id, invoices, xml_hashes FROM invoice_session_versions WHERE session_id = $1 ORDER BY created_at DESC, id DESC LIMIT 1`, [sessionId],
  );
  return rows[0] ? { id: rows[0].id, invoices: rows[0].invoices, xml: rows[0].xml_hashes } : null;
}

/**
 * Chụp cả bảng hiện tại của phiên thành một bản (gọi trong transaction). stats do người gọi tính (so với bản liền trước).
 * Trả null nếu không có phiên.
 */
export async function createVersion(
  db: Db, sessionId: string, meta: VersionMetaInput,
  statsOf: (invoices: SessionInvoice[], xml: Record<string, string>) => Promise<Record<string, unknown>> | Record<string, unknown>,
) {
  const { rows } = await db.query<{ invoices: SessionInvoice[] }>(`SELECT invoices FROM invoice_sessions WHERE id = $1 FOR UPDATE`, [sessionId]);
  if (!rows[0]) return null;
  const xmlRows = await db.query<{ invoice_key: string; data: Buffer }>(`SELECT invoice_key, data FROM invoice_session_xml WHERE session_id = $1`, [sessionId]);
  const hashes = await storeBlobs(db, xmlRows.rows);
  const invoices = rows[0].invoices || [];
  const stats = await statsOf(invoices, hashes);
  const inserted = await db.query<VersionDbRow>(
    // clock_timestamp(): giờ thật lúc ghi (now() là giờ đầu transaction — "dùng lại" ghi bản trong cùng transaction với việc khác).
    `INSERT INTO invoice_session_versions (session_id, created_at, created_by, source, summary, ok, fetch_mode, skip_fetched, invoice_count, xml_count, stats, invoices, xml_hashes, log)
     VALUES ($1, clock_timestamp(), $2, $3, $4, $5, $6, $7, $8, $9, $10, $11, $12, $13) RETURNING ${VERSION_COLUMNS}`,
    [sessionId, meta.createdBy.slice(0, 200), meta.source.slice(0, 20), meta.summary.slice(0, 1000), meta.ok, (meta.fetchMode || '').slice(0, 20),
      meta.skipFetched ?? null, invoices.length, Object.keys(hashes).length, JSON.stringify(stats), JSON.stringify(invoices), JSON.stringify(hashes),
      (meta.log || '').replace(/\u0000/g, '').slice(-VERSION_LOG_MAX)],
  );
  return toVersion(inserted.rows[0]);
}

/** Danh sách bản của phiên, mới nhất trước (không kèm cả bảng). */
export async function listVersions(db: Db, sessionId: string) {
  const { rows } = await db.query<VersionDbRow>(
    `SELECT ${VERSION_COLUMNS} FROM invoice_session_versions WHERE session_id = $1 ORDER BY created_at DESC, id DESC`, [sessionId],
  );
  return rows.map(toVersion);
}

/** Một bản (kèm cả bảng + XML hash nếu full). */
export async function getVersion(db: Db, id: string, full = false) {
  const { rows } = await db.query<VersionDbRow & { invoices?: SessionInvoice[]; xml_hashes?: Record<string, string> }>(
    `SELECT ${VERSION_COLUMNS}${full ? ', invoices, xml_hashes' : ''} FROM invoice_session_versions WHERE id = $1`, [id],
  );
  if (!rows[0]) return null;
  return { ...toVersion(rows[0]), invoices: rows[0].invoices || [], xml: rows[0].xml_hashes || {} };
}

/** Nhật ký lượt lấy đã lưu kèm bản ('' nếu không có). */
export async function getVersionLog(db: Db, id: string) {
  const { rows } = await db.query<{ log: string }>(`SELECT log FROM invoice_session_versions WHERE id = $1`, [id]);
  return rows[0]?.log ?? '';
}

/** Sửa ghi chú / gắn sao của một bản. */
export async function updateVersion(db: Db, id: string, patch: { note?: string; starred?: boolean }) {
  const { rows } = await db.query<VersionDbRow>(
    `UPDATE invoice_session_versions SET note = COALESCE($2, note), starred = COALESCE($3, starred) WHERE id = $1 RETURNING ${VERSION_COLUMNS}`,
    [id, patch.note === undefined ? null : patch.note.slice(0, 2000), patch.starred === undefined ? null : patch.starred],
  );
  return rows[0] ? toVersion(rows[0]) : null;
}

export async function deleteVersion(db: Db, id: string) {
  const result = await db.query(`DELETE FROM invoice_session_versions WHERE id = $1`, [id]);
  return (result.rowCount || 0) > 0;
}

/**
 * Dùng lại một bản: bảng phiên + XML trở về đúng như lúc chụp bản đó (gọi trong transaction).
 * Lịch sử thay đổi của hóa đơn không còn trong bản bị bỏ theo (như bỏ tháng).
 */
export async function restoreVersion(db: Db, id: string) {
  const { rows } = await db.query<{ session_id: string; invoices: SessionInvoice[]; xml_hashes: Record<string, string> }>(
    `SELECT session_id, invoices, xml_hashes FROM invoice_session_versions WHERE id = $1`, [id],
  );
  if (!rows[0]) return null;
  const { session_id: sessionId, invoices, xml_hashes: hashes } = rows[0];
  await db.query(`SELECT id FROM invoice_sessions WHERE id = $1 FOR UPDATE`, [sessionId]);
  await db.query(`UPDATE invoice_sessions SET invoices = $2, updated_at = now() WHERE id = $1`, [sessionId, JSON.stringify(invoices)]);
  await db.query(`DELETE FROM invoice_session_xml WHERE session_id = $1`, [sessionId]);
  await db.query(
    `INSERT INTO invoice_session_xml (session_id, invoice_key, data)
     SELECT $1, e.key, b.data FROM jsonb_each_text($2::jsonb) AS e JOIN invoice_xml_blobs b ON b.hash = e.value`,
    [sessionId, JSON.stringify(hashes || {})],
  );
  await db.query(`DELETE FROM invoice_session_changes WHERE session_id = $1 AND NOT (invoice_key = ANY($2))`, [sessionId, invoices.map(sessionKey)]);
  return { sessionId };
}

/** Số bản gắn sao của phiên (phiên có bản gắn sao thì không tự xóa). */
export async function starredCount(db: Db, sessionId: string) {
  const { rows } = await db.query<{ n: number }>(`SELECT count(*)::int AS n FROM invoice_session_versions WHERE session_id = $1 AND starred`, [sessionId]);
  return rows[0]?.n || 0;
}

/**
 * Tự dọn bản: bản KHÔNG gắn sao tạo quá keepDays ngày thì xóa — luôn giữ bản mới nhất của mỗi phiên (để lần lấy sau còn so).
 * Trả số bản đã xóa.
 */
export async function pruneVersions(db: Db, keepDays: number) {
  const result = await db.query(
    `DELETE FROM invoice_session_versions v
     WHERE NOT v.starred AND v.created_at < now() - make_interval(days => $1)
       AND v.id <> (SELECT w.id FROM invoice_session_versions w WHERE w.session_id = v.session_id ORDER BY w.created_at DESC, w.id DESC LIMIT 1)`,
    [keepDays],
  );
  return result.rowCount || 0;
}

/** Xóa XML trong kho dùng chung không còn bản nào trỏ tới. */
export async function gcBlobs(db: Db) {
  const result = await db.query(
    `DELETE FROM invoice_xml_blobs b WHERE NOT EXISTS (
       SELECT 1 FROM invoice_session_versions v, jsonb_each_text(v.xml_hashes) AS e WHERE e.value = b.hash)`,
  );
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
