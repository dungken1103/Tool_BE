import { BadRequestException, ForbiddenException, Injectable, Logger, NotFoundException, OnModuleDestroy, OnModuleInit } from '@nestjs/common';
import { AuditService } from '../../core/audit/audit.service';
import { AuthService } from '../../core/auth/auth.service';
import type { UserView } from '../../core/auth/auth.types';
import { DatabaseService } from '../../core/database/database.service';
import { PortalInvoice, PortalJob, TaxPortalService, invoiceKey } from '../taxportal/taxportal.service';
import { SessionInvoice, clampKeepDays, cleanupDue, countByMonth, sessionKey, vietnamDate } from './invoice-session.logic';
import * as sql from './invoice-sessions.sql';
import { diffVersions, versionStats } from './invoice-versions.logic';

const KEEP_DAYS = 'invoiceSessionKeepDays';
const CLEANUP_DATE = 'invoiceCleanupDate';
/** Kiểm tra giờ dọn mỗi 10 phút (khung 11–12 giờ trưa, dọn bù khi máy bật muộn). */
const CHECK_EVERY_MS = 10 * 60_000;

export interface SessionInfo {
  id: string;
  companyId: string;
  year: number;
  invoiceCount: number;
  /** Số hóa đơn từng tháng T1–T12 của năm phiên. */
  months: number[];
  /** Hóa đơn ngày lập khác năm phiên (vd đồng bộ 25/12–05/01). */
  otherYears: number;
  xmlCount: number;
  updatedAt: string;
  /** Ngày tự xóa nếu không sửa gì thêm (starred > 0 thì không tự xóa). */
  expiresAt: string;
  /** Số bản gắn sao: có bản gắn sao thì phiên không tự xóa. */
  starred: number;
}

type Stored = Awaited<ReturnType<typeof sql.loadSession<SessionInvoice>>>;

/**
 * Phiên hóa đơn: một công ty + một năm của một người dùng, lưu trong PostgreSQL (dữ liệu đã đọc + XML gốc).
 * Mở phiên = dựng lại thành lượt trong TaxPortalService → mọi nút tải / xem hiện có dùng lại nguyên vẹn.
 * Phiên không sửa quá N ngày (admin đặt, mặc định 5) tự xóa lúc 11–12 giờ trưa giờ Việt Nam.
 */
@Injectable()
export class InvoiceSessionsService implements OnModuleInit, OnModuleDestroy {
  private readonly logger = new Logger(InvoiceSessionsService.name);
  private timer?: NodeJS.Timeout;
  private cleaning = false;
  /**
   * Lượt trong bộ nhớ đang đại diện cho từng phiên của TỪNG NGƯỜI ("userId|sessionId"): dựng lượt mới thì bỏ lượt cũ của chính
   * người đó (tránh mỗi lần mở lại giữ thêm một bản XML). Phiên dùng chung nhiều người: khóa theo phiên không thôi thì lượt cũ
   * của người khác bị quên, nằm lại trong bộ nhớ tới lúc hết hạn.
   */
  private readonly jobOfSession = new Map<string, { userId: number; jobId: string }>();

  constructor(
    private readonly database: DatabaseService,
    private readonly portal: TaxPortalService,
    private readonly auth: AuthService,
    private readonly audit: AuditService,
  ) {}

  private get pool() {
    return this.database.pool;
  }

  async onModuleInit() {
    try {
      await sql.ensureTables(this.pool);
    } catch (error) {
      this.logger.error(`Không tạo được bảng phiên hóa đơn: ${error instanceof Error ? error.message : String(error)}`);
      return;
    }
    try {
      // Một lần: đổi phiên cũ (riêng từng người) sang phiên dùng chung theo (công ty, năm).
      const result = await sql.migrateToSharedSessions(this.pool);
      if (result.migrated) this.logger.log(`Đã chuyển phiên hóa đơn sang dùng chung theo công ty-năm (gộp ${result.mergedRows} phiên trùng của nhiều người).`);
    } catch (error) {
      this.logger.error(`Không chuyển được phiên hóa đơn sang dùng chung (giữ nguyên như cũ): ${error instanceof Error ? error.message : String(error)}`);
    }
    // Lượt máy chủ tự lấy hóa đơn xong → tự lưu vào phiên công ty (không cần trình duyệt nhân viên mở).
    this.portal.setCompletionHandler((job) => this.saveJobToSession(job));
    // Máy chạy nhận lượt mới → biết sẵn hóa đơn nào phiên công ty đã có XML để bỏ qua (không chạy lại từ đầu).
    this.portal.setSessionKeysHandler((companyId, year, detail) => sql.sessionXmlKeys(this.pool, companyId, year, detail));
    // Lượt máy chạy xong (đã lưu hóa đơn) → phiên chụp một bản.
    this.portal.setRunFinishedHandler(async (job, outcome) => {
      try {
        await this.snapshot(job.companyId!, job.year!, { createdBy: job.submittedBy || '', source: 'runner', summary: outcome.summary, ok: outcome.ok, fetchMode: outcome.fetchMode, skipFetched: outcome.skipFetched, log: outcome.log });
      } catch (error) {
        this.logger.error(`Không chụp được bản phiên hóa đơn sau lượt máy chạy: ${error instanceof Error ? error.message : String(error)}`);
      }
    });
    void this.maybeCleanup();
    this.timer = setInterval(() => void this.maybeCleanup(), CHECK_EVERY_MS);
  }

  onModuleDestroy() {
    if (this.timer) clearInterval(this.timer);
  }

  async keepDays() {
    return clampKeepDays(await sql.getSetting(this.pool, KEEP_DAYS));
  }

  async setKeepDays(value: unknown) {
    const days = clampKeepDays(value);
    await sql.setSetting(this.pool, KEEP_DAYS, String(days));
    return { keepDays: days };
  }

  /** Mở phiên của công ty-năm: chưa có → session null, job null. */
  async open(user: UserView, companyId: string, year: number) {
    await this.assertCompany(user, companyId);
    // Phiên dùng chung theo (công ty, năm): chọn công ty là thấy dữ liệu đã có, dù ai tạo.
    const stored = await sql.loadSession<SessionInvoice>(this.pool, companyId, year);
    return this.present(user, stored);
  }

  /** Gộp lượt vừa đọc (jobId) vào phiên công ty-năm; trả lượt của cả phiên. */
  async append(user: UserView, companyId: string, year: number, jobId: string) {
    await this.assertCompany(user, companyId);
    const raw = this.portal.rawJob(user.id, jobId);
    const xmlByKey = new Map<string, Buffer>();
    for (const invoice of raw.invoices) {
      const data = raw.xml.get(invoiceKey(invoice));
      if (data) xmlByKey.set(sessionKey(invoice as unknown as SessionInvoice), data);
    }
    await this.transaction((client) =>
      sql.appendToSession(client, user.id, companyId, year, this.withListOnly(raw), xmlByKey));
    return this.present(user, await sql.loadSession<SessionInvoice>(this.pool, companyId, year));
  }

  /**
   * Hóa đơn của lượt + các dòng chỉ-danh-sách (hóa đơn phiên đã có XML nên tiện ích không tải lại, chỉ gửi dòng danh sách cổng)
   * → mergeWithChanges chỉ cập nhật trường so sánh của chúng (trạng thái, kết quả kiểm tra…) và ghi lịch sử.
   */
  private withListOnly(job: Pick<PortalJob, 'invoices' | 'listOnly'>) {
    return [...job.invoices, ...(job.listOnly || []).map((invoice) => ({ ...invoice, listOnly: true }))] as unknown as SessionInvoice[];
  }

  /**
   * Máy chủ chạy lượt xong (pushSync) → tự lưu thẳng vào phiên công ty, không qua trình duyệt nhân viên.
   * Nhờ vậy nhân viên bấm đẩy rồi tắt máy, kết quả vẫn vào phiên; ai chọn đúng công ty + năm là thấy.
   * owner_id lưu người đẩy (người cập nhật gần nhất); phiên dùng chung nên mọi người được phân đều thấy.
   */
  async saveJobToSession(job: PortalJob) {
    if (!job.companyId || job.year == null || (!job.invoices.length && !job.listOnly?.length)) return;
    const xmlByKey = new Map<string, Buffer>();
    for (const invoice of job.invoices) {
      const data = job.xml.get(invoiceKey(invoice));
      if (data) xmlByKey.set(sessionKey(invoice as unknown as SessionInvoice), data);
    }
    await this.transaction((client) =>
      sql.appendToSession(client, job.ownerId, job.companyId!, job.year!, this.withListOnly(job), xmlByKey));
  }

  async removeMonth(user: UserView, id: string, month: number) {
    const session = await this.transaction(async (client) => {
      const found = await sql.sessionById(client, id);
      if (!found) return null;
      await this.assertCompany(user, found.companyId); // quyền theo công ty của phiên dùng chung
      return sql.removeMonth(client, id, found.year, month);
    });
    if (!session) throw new NotFoundException('Không tìm thấy phiên hóa đơn.');
    return this.present(user, await sql.loadSession<SessionInvoice>(this.pool, session.companyId, session.year));
  }

  async remove(user: UserView, id: string) {
    const found = await sql.sessionById(this.pool, id);
    if (!found) throw new NotFoundException('Không tìm thấy phiên hóa đơn.');
    await this.assertCompany(user, found.companyId); // quyền theo công ty của phiên dùng chung
    if (!(await sql.deleteSession(this.pool, id))) throw new NotFoundException('Không tìm thấy phiên hóa đơn.');
    // Bỏ lượt của MỌI người đang mở phiên này.
    for (const [key, job] of this.jobOfSession) {
      if (!key.endsWith(`|${id}`)) continue;
      this.portal.dropJob(job.userId, job.jobId);
      this.jobOfSession.delete(key);
    }
    return { ok: true };
  }

  // ---------- Bản của phiên: mỗi lần lấy xong chụp lại cả bảng (so sánh, ghi chú, gắn sao, dùng lại, xóa lẻ) ----------

  /** Chụp bảng hiện tại của phiên (công ty, năm) thành một bản; số liệu "khác bao nhiêu" so với bản liền trước. */
  async snapshot(companyId: string, year: number, meta: sql.VersionMetaInput) {
    return this.transaction(async (client) => {
      const { rows } = await client.query<{ id: string }>(`SELECT id FROM invoice_sessions WHERE company_id = $1 AND year = $2`, [companyId, year]);
      if (!rows[0]) return null;
      const previous = await sql.latestVersion(client, rows[0].id);
      return sql.createVersion(client, rows[0].id, meta, (invoices, xml) => versionStats(invoices, xml, previous) as unknown as Record<string, unknown>);
    });
  }

  /** Trang Đồng bộ báo đã lấy xong một đợt (đã gửi hóa đơn vào phiên) → chụp bản. */
  async recordRun(user: UserView, companyId: string, year: number, input: { summary?: string; ok?: boolean; fetchMode?: string; skipFetched?: boolean; log?: string }) {
    await this.assertCompany(user, companyId);
    const version = await this.snapshot(companyId, year, {
      createdBy: user.name || user.email, source: 'sync', summary: String(input.summary || '').slice(0, 1000), ok: input.ok !== false,
      fetchMode: ['xml', 'detail', 'list'].includes(input.fetchMode || '') ? input.fetchMode : '', skipFetched: typeof input.skipFetched === 'boolean' ? input.skipFetched : null,
      log: typeof input.log === 'string' ? input.log : '',
    });
    if (!version) throw new NotFoundException('Không tìm thấy phiên hóa đơn.');
    return version;
  }

  /** Phiên của một bản + kiểm quyền theo công ty của phiên. */
  private async versionSession(user: UserView, versionId: string) {
    const version = await sql.getVersion(this.pool, versionId);
    if (!version) throw new NotFoundException('Không tìm thấy bản này (có thể đã bị xóa).');
    const { rows } = await this.pool.query<{ company_id: string; year: number }>(`SELECT company_id, year FROM invoice_sessions WHERE id = $1`, [version.sessionId]);
    if (!rows[0]) throw new NotFoundException('Không tìm thấy phiên hóa đơn.');
    await this.assertCompany(user, rows[0].company_id);
    return { version, companyId: rows[0].company_id, year: rows[0].year };
  }

  async listVersions(user: UserView, sessionId: string) {
    const { rows } = await this.pool.query<{ company_id: string }>(`SELECT company_id FROM invoice_sessions WHERE id = $1`, [sessionId]);
    if (!rows[0]) throw new NotFoundException('Không tìm thấy phiên hóa đơn.');
    await this.assertCompany(user, rows[0].company_id);
    return { versions: await sql.listVersions(this.pool, sessionId), keepDays: await this.keepDays() };
  }

  /** Nhật ký của lượt lấy đã lưu kèm bản. */
  async versionLog(user: UserView, versionId: string) {
    const { version } = await this.versionSession(user, versionId);
    return { id: version.id, createdAt: version.createdAt, source: version.source, summary: version.summary, log: await sql.getVersionLog(this.pool, versionId) };
  }

  async updateVersion(user: UserView, versionId: string, patch: { note?: string; starred?: boolean }) {
    await this.versionSession(user, versionId);
    const updated = await sql.updateVersion(this.pool, versionId, {
      note: typeof patch.note === 'string' ? patch.note : undefined,
      starred: typeof patch.starred === 'boolean' ? patch.starred : undefined,
    });
    if (!updated) throw new NotFoundException('Không tìm thấy bản này (có thể đã bị xóa).');
    return updated;
  }

  async deleteVersion(user: UserView, versionId: string) {
    await this.versionSession(user, versionId);
    await sql.deleteVersion(this.pool, versionId);
    await sql.gcBlobs(this.pool).catch(() => 0); // XML không còn bản nào dùng
    return { ok: true };
  }

  /** "Dùng bản này": bảng phiên + XML trở về đúng bản đó; ghi thêm một bản "dùng lại" để còn quay lại được. */
  async restoreVersion(user: UserView, versionId: string) {
    const { version, companyId, year } = await this.versionSession(user, versionId);
    const at = new Date(version.createdAt).toLocaleString('vi-VN', { timeZone: 'Asia/Ho_Chi_Minh', dateStyle: 'short', timeStyle: 'short' });
    await this.transaction(async (client) => {
      await sql.restoreVersion(client, versionId);
      const previous = await sql.latestVersion(client, version.sessionId);
      await sql.createVersion(client, version.sessionId, {
        createdBy: user.name || user.email, source: 'restore', ok: true, fetchMode: version.fetchMode, skipFetched: version.skipFetched,
        summary: `Dùng lại bản lúc ${at}${version.note ? ` (ghi chú: ${version.note.slice(0, 200)})` : ''}`,
      }, (invoices, xml) => versionStats(invoices, xml, previous) as unknown as Record<string, unknown>);
    });
    return this.present(user, await sql.loadSession<SessionInvoice>(this.pool, companyId, year));
  }

  /** So hai bản cùng phiên: bản tạo trước là "cũ", bản tạo sau là "mới" (bấm theo thứ tự nào cũng vậy). */
  async compareVersions(user: UserView, firstId: string, secondId: string) {
    const first = await this.versionSession(user, firstId);
    const second = await this.versionSession(user, secondId);
    if (first.version.sessionId !== second.version.sessionId) throw new BadRequestException('Chỉ so được hai bản của cùng một phiên (cùng công ty, cùng năm).');
    const [a, b] = await Promise.all([sql.getVersion(this.pool, firstId, true), sql.getVersion(this.pool, secondId, true)]);
    if (!a || !b) throw new NotFoundException('Không tìm thấy bản này (có thể đã bị xóa).');
    const [older, newer] = a.createdAt <= b.createdAt ? [a, b] : [b, a];
    const strip = ({ invoices: _i, xml: _x, ...meta }: typeof a) => meta;
    const diff = diffVersions(older.invoices, older.xml, newer.invoices, newer.xml, {
      before: { label: older.createdAt, fetchMode: older.fetchMode, skipFetched: older.skipFetched },
      after: { label: newer.createdAt, fetchMode: newer.fetchMode, skipFetched: newer.skipFetched },
    });
    return { before: strip(older), after: strip(newer), ...diff };
  }

  /** Đến giờ (11–12 giờ trưa VN, hoặc bật máy muộn mà hôm nay chưa dọn) → xóa phiên không sửa quá N ngày. */
  async maybeCleanup(now = new Date()) {
    if (this.cleaning) return 0;
    this.cleaning = true;
    try {
      if (!cleanupDue(now, await sql.getSetting(this.pool, CLEANUP_DATE))) return 0;
      const days = await this.keepDays();
      // Phiên có bản gắn sao không tự xóa; bản không gắn sao quá N ngày tự xóa (luôn giữ bản mới nhất của mỗi phiên).
      const removed = await sql.deleteExpired(this.pool, days);
      const prunedVersions = await sql.pruneVersions(this.pool, days);
      await sql.gcBlobs(this.pool);
      await sql.setSetting(this.pool, CLEANUP_DATE, vietnamDate(now));
      if (removed || prunedVersions) {
        await this.audit.record({ action: 'invoice_session.cleanup', summary: `Tự xóa ${removed} phiên hóa đơn và ${prunedVersions} bản không gắn sao quá ${days} ngày` });
        this.logger.log(`Tự xóa ${removed} phiên hóa đơn, ${prunedVersions} bản quá ${days} ngày.`);
      }
      return removed;
    } catch (error) {
      this.logger.error(`Không dọn được phiên hóa đơn: ${error instanceof Error ? error.message : String(error)}`);
      return 0;
    } finally {
      this.cleaning = false;
    }
  }

  /** Phiên → thông tin hiển thị + lượt trong bộ nhớ (khóa XML theo invoiceKey của TaxPortalService). */
  private async present(user: UserView, stored: Stored) {
    if (!stored) return { session: null, job: null, changes: [] };
    const invoices = stored.invoices as unknown as PortalInvoice[];
    const xml = new Map<string, Buffer>();
    for (const invoice of invoices) {
      const data = stored.xml.get(sessionKey(invoice as unknown as SessionInvoice));
      if (data) xml.set(invoiceKey(invoice), data);
    }
    const { months, otherYears } = countByMonth(stored.invoices, stored.year);
    const days = await this.keepDays();
    const session: SessionInfo = {
      id: stored.id,
      companyId: stored.companyId,
      year: stored.year,
      invoiceCount: invoices.length,
      months,
      otherYears,
      xmlCount: xml.size,
      updatedAt: stored.updatedAt.toISOString(),
      expiresAt: new Date(stored.updatedAt.getTime() + days * 86_400_000).toISOString(),
      starred: await sql.starredCount(this.pool, stored.id),
    };
    const key = `${user.id}|${stored.id}`;
    const previous = this.jobOfSession.get(key);
    if (previous) this.portal.dropJob(user.id, previous.jobId);
    const job = this.portal.registerJob(user.id, invoices, xml, `Phiên năm ${stored.year}: ${invoices.length} hóa đơn.`);
    this.jobOfSession.set(key, { userId: user.id, jobId: job.id });
    // Lịch sử thay đổi hóa đơn giữa các lần đồng bộ (mới nhất trước) — bảng "Hóa đơn thay đổi" trên trang phiên.
    return { session, job, changes: stored.changes };
  }

  /** Nhân viên chỉ dùng phiên của công ty được phân (admin / quản lý: mọi công ty). */
  private async assertCompany(user: UserView, companyId: string) {
    const allowed = await this.auth.companyIdsFor(user);
    if (allowed && !allowed.has(companyId)) throw new ForbiddenException('Bạn chưa được phân quyền với công ty này.');
  }

  private async transaction<T>(fn: (client: import('pg').PoolClient) => Promise<T>) {
    const client = await this.pool.connect();
    try {
      await client.query('BEGIN');
      const result = await fn(client);
      await client.query('COMMIT');
      return result;
    } catch (error) {
      await client.query('ROLLBACK').catch(() => undefined);
      throw error;
    } finally {
      client.release();
    }
  }
}
