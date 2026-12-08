import { ForbiddenException, Injectable, Logger, NotFoundException, OnModuleDestroy, OnModuleInit } from '@nestjs/common';
import { AuditService } from '../../core/audit/audit.service';
import { AuthService } from '../../core/auth/auth.service';
import type { UserView } from '../../core/auth/auth.types';
import { DatabaseService } from '../../core/database/database.service';
import { PortalInvoice, TaxPortalService, invoiceKey } from '../taxportal/taxportal.service';
import { SessionInvoice, clampKeepDays, cleanupDue, countByMonth, sessionKey, vietnamDate } from './invoice-session.logic';
import * as sql from './invoice-sessions.sql';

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
  /** Ngày tự xóa nếu không sửa gì thêm. */
  expiresAt: string;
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
  /** Lượt trong bộ nhớ đang đại diện cho từng phiên: dựng lượt mới thì bỏ lượt cũ (tránh mỗi lần mở lại giữ thêm một bản XML). */
  private readonly jobOfSession = new Map<string, string>();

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
    const stored = await sql.loadSession<SessionInvoice>(this.pool, user.id, companyId, year);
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
      sql.appendToSession(client, user.id, companyId, year, raw.invoices as unknown as SessionInvoice[], xmlByKey));
    return this.present(user, await sql.loadSession<SessionInvoice>(this.pool, user.id, companyId, year));
  }

  async removeMonth(user: UserView, id: string, month: number) {
    const session = await this.transaction(async (client) => {
      const found = await client.query<{ year: number }>(`SELECT year FROM invoice_sessions WHERE id = $1 AND owner_id = $2`, [id, user.id]);
      if (!found.rows[0]) return null;
      return sql.removeMonth(client, user.id, id, found.rows[0].year, month);
    });
    if (!session) throw new NotFoundException('Không tìm thấy phiên hóa đơn.');
    return this.present(user, await sql.loadSession<SessionInvoice>(this.pool, user.id, session.companyId, session.year));
  }

  async remove(user: UserView, id: string) {
    if (!(await sql.deleteSession(this.pool, user.id, id))) throw new NotFoundException('Không tìm thấy phiên hóa đơn.');
    const job = this.jobOfSession.get(id);
    if (job) this.portal.dropJob(user.id, job);
    this.jobOfSession.delete(id);
    return { ok: true };
  }

  /** Đến giờ (11–12 giờ trưa VN, hoặc bật máy muộn mà hôm nay chưa dọn) → xóa phiên không sửa quá N ngày. */
  async maybeCleanup(now = new Date()) {
    if (this.cleaning) return 0;
    this.cleaning = true;
    try {
      if (!cleanupDue(now, await sql.getSetting(this.pool, CLEANUP_DATE))) return 0;
      const days = await this.keepDays();
      const removed = await sql.deleteExpired(this.pool, days);
      await sql.setSetting(this.pool, CLEANUP_DATE, vietnamDate(now));
      if (removed) {
        await this.audit.record({ action: 'invoice_session.cleanup', summary: `Tự xóa ${removed} phiên hóa đơn không sửa quá ${days} ngày` });
        this.logger.log(`Tự xóa ${removed} phiên hóa đơn quá ${days} ngày.`);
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
    if (!stored) return { session: null, job: null };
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
    };
    const previous = this.jobOfSession.get(stored.id);
    if (previous) this.portal.dropJob(user.id, previous);
    const job = this.portal.registerJob(user.id, invoices, xml, `Phiên năm ${stored.year}: ${invoices.length} hóa đơn.`);
    this.jobOfSession.set(stored.id, job.id);
    return { session, job };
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
