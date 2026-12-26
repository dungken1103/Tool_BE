import { Injectable, Logger, OnModuleInit } from '@nestjs/common';
import { DatabaseService } from '../database/database.service';

export interface AuditEntry {
  userId?: number | null;
  userEmail?: string | null;
  /** Mã hành động, vd "auth.login", "company.rules.save", "export.payments". */
  action: string;
  /** Mô tả dễ đọc (tiếng Việt). */
  summary: string;
  entityType?: string | null;
  entityId?: string | null;
  ip?: string | null;
  /** Địa chỉ MAC / tên máy tra theo IP trong mạng nội bộ (device-lookup.ts); không tra được thì null. */
  mac?: string | null;
  device?: string | null;
  success?: boolean;
  /** Chi tiết thêm (không chứa mật khẩu / token). */
  detail?: Record<string, unknown> | null;
}

export interface AuditRow {
  id: number;
  at: string;
  userId: number | null;
  userEmail: string | null;
  action: string;
  summary: string;
  entityType: string | null;
  entityId: string | null;
  ip: string | null;
  mac: string | null;
  device: string | null;
  success: boolean;
  count: number;
  detail: Record<string, unknown> | null;
}

/** Thao tác lặp liên tục (tự lưu phiên mỗi vài giây) gộp thành một dòng nhật ký trong khoảng này. */
const COALESCE_MINUTES = 10;
/** Nhật ký giữ tối đa bao lâu. */
const KEEP_DAYS = 365;

/** Nhật ký thao tác: ai làm gì, lúc nào, trên đối tượng nào. */
export interface AuditFilter { limit?: number; userId?: number; action?: string; entityType?: string; entityId?: string; search?: string; failedOnly?: boolean }

@Injectable()
export class AuditService implements OnModuleInit {
  private readonly logger = new Logger(AuditService.name);

  constructor(private readonly database: DatabaseService) {}

  private get pool() {
    return this.database.pool;
  }

  async onModuleInit() {
    try {
      await this.pool.query(`
        CREATE TABLE IF NOT EXISTS audit_logs (
          id BIGSERIAL PRIMARY KEY,
          at TIMESTAMPTZ NOT NULL DEFAULT now(),
          first_at TIMESTAMPTZ NOT NULL DEFAULT now(),
          user_id INTEGER,
          user_email TEXT,
          action TEXT NOT NULL,
          summary TEXT NOT NULL,
          entity_type TEXT,
          entity_id TEXT,
          ip TEXT,
          success BOOLEAN NOT NULL DEFAULT true,
          count INTEGER NOT NULL DEFAULT 1,
          detail JSONB
        );
        ALTER TABLE audit_logs ADD COLUMN IF NOT EXISTS mac TEXT;
        ALTER TABLE audit_logs ADD COLUMN IF NOT EXISTS device TEXT;
        CREATE INDEX IF NOT EXISTS audit_logs_at ON audit_logs (at DESC);
        CREATE INDEX IF NOT EXISTS audit_logs_entity ON audit_logs (entity_type, entity_id, at DESC);
        DELETE FROM audit_logs WHERE at < now() - interval '${KEEP_DAYS} days';
      `);
    } catch (error) {
      this.logger.error(`Không tạo được bảng nhật ký (kiểm tra DATABASE_URL): ${error instanceof Error ? error.message : error}`);
    }
  }

  /** Ghi nhật ký; lỗi ghi nhật ký không làm hỏng thao tác chính. */
  async record(entry: AuditEntry, options: { coalesce?: boolean; coalesceMinutes?: number } = {}) {
    try {
      const values = [
        entry.userId ?? null,
        entry.userEmail ?? null,
        entry.action,
        entry.summary.slice(0, 500),
        entry.entityType ?? null,
        entry.entityId ?? null,
        entry.ip ?? null,
        entry.success ?? true,
        entry.detail ? JSON.stringify(entry.detail) : null,
        entry.mac ?? null,
        entry.device ?? null,
      ];
      if (options.coalesce) {
        // Cùng người, cùng hành động, cùng đối tượng trong COALESCE_MINUTES phút → cập nhật dòng cũ (giờ sửa cuối, số lần).
        // coalesceMinutes: thao tác kéo dài (vd 1 lượt máy chạy hóa đơn nhiều giờ, khóa theo mã lượt) gộp lâu hơn.
        const minutes = Math.max(1, Math.min(24 * 60, Math.round(options.coalesceMinutes ?? COALESCE_MINUTES)));
        const updated = await this.pool.query(
          `UPDATE audit_logs SET at = now(), count = count + 1, summary = $3, detail = $7::jsonb, ip = $8, mac = $9, device = $10
           WHERE id = (
             SELECT id FROM audit_logs
             WHERE user_id IS NOT DISTINCT FROM $1::integer AND action = $2 AND entity_type IS NOT DISTINCT FROM $4::text
               AND entity_id IS NOT DISTINCT FROM $5::text AND success = $6 AND at > now() - interval '${minutes} minutes'
             ORDER BY at DESC LIMIT 1
           )`,
          [values[0], values[2], values[3], values[4], values[5], values[7], values[8], values[6], values[9], values[10]],
        );
        if (updated.rowCount) return;
      }
      await this.pool.query(
        `INSERT INTO audit_logs (user_id, user_email, action, summary, entity_type, entity_id, ip, success, detail, mac, device)
         VALUES ($1, $2, $3, $4, $5, $6, $7, $8, $9::jsonb, $10, $11)`,
        values,
      );
    } catch (error) {
      this.logger.warn(`Không ghi được nhật ký: ${error instanceof Error ? error.message : error}`);
    }
  }

  async list(filter: AuditFilter) {
    return (await this.query(filter, false)).rows;
  }

  /** Một trang nhật ký (mới nhất trước) + tổng số dòng khớp bộ lọc — để phân trang. */
  async page(filter: AuditFilter, offset: number) {
    return this.query({ ...filter, offset }, true);
  }

  private async query(filter: AuditFilter & { offset?: number }, withTotal: boolean): Promise<{ rows: AuditRow[]; total: number }> {
    const where: string[] = [];
    const params: unknown[] = [];
    /** `sql` dùng "$" làm chỗ giữ tham số; mỗi "$" được thay bằng $n của cùng một giá trị. */
    const add = (sql: string, value: unknown) => {
      params.push(value);
      where.push(sql.split('$').join(`$${params.length}`));
    };
    if (filter.userId) add('user_id = $', filter.userId);
    if (filter.action) add('action LIKE $', `${filter.action}%`);
    if (filter.entityType) add('entity_type = $', filter.entityType);
    if (filter.entityId) add('entity_id = $', filter.entityId);
    if (filter.search) add('(summary ILIKE $ OR user_email ILIKE $ OR ip ILIKE $ OR mac ILIKE $ OR device ILIKE $)', `%${filter.search}%`);
    if (filter.failedOnly) where.push('success = false');
    const whereSql = where.length ? `WHERE ${where.join(' AND ')}` : '';
    const total = withTotal ? Number((await this.pool.query(`SELECT count(*)::int AS n FROM audit_logs ${whereSql}`, params)).rows[0]?.n || 0) : 0;
    const listParams = [...params, Math.min(Math.max(filter.limit || 200, 1), 1000), Math.max(0, Math.floor(filter.offset || 0))];
    const { rows } = await this.pool.query(
      `SELECT * FROM audit_logs ${whereSql} ORDER BY at DESC, id DESC LIMIT $${listParams.length - 1} OFFSET $${listParams.length}`,
      listParams,
    );
    return { total, rows: rows.map((row): AuditRow => ({
      id: Number(row.id),
      at: row.at.toISOString(),
      userId: row.user_id,
      userEmail: row.user_email,
      action: row.action,
      summary: row.summary,
      entityType: row.entity_type,
      entityId: row.entity_id,
      ip: row.ip,
      mac: row.mac,
      device: row.device,
      success: row.success,
      count: row.count,
      detail: row.detail,
    })) };
  }

  /** Lần sửa cuối của một đối tượng (vd công ty): ai, lúc nào, làm gì. */
  async last(entityType: string, entityId: string) {
    const [row] = await this.list({ entityType, entityId, limit: 1 });
    return row || null;
  }
}
