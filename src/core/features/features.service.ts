import { Injectable, Logger, NotFoundException, OnModuleInit } from '@nestjs/common';
import { DatabaseService } from '../database/database.service';

/** Các card trên trang chủ và trạng thái mặc định khi admin chưa gạt lần nào (bản thử nghiệm: ẩn). */
const DEFAULTS = { statement: true, invoices: true, invoiceSync: false, labor: false, compare: true, stockIssue: false, debt: false };
/** Card nào hiện trên trang chủ của tài khoản admin (cài ở menu Tính năng). Hóa đơn điện tử mặc định ẩn: code vẫn giữ, chỉ không hiện giao diện. */
const ADMIN_DEFAULTS = { statement: true, invoices: false, invoiceSync: true, labor: true, compare: true, stockIssue: true, debt: true };
type FeatureId = keyof typeof DEFAULTS;

const isFeature = (id: string): id is FeatureId => Object.keys(DEFAULTS).includes(id);

/** Card nào hiện trên trang chủ cho mọi người. Chỉ ẩn / hiện card, không chặn chức năng (mở bằng URL vẫn dùng được). */
@Injectable()
export class FeaturesService implements OnModuleInit {
  private readonly logger = new Logger(FeaturesService.name);

  constructor(private readonly database: DatabaseService) {}

  async onModuleInit() {
    try {
      await this.database.pool.query(`
        CREATE TABLE IF NOT EXISTS feature_visibility (
          id TEXT PRIMARY KEY,
          visible BOOLEAN NOT NULL,
          updated_at TIMESTAMPTZ NOT NULL DEFAULT now()
        )
      `);
    } catch (error) {
      this.logger.error(`Không tạo được bảng ẩn / hiện card: ${error instanceof Error ? error.message : String(error)}`);
    }
  }

  async list(): Promise<Record<FeatureId, boolean>> {
    const { rows } = await this.database.pool.query<{ id: string; visible: boolean }>('SELECT id, visible FROM feature_visibility');
    const result = { ...DEFAULTS };
    for (const { id, visible } of rows) if (isFeature(id)) result[id] = visible;
    return result;
  }

  async listAdmin(): Promise<Record<FeatureId, boolean>> {
    const { rows } = await this.database.pool.query<{ id: string; visible: boolean }>("SELECT id, visible FROM feature_visibility WHERE id LIKE 'admin:%'");
    const result = { ...ADMIN_DEFAULTS };
    for (const { id, visible } of rows) {
      const key = id.slice('admin:'.length);
      if (isFeature(key)) result[key] = visible;
    }
    return result;
  }

  async setAdmin(id: string, visible: boolean) {
    if (!isFeature(id)) throw new NotFoundException('Không có chức năng này.');
    await this.database.pool.query(
      `INSERT INTO feature_visibility (id, visible) VALUES ($1, $2)
       ON CONFLICT (id) DO UPDATE SET visible = EXCLUDED.visible, updated_at = now()`,
      [`admin:${id}`, visible],
    );
    return this.listAdmin();
  }

  async set(id: string, visible: boolean) {
    if (!isFeature(id)) throw new NotFoundException('Không có chức năng này.');
    await this.database.pool.query(
      `INSERT INTO feature_visibility (id, visible) VALUES ($1, $2)
       ON CONFLICT (id) DO UPDATE SET visible = EXCLUDED.visible, updated_at = now()`,
      [id, visible],
    );
    return this.list();
  }
}
