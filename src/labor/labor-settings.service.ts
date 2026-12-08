import { Injectable, Logger, OnModuleInit } from '@nestjs/common';
import { DatabaseService } from '../core/database/database.service';

export interface LaborSettings {
  /** true = người dùng tự đặt tên file Word khi tải; false = tên tự động (admin bật / tắt). */
  customWordName: boolean;
}

const DEFAULTS: LaborSettings = { customWordName: true };

/** Cài đặt chung của thẻ "Thông tin người lao động" (admin chỉnh, mọi người dùng đọc). */
@Injectable()
export class LaborSettingsService implements OnModuleInit {
  private readonly logger = new Logger(LaborSettingsService.name);

  constructor(private readonly database: DatabaseService) {}

  async onModuleInit() {
    try {
      await this.database.pool.query('CREATE TABLE IF NOT EXISTS labor_settings (key TEXT PRIMARY KEY, value TEXT NOT NULL)');
    } catch (error) {
      this.logger.error(`Không tạo được bảng cài đặt: ${error instanceof Error ? error.message : String(error)}`);
    }
  }

  async get(): Promise<LaborSettings> {
    try {
      const { rows } = await this.database.pool.query<{ key: string; value: string }>('SELECT key, value FROM labor_settings');
      const map = new Map(rows.map((row) => [row.key, row.value]));
      return { customWordName: map.has('customWordName') ? map.get('customWordName') === '1' : DEFAULTS.customWordName };
    } catch {
      return DEFAULTS;
    }
  }

  async set(patch: Partial<LaborSettings>): Promise<LaborSettings> {
    if (typeof patch.customWordName === 'boolean') {
      await this.database.pool.query(
        `INSERT INTO labor_settings (key, value) VALUES ('customWordName', $1) ON CONFLICT (key) DO UPDATE SET value = EXCLUDED.value`,
        [patch.customWordName ? '1' : '0'],
      );
    }
    return this.get();
  }
}
