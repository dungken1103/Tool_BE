import { BadRequestException, Injectable, Logger, NotFoundException, OnModuleInit } from '@nestjs/common';
import { DatabaseService } from '../core/database/database.service';
import { SURNAME_SEED } from './surnames-seed';

export interface SurnameRow {
  id: number;
  name: string;
  source: 'seed' | 'user' | 'admin';
  addedBy: string | null;
  createdAt: string;
}

/** "đành" / "ĐÀNH" → "Đành": một tiếng, chỉ chữ cái, viết hoa chữ đầu. */
export function normalizeSurname(input: unknown) {
  const text = typeof input === 'string' ? input.normalize('NFC').trim() : '';
  if (!/^\p{L}{1,12}$/u.test(text)) throw new BadRequestException('Họ phải là một tiếng, chỉ gồm chữ cái (tối đa 12 chữ).');
  const lower = text.toLocaleLowerCase('vi');
  return { name: lower.charAt(0).toLocaleUpperCase('vi') + lower.slice(1), key: lower };
}

/** Bảng họ dùng gợi ý khi kiểm tra họ tên đọc từ CCCD. Ai cũng xem và thêm được; chỉ admin xóa. */
@Injectable()
export class SurnamesService implements OnModuleInit {
  private readonly logger = new Logger(SurnamesService.name);

  constructor(private readonly database: DatabaseService) {}

  async onModuleInit() {
    try {
      await this.database.pool.query(`
        CREATE TABLE IF NOT EXISTS labor_surnames (
          id SERIAL PRIMARY KEY,
          name TEXT NOT NULL,
          key TEXT NOT NULL UNIQUE,
          source TEXT NOT NULL,
          added_by TEXT,
          created_at TIMESTAMPTZ NOT NULL DEFAULT now()
        )
      `);
      const { rows } = await this.database.pool.query<{ count: string }>('SELECT count(*) FROM labor_surnames');
      if (Number(rows[0].count) === 0) {
        for (const surname of SURNAME_SEED) {
          const { name, key } = normalizeSurname(surname);
          await this.database.pool.query(`INSERT INTO labor_surnames (name, key, source) VALUES ($1, $2, 'seed') ON CONFLICT (key) DO NOTHING`, [name, key]);
        }
      }
    } catch (error) {
      this.logger.error(`Không tạo được bảng họ: ${error instanceof Error ? error.message : String(error)}`);
    }
  }

  async list(): Promise<SurnameRow[]> {
    const { rows } = await this.database.pool.query(
      `SELECT id, name, source, added_by AS "addedBy", created_at AS "createdAt" FROM labor_surnames ORDER BY name COLLATE "C"`,
    );
    return rows;
  }

  /** Thêm họ (đã có thì trả lại họ cũ, không báo lỗi). */
  async add(input: unknown, source: 'user' | 'admin', addedBy: string): Promise<SurnameRow> {
    const { name, key } = normalizeSurname(input);
    await this.database.pool.query(
      `INSERT INTO labor_surnames (name, key, source, added_by) VALUES ($1, $2, $3, $4) ON CONFLICT (key) DO NOTHING`,
      [name, key, source, addedBy],
    );
    const { rows } = await this.database.pool.query(
      `SELECT id, name, source, added_by AS "addedBy", created_at AS "createdAt" FROM labor_surnames WHERE key = $1`, [key],
    );
    return rows[0];
  }

  async remove(id: number) {
    const { rowCount } = await this.database.pool.query('DELETE FROM labor_surnames WHERE id = $1', [id]);
    if (!rowCount) throw new NotFoundException('Không có họ này trong bảng.');
  }
}
