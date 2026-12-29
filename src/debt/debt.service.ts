import { createHash } from 'crypto';
import { BadRequestException, Injectable, Logger, OnModuleInit } from '@nestjs/common';
import { DatabaseService } from '../core/database/database.service';

/** Các cột của từng loại file (khớp FORM_FIELDS ở web). */
const FIELDS: Record<string, string[]> = {
  receipts: ['date', 'amount', 'description', 'party', 'voucher', 'code', 'type', 'reason'],
  sales: ['date', 'number', 'total', 'pretax', 'tax', 'series', 'name', 'taxCode', 'code', 'voucher', 'paid', 'status', 'note'],
};
const MAX_COLUMN = 500;

interface Row { id: string; kind: string; headers: string; columns: Record<string, number>; sample_name: string; updated_by: string; updated_at: Date }

/** Mẫu cột file sao kê / danh sách hóa đơn. Mỗi công ty có các mẫu riêng, nhận ra theo dòng tiêu đề. */
@Injectable()
export class DebtService implements OnModuleInit {
  private readonly logger = new Logger(DebtService.name);

  constructor(private readonly database: DatabaseService) {}

  async onModuleInit() {
    try {
      await this.database.pool.query(`
        CREATE TABLE IF NOT EXISTS debt_file_forms (
          id TEXT PRIMARY KEY,
          company_id TEXT NOT NULL DEFAULT '',
          kind TEXT NOT NULL,
          headers TEXT NOT NULL,
          columns JSONB NOT NULL,
          sample_name TEXT NOT NULL DEFAULT '',
          updated_by TEXT NOT NULL DEFAULT '',
          updated_at TIMESTAMPTZ NOT NULL DEFAULT now()
        )
      `);
      // Bản 20261228-1705 lưu mẫu dùng chung, không rõ của công ty nào: để công ty trống, không hiện ở công ty nào.
      await this.database.pool.query(`ALTER TABLE debt_file_forms ADD COLUMN IF NOT EXISTS company_id TEXT NOT NULL DEFAULT ''`);
    } catch (error) {
      this.logger.error(`Không tạo được bảng mẫu cột đối soát công nợ: ${error instanceof Error ? error.message : String(error)}`);
    }
  }

  private toForm(row: Row) {
    return { id: row.id, kind: row.kind, headers: row.headers, columns: row.columns, sampleName: row.sample_name, updatedBy: row.updated_by, updatedAt: row.updated_at.toISOString() };
  }

  async list(companyId: string) {
    const { rows } = await this.database.pool.query<Row>('SELECT * FROM debt_file_forms WHERE company_id = $1 ORDER BY updated_at DESC', [companyId]);
    return rows.map((row) => this.toForm(row));
  }

  async save(companyId: string, body: { kind?: unknown; headers?: unknown; columns?: unknown; sampleName?: unknown }, user: string) {
    const kind = body?.kind === 'receipts' || body?.kind === 'sales' ? body.kind : '';
    const headers = typeof body?.headers === 'string' ? body.headers.trim() : '';
    if (!companyId) throw new BadRequestException('Chưa chọn công ty.');
    if (!kind) throw new BadRequestException('Thiếu loại file của mẫu.');
    if (!headers || headers.length > 10_000) throw new BadRequestException('Mẫu phải có dòng tiêu đề.');
    const given = (body.columns && typeof body.columns === 'object' ? body.columns : {}) as Record<string, unknown>;
    const columns: Record<string, number> = {};
    for (const field of FIELDS[kind]) {
      const column = given[field];
      if (typeof column === 'number' && Number.isInteger(column) && column >= 0 && column < MAX_COLUMN) columns[field] = column;
    }
    const needed = kind === 'receipts' ? columns.amount !== undefined : columns.number !== undefined && (columns.total !== undefined || columns.pretax !== undefined);
    if (columns.date === undefined || !needed) throw new BadRequestException(kind === 'receipts' ? 'Mẫu phải có cột ngày và cột số tiền vào.' : 'Mẫu phải có cột ngày, số hóa đơn và số tiền.');
    const id = createHash('sha256').update(`${companyId}\n${kind}\n${headers}`).digest('hex').slice(0, 32);
    const { rows } = await this.database.pool.query<Row>(
      `INSERT INTO debt_file_forms (id, company_id, kind, headers, columns, sample_name, updated_by, updated_at)
       VALUES ($1, $2, $3, $4, $5, $6, $7, now())
       ON CONFLICT (id) DO UPDATE SET columns = EXCLUDED.columns, sample_name = EXCLUDED.sample_name, updated_by = EXCLUDED.updated_by, updated_at = now()
       RETURNING *`,
      [id, companyId, kind, headers, JSON.stringify(columns), typeof body.sampleName === 'string' ? body.sampleName.slice(0, 200) : '', user.slice(0, 200)],
    );
    return this.toForm(rows[0]);
  }

  async remove(companyId: string, id: string) {
    await this.database.pool.query('DELETE FROM debt_file_forms WHERE id = $1 AND company_id = $2', [id, companyId]);
    return { ok: true };
  }
}
