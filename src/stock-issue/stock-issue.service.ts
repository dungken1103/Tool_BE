import { BadRequestException, Injectable, Logger, OnModuleInit } from '@nestjs/common';
import { Schema, Type } from '@google/genai';
import { DatabaseService } from '../core/database/database.service';
import { GeminiService, GeminiTrace } from '../core/gemini/gemini.service';
import { COLUMN_KEYS, FIELD_KEYS, FormRule, StoredForm, cleanRule } from './stock-issue.types';
import { DOC_INSTRUCTION, DOC_SCHEMA, docChatPrompt, docPrompt } from './stock-issue.doc-ai';
import { SheetMatch, docMatchTable } from './stock-issue.doc-match';
import { DocRule, ExcelSample, cleanDocRule, excelForAi, excelSample, isDocRule, readExcelBook } from './stock-issue.doc';
import { LEARN_SCAN_INSTRUCTION, LEARN_SCAN_SCHEMA, SCAN_INSTRUCTION, ScanPageResult, cleanPages, cleanSpec, learnedRule, scanRequest, scanSchema } from './stock-issue.scan';
import type { WorkBook } from 'xlsx';

const SOURCES: StoredForm['source'][] = ['auto', 'ai', 'manual', 'copy'];
/** Số dòng chữ PDF mẫu tối đa nhận để dựng bảng đối chiếu (lời nhắc chỉ đưa phần đầu, có ghi rõ đã cắt). */
const MAX_PDF_LINES = 20000;

/** Nhật ký một lượt AI lập mẫu: model đã trả lời, tổng số giây, từng lần gọi Google (gồm các lần quá tải). */
export interface LearnAiInfo { model: string | null; seconds: number; calls: GeminiTrace[] }

const nullable = (description: string): Schema => ({ type: Type.STRING, nullable: true, description });

const RESPONSE_SCHEMA: Schema = {
  type: Type.OBJECT,
  properties: {
    title: { type: Type.STRING, description: 'Tiêu đề in trên phiếu, vd "PHIẾU XUẤT KHO".' },
    fields: {
      type: Type.ARRAY,
      items: {
        type: Type.OBJECT,
        properties: {
          key: { type: Type.STRING, enum: [...FIELD_KEYS] },
          label: { type: Type.STRING, description: 'Nhãn đứng ngay trước giá trị, chép nguyên văn (kể cả dấu hai chấm).' },
          until: nullable('Nhãn đứng ngay sau giá trị (cùng dòng hoặc dòng dưới) để biết giá trị dừng ở đâu.'),
          after: nullable('Chữ đứng trước nhãn trong phiếu, dùng để tránh nhầm với nhãn giống nhau ở chỗ khác.'),
          pattern: nullable('Biểu thức chính quy JavaScript lọc giá trị, chỉ khi thật cần.'),
        },
        required: ['key', 'label'],
      },
    },
    columns: {
      type: Type.ARRAY,
      items: {
        type: Type.OBJECT,
        properties: {
          header: { type: Type.STRING, description: 'Tiêu đề cột in trên phiếu, chép nguyên văn.' },
          field: { type: Type.STRING, enum: [...COLUMN_KEYS] },
        },
        required: ['header', 'field'],
      },
    },
    tableEnd: { type: Type.ARRAY, items: { type: Type.STRING } },
    decimal: { type: Type.STRING, enum: ['.', ','] },
    ignore: { type: Type.ARRAY, items: { type: Type.STRING } },
  },
  required: ['title', 'fields', 'columns', 'tableEnd', 'decimal'],
};

const SYSTEM_INSTRUCTION = `Bạn lập "mẫu đọc" cho phiếu xuất kho PDF của một công ty. Một chương trình (không phải AI) sẽ dùng mẫu này để đọc hàng trăm phiếu cùng mẫu, nên mọi chữ bạn ghi phải CHÉP NGUYÊN VĂN từ phiếu mẫu (đúng dấu, đúng hoa / thường, đúng dấu câu).

Dữ liệu vào: chữ của phiếu mẫu theo thứ tự in, mỗi dòng bắt đầu bằng [trang N], các mẩu chữ trong một dòng cách nhau " | ". Khi so nhãn, chương trình ghép các mẩu trên một dòng bằng MỘT dấu cách, nên nhãn trải qua nhiều mẩu thì ghi liền bằng dấu cách, KHÔNG ghi " | ".

Cách chương trình dùng mẫu:
- fields: mỗi thông tin đầu phiếu lấy phần chữ đứng SAU "label" tới hết dòng; nếu có "until" thì dừng trước chữ "until" (tìm trong dòng đó và tối đa 2 dòng dưới). Nhãn đứng đầu dòng được ưu tiên. "after": chỉ tìm nhãn nằm sau chữ này.
  key: soPhieu = số phiếu (BẮT BUỘC); ngay = ngày lập phiếu (BẮT BUỘC; nếu phiếu in "Ngày 14 tháng 11 năm 2026" thì label "Ngày" và after = tiêu đề phiếu, để không nhầm "Ngày in" hay ngày ký cuối phiếu); maKhach = mã khách hàng / mã đối tượng; tenKhach = họ tên người nhận / khách hàng / bộ phận; noiDung = nội dung / lý do xuất; kho = xuất tại kho; donVi = tên đơn vị (công ty) ở góc trên; diaChi = địa chỉ đơn vị; dienThoai = điện thoại đơn vị; tongTienChu = tổng tiền bằng chữ; chungTuGoc = số chứng từ gốc kèm theo.
  Hai nhãn cùng một dòng (vd "Họ và tên: A    Mã số: B"): nhãn trước ghi until = nhãn sau. Giá trị xuống dòng (vd tên công ty dài): until = nhãn của dòng kế tiếp có nhãn.
  Phiếu không có thông tin nào thì bỏ qua key đó.
- columns: tiêu đề các cột của bảng hàng, từ TRÁI sang PHẢI, mỗi cột một mục. Tiêu đề in 2 dòng thì ghép bằng dấu cách. field: stt = số thứ tự; ten = tên vật tư, hàng hóa; ma = mã hàng / mã hiệu / mã số; dvt = đơn vị tính; donGia = đơn giá; soLuong = số lượng (có 2 cột "Yêu cầu" và "Thực xuất" thì "Thực xuất" là soLuong, "Yêu cầu" là bo, KHÔNG ghi cột cha "Số lượng"); chietKhau = khuyến mại / chiết khấu; thanhTien = thành tiền; bo = cột khác không cần.
- tableEnd: chữ đứng đầu dòng cộng ngay dưới bảng (vd "Cộng", "Tổng cộng"), chép nguyên văn.
- decimal: dấu thập phân trong các số của bảng ("." nếu số in kiểu 0.5 hoặc 1,200,000; "," nếu kiểu 0,5 hoặc 1.200.000).
- ignore: chỉ những chữ lặp lại ở đầu / chân mỗi trang không thuộc phiếu (giờ in, đường dẫn, số trang của trình duyệt chương trình đã tự bỏ). Không có thì để trống.`;

/** Mẫu đọc phiếu xuất kho PDF theo công ty (chữ nhãn + tiêu đề cột) và bước "AI đọc phiếu mẫu". */
@Injectable()
export class StockIssueService implements OnModuleInit {
  private readonly logger = new Logger(StockIssueService.name);

  constructor(private readonly database: DatabaseService, private readonly gemini: GeminiService) {}

  async onModuleInit() {
    try {
      await this.database.pool.query(`
        CREATE TABLE IF NOT EXISTS stock_issue_forms (
          company_id TEXT PRIMARY KEY,
          rule JSONB NOT NULL,
          sample_name TEXT NOT NULL DEFAULT '',
          source TEXT NOT NULL DEFAULT 'manual',
          updated_by TEXT NOT NULL DEFAULT '',
          updated_at TIMESTAMPTZ NOT NULL DEFAULT now()
        )
      `);
    } catch (error) {
      this.logger.error(`Không tạo được bảng mẫu đọc phiếu xuất kho: ${error instanceof Error ? error.message : String(error)}`);
    }
  }

  private toForm(row: { company_id: string; rule: unknown; sample_name: string; source: string; updated_by: string; updated_at: Date }): StoredForm {
    return {
      companyId: row.company_id,
      rule: isDocRule(row.rule) ? cleanDocRule(row.rule) : cleanRule(row.rule),
      sampleName: row.sample_name,
      source: (SOURCES as string[]).includes(row.source) ? (row.source as StoredForm['source']) : 'manual',
      updatedBy: row.updated_by,
      updatedAt: row.updated_at.toISOString(),
    };
  }

  /** allowed = null: xem được mọi công ty. */
  async list(allowed: Set<string> | null): Promise<StoredForm[]> {
    const { rows } = await this.database.pool.query('SELECT * FROM stock_issue_forms ORDER BY updated_at DESC');
    return rows.map((row) => this.toForm(row)).filter((form) => !allowed || allowed.has(form.companyId));
  }

  async get(companyId: string): Promise<StoredForm | null> {
    const { rows } = await this.database.pool.query('SELECT * FROM stock_issue_forms WHERE company_id = $1', [companyId]);
    return rows[0] ? this.toForm(rows[0]) : null;
  }

  async save(companyId: string, body: { rule?: unknown; sampleName?: unknown; source?: unknown }, user: string): Promise<StoredForm> {
    if (!companyId) throw new BadRequestException('Chưa chọn công ty.');
    let rule: FormRule | DocRule;
    if (isDocRule(body?.rule)) {
      // Mẫu tổng quát (giấy tờ bất kỳ + bố cục Excel riêng).
      rule = cleanDocRule(body?.rule);
      if (!rule.fields.length) throw new BadRequestException('Mẫu đọc chưa có thông tin nào để lấy.');
      if (!rule.sheets.length) throw new BadRequestException('Mẫu đọc chưa có sheet Excel nào.');
    } else {
      rule = cleanRule(body?.rule);
      if (!rule.columns.some((column) => column.field === 'soLuong')) throw new BadRequestException('Mẫu đọc phải có cột "Số lượng".');
      if (!rule.fields.soPhieu) throw new BadRequestException('Mẫu đọc phải có nhãn của số phiếu.');
    }
    const source = (SOURCES as unknown[]).includes(body?.source) ? (body.source as StoredForm['source']) : 'manual';
    const sampleName = typeof body?.sampleName === 'string' ? body.sampleName.slice(0, 200) : '';
    const { rows } = await this.database.pool.query(
      `INSERT INTO stock_issue_forms (company_id, rule, sample_name, source, updated_by, updated_at)
       VALUES ($1, $2, $3, $4, $5, now())
       ON CONFLICT (company_id) DO UPDATE SET rule = EXCLUDED.rule, sample_name = EXCLUDED.sample_name,
         source = EXCLUDED.source, updated_by = EXCLUDED.updated_by, updated_at = now()
       RETURNING *`,
      [companyId, JSON.stringify(rule), sampleName, source, user.slice(0, 200)],
    );
    return this.toForm(rows[0]);
  }

  async remove(companyId: string) {
    await this.database.pool.query('DELETE FROM stock_issue_forms WHERE company_id = $1', [companyId]);
  }

  /**
   * MỘT NGUỒN lời nhắc lập mẫu tổng quát: chữ PDF mẫu (đánh số dòng) + Excel mẫu + bảng đối chiếu tính sẵn bằng code.
   * mode "api": phần nội dung web gửi Gemini (lời dặn đi riêng qua systemInstruction) — bắt buộc có Excel mẫu;
   * mode "chat": lời nhắc đầy đủ để người dùng chép sang Gemini web (lời dặn + nội dung + cách trả lời);
   *   chưa có Excel mẫu thì lời nhắc ghi rõ "KHÔNG CÓ BẢNG ĐỐI CHIẾU" và dặn người dùng đính kèm file Excel.
   * Bảng đối chiếu dò trên toàn bộ chữ PDF (tối đa MAX_PDF_LINES dòng); lời nhắc chỉ đưa phần đầu và ghi rõ đã cắt.
   */
  buildDocPrompt(lines: unknown, excel: Buffer | undefined, options: { feedback?: unknown; mode: 'api' | 'chat'; pdfName?: unknown }) {
    const all = (Array.isArray(lines) ? lines : []).filter((line): line is string => typeof line === 'string');
    if (all.length > MAX_PDF_LINES) throw new BadRequestException(`PDF mẫu quá dài (${all.length} dòng chữ, tối đa ${MAX_PDF_LINES}) — hãy chọn một PDF mẫu ngắn hơn.`);
    const text = all.map((line) => line.slice(0, 500));
    if (text.length < 5) throw new BadRequestException('PDF mẫu gần như không có chữ (có thể là ảnh scan) — không lập được mẫu đọc.');
    if (!excel?.length && options.mode === 'api') throw new BadRequestException('Chưa chọn file Excel mẫu.');
    let table: SheetMatch[] | null = null;
    let tableNote = '';
    let excelText: string | null = null;
    let sample: ExcelSample[] = [];
    if (excel?.length) {
      let book: WorkBook;
      try {
        book = readExcelBook(excel);
      } catch {
        throw new BadRequestException('Không đọc được file Excel mẫu (.xlsx / .xls).');
      }
      try {
        table = docMatchTable(book, text);
      } catch (error) {
        // Bảng đối chiếu chỉ là phần trợ giúp: lỗi thì vẫn gửi lời nhắc (không có bảng), ghi đúng lý do và ghi nhật ký.
        const reason = error instanceof Error ? error.message : String(error);
        tableNote = `chương trình gặp lỗi khi dựng bảng (${reason.slice(0, 200)})`;
        this.logger.warn(`Không dựng được bảng đối chiếu Excel mẫu ↔ PDF mẫu: ${reason}`);
      }
      try {
        // Có bảng đối chiếu (đã nêu tiêu đề, độ rộng, công thức, từng cột) thì chỉ cần vài dòng đầu của Excel mẫu.
        excelText = excelForAi(book, table?.some((sheet) => sheet.columns.length) ? 12 : 30);
        sample = excelSample(book);
      } catch {
        throw new BadRequestException('Không đọc được file Excel mẫu (.xlsx / .xls).');
      }
    } else tableNote = 'chưa có file Excel mẫu trên web';
    const previous = options.feedback && typeof options.feedback === 'object' ? (options.feedback as { rule?: unknown; problems?: unknown }) : null;
    const problems = Array.isArray(previous?.problems) ? previous!.problems.filter((item): item is string => typeof item === 'string').slice(0, 30).map((item) => item.slice(0, 400)) : [];
    const feedback = problems.length ? { rule: previous?.rule, problems } : undefined;
    const pdfName = typeof options.pdfName === 'string' ? options.pdfName.slice(0, 200) : '';
    const input = { lines: text, excel: excelText, table, tableNote };
    const prompt = options.mode === 'chat' ? docChatPrompt(input, pdfName) : docPrompt(input, feedback);
    return { prompt, sample, table };
  }

  /**
   * AI đọc PDF mẫu (chữ) + Excel mẫu → mẫu đọc tổng quát (1 lượt AI). Trả kèm dữ liệu Excel mẫu để web chạy thử mẫu
   * trên PDF mẫu và so từng ô; còn lệch thì web gọi lại với feedback (lỗi + mẫu lần trước) để AI sửa.
   */
  async learnDoc(lines: unknown, excel: Buffer | undefined, feedback?: unknown): Promise<{ rule: DocRule; excel: ExcelSample[]; ai: LearnAiInfo }> {
    const { prompt, sample } = this.buildDocPrompt(lines, excel, { feedback, mode: 'api' });
    await this.gemini.assertConfigured();
    const calls: GeminiTrace[] = [];
    const started = Date.now();
    const response = await this.gemini.generateJson<Record<string, unknown>>(
      [{ text: prompt }],
      DOC_SCHEMA,
      DOC_INSTRUCTION,
      calls,
    );
    const answered = [...calls].reverse().find((call) => call.result === 'ok');
    const ai: LearnAiInfo = { model: answered?.model ?? null, seconds: Math.round((Date.now() - started) / 1000), calls };
    return { rule: cleanDocRule({ ...response, kind: 'doc' }), excel: sample, ai };
  }

  /** Trang ảnh chụp / scan: AI nhìn ảnh, chép các thông tin mẫu của công ty cần (1 lượt AI cho cả lô ảnh). Ảnh không lưu lại. */
  async readScan(files: Express.Multer.File[], rawSpec: unknown): Promise<{ pages: ScanPageResult[]; model: string | null }> {
    const spec = cleanSpec(rawSpec);
    if (!spec.fields.length && !spec.items.length) throw new BadRequestException('Mẫu đọc của công ty chưa có thông tin nào cần lấy — sửa mẫu trước.');
    await this.gemini.assertConfigured();
    const parts = files.flatMap((file, index) => [
      { text: `Ảnh ${index}:` },
      { inlineData: { mimeType: file.mimetype, data: file.buffer.toString('base64') } },
    ]);
    const calls: GeminiTrace[] = [];
    const response = await this.gemini.generateJson<unknown>([...parts, { text: scanRequest(spec, files.length) }], scanSchema(spec), SCAN_INSTRUCTION, calls);
    return { pages: cleanPages(response, spec, files.length), model: [...calls].reverse().find((call) => call.result === 'ok')?.model ?? null };
  }

  /** Phiếu mẫu là ảnh chụp (kèm Excel mẫu nếu có) → AI nhìn ảnh lập mẫu đọc và đọc thử luôn trang đầu (1 lượt AI). */
  async learnScan(files: Express.Multer.File[], excel?: Buffer): Promise<{ rule: DocRule; sample: { fields: Record<string, string>; items: Record<string, string>[] }; model: string | null }> {
    let excelText = '';
    if (excel?.length) {
      try {
        excelText = excelForAi(readExcelBook(excel), 30);
      } catch {
        throw new BadRequestException('Không đọc được file Excel mẫu (.xlsx / .xls).');
      }
    }
    await this.gemini.assertConfigured();
    const calls: GeminiTrace[] = [];
    const response = await this.gemini.generateJson<unknown>([
      ...files.flatMap((file, index) => [{ text: `Ảnh ${index}:` }, { inlineData: { mimeType: file.mimetype, data: file.buffer.toString('base64') } }]),
      { text: excelText ? `File Excel mẫu công ty muốn nhận:\n${excelText}` : 'Không có file Excel mẫu.' },
      { text: 'Lập mẫu đọc cho loại giấy tờ này.' },
    ], LEARN_SCAN_SCHEMA, LEARN_SCAN_INSTRUCTION, calls);
    const { rule: raw, sample } = learnedRule(response);
    const rule = cleanDocRule(raw);
    if (!rule.sheets.length || (!rule.fields.length && !rule.items)) throw new BadRequestException('AI chưa nhận ra loại giấy tờ này — chọn ảnh rõ hơn rồi thử lại.');
    return { rule, sample, model: [...calls].reverse().find((call) => call.result === 'ok')?.model ?? null };
  }

  /** Phiếu kho dạng bảng hàng: một lần gọi AI đọc chữ của phiếu mẫu (không gửi file PDF) → mẫu đọc. */
  async learn(lines: unknown): Promise<FormRule> {
    const text = (Array.isArray(lines) ? lines : [])
      .filter((line): line is string => typeof line === 'string')
      .slice(0, 400)
      .map((line) => line.slice(0, 400));
    if (text.length < 5) throw new BadRequestException('Phiếu mẫu gần như không có chữ (có thể là ảnh scan) — không lập được mẫu đọc.');
    await this.gemini.assertConfigured();
    const response = await this.gemini.generateJson<Record<string, unknown>>(
      [{ text: `Chữ của phiếu mẫu:\n${text.join('\n')}` }],
      RESPONSE_SCHEMA,
      SYSTEM_INSTRUCTION,
    );
    const fields: Record<string, unknown> = {};
    for (const field of Array.isArray(response.fields) ? response.fields : []) {
      const item = (field && typeof field === 'object' ? field : {}) as Record<string, unknown>;
      if (typeof item.key === 'string' && !(item.key in fields)) fields[item.key] = item;
    }
    return cleanRule({ ...response, fields });
  }
}
