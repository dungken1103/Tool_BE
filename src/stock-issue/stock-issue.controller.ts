import JSZip from 'jszip';
import { BadRequestException, Body, Controller, Delete, ForbiddenException, Get, Param, Post, Put, Res, UploadedFile, UploadedFiles, UseInterceptors } from '@nestjs/common';
import { FileFieldsInterceptor, FileInterceptor, FilesInterceptor } from '@nestjs/platform-express';
import type { Response } from 'express';
import { memoryStorage } from 'multer';
import { loadUploadedWorkbook } from '../core/common/excel-file';
import { guessExcelLayout } from './stock-issue.layout';
import { buildDocWorkbook, cleanSheets, excelSample } from './stock-issue.doc';
import { CurrentUser, StaffOnly } from '../core/auth/auth.guard';
import { AuthService } from '../core/auth/auth.service';
import type { UserView } from '../core/auth/auth.types';
import { buildStockIssueWorkbook } from './stock-issue.excel';
import { StockIssueService } from './stock-issue.service';
import { cleanLayout, cleanSlip } from './stock-issue.types';

const MAX_SLIPS = 3000;
const MAX_LINES = 60000;
/** Số trang ảnh tối đa mỗi lượt AI (web tự chia lô, khớp SCAN_BATCH ở web). */
const MAX_SCANS = 4;

/** Trường JSON trong form multipart (lines, feedback). */
const parseJsonField = (value: unknown) => {
  if (typeof value !== 'string') return value;
  try { return JSON.parse(value) as unknown; } catch { throw new BadRequestException('Dữ liệu gửi lên bị lỗi.'); }
};

/**
 * Phiếu xuất kho PDF → Excel (thử nghiệm, mặc định chỉ admin thấy thẻ). File PDF có chữ đọc ngay trên trình duyệt, chỉ trang là ảnh chụp mới gửi lên cho AI đọc;
 * máy chủ chỉ giữ "mẫu đọc" của từng công ty, gọi AI khi lập mẫu và dựng file Excel.
 */
@Controller('stock-issue')
export class StockIssueController {
  constructor(private readonly service: StockIssueService, private readonly auth: AuthService) {}

  private async assertCompany(user: UserView, companyId: string) {
    const allowed = await this.auth.companyIdsFor(user);
    if (allowed && !allowed.has(companyId)) throw new ForbiddenException('Bạn không được giao công ty này.');
  }

  /** Mẫu đọc đã lưu của các công ty mình được xem (để chép mẫu sang công ty dùng cùng phần mềm). */
  @Get('forms')
  async list(@CurrentUser() user: UserView) {
    return this.service.list(await this.auth.companyIdsFor(user));
  }

  /**
   * Lời nhắc đầy đủ để chép sang Gemini của người dùng, dựng bằng CÙNG hàm với lời nhắc web gửi Gemini
   * (chữ PDF mẫu đánh số dòng + Excel mẫu + bảng đối chiếu tính sẵn). Excel mẫu không bắt buộc: thiếu thì lời nhắc
   * ghi rõ "KHÔNG CÓ BẢNG ĐỐI CHIẾU" và dặn đính kèm file. Không gọi AI, không đổi dữ liệu.
   */
  @StaffOnly()
  @Post('doc-prompt')
  @UseInterceptors(FileInterceptor('excel', { storage: memoryStorage(), limits: { fileSize: 20 * 1024 * 1024 } }))
  docPrompt(@UploadedFile() excel: Express.Multer.File, @Body() body: { lines?: unknown; pdfName?: unknown }) {
    const { prompt } = this.service.buildDocPrompt(parseJsonField(body?.lines), excel?.buffer, { mode: 'chat', pdfName: body?.pdfName });
    return { prompt };
  }

  @Get('forms/:companyId')
  async get(@Param('companyId') companyId: string, @CurrentUser() user: UserView) {
    await this.assertCompany(user, companyId);
    return (await this.service.get(companyId)) ?? { companyId, rule: null };
  }

  /** Lưu / sửa mẫu đọc của công ty — chỉ admin / quản lý (mẫu dùng chung cho mọi người đọc phiếu công ty đó). */
  @StaffOnly()
  @Put('forms/:companyId')
  async save(@Param('companyId') companyId: string, @Body() body: { rule?: unknown; sampleName?: unknown; source?: unknown }, @CurrentUser() user: UserView) {
    await this.assertCompany(user, companyId);
    return this.service.save(companyId, body, user.name || user.email);
  }

  @StaffOnly()
  @Delete('forms/:companyId')
  async remove(@Param('companyId') companyId: string, @CurrentUser() user: UserView) {
    await this.assertCompany(user, companyId);
    await this.service.remove(companyId);
    return { ok: true };
  }

  /** AI đọc chữ của phiếu mẫu → mẫu đọc (chưa lưu: web cho xem thử rồi mới lưu). Một lượt gọi AI. */
  @StaffOnly()
  @Post('learn')
  learn(@Body() body: { lines?: unknown }) {
    return this.service.learn(body?.lines);
  }

  /** AI đọc chữ PDF mẫu (lines, JSON) + file Excel mẫu (excel) → mẫu đọc tổng quát cho giấy tờ bất kỳ (1–2 lượt AI). */
  @StaffOnly()
  @Post('learn-doc')
  @UseInterceptors(FileInterceptor('excel', { storage: memoryStorage(), limits: { fileSize: 20 * 1024 * 1024 } }))
  learnDoc(@UploadedFile() excel: Express.Multer.File, @Body() body: { lines?: unknown; feedback?: unknown }) {
    return this.service.learnDoc(parseJsonField(body?.lines), excel?.buffer, parseJsonField(body?.feedback));
  }

  /** Phiếu mẫu là ảnh chụp / scan (files) + Excel mẫu (excel, không bắt buộc) → mẫu đọc. Một lượt AI. */
  @StaffOnly()
  @Post('learn-scan')
  @UseInterceptors(FileFieldsInterceptor([{ name: 'files', maxCount: 2 }, { name: 'excel', maxCount: 1 }], { storage: memoryStorage(), limits: { fileSize: 20 * 1024 * 1024 } }))
  learnScan(@UploadedFiles() uploaded: { files?: Express.Multer.File[]; excel?: Express.Multer.File[] }) {
    const files = uploaded?.files ?? [];
    if (!files.length) throw new BadRequestException('Chưa có ảnh phiếu mẫu.');
    if (files.some((file) => !/^image\/(jpeg|png|webp)$/i.test(file.mimetype))) throw new BadRequestException('Chỉ nhận ảnh JPG / PNG / WEBP.');
    return this.service.learnScan(files, uploaded.excel?.[0]?.buffer);
  }

  /** Trang PDF là ảnh chụp / scan (web tự nhận ra) → AI nhìn ảnh, chép theo các thông tin trong mẫu đọc của công ty. */
  @Post('read-scan')
  @UseInterceptors(FilesInterceptor('files', MAX_SCANS, { storage: memoryStorage(), limits: { fileSize: 15 * 1024 * 1024, files: MAX_SCANS } }))
  async readScan(@UploadedFiles() files: Express.Multer.File[], @Body() body: { companyId?: unknown; spec?: unknown }, @CurrentUser() user: UserView) {
    if (typeof body?.companyId !== 'string' || !body.companyId) throw new BadRequestException('Chưa chọn công ty.');
    await this.assertCompany(user, body.companyId);
    if (!files?.length) throw new BadRequestException('Chưa có trang ảnh nào.');
    if (files.some((file) => !/^image\/(jpeg|png|webp)$/i.test(file.mimetype))) throw new BadRequestException('Chỉ nhận ảnh JPG / PNG / WEBP.');
    return this.service.readScan(files, parseJsonField(body.spec));
  }

  /** Xuất Excel theo mẫu tổng quát: web gửi sẵn dữ liệu từng sheet (đọc PDF ở trình duyệt). */
  @Post('export-doc')
  async exportDoc(@Body() body: { sheets?: unknown; fileName?: unknown; files?: unknown }, @Res() response: Response) {
    const safeName = (wanted: unknown, extension: string) =>
      ((typeof wanted === 'string' ? wanted : '').replace(/[^\w.-]+/g, '_').replace(/^_+|_+$/g, '').slice(0, 120).replace(/\.(xlsx|zip)$/i, '') || 'Tong_hop') + extension;
    // Nhiều nhóm (vd mỗi tài khoản quảng cáo một file): mỗi nhóm một file Excel, gói trong 1 .zip.
    if (Array.isArray(body?.files)) {
      const files = (body.files as unknown[]).slice(0, 200).map((item) => {
        const source = (item && typeof item === 'object' ? item : {}) as { sheets?: unknown; fileName?: unknown };
        return { fileName: safeName(source.fileName, '.xlsx'), sheets: cleanSheets(source.sheets) };
      }).filter((file) => file.sheets.length);
      if (!files.length) throw new BadRequestException('Chưa có dữ liệu để xuất.');
      if (files.reduce((sum, file) => sum + file.sheets.reduce((rows, sheet) => rows + sheet.rows.length, 0), 0) > MAX_LINES) throw new BadRequestException(`Tối đa ${MAX_LINES} dòng mỗi lần xuất.`);
      const zip = new JSZip();
      const used = new Set<string>();
      for (const file of files) {
        let name = file.fileName;
        for (let index = 2; used.has(name.toLowerCase()); index += 1) name = file.fileName.replace(/\.xlsx$/,`_${index}.xlsx`);
        used.add(name.toLowerCase());
        zip.file(name, await buildDocWorkbook(file.sheets));
      }
      const buffer = await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
      response.set({ 'Content-Type': 'application/zip', 'Content-Disposition': `attachment; filename="${safeName(body.fileName, '.zip')}"`, 'Content-Length': buffer.length });
      response.end(buffer);
      return;
    }
    const sheets = cleanSheets(body?.sheets);
    if (!sheets.length) throw new BadRequestException('Chưa có dữ liệu để xuất.');
    if (sheets.reduce((sum, sheet) => sum + sheet.rows.length, 0) > MAX_LINES) throw new BadRequestException(`Tối đa ${MAX_LINES} dòng mỗi lần xuất.`);
    const buffer = await buildDocWorkbook(sheets);
    const wanted = typeof body?.fileName === 'string' ? body.fileName : '';
    const fileName = (wanted.replace(/[^\w.-]+/g, '_').replace(/^_+|_+$/g, '').slice(0, 120) || 'Tong_hop').replace(/(\.xlsx)?$/i, '.xlsx');
    response.set({
      'Content-Type': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      'Content-Disposition': `attachment; filename="${fileName}"`,
      'Content-Length': buffer.length,
    });
    response.end(buffer);
  }

  /** Dữ liệu file Excel mẫu (giá trị từng ô) để web so với kết quả đọc PDF mẫu — không dùng AI. */
  @StaffOnly()
  @Post('excel-sample')
  @UseInterceptors(FileInterceptor('file', { storage: memoryStorage(), limits: { fileSize: 20 * 1024 * 1024 } }))
  excelSampleData(@UploadedFile() file: Express.Multer.File) {
    if (!file) throw new BadRequestException('Vui lòng chọn file Excel mẫu.');
    try {
      return excelSample(file.buffer);
    } catch {
      throw new BadRequestException('Không đọc được file Excel mẫu.');
    }
  }

  /** File Excel tổng hợp mẫu của công ty → bố cục Excel xuất ra (tự đoán theo tiêu đề cột, không dùng AI). */
  @StaffOnly()
  @Post('excel-layout')
  @UseInterceptors(FileInterceptor('file', { storage: memoryStorage(), limits: { fileSize: 20 * 1024 * 1024 } }))
  async excelLayout(@UploadedFile() file: Express.Multer.File) {
    if (!file) throw new BadRequestException('Vui lòng chọn file Excel mẫu.');
    const guessed = guessExcelLayout(await loadUploadedWorkbook(file));
    if (!guessed) throw new BadRequestException('Không tìm thấy bảng có tiêu đề cột kiểu "Tên hàng / Mã hàng" và "Số lượng" trong file Excel này.');
    return guessed;
  }

  @Post('export')
  async export(@Body() body: { slips?: unknown; perSlipSheets?: unknown; fileName?: unknown; layout?: unknown }, @Res() response: Response) {
    const raw = Array.isArray(body?.slips) ? body.slips : [];
    if (!raw.length) throw new BadRequestException('Chưa có phiếu nào để xuất.');
    if (raw.length > MAX_SLIPS) throw new BadRequestException(`Tối đa ${MAX_SLIPS} phiếu mỗi lần xuất.`);
    const slips = raw.map(cleanSlip);
    if (slips.reduce((sum, slip) => sum + slip.lines.length, 0) > MAX_LINES) throw new BadRequestException(`Tối đa ${MAX_LINES} dòng hàng mỗi lần xuất.`);
    const buffer = await buildStockIssueWorkbook(slips, body?.perSlipSheets !== false, cleanLayout(body?.layout));
    const wanted = typeof body?.fileName === 'string' ? body.fileName : '';
    const fileName = (wanted.replace(/[^\w.-]+/g, '_').replace(/^_+|_+$/g, '').slice(0, 120) || 'Phieu_Xuat_Kho').replace(/(\.xlsx)?$/i, '.xlsx');
    response.set({
      'Content-Type': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      'Content-Disposition': `attachment; filename="${fileName}"`,
      'Content-Length': buffer.length,
    });
    response.end(buffer);
  }
}
