import { BadRequestException, Body, Controller, Get, Param, Post, Query, Res, UploadedFiles, UseInterceptors } from '@nestjs/common';
import { FileFieldsInterceptor } from '@nestjs/platform-express';
import type { Response } from 'express';
import { memoryStorage } from 'multer';
import JSZip from 'jszip';
import { CurrentUser } from '../../core/auth/auth.guard';
import { UserView } from '../../core/auth/auth.types';
import { InvoiceKind, TaxPortalService } from './taxportal.service';
import { ExportService } from '../../export/export.service';
import { formatOf } from '../../export/voucher-templates';
import { NO_STOCK, PurchaseOptions, STOCK, purchaseRows } from './purchase-voucher';
import { SalesOptions, salesRows } from './sales-voucher';

const XLSX_MIME = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

/** Lấy hóa đơn từ cổng hoadondientu.gdt.gov.vn bằng tài khoản người nộp thuế (mỗi tài khoản công cụ một phiên riêng). */
@Controller('tax-portal')
export class TaxPortalController {
  constructor(
    private readonly portal: TaxPortalService,
    private readonly exports: ExportService,
  ) {}

  @Get('captcha')
  captcha() {
    return this.portal.captcha();
  }

  @Get('status')
  status(@CurrentUser() user: UserView) {
    return this.portal.status(user.id);
  }

  @Post('login')
  login(@CurrentUser() user: UserView, @Body() body: { username?: string; password?: string; ckey?: string; cvalue?: string }) {
    return this.portal.login(user.id, body || {});
  }

  @Post('logout')
  logout(@CurrentUser() user: UserView) {
    return this.portal.logout(user.id);
  }

  @Post('sync')
  sync(@CurrentUser() user: UserView, @Body() body: { kinds?: InvoiceKind[]; from?: string; to?: string; details?: boolean; xml?: boolean }) {
    return this.portal.startSync(user.id, body || {});
  }

  /**
   * File hóa đơn người dùng tải từ cổng (.zip / .xml của tiện ích, danh sách .xlsx).
   * Trường "purchase" = ô Mua vào, "sold" = ô Bán ra (ép loại); "files" = tự nhận theo MST.
   */
  @Post('import')
  @UseInterceptors(FileFieldsInterceptor(
    [{ name: 'purchase', maxCount: 500 }, { name: 'sold', maxCount: 500 }, { name: 'files', maxCount: 500 }],
    { storage: memoryStorage(), limits: { fileSize: 300 * 1024 * 1024, files: 1000 } },
  ))
  import(@CurrentUser() user: UserView, @UploadedFiles() groups: Record<string, Express.Multer.File[] | undefined>) {
    const pick = (field: string, kind?: InvoiceKind) =>
      (groups?.[field] || []).map((file) => ({ name: Buffer.from(file.originalname, 'latin1').toString('utf8'), buffer: file.buffer, kind }));
    return this.portal.importFiles(user.id, [...pick('purchase', 'purchase'), ...pick('sold', 'sold'), ...pick('files')]);
  }

  @Get('sync/:id')
  job(@CurrentUser() user: UserView, @Param('id') id: string, @Query('invoices') invoices?: string) {
    return this.portal.getJob(user.id, id, invoices !== '0');
  }

  @Post('sync/:id/cancel')
  cancel(@CurrentUser() user: UserView, @Param('id') id: string) {
    return this.portal.cancel(user.id, id);
  }

  /**
   * File chi tiết theo mẫu mua_chi_tiet / ban_chi_tiet (49 cột).
   * Chứng từ mua hàng trong nước (ASP / AMIS / SME) từ hóa đơn mua vào của lần lấy này.
   * MISA SME bắt buộc 2 file riêng (nhập kho / không qua kho) nên trả về .zip; ASP, AMIS trả .xlsx như cũ.
   */
  @Post('sync/:id/purchase-voucher')
  async purchaseVoucher(@CurrentUser() user: UserView, @Param('id') id: string, @Body() body: PurchaseOptions & { format?: string }, @Res() response: Response) {
    const job = this.portal.getJob(user.id, id, true) as { invoices?: Parameters<typeof purchaseRows>[0] };
    const format = formatOf(body?.format);
    const rows = purchaseRows(job.invoices || [], body || {});

    if (format === 'SME') {
      const stockRows = rows.filter((row) => row.purchaseType === STOCK);
      const noStockRows = rows.filter((row) => row.purchaseType === NO_STOCK);
      const { stock, noStock } = await this.exports.purchaseVoucherSME(stockRows, noStockRows);
      if (!stock && !noStock) throw new BadRequestException('Không có dòng dữ liệu để xuất.');
      const zip = new JSZip();
      if (stock) zip.file('Mua_hang_qua_kho_SME.xlsx', stock);
      if (noStock) zip.file('Mua_hang_khong_qua_kho_SME.xlsx', noStock);
      const buffer = await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
      response.set({ 'Content-Type': 'application/zip', 'Content-Disposition': 'attachment; filename="Mua_hang_trong_nuoc_SME.zip"', 'Content-Length': buffer.length });
      return response.end(buffer);
    }

    const buffer = await this.exports.purchaseVoucher(rows, format);
    const fileName = format === 'AMIS' ? 'Mua_hang_trong_nuoc_AMIS.xlsx' : 'Mua_hang_trong_nuoc.xlsx';
    response.set({ 'Content-Type': XLSX_MIME, 'Content-Disposition': `attachment; filename="${fileName}"`, 'Content-Length': buffer.length });
    response.end(buffer);
  }

  /** Dòng chứng từ mua hàng dạng JSON để web hiển thị, cho sửa rồi mới xuất file (POST /export/purchase-voucher...). */
  @Post('sync/:id/purchase-rows')
  purchaseRowsJson(@CurrentUser() user: UserView, @Param('id') id: string, @Body() body: PurchaseOptions) {
    const job = this.portal.getJob(user.id, id, true) as { invoices?: Parameters<typeof purchaseRows>[0] };
    return { rows: purchaseRows(job.invoices || [], body || {}) };
  }

  /** Chứng từ bán hàng đa tiền tệ (mẫu MISA AMIS) từ hóa đơn bán ra của lần lấy này. */
  @Post('sync/:id/sales-voucher')
  async salesVoucher(@CurrentUser() user: UserView, @Param('id') id: string, @Body() body: SalesOptions, @Res() response: Response) {
    const job = this.portal.getJob(user.id, id, true) as { invoices?: Parameters<typeof salesRows>[0] };
    const buffer = await this.exports.salesVoucher(salesRows(job.invoices || [], body || {}));
    response.set({ 'Content-Type': XLSX_MIME, 'Content-Disposition': 'attachment; filename="Ban_hang_da_tien_te.xlsx"', 'Content-Length': buffer.length });
    response.end(buffer);
  }

  /** Dòng chứng từ bán hàng dạng JSON để web hiển thị, cho sửa rồi mới xuất file (POST /export/sales-voucher). */
  @Post('sync/:id/sales-rows')
  salesRowsJson(@CurrentUser() user: UserView, @Param('id') id: string, @Body() body: SalesOptions) {
    const job = this.portal.getJob(user.id, id, true) as { invoices?: Parameters<typeof salesRows>[0] };
    return { rows: salesRows(job.invoices || [], body || {}) };
  }

  /** File 2 trang đúng bảng kết quả trên web (Tổng hợp theo hóa đơn, Chi tiết theo dòng hàng), mua và bán chung một file. */
  @Get('sync/:id/overview')
  async overview(@CurrentUser() user: UserView, @Param('id') id: string, @Res() response: Response, @Query('sheet') sheet?: string) {
    const { buffer, filename } = await this.portal.excelOverview(user.id, id, sheet === 'summary' || sheet === 'detail' ? sheet : undefined);
    response.set({
      'Content-Type': XLSX_MIME,
      'Content-Disposition': `attachment; filename="${filename}"; filename*=UTF-8''${encodeURIComponent(filename)}`,
      'Content-Length': buffer.length,
    });
    response.end(buffer);
  }

  @Get('sync/:id/detail/:kind')
  async detail(@CurrentUser() user: UserView, @Param('id') id: string, @Param('kind') kind: string, @Res() response: Response) {
    const { buffer, filename } = await this.portal.excelDetail(user.id, id, kind === 'sold' ? 'sold' : 'purchase');
    response.set({
      'Content-Type': XLSX_MIME,
      'Content-Disposition': `attachment; filename="${filename}"; filename*=UTF-8''${encodeURIComponent(filename)}`,
      'Content-Length': buffer.length,
    });
    response.end(buffer);
  }

  /**
   * Gộp các file PDF hóa đơn gốc (tiện ích extension-sync tải từ trang tra cứu của nhà cung cấp) thành 1 file .zip.
   * Không lưu gì trên máy chủ.
   */
  @Post('pdf-zip')
  @UseInterceptors(FileFieldsInterceptor([{ name: 'files', maxCount: 2000 }], { storage: memoryStorage(), limits: { fileSize: 50 * 1024 * 1024, files: 2000 } }))
  async pdfZip(@UploadedFiles() groups: Record<string, Express.Multer.File[] | undefined>, @Res() response: Response) {
    const zip = new JSZip();
    const used = new Set<string>();
    for (const file of groups?.files || []) {
      let name = Buffer.from(file.originalname, 'latin1').toString('utf8').replace(/[\\/:*?"<>|]+/g, '_') || 'hoa_don.pdf';
      for (let i = 2; used.has(name); i += 1) name = name.replace(/(\.pdf)?$/i, `_${i}.pdf`);
      used.add(name);
      zip.file(name, file.buffer);
    }
    const buffer = await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
    response.set({ 'Content-Type': 'application/zip', 'Content-Disposition': 'attachment; filename="Hoa_don_PDF_goc.zip"', 'Content-Length': buffer.length });
    response.end(buffer);
  }

  @Get('sync/:id/xml')
  async xml(@CurrentUser() user: UserView, @Param('id') id: string, @Res() response: Response) {
    const buffer = await this.portal.xmlZip(user.id, id);
    response.set({ 'Content-Type': 'application/zip', 'Content-Disposition': 'attachment; filename="Hoa_don_XML.zip"', 'Content-Length': buffer.length });
    response.end(buffer);
  }
}
