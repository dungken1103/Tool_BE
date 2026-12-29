import { BadRequestException, Body, Controller, ForbiddenException, Get, Param, Post, Put, Query, Req, Res, UploadedFiles, UseInterceptors } from '@nestjs/common';
import { FileFieldsInterceptor } from '@nestjs/platform-express';
import type { Request, Response } from 'express';
import { memoryStorage } from 'multer';
import JSZip from 'jszip';
import { AdminOnly, CurrentUser, Public, StaffOnly } from '../../core/auth/auth.guard';
import { AuthService } from '../../core/auth/auth.service';
import { UserView, isStaff } from '../../core/auth/auth.types';
import { CompanyService } from '../../company/company.service';
import { assertPushTarget } from './push-target';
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
    private readonly companies: CompanyService,
    private readonly auth: AuthService,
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

  /** Nhân viên đẩy lượt lấy hóa đơn: MST + mật khẩu + tên công ty + ngày. Máy chủ tự đăng nhập, mật khẩu KHÔNG lưu. */
  @Post('push')
  async push(
    @CurrentUser() user: UserView,
    @Body() body: { username?: string; password?: string; companyName?: string; companyId?: string; year?: number; kinds?: InvoiceKind[]; from?: string; to?: string; details?: boolean; xml?: boolean; check?: string; fetchMode?: string; fresh?: boolean },
  ) {
    const company = assertPushTarget(await this.auth.companyIdsFor(user), await this.companies.list(), body?.companyId, body?.username);
    return this.portal.pushSync({ id: user.id, name: user.name }, { ...body, companyName: company.name });
  }

  // ---- Máy chạy: trang "Máy chạy hóa đơn" mở trong Chrome thật trên máy chủ (có tiện ích đồng bộ), tài khoản admin ----

  /**
   * Trình canh trên máy chủ (server-runner-watch.ps1) hỏi: có lượt đang chờ mà máy chạy chưa bật không → tự mở Chrome.
   * Không cần đăng nhập nhưng CHỈ trả lời khi hỏi từ chính máy chủ; chỉ trả có / không.
   */
  @Public()
  @Get('runner/need')
  runnerNeed(@Req() request: Request) {
    const ip = request.socket.remoteAddress || '';
    const local = ip === '::1' || ip.startsWith('127.') || ip.startsWith('::ffff:127.');
    if (!local) throw new ForbiddenException();
    return this.portal.runnerNeed();
  }

  /**
   * Trình tự cập nhật trên máy chủ hỏi: máy chạy còn lượt nào không (hold=1: rảnh thì ngừng nhận lượt mới để đổi bản).
   * Chỉ trả lời khi hỏi thẳng từ chính máy chủ (qua cổng chuyển tiếp / tên miền thì từ chối).
   */
  @Public()
  @Get('runner/busy')
  runnerBusy(@Req() request: Request, @Query('hold') hold?: string) {
    const ip = request.socket.remoteAddress || '';
    const local = ip === '::1' || ip.startsWith('127.') || ip.startsWith('::ffff:127.');
    if (!local || request.headers['x-forwarded-for'] || request.headers['cf-connecting-ip'] || request.headers.forwarded) throw new ForbiddenException();
    return this.portal.runnerBusy(hold === '1');
  }

  /** Máy chạy hỏi việc: trả lượt chờ lâu nhất (kèm mật khẩu, máy chủ xóa ngay sau khi giao) hoặc null. */
  @StaffOnly()
  @Post('runner/claim')
  runnerClaim(@Body() body: { fetchMode?: string }) {
    // fetchMode: cách máy chạy sẽ lấy lượt này — 'detail' thì hóa đơn phiên đã xem chi tiết cũng bỏ qua.
    return this.portal.runnerClaim(body?.fetchMode === 'detail');
  }

  @StaffOnly()
  @Post('runner/:id/progress')
  runnerProgress(@Param('id') id: string, @Body() body: { phase?: string; done?: number; total?: number; lines?: unknown[] }) {
    return this.portal.runnerProgress(id, body || {});
  }

  /** Hóa đơn máy chạy vừa lấy (cùng dạng /import) → lưu ngay vào phiên công ty của lượt. */
  @StaffOnly()
  @Post('runner/:id/import')
  @UseInterceptors(FileFieldsInterceptor(
    [{ name: 'purchase', maxCount: 500 }, { name: 'sold', maxCount: 500 }],
    { storage: memoryStorage(), limits: { fileSize: 300 * 1024 * 1024, files: 1000 } },
  ))
  runnerImport(@Param('id') id: string, @UploadedFiles() groups: Record<string, Express.Multer.File[] | undefined>) {
    const pick = (field: InvoiceKind) =>
      (groups?.[field] || []).map((file) => ({ name: Buffer.from(file.originalname, 'latin1').toString('utf8'), buffer: file.buffer, kind: field }));
    return this.portal.runnerImport(id, [...pick('purchase'), ...pick('sold')]);
  }

  @StaffOnly()
  @Post('runner/:id/finish')
  runnerFinish(@Param('id') id: string, @Body() body: { ok?: boolean; error?: string; summary?: string; lines?: unknown[]; missing?: unknown }) {
    return this.portal.runnerFinish(id, body || {});
  }

  /** Lượt đã đẩy vừa kết thúc mà tài khoản này chưa bấm OK. Người khác không thấy. */
  @Get('notices')
  notices(@CurrentUser() user: UserView) {
    return this.portal.notices(user.id);
  }

  @Post('notices/:id/seen')
  noticeSeen(@CurrentUser() user: UserView, @Param('id') id: string) {
    return this.portal.noticeSeen(user.id, id);
  }

  /** Danh sách hàng chờ — mọi nhân viên thấy hết (không kèm mật khẩu / hóa đơn). */
  @Get('queue')
  queue() {
    return this.portal.queueList();
  }

  /**
   * Nhật ký một lượt máy chạy (đang chạy / chờ / vừa xong) từ dòng số after — trang Máy chạy ở tab / máy khác, hay sau F5,
   * vẫn xem được quá trình chạy. Quản trị, quản lý, hoặc người đẩy lượt.
   */
  @Get('queue/:id/log')
  queueLog(@CurrentUser() user: UserView, @Param('id') id: string, @Query('after') after?: string) {
    return this.portal.runnerLog(id, Number(after) || 0, { id: user.id, staff: isStaff(user) });
  }

  /** Quản trị viên dừng một lượt trong hàng (đang chờ hoặc đang chạy) để không nghẽn các đơn vị sau. */
  @StaffOnly()
  @Post('queue/:id/stop')
  stopQueued(@Param('id') id: string) {
    return this.portal.adminStop(id);
  }

  /** Chế độ lấy hóa đơn hiện tại: 'client' (tiện ích trên máy) hay 'server' (máy chủ tự chạy). Ai cũng đọc được. */
  @Get('mode')
  async mode() {
    return { mode: await this.portal.getSyncMode() };
  }

  /** Cách máy chạy hóa đơn lấy dữ liệu: 'xml' (tải XML) hay 'detail' (chỉ xem chi tiết). */
  @Get('fetch-mode')
  async fetchMode() {
    return { mode: await this.portal.getFetchMode() };
  }

  @StaffOnly()
  @Put('fetch-mode')
  setFetchMode(@Body() body: { mode?: string }) {
    return this.portal.setFetchMode(body?.mode);
  }

  /** Có bỏ qua hóa đơn phiên công ty đã lấy từ trước không (mặc định có). Ai cũng đọc được. */
  @Get('skip-fetched')
  async skipFetched() {
    return { skip: await this.portal.getSkipFetched() };
  }

  /** Quản trị bật / tắt bỏ qua hóa đơn đã lấy (tắt = lấy lại hết từ cổng). */
  @AdminOnly()
  @Put('skip-fetched')
  setSkipFetched(@Body() body: { skip?: boolean }) {
    return this.portal.setSkipFetched(body?.skip);
  }

  /** Thẻ "Không có XML" có hiện với nhân viên không (mặc định có). Ai cũng đọc được; admin luôn thấy thẻ. */
  @Get('show-no-xml')
  async showNoXml() {
    return { show: await this.portal.getShowNoXml() };
  }

  /** Quản trị bật / tắt thẻ "Không có XML" trên giao diện nhân viên. */
  @AdminOnly()
  @Put('show-no-xml')
  setShowNoXml(@Body() body: { show?: boolean }) {
    return this.portal.setShowNoXml(body?.show);
  }

  /** Quản trị chuyển chế độ lấy hóa đơn. */
  @AdminOnly()
  @Put('mode')
  setMode(@Body() body: { mode?: string }) {
    return this.portal.setSyncMode(body?.mode);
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
  import(@CurrentUser() user: UserView, @UploadedFiles() groups: Record<string, Express.Multer.File[] | undefined>, @Query('into') into?: string) {
    const pick = (field: string, kind?: InvoiceKind) =>
      (groups?.[field] || []).map((file) => ({ name: Buffer.from(file.originalname, 'latin1').toString('utf8'), buffer: file.buffer, kind }));
    return this.portal.importFiles(user.id, [...pick('purchase', 'purchase'), ...pick('sold', 'sold'), ...pick('files')], into || undefined);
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
