import { Body, Controller, Get, Param, Post, Query, Res, UploadedFiles, UseInterceptors } from '@nestjs/common';
import { FileFieldsInterceptor } from '@nestjs/platform-express';
import type { Response } from 'express';
import { memoryStorage } from 'multer';
import { CurrentUser } from '../auth/auth.guard';
import { UserView } from '../auth/auth.types';
import { InvoiceKind, TaxPortalService } from './taxportal.service';

const XLSX_MIME = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

/** Lấy hóa đơn từ cổng hoadondientu.gdt.gov.vn bằng tài khoản người nộp thuế (mỗi tài khoản công cụ một phiên riêng). */
@Controller('tax-portal')
export class TaxPortalController {
  constructor(private readonly portal: TaxPortalService) {}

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

  @Get('sync/:id/excel')
  async excel(@CurrentUser() user: UserView, @Param('id') id: string, @Res() response: Response) {
    const buffer = await this.portal.excel(user.id, id);
    response.set({ 'Content-Type': XLSX_MIME, 'Content-Disposition': 'attachment; filename="Bang_ke_hoa_don.xlsx"', 'Content-Length': buffer.length });
    response.end(buffer);
  }

  @Get('sync/:id/xml')
  async xml(@CurrentUser() user: UserView, @Param('id') id: string, @Res() response: Response) {
    const buffer = await this.portal.xmlZip(user.id, id);
    response.set({ 'Content-Type': 'application/zip', 'Content-Disposition': 'attachment; filename="Hoa_don_XML.zip"', 'Content-Length': buffer.length });
    response.end(buffer);
  }
}
