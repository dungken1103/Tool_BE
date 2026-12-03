import { Body, Controller, Post, Res } from '@nestjs/common';
import { Response } from 'express';
import { ExportService } from './export.service';
import { ExportBundle, ObjectRow, StatementReport, VoucherRow } from './export.types';
import { VoucherKind, formatOf, voucherFileName } from './voucher-templates';

type VoucherBody = { rows: VoucherRow[]; format?: string };

const XLSX_MIME = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

function sendXlsx(response: Response, buffer: Buffer, fileName: string, contentType = XLSX_MIME) {
  response.set({
    'Content-Type': contentType,
    'Content-Disposition': `attachment; filename="${fileName}"`,
    'Content-Length': buffer.length,
  });
  response.end(buffer);
}

@Controller('export')
export class ExportController {
  constructor(private readonly exportService: ExportService) {}

  // format: phần mềm nhận file (ASP, AMIS, SME); không gửi → ASP như trước.
  @Post('receipts')
  receipts(@Body() body: VoucherBody, @Res() response: Response) {
    return this.sendVoucher('receipts', body, response);
  }

  @Post('payments')
  payments(@Body() body: VoucherBody, @Res() response: Response) {
    return this.sendVoucher('payments', body, response);
  }

  @Post('cash-receipts')
  cashReceipts(@Body() body: VoucherBody, @Res() response: Response) {
    return this.sendVoucher('cashReceipts', body, response);
  }

  @Post('cash-payments')
  cashPayments(@Body() body: VoucherBody, @Res() response: Response) {
    return this.sendVoucher('cashPayments', body, response);
  }

  private async sendVoucher(kind: VoucherKind, body: VoucherBody, response: Response) {
    const format = formatOf(body?.format);
    sendXlsx(response, await this.exportService.voucher(kind, format, body?.rows), voucherFileName(kind, format));
  }

  @Post('new-objects')
  async newObjects(@Body() body: { objects: ObjectRow[] }, @Res() response: Response) {
    sendXlsx(response, await this.exportService.newObjects(body?.objects), 'Danh_sach_doi_tuong_moi.xlsx');
  }

  @Post('statement')
  async statement(@Body() body: StatementReport, @Res() response: Response) {
    sendXlsx(response, await this.exportService.statementReport(body), 'Sao_ke_tai_khoan.xlsx');
  }

  @Post('all')
  async all(@Body() body: ExportBundle, @Res() response: Response) {
    sendXlsx(response, await this.exportService.bundle(body, formatOf(body?.format)), 'Sao_ke_va_chung_tu.zip', 'application/zip');
  }
}
