import { BadRequestException, Body, Controller, Post, Res } from '@nestjs/common';
import { Response } from 'express';
import JSZip from 'jszip';
import { ExportService } from './export.service';
import { ExportBundle, ObjectRow, SheetColumn, StatementReport, VoucherRow } from './export.types';
import { NewCustomer, NewItem, NewSupplier, customersWorkbook, itemsWorkbook, suppliersWorkbook } from './catalog-template';
import { salesFileName } from './sales-template';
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

  /** Chứng từ mua hàng ASP / AMIS từ các dòng người dùng đã xem và sửa trên web (không tính lại từ hóa đơn). */
  @Post('purchase-voucher')
  async purchaseVoucher(@Body() body: VoucherBody, @Res() response: Response) {
    const format = formatOf(body?.format);
    sendXlsx(response, await this.exportService.purchaseVoucher(body?.rows, format), format === 'AMIS' ? 'Mua_hang_trong_nuoc_AMIS.xlsx' : 'Mua_hang_trong_nuoc.xlsx');
  }

  /** MISA SME: nhập kho và không qua kho là 2 file riêng, gói trong 1 .zip. */
  @Post('purchase-voucher-sme')
  async purchaseVoucherSME(@Body() body: { stockRows?: VoucherRow[]; noStockRows?: VoucherRow[] }, @Res() response: Response) {
    const { stock, noStock } = await this.exportService.purchaseVoucherSME(body?.stockRows || [], body?.noStockRows || []);
    if (!stock && !noStock) throw new BadRequestException('Không có dòng dữ liệu để xuất.');
    const zip = new JSZip();
    if (stock) zip.file('Mua_hang_qua_kho_SME.xlsx', stock);
    if (noStock) zip.file('Mua_hang_khong_qua_kho_SME.xlsx', noStock);
    sendXlsx(response, await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' }), 'Mua_hang_trong_nuoc_SME.zip', 'application/zip');
  }

  /** Chứng từ bán hàng (ASP / AMIS / SME) từ các dòng người dùng đã sửa trên web. */
  @Post('sales-voucher')
  async salesVoucher(@Body() body: { rows?: VoucherRow[]; format?: string }, @Res() response: Response) {
    const format = formatOf(body?.format);
    sendXlsx(response, await this.exportService.salesVoucher(body?.rows || [], format), salesFileName(format));
  }

  /** Bảng tự do (Tổng hợp / Chi tiết) đúng như đang hiện trên web: cột và dòng do trình duyệt gửi lên. */
  @Post('rows')
  async rows(@Body() body: { rows?: VoucherRow[]; columns?: SheetColumn[]; sheetName?: string; fileName?: string; highlightKey?: string }, @Res() response: Response) {
    const buffer = await this.exportService.rowsSheet(body?.rows || [], body?.columns || [], body?.sheetName, body?.highlightKey);
    sendXlsx(response, buffer, (body?.fileName || 'Bang.xlsx').replace(/[\\/:*?"<>|]+/g, '_'));
  }

  /** Nhà cung cấp / vật tư hàng hóa mới theo mẫu danh mục của phần mềm (ASP, AMIS, SME): 1 file mỗi loại, gói trong .zip. */
  @Post('catalog-templates')
  async catalogTemplates(@Body() body: { format?: string; suppliers?: NewSupplier[]; customers?: NewCustomer[]; items?: NewItem[] }, @Res() response: Response) {
    const format = formatOf(body?.format);
    const suppliers = Array.isArray(body?.suppliers) ? body.suppliers : [];
    const customers = Array.isArray(body?.customers) ? body.customers : [];
    const items = Array.isArray(body?.items) ? body.items : [];
    if (!suppliers.length && !customers.length && !items.length) throw new BadRequestException('Không có đối tượng hoặc hàng hóa mới để xuất.');
    const zip = new JSZip();
    if (suppliers.length) zip.file(`Danh_muc_nha_cung_cap_moi_${format}.xlsx`, await suppliersWorkbook(format, suppliers));
    if (customers.length) zip.file(`Danh_muc_khach_hang_moi_${format}.xlsx`, await customersWorkbook(format, customers));
    if (items.length) zip.file(`Danh_muc_vat_tu_hang_hoa_moi_${format}.xlsx`, await itemsWorkbook(format, items));
    sendXlsx(response, await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' }), `Danh_muc_moi_${format}.zip`, 'application/zip');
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
