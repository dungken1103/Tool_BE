import {
  BadRequestException,
  Body,
  Controller,
  Delete,
  Get,
  Param,
  Patch,
  Post,
  Put,
  Res,
  UploadedFile,
  UseInterceptors,
} from '@nestjs/common';
import { FileInterceptor } from '@nestjs/platform-express';
import { Response } from 'express';
import { memoryStorage } from 'multer';
import { loadUploadedWorkbook } from '../core/common/excel-file';
import { CompanyScoped, CurrentUser, StaffOnly } from '../core/auth/auth.guard';
import { AuthService } from '../core/auth/auth.service';
import type { UserView } from '../core/auth/auth.types';
import { buildRulesWorkbook, parseRulesWorkbook } from './rules-excel';
import { CompanyService } from './company.service';
import { AccountingRule, CatalogObject, CompanySettings, NameAlias } from './company.types';

/** Mọi API có `:id` chỉ cho tài khoản được phân công ty đó (admin / quản lý thấy tất cả). */
@CompanyScoped()
@Controller('companies')
export class CompanyController {
  constructor(
    private readonly companyService: CompanyService,
    private readonly auth: AuthService,
  ) {}

  /** Đọc file quy tắc (.xlsx / .xls) → danh sách quy tắc để người dùng xem lại rồi mới lưu. */
  @Post('rules/import')
  @UseInterceptors(FileInterceptor('file', { storage: memoryStorage(), limits: { fileSize: 5 * 1024 * 1024 } }))
  async importRules(@UploadedFile() file: Express.Multer.File) {
    if (!file) throw new BadRequestException('Vui lòng chọn file quy tắc.');
    return { rules: parseRulesWorkbook(await loadUploadedWorkbook(file)) };
  }

  /** Xuất quy tắc ra Excel (danh sách trống → file mẫu có một dòng ví dụ). */
  @Post('rules/export')
  async exportRules(@Body() body: { rules: AccountingRule[] }, @Res() response: Response) {
    const buffer = await buildRulesWorkbook(Array.isArray(body?.rules) ? body.rules : []);
    response.set({
      'Content-Type': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      'Content-Disposition': 'attachment; filename="Quy_tac_hach_toan.xlsx"',
      'Content-Length': buffer.length,
    });
    response.end(buffer);
  }

  @Get()
  async list(@CurrentUser() user: UserView) {
    const allowed = await this.auth.companyIdsFor(user);
    const companies = await this.companyService.list();
    return allowed ? companies.filter((company) => allowed.has(company.id)) : companies;
  }

  /** Chỉ admin / quản lý thêm công ty. */
  @StaffOnly()
  @Post()
  create(@Body() body: { name: string; taxCode?: string }) {
    return this.companyService.create(body?.name, body?.taxCode);
  }

  /** Công ty đã xóa (thùng rác) — chỉ admin / quản lý. */
  @StaffOnly()
  @Get('trash')
  trash() {
    return this.companyService.listTrash();
  }

  @StaffOnly()
  @Post('trash/:id/restore')
  restore(@Param('id') id: string) {
    return this.companyService.restore(id);
  }

  /** Tra tên doanh nghiệp theo MST (dữ liệu công khai của Cục Thuế) để kiểm tra MST đăng nhập có đúng công ty. */
  @Get('tax-lookup/:taxCode')
  taxLookup(@Param('taxCode') taxCode: string) {
    return this.companyService.lookupTaxCode(taxCode);
  }

  @Get(':id')
  get(@Param('id') id: string) {
    return this.companyService.get(id);
  }

  /** Đổi tên — chỉ admin / quản lý. */
  @StaffOnly()
  @Patch(':id')
  rename(@Param('id') id: string, @Body() body: { name: string }) {
    return this.companyService.rename(id, body?.name);
  }

  /** Danh sách hàng hóa, dịch vụ (đường dẫn riêng, không nhầm với loại đối tượng). */
  @Post(':id/catalog-items')
  @UseInterceptors(FileInterceptor('file', { storage: memoryStorage(), limits: { fileSize: 20 * 1024 * 1024 } }))
  importItems(@Param('id') id: string, @UploadedFile() file: Express.Multer.File, @Body('mode') mode?: string) {
    if (!file) throw new BadRequestException('Vui lòng chọn file danh sách hàng hóa, dịch vụ.');
    return this.companyService.importItems(id, file, mode === 'append');
  }

  @Post(':id/catalog/:kind')
  @UseInterceptors(FileInterceptor('file', { storage: memoryStorage(), limits: { fileSize: 20 * 1024 * 1024 } }))
  importCatalog(
    @Param('id') id: string,
    @Param('kind') kind: string,
    @UploadedFile() file: Express.Multer.File,
    @Body('mode') mode?: string,
  ) {
    if (!file) throw new BadRequestException('Vui lòng chọn file danh mục.');
    const kinds = { customers: 'CUSTOMER', suppliers: 'SUPPLIER', employees: 'EMPLOYEE' } as const;
    if (!(kind in kinds)) throw new BadRequestException('Loại danh mục không hợp lệ.');
    return this.companyService.importCatalog(id, kinds[kind as keyof typeof kinds], file, mode === 'append');
  }

  @Post(':id/bank-accounts')
  @UseInterceptors(FileInterceptor('file', { storage: memoryStorage(), limits: { fileSize: 20 * 1024 * 1024 } }))
  importBankAccounts(@Param('id') id: string, @UploadedFile() file: Express.Multer.File, @Body('mode') mode?: string) {
    if (!file) throw new BadRequestException('Vui lòng chọn file danh sách tài khoản ngân hàng.');
    return this.companyService.importBankAccounts(id, file, mode === 'append');
  }

  @Post(':id/ledger/:kind')
  @UseInterceptors(FileInterceptor('file', { storage: memoryStorage(), limits: { fileSize: 20 * 1024 * 1024 } }))
  importLedger(
    @Param('id') id: string,
    @Param('kind') kind: string,
    @UploadedFile() file: Express.Multer.File,
    @Body('mode') mode?: string,
  ) {
    if (!file) throw new BadRequestException('Vui lòng chọn file.');
    if (kind !== 'sales' && kind !== 'purchases') throw new BadRequestException('Loại sổ không hợp lệ.');
    return this.companyService.importLedger(id, kind === 'sales' ? 'SALES' : 'PURCHASES', file, mode === 'append');
  }

  /** Lưu danh mục sửa trên bảng: customers, suppliers, employees, bank-accounts, sales, purchases, items. */
  @Put(':id/lists/:kind')
  saveList(@Param('id') id: string, @Param('kind') kind: string, @Body() body: { rows: unknown }) {
    return this.companyService.saveList(id, kind, body?.rows);
  }

  @Put(':id/preferred-codes')
  setPreferredCode(@Param('id') id: string, @Body() body: { nameKey: string; code: string }) {
    return this.companyService.setPreferredCode(id, body?.nameKey, body?.code);
  }

  @Put(':id/aliases')
  saveAliases(@Param('id') id: string, @Body() body: { aliases: NameAlias[] }) {
    return this.companyService.saveAliases(id, body?.aliases);
  }

  @Post(':id/objects')
  addObjects(@Param('id') id: string, @Body() body: { objects: CatalogObject[] }) {
    return this.companyService.addObjects(id, body?.objects);
  }

  @Put(':id/rules')
  saveRules(@Param('id') id: string, @Body() body: { rules: AccountingRule[] }) {
    return this.companyService.saveRules(id, body?.rules);
  }

  /** Gắn MST công ty (chỉ admin / quản lý) — đồng bộ hóa đơn dùng để chặn nhầm công ty. */
  @StaffOnly()
  @Put(':id/tax-code')
  setTaxCode(@Param('id') id: string, @Body() body: { taxCode?: string }) {
    return this.companyService.setTaxCode(id, String(body?.taxCode ?? ''));
  }

  /** Xóa công ty (chuyển vào thùng rác, khôi phục được) — chỉ admin / quản lý. */
  @StaffOnly()
  @Delete(':id')
  remove(@Param('id') id: string) {
    return this.companyService.remove(id);
  }

  @Put(':id/settings')
  saveSettings(@Param('id') id: string, @Body() body: { settings: CompanySettings }) {
    return this.companyService.saveSettings(id, body?.settings);
  }
}
