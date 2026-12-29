import { Body, Controller, Delete, ForbiddenException, Get, Param, Put } from '@nestjs/common';
import { CurrentUser, StaffOnly } from '../core/auth/auth.guard';
import { AuthService } from '../core/auth/auth.service';
import type { UserView } from '../core/auth/auth.types';
import { DebtService } from './debt.service';

/** Đối soát công nợ chạy trên trình duyệt; máy chủ chỉ giữ mẫu cột của file Excel, riêng từng công ty. */
@Controller('debt')
export class DebtController {
  constructor(private readonly service: DebtService, private readonly auth: AuthService) {}

  private async assertCompany(user: UserView, companyId: string) {
    const allowed = await this.auth.companyIdsFor(user);
    if (allowed && !allowed.has(companyId)) throw new ForbiddenException('Bạn không được giao công ty này.');
  }

  @Get('forms/:companyId')
  async list(@Param('companyId') companyId: string, @CurrentUser() user: UserView) {
    await this.assertCompany(user, companyId);
    return this.service.list(companyId);
  }

  @StaffOnly()
  @Put('forms/:companyId')
  async save(@Param('companyId') companyId: string, @Body() body: { kind?: unknown; headers?: unknown; columns?: unknown; sampleName?: unknown }, @CurrentUser() user: UserView) {
    await this.assertCompany(user, companyId);
    return this.service.save(companyId, body, user.name || user.email);
  }

  @StaffOnly()
  @Delete('forms/:companyId/:id')
  async remove(@Param('companyId') companyId: string, @Param('id') id: string, @CurrentUser() user: UserView) {
    await this.assertCompany(user, companyId);
    return this.service.remove(companyId, id);
  }
}
