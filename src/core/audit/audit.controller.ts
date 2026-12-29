import { Controller, ForbiddenException, Get, Query } from '@nestjs/common';
import { AdminOnly, CurrentUser } from '../auth/auth.guard';
import { AuthService } from '../auth/auth.service';
import type { UserView } from '../auth/auth.types';
import { AuditService } from './audit.service';

@Controller('audit')
export class AuditController {
  constructor(
    private readonly audit: AuditService,
    private readonly auth: AuthService,
  ) {}

  /** Nhật ký thao tác (chỉ admin): lọc theo người dùng, loại hành động, đối tượng, từ khóa. */
  @AdminOnly()
  @Get()
  list(
    @Query('limit') limit?: string,
    @Query('userId') userId?: string,
    @Query('action') action?: string,
    @Query('entityType') entityType?: string,
    @Query('entityId') entityId?: string,
    @Query('search') search?: string,
    @Query('offset') offset?: string,
    @Query('failed') failed?: string,
  ) {
    const filter = { limit: Number(limit) || 200, userId: Number(userId) || undefined, action, entityType, entityId, search: search?.trim() || undefined, failedOnly: failed === '1' };
    // Có offset = xem theo trang: trả { rows, total } để web hiện "trang x / y".
    if (offset !== undefined) return this.audit.page(filter, Number(offset) || 0);
    return this.audit.list(filter);
  }

  /** Lần sửa cuối của một đối tượng: vd công ty đang làm. Nhân viên chỉ xem được của công ty mình được phân. */
  @Get('last')
  async last(@CurrentUser() user: UserView, @Query('entityType') entityType: string, @Query('entityId') entityId: string) {
    const allowed = await this.auth.companyIdsFor(user);
    if (allowed && (entityType !== 'company' || !allowed.has(entityId))) throw new ForbiddenException('Bạn chưa được phân quyền với công ty này.');
    return entityType && entityId ? this.audit.last(entityType, entityId) : null;
  }
}
