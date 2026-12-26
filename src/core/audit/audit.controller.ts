import { Controller, Get, Query } from '@nestjs/common';
import { AdminOnly } from '../auth/auth.guard';
import { AuditService } from './audit.service';

@Controller('audit')
export class AuditController {
  constructor(private readonly audit: AuditService) {}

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

  /** Lần sửa cuối của một đối tượng (mọi người dùng đã duyệt xem được): vd công ty đang làm. */
  @Get('last')
  last(@Query('entityType') entityType: string, @Query('entityId') entityId: string) {
    return entityType && entityId ? this.audit.last(entityType, entityId) : null;
  }
}
