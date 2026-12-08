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
  ) {
    return this.audit.list({ limit: Number(limit) || 200, userId: Number(userId) || undefined, action, entityType, entityId, search: search?.trim() || undefined });
  }

  /** Lần sửa cuối của một đối tượng (mọi người dùng đã duyệt xem được): vd công ty đang làm. */
  @Get('last')
  last(@Query('entityType') entityType: string, @Query('entityId') entityId: string) {
    return entityType && entityId ? this.audit.last(entityType, entityId) : null;
  }
}
