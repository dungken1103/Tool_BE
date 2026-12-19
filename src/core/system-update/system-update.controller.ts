import { Body, Controller, Get, Post, Put } from '@nestjs/common';
import { AdminOnly, CurrentUser } from '../auth/auth.guard';
import type { UserView } from '../auth/auth.types';
import { SystemStatsService } from './system-stats.service';
import { SystemUpdateService } from './system-update.service';

/** Cập nhật phần mềm của máy chủ ngay trên web — chỉ admin. */
@Controller('system-update')
export class SystemUpdateController {
  constructor(private readonly updates: SystemUpdateService, private readonly statsService: SystemStatsService) {}

  /** Số liệu máy chủ cho bảng điều khiển quản trị. */
  @AdminOnly()
  @Get('stats')
  stats() {
    return this.statsService.stats();
  }

  @AdminOnly()
  @Get('status')
  status() {
    return this.updates.status();
  }

  @AdminOnly()
  @Get('schedule')
  schedule() {
    return this.updates.schedule();
  }

  @AdminOnly()
  @Put('schedule')
  setSchedule(@Body() body: { enabled?: boolean; time?: string }) {
    return this.updates.setSchedule(body?.enabled !== false, String(body?.time || ''));
  }

  @AdminOnly()
  @Post('check')
  check() {
    return this.updates.check();
  }

  @AdminOnly()
  @Post('start')
  start(@CurrentUser() user: UserView) {
    return this.updates.start(user.email);
  }
}
