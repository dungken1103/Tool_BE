import { Body, Controller, Delete, Get, Param, ParseIntPipe, ParseUUIDPipe, Post, Put } from '@nestjs/common';
import { IsInt, IsString, Max, Min, MinLength } from 'class-validator';
import { AdminOnly, CurrentUser } from '../../core/auth/auth.guard';
import type { UserView } from '../../core/auth/auth.types';
import { InvoiceSessionsService } from './invoice-sessions.service';

class OpenDto {
  @IsString()
  @MinLength(1)
  companyId!: string;

  @IsInt()
  // Ô Năm cho chọn tối đa 30 năm trước năm nay.
  @Min(1990)
  @Max(2100)
  year!: number;
}

class AppendDto extends OpenDto {
  @IsString()
  @MinLength(1)
  jobId!: string;
}

class SettingsDto {
  @IsInt()
  @Min(1)
  @Max(365)
  keepDays!: number;
}

/** Phiên hóa đơn gom nhiều tháng (một công ty + một năm) của chính người dùng. */
@Controller('invoice-sessions')
export class InvoiceSessionsController {
  constructor(private readonly sessions: InvoiceSessionsService) {}

  @Get('settings')
  async settings() {
    return { keepDays: await this.sessions.keepDays() };
  }

  @AdminOnly()
  @Put('settings')
  setSettings(@Body() body: SettingsDto) {
    return this.sessions.setKeepDays(body.keepDays);
  }

  @Post('open')
  open(@CurrentUser() user: UserView, @Body() body: OpenDto) {
    return this.sessions.open(user, body.companyId, body.year);
  }

  @Post('append')
  append(@CurrentUser() user: UserView, @Body() body: AppendDto) {
    return this.sessions.append(user, body.companyId, body.year, body.jobId);
  }

  @Delete(':sessionId/month/:month')
  removeMonth(@CurrentUser() user: UserView, @Param('sessionId', ParseUUIDPipe) id: string, @Param('month', ParseIntPipe) month: number) {
    return this.sessions.removeMonth(user, id, month);
  }

  @Delete(':sessionId')
  remove(@CurrentUser() user: UserView, @Param('sessionId', ParseUUIDPipe) id: string) {
    return this.sessions.remove(user, id);
  }
}
