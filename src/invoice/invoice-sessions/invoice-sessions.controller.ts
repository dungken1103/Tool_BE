import { Body, Controller, Delete, Get, Param, ParseIntPipe, ParseUUIDPipe, Patch, Post, Put } from '@nestjs/common';
import { IsBoolean, IsIn, IsInt, IsOptional, IsString, Max, MaxLength, Min, MinLength } from 'class-validator';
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

export class RecordRunDto extends OpenDto {
  @IsOptional()
  @IsString()
  @MaxLength(1000)
  summary?: string;

  @IsOptional()
  @IsBoolean()
  ok?: boolean;

  @IsOptional()
  @IsIn(['xml', 'detail', 'list'])
  fetchMode?: string;

  @IsOptional()
  @IsBoolean()
  skipFetched?: boolean;

  /** Nhật ký của đợt lấy (các dòng tiến độ trên thanh Đồng bộ) — lưu kèm bản để xem lại. */
  @IsOptional()
  @IsString()
  @MaxLength(4_000_000)
  log?: string;
}

class VersionPatchDto {
  @IsOptional()
  @IsString()
  @MaxLength(2000)
  note?: string;

  @IsOptional()
  @IsBoolean()
  starred?: boolean;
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

  // ---- Bản của phiên (mỗi lần lấy xong): danh sách, chụp, ghi chú / sao, xóa lẻ, dùng lại, so sánh ----

  /** Trang Đồng bộ lấy xong một đợt (đã gửi hóa đơn vào phiên) → chụp bản. */
  @Post('versions')
  recordRun(@CurrentUser() user: UserView, @Body() body: RecordRunDto) {
    return this.sessions.recordRun(user, body.companyId, body.year, body);
  }

  @Get(':sessionId/versions')
  listVersions(@CurrentUser() user: UserView, @Param('sessionId', ParseUUIDPipe) id: string) {
    return this.sessions.listVersions(user, id);
  }

  @Patch('versions/:versionId')
  updateVersion(@CurrentUser() user: UserView, @Param('versionId', ParseUUIDPipe) id: string, @Body() body: VersionPatchDto) {
    return this.sessions.updateVersion(user, id, body);
  }

  @Delete('versions/:versionId')
  deleteVersion(@CurrentUser() user: UserView, @Param('versionId', ParseUUIDPipe) id: string) {
    return this.sessions.deleteVersion(user, id);
  }

  @Post('versions/:versionId/restore')
  restoreVersion(@CurrentUser() user: UserView, @Param('versionId', ParseUUIDPipe) id: string) {
    return this.sessions.restoreVersion(user, id);
  }

  @Get('versions/:versionId/log')
  versionLog(@CurrentUser() user: UserView, @Param('versionId', ParseUUIDPipe) id: string) {
    return this.sessions.versionLog(user, id);
  }

  @Get('versions/:first/compare/:second')
  compareVersions(@CurrentUser() user: UserView, @Param('first', ParseUUIDPipe) first: string, @Param('second', ParseUUIDPipe) second: string) {
    return this.sessions.compareVersions(user, first, second);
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
