import { BadRequestException, Body, Controller, Delete, Get, Param, ParseIntPipe, Post, Put, Res, UploadedFiles, UseInterceptors } from '@nestjs/common';
import { FilesInterceptor } from '@nestjs/platform-express';
import type { Response } from 'express';
import { memoryStorage } from 'multer';
import { AdminOnly, CurrentUser } from '../core/auth/auth.guard';
import type { UserView } from '../core/auth/auth.types';
import { LaborRow, LaborService } from './labor.service';
import { SurnamesService } from './surnames.service';
import { LaborSettings, LaborSettingsService } from './labor-settings.service';

/** Số ảnh tối đa mỗi lần gọi AI: web tự chia lô (ảnh CCCD nhỏ, gộp nhiều ảnh một lần đỡ tốn lượt gọi). */
const MAX_IMAGES = 10;

/** Thông tin người lao động từ ảnh CCCD / căn cước / CMND (thử nghiệm). Ảnh chỉ nằm trong bộ nhớ để gửi AI, không lưu. */
@Controller('labor')
export class LaborController {
  constructor(private readonly labor: LaborService, private readonly surnames: SurnamesService, private readonly settings: LaborSettingsService) {}

  /** Cài đặt chung của thẻ (vd có cho tự đặt tên file Word không): ai cũng đọc được, chỉ admin sửa. */
  @Get('settings')
  getSettings() {
    return this.settings.get();
  }

  @AdminOnly()
  @Put('settings')
  setSettings(@Body() body: Partial<LaborSettings>) {
    return this.settings.set(body || {});
  }

  /** Bảng họ dùng để gợi ý khi kiểm tra họ tên: ai dùng thẻ này cũng xem được. */
  @Get('surnames')
  listSurnames() {
    return this.surnames.list();
  }

  /** Người dùng bấm "Giữ họ này" hoặc admin thêm tay: tự thêm vào bảng (đã có thì giữ nguyên). */
  @Post('surnames')
  addSurname(@Body() body: { name?: string }, @CurrentUser() user: UserView) {
    return this.surnames.add(body?.name, user.role === 'ADMIN' ? 'admin' : 'user', user.name || user.email);
  }

  @AdminOnly()
  @Delete('surnames/:id')
  async removeSurname(@Param('id', ParseIntPipe) id: number) {
    await this.surnames.remove(id);
    return this.surnames.list();
  }

  @Post('read')
  @UseInterceptors(FilesInterceptor('files', MAX_IMAGES, { storage: memoryStorage(), limits: { fileSize: 15 * 1024 * 1024, files: MAX_IMAGES } }))
  read(@UploadedFiles() files: Express.Multer.File[]) {
    if (!files?.length) throw new BadRequestException('Chưa có ảnh nào.');
    const wrong = files.find((file) => !/^image\/(jpeg|png|webp|heic|heif)$/i.test(file.mimetype));
    if (wrong) throw new BadRequestException(`Chỉ nhận ảnh JPG / PNG / WEBP: ${Buffer.from(wrong.originalname, 'latin1').toString('utf8')}`);
    return this.labor.readImages(files);
  }

  @Post('export')
  async export(@Body() body: { rows?: LaborRow[]; withTaxCode?: boolean }, @Res() response: Response) {
    const buffer = await this.labor.exportRows(Array.isArray(body?.rows) ? body.rows : [], body?.withTaxCode === true);
    const fileName = 'THONG_TIN_NGUOI_LAO_DONG.xlsx';
    response.set({
      'Content-Type': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      'Content-Disposition': `attachment; filename="${fileName}"`,
      'Content-Length': buffer.length,
    });
    response.end(buffer);
  }
}
