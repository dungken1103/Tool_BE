import { BadRequestException, Body, Controller, Post, Res, UploadedFiles, UseInterceptors } from '@nestjs/common';
import { FilesInterceptor } from '@nestjs/platform-express';
import type { Response } from 'express';
import { memoryStorage } from 'multer';
import { LaborRow, LaborService } from './labor.service';

/** Số ảnh tối đa mỗi lần gọi AI: web tự chia lô (ảnh CCCD nhỏ, gộp nhiều ảnh một lần đỡ tốn lượt gọi). */
const MAX_IMAGES = 10;

/** Thông tin người lao động từ ảnh CCCD / căn cước / CMND (thử nghiệm). Ảnh chỉ nằm trong bộ nhớ để gửi AI, không lưu. */
@Controller('labor')
export class LaborController {
  constructor(private readonly labor: LaborService) {}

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
