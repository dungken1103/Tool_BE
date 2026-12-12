import { BadRequestException, Controller, Post, UploadedFile, UseInterceptors } from '@nestjs/common';
import { FileInterceptor } from '@nestjs/platform-express';
import { memoryStorage } from 'multer';
import * as XLSX from 'xlsx';

const MAX_ROWS = 50_000;

/** Đọc file Excel / CSV thành bảng ô thô; việc nhận cột và so sánh làm ở trình duyệt. File không được lưu lại. */
@Controller('compare')
export class CompareController {
  @Post('parse')
  @UseInterceptors(FileInterceptor('file', { storage: memoryStorage(), limits: { fileSize: 15 * 1024 * 1024 } }))
  parse(@UploadedFile() file: Express.Multer.File | undefined) {
    if (!file?.buffer?.length) throw new BadRequestException('Chọn tệp Excel hoặc CSV.');
    let book: XLSX.WorkBook;
    try {
      // CSV: đọc dạng chữ UTF-8 và giữ nguyên chuỗi (để thư viện tự đoán thì ngày dd/mm bị đảo thành mm/dd).
      book = /\.csv$/i.test(file.originalname)
        ? XLSX.read(file.buffer.toString('utf8').replace(/^﻿/, ''), { type: 'string', raw: true })
        : XLSX.read(file.buffer, { type: 'buffer', sheetRows: MAX_ROWS });
    } catch {
      throw new BadRequestException('Không đọc được tệp này (cần .xlsx, .xls hoặc .csv).');
    }
    const sheets = book.SheetNames.map((name) => ({
      name,
      rows: XLSX.utils.sheet_to_json<unknown[]>(book.Sheets[name], { header: 1, raw: true, defval: '' }).slice(0, MAX_ROWS),
    })).filter((sheet) => sheet.rows.length);
    if (!sheets.length) throw new BadRequestException('Tệp không có dữ liệu.');
    return { sheets };
  }
}
