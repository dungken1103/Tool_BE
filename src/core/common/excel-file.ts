import { BadRequestException, InternalServerErrorException } from '@nestjs/common';
import ExcelJS from 'exceljs';

/** Tên tệp do multer nhận ở dạng latin1 — đổi về UTF-8 để đọc đúng tên tiếng Việt / đuôi tệp. */
export const uploadedName = (file: Express.Multer.File) => Buffer.from(file.originalname, 'latin1').toString('utf8');

/** Tệp Excel 97–2003 (.xls) là tệp OLE/CFB: luôn bắt đầu bằng D0 CF 11 E0 A1 B1 1A E1. */
const OLE_SIGNATURE = Buffer.from([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]);
/** .xlsx là tệp zip: bắt đầu bằng "PK". */
const ZIP_SIGNATURE = Buffer.from([0x50, 0x4b]);

/**
 * Một số ngân hàng (vd Vietcombank) xuất "tệp .xls" thực chất là trang HTML chứa bảng. Excel vẫn mở được nên nhận luôn:
 * bắt đầu bằng thẻ HTML (có thể có BOM / dòng trống) và có <table>.
 */
function htmlText(buffer: Buffer): string | null {
  const text = buffer.toString('utf8').replace(/^﻿/, '').trimStart();
  return /^<(!doctype html|\?xml|html|head|meta|table|style|body)\b/i.test(text) && /<table\b/i.test(text) ? text : null;
}

interface SheetJs {
  read(data: Buffer | string, options: { type: 'buffer' | 'string'; cellDates?: boolean; raw?: boolean }): unknown;
  write(workbook: unknown, options: { type: 'buffer'; bookType: 'xlsx' }): Buffer;
}

/** SheetJS (gói `xlsx`) chỉ cần cho tệp .xls; nạp khi dùng để thiếu gói thì các chức năng khác vẫn chạy. */
function loadSheetJs(): SheetJs {
  try {
    // eslint-disable-next-line @typescript-eslint/no-require-imports
    return require('xlsx') as SheetJs;
  } catch {
    throw new InternalServerErrorException(
      'Máy chủ chưa cài thư viện đọc tệp .xls. Trong thư mục backend chạy: npm install https://cdn.sheetjs.com/xlsx-0.20.3/xlsx-0.20.3.tgz rồi khởi động lại backend.',
    );
  }
}

/**
 * Đọc tệp Excel tải lên (.xlsx hoặc .xls) thành workbook ExcelJS.
 * Tệp .xls được SheetJS đổi sang .xlsx trong bộ nhớ trước (giữ ô ngày là ngày).
 */
export async function loadUploadedWorkbook(file: Express.Multer.File) {
  const name = uploadedName(file);
  const buffer = file.buffer;
  const isXls = buffer.subarray(0, OLE_SIGNATURE.length).equals(OLE_SIGNATURE);
  const isXlsx = buffer.subarray(0, ZIP_SIGNATURE.length).equals(ZIP_SIGNATURE);
  const html = !isXls && !isXlsx ? htmlText(buffer) : null;
  if (!isXls && !isXlsx && !html) {
    throw new BadRequestException(`Tệp "${name}" không phải tệp Excel (.xlsx / .xls).`);
  }

  let xlsxBuffer = buffer;
  if (html) {
    const sheetJs = loadSheetJs();
    // raw: giữ nguyên chữ ("2026-12-01", "3,370,000.00") — SheetJS tự đoán ngày / số của HTML theo kiểu Mỹ dễ sai.
    xlsxBuffer = sheetJs.write(sheetJs.read(html, { type: 'string', raw: true }), { type: 'buffer', bookType: 'xlsx' });
  } else if (isXls) {
    const sheetJs = loadSheetJs();
    try {
      xlsxBuffer = sheetJs.write(sheetJs.read(buffer, { type: 'buffer', cellDates: true }), { type: 'buffer', bookType: 'xlsx' });
    } catch (error) {
      throw new BadRequestException(`Không đọc được tệp .xls "${name}": ${error instanceof Error ? error.message : 'tệp hỏng hoặc có mật khẩu'}.`);
    }
  }

  const workbook = new ExcelJS.Workbook();
  try {
    await workbook.xlsx.load(xlsxBuffer as unknown as ExcelJS.Buffer);
    // Tệp đuôi .xls / .xlsx nhưng ruột là ODS (mẫu danh mục ASP): ExcelJS không lỗi mà ra 0 sheet → để SheetJS đọc lại bên dưới.
    if (!workbook.worksheets.length) throw new Error('không có sheet dữ liệu');
    return workbook;
  } catch (error) {
    // ExcelJS lỗi với một số tệp .xlsx (hình vẽ, đối tượng nhúng…): thử cho SheetJS đọc rồi ghi lại bản .xlsx sạch (chỉ dữ liệu).
    if (!isXls) {
      try {
        const sheetJs = loadSheetJs();
        const cleaned = sheetJs.write(sheetJs.read(buffer, { type: 'buffer', cellDates: true }), { type: 'buffer', bookType: 'xlsx' });
        const retry = new ExcelJS.Workbook();
        await retry.xlsx.load(cleaned as unknown as ExcelJS.Buffer);
        return retry;
      } catch {
        /* báo lỗi gốc bên dưới */
      }
    }
    throw new BadRequestException(`Không đọc được tệp "${name}": ${error instanceof Error ? error.message : 'tệp hỏng'}.`);
  }
}
