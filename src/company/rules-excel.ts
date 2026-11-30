import { BadRequestException } from '@nestjs/common';
import ExcelJS from 'exceljs';
import { randomUUID } from 'crypto';
import { AccountingRule } from './company.types';

/**
 * Nhập / xuất "Quy tắc hạch toán" dạng Excel (.xlsx; .xls đọc qua loadUploadedWorkbook).
 * Cột nhận theo tiêu đề (không phân biệt hoa thường, có dấu hay không), giá trị nhận cả chữ tiếng Việt lẫn mã.
 */

type RuleField = 'keyword' | 'direction' | 'debitAccount' | 'creditAccount' | 'objectCode' | 'reason' | 'voucherType';

const plain = (value: string) =>
  value.normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/đ/gi, 'd').toLowerCase().replace(/\s+/g, ' ').trim();

/** Tiêu đề khi xuất (thứ tự cột của file mẫu). */
const HEADERS: [RuleField, string][] = [
  ['keyword', 'Từ khóa trong diễn giải'],
  ['direction', 'Chiều tiền'],
  ['debitAccount', 'TK Nợ'],
  ['creditAccount', 'TK Có'],
  ['objectCode', 'Mã đối tượng'],
  ['reason', 'Diễn giải lý do'],
  ['voucherType', 'Xuất vào file'],
];

/** Nhận diện cột khi nhập (so trên chữ không dấu). */
const HEADER_PATTERNS: [RuleField, RegExp][] = [
  ['keyword', /^tu khoa/],
  ['direction', /^chieu( tien)?/],
  ['debitAccount', /^(tk|tai khoan) no/],
  ['creditAccount', /^(tk|tai khoan) co/],
  ['objectCode', /^(ma )?doi tuong/],
  ['reason', /^(dien giai )?ly do/],
  ['voucherType', /^(xuat vao file|loai phieu|file xuat)/],
];

const DIRECTION_LABELS: Record<AccountingRule['direction'], string> = { IN: 'Tiền vào', OUT: 'Tiền ra', ANY: 'Cả hai' };
const VOUCHER_LABELS: Record<NonNullable<AccountingRule['voucherType']>, string> = {
  AUTO: 'Theo chiều tiền',
  RECEIPT: 'Phiếu thu tiền gửi',
  PAYMENT: 'Phiếu chi tiền gửi',
  CASH_RECEIPT: 'Phiếu thu tiền mặt',
  CASH_PAYMENT: 'Phiếu chi tiền mặt',
};
/** Ghi ở cột "Mã đối tượng" để lấy mã nhân viên của người chuyển tiền. */
const EMPLOYEE_LABEL = 'Lấy từ danh sách nhân viên';

const cellText = (cell: ExcelJS.Cell) => {
  try {
    return cell.text.trim();
  } catch {
    return '';
  }
};

function parseDirection(value: string, rowNumber: number): AccountingRule['direction'] {
  const text = plain(value);
  if (!text || /^(ca hai|any|ca 2|tat ca)$/.test(text)) return 'ANY';
  if (/^(tien vao|vao|thu|in)$/.test(text)) return 'IN';
  if (/^(tien ra|ra|chi|out)$/.test(text)) return 'OUT';
  throw new BadRequestException(`Dòng ${rowNumber}: "Chiều tiền" = "${value}" không hợp lệ (Tiền vào / Tiền ra / Cả hai).`);
}

function parseVoucherType(value: string, rowNumber: number): NonNullable<AccountingRule['voucherType']> {
  const text = plain(value);
  if (!text || /^(theo chieu tien|tu dong|auto)$/.test(text)) return 'AUTO';
  const found = (Object.entries(VOUCHER_LABELS) as [NonNullable<AccountingRule['voucherType']>, string][]).find(
    ([code, label]) => text === plain(label) || text === code.toLowerCase(),
  );
  if (found) return found[0];
  throw new BadRequestException(
    `Dòng ${rowNumber}: "Xuất vào file" = "${value}" không hợp lệ (${Object.values(VOUCHER_LABELS).join(' / ')}).`,
  );
}

export function parseRulesWorkbook(workbook: ExcelJS.Workbook): AccountingRule[] {
  const sheet = workbook.worksheets[0];
  if (!sheet) throw new BadRequestException('File không có sheet dữ liệu.');

  let headerRow = 0;
  const columns = new Map<RuleField, number>();
  for (let rowNumber = 1; rowNumber <= Math.min(sheet.rowCount, 15) && !headerRow; rowNumber += 1) {
    const found = new Map<RuleField, number>();
    sheet.getRow(rowNumber).eachCell((cell, column) => {
      const title = plain(cellText(cell));
      const match = HEADER_PATTERNS.find(([field, pattern]) => !found.has(field) && pattern.test(title));
      if (match) found.set(match[0], column);
    });
    if (found.has('keyword')) {
      headerRow = rowNumber;
      found.forEach((column, field) => columns.set(field, column));
    }
  }
  if (!headerRow) throw new BadRequestException('Không tìm thấy dòng tiêu đề có cột "Từ khóa trong diễn giải".');

  const rules: AccountingRule[] = [];
  for (let rowNumber = headerRow + 1; rowNumber <= sheet.rowCount; rowNumber += 1) {
    const row = sheet.getRow(rowNumber);
    const read = (field: RuleField) => (columns.has(field) ? cellText(row.getCell(columns.get(field)!)) : '');
    const keyword = read('keyword');
    // Từ khóa không bắt buộc (trống = quy tắc mặc định); chỉ bỏ dòng trống hẳn.
    if (!(['keyword', 'direction', 'debitAccount', 'creditAccount', 'objectCode', 'reason', 'voucherType'] as RuleField[]).some((field) => read(field))) continue;
    const objectText = read('objectCode');
    const fromEmployees = /nhan vien/.test(plain(objectText));
    rules.push({
      id: randomUUID(),
      keyword,
      direction: parseDirection(read('direction'), rowNumber),
      debitAccount: read('debitAccount'),
      creditAccount: read('creditAccount'),
      objectCode: fromEmployees ? '' : objectText,
      objectSource: fromEmployees ? 'EMPLOYEE' : 'FIXED',
      reason: read('reason'),
      voucherType: parseVoucherType(read('voucherType'), rowNumber),
    });
  }
  if (!rules.length) throw new BadRequestException('File không có quy tắc nào.');
  return rules;
}

/** File quy tắc: sheet "Quy tắc" (các quy tắc hiện có, hoặc một dòng ví dụ) + sheet "Hướng dẫn" liệt kê giá trị hợp lệ. */
export async function buildRulesWorkbook(rules: AccountingRule[]): Promise<Buffer> {
  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet('Quy tắc');
  sheet.columns = HEADERS.map(([key, header]) => ({ key, header, width: key === 'keyword' || key === 'objectCode' ? 32 : 20 }));
  sheet.getRow(1).font = { bold: true };
  sheet.views = [{ state: 'frozen', ySplit: 1 }];
  const rows = rules.length
    ? rules
    : [{ keyword: 'nop quy', direction: 'ANY', debitAccount: '', creditAccount: '', objectCode: '', objectSource: 'EMPLOYEE', reason: '', voucherType: 'CASH_PAYMENT' } as AccountingRule];
  for (const rule of rows) {
    const row = sheet.addRow({
      keyword: rule.keyword,
      direction: DIRECTION_LABELS[rule.direction] || 'Cả hai',
      debitAccount: rule.debitAccount,
      creditAccount: rule.creditAccount,
      objectCode: rule.objectSource === 'EMPLOYEE' ? EMPLOYEE_LABEL : rule.objectCode,
      reason: rule.reason,
      voucherType: VOUCHER_LABELS[rule.voucherType || 'AUTO'],
    });
    [3, 4, 5].forEach((column) => (row.getCell(column).numFmt = '@'));
  }
  // Danh sách chọn cho cột Chiều tiền / Xuất vào file.
  for (let rowNumber = 2; rowNumber <= 500; rowNumber += 1) {
    sheet.getCell(rowNumber, 2).dataValidation = { type: 'list', allowBlank: true, formulae: [`"${Object.values(DIRECTION_LABELS).join(',')}"`] };
    sheet.getCell(rowNumber, 7).dataValidation = { type: 'list', allowBlank: true, formulae: [`"${Object.values(VOUCHER_LABELS).join(',')}"`] };
  }

  const guide = workbook.addWorksheet('Hướng dẫn');
  guide.columns = [{ width: 28 }, { width: 90 }];
  [
    ['Cột', 'Cách điền'],
    ['Từ khóa trong diễn giải', 'Không bắt buộc. Không phân biệt hoa thường, có dấu hay không; nhiều từ khóa cách nhau bằng dấu | (vd: nop quy|nộp quỹ). Để trống = quy tắc mặc định: áp dụng cho giao dịch đúng chiều tiền không khớp quy tắc có từ khóa nào.'],
    ['Chiều tiền', 'Tiền vào / Tiền ra / Cả hai (trống = Cả hai).'],
    ['TK Nợ, TK Có', 'Trống thì dùng TK ngân hàng cho phía ngân hàng (và 1111 cho phiếu tiền mặt), phía còn lại chờ nhập.'],
    ['Mã đối tượng', `Mã cố định trong danh mục, hoặc ghi "${EMPLOYEE_LABEL}" để lấy mã nhân viên là người chuyển tiền.`],
    ['Diễn giải lý do', 'Tùy chọn. Ghi vào cột "Diễn giải lý do thu / chi / nộp" (phiếu chi tiền gửi: "Nội dung thanh toán"). Trống = diễn giải sao kê (thu) hoặc "Chuyển tiền cho <đối tượng>" (chi).'],
    ['Xuất vào file', `${Object.values(VOUCHER_LABELS).join(' / ')} (trống = Theo chiều tiền).`],
    ['', 'Quy tắc áp dụng theo thứ tự từ trên xuống: dòng đầu tiên khớp từ khóa được dùng.'],
  ].forEach((values, index) => {
    const row = guide.addRow(values);
    if (index === 0) row.font = { bold: true };
  });

  return Buffer.from(await workbook.xlsx.writeBuffer());
}
