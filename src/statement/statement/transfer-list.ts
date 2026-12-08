import ExcelJS from 'exceljs';

/** Một lệnh chuyển tiền trong file "Quản lý trạng thái lệnh giao dịch" (Transfer…list…xlsx) của Vietcombank. */
export interface TransferOrder {
  /** Ngày lập lệnh (dd/mm/yyyy). */
  date: string;
  beneficiary: string;
  account: string;
  bank: string;
  /** Số tiền giao dịch (chưa gồm phí). */
  amount: number;
  /** Số tiền phí; 0 nếu không thu phí. */
  fee: number;
  /** Ai chịu phí: "Người chuyển chịu" / "Người nhận chịu". */
  feeBy: string;
  content: string;
  status: string;
}

type Field = 'beneficiary' | 'account' | 'bank' | 'amount' | 'fee' | 'feeBy' | 'content' | 'created' | 'status';

const HEADERS: [Field, RegExp][] = [
  ['beneficiary', /^tên người thụ hưởng/i],
  ['account', /^số tk\/số thẻ/i],
  ['bank', /^ngân hàng thụ hưởng/i],
  ['amount', /^số tiền giao dịch/i],
  ['feeBy', /^phí giao dịch/i],
  ['fee', /^số tiền phí/i],
  ['content', /^nội dung/i],
  ['created', /^thời gian lập/i],
  ['status', /^trạng thái giao dịch/i],
];

const text = (cell: ExcelJS.Cell) => {
  try { return cell.text.trim(); } catch { return ''; }
};

const money = (cell: ExcelJS.Cell) => {
  const value = cell.value as unknown;
  if (typeof value === 'number') return value;
  return Number(text(cell).replace(/[^\d.-]/g, '')) || 0;
};

/** Tìm dòng tiêu đề (có "Tên người thụ hưởng" và "Số tiền giao dịch") rồi đọc các dòng lệnh phía dưới; dừng ở dòng trống đầu tiên. */
export function parseTransferList(workbook: ExcelJS.Workbook): TransferOrder[] {
  const sheet = workbook.worksheets[0];
  if (!sheet) return [];
  let headerRow = 0;
  const columns = new Map<Field, number>();
  for (let rowNumber = 1; rowNumber <= Math.min(sheet.rowCount, 30) && !headerRow; rowNumber += 1) {
    const found = new Map<Field, number>();
    sheet.getRow(rowNumber).eachCell((cell, column) => {
      const title = text(cell);
      const match = HEADERS.find(([field, pattern]) => !found.has(field) && pattern.test(title));
      if (match) found.set(match[0], column);
    });
    if (found.has('beneficiary') && found.has('amount')) {
      headerRow = rowNumber;
      found.forEach((column, field) => columns.set(field, column));
    }
  }
  if (!headerRow) return [];

  const orders: TransferOrder[] = [];
  for (let rowNumber = headerRow + 1; rowNumber <= sheet.rowCount; rowNumber += 1) {
    const row = sheet.getRow(rowNumber);
    const read = (field: Field) => (columns.has(field) ? text(row.getCell(columns.get(field)!)) : '');
    const beneficiary = read('beneficiary');
    const amount = columns.has('amount') ? money(row.getCell(columns.get('amount')!)) : 0;
    if (!beneficiary && !amount) break;
    if (!amount) continue;
    const date = /(\d{1,2})\/(\d{1,2})\/(\d{4})/.exec(read('created'));
    orders.push({
      date: date ? `${date[1].padStart(2, '0')}/${date[2].padStart(2, '0')}/${date[3]}` : '',
      beneficiary,
      account: read('account'),
      bank: read('bank'),
      amount,
      fee: columns.has('fee') ? money(row.getCell(columns.get('fee')!)) : 0,
      feeBy: read('feeBy'),
      content: read('content'),
      status: read('status'),
    });
  }
  return orders;
}
