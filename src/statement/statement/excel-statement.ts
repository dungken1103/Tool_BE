import ExcelJS from 'exceljs';
import { StatementHeader } from './statement.types';

/**
 * Đọc sao kê dạng Excel (tải từ internet banking, .xlsx / .xls) trực tiếp — không cần AI.
 * Tìm dòng tiêu đề theo tên cột (Ngày / Diễn giải / Ghi nợ / Ghi có / Số dư…, có dấu hay không, tiếng Anh cũng được),
 * đọc các dòng giao dịch bên dưới, thông tin tài khoản ở phần trên và dòng tổng / số dư cuối ở phần dưới.
 */

export interface ParsedStatement {
  header: Partial<StatementHeader>;
  transactions: {
    page: number;
    transactionDate: string;
    documentNo: string;
    description: string;
    debitAmount: number | null;
    creditAmount: number | null;
    balance: number | null;
    uncertainFields: string[];
    counterAccount?: string;
    counterName?: string;
  }[];
}

type Field = 'date' | 'documentNo' | 'description' | 'debit' | 'credit' | 'amount' | 'direction' | 'balance' | 'counterName' | 'counterAccount';

/** Chữ thường, bỏ dấu, gộp khoảng trắng — để so tiêu đề cột. */
const plain = (value: string) =>
  value.normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/đ/gi, 'd').toLowerCase().replace(/[\s_]+/g, ' ').trim();

/** Tên cột theo thứ tự ưu tiên (mẫu đầu tiên khớp được chọn). So trên chữ không dấu. */
const HEADER_PATTERNS: [Field, RegExp][] = [
  ['balance', /(^| )(so du|balance)( |$)/],
  ['debit', /(ghi no|phat sinh no|so tien no|rut ra|tien ra|debit|withdrawal|^no$|^chi$|so tien chi)/],
  ['credit', /(ghi co|phat sinh co|so tien co|gui vao|tien vao|credit|deposit|^co$|^thu$|so tien thu)/],
  ['date', /(ngay giao dich|ngay hach toan|ngay gd|ngay ghi so|transaction date|posting date|ngay thuc hien|^ngay$|^date$|ngay hieu luc|value date|^ngay\b)/],
  ['documentNo', /(so chung tu|so ct|so but toan|so tham chieu|ma giao dich|ma gd|so giao dich|reference|^ref|doc(ument)? no|transaction (no|id|number)|so gd)/],
  ['description', /(dien giai|noi dung|mo ta|description|details?|remark|narrative|chi tiet)/],
  ['direction', /^(loai( giao dich)?|no\/co|d\/c|dr\/cr|type)$/],
  ['amount', /(^so tien$|^amount$|so tien giao dich|transaction amount)/],
  // Tài khoản ngân hàng của BÊN KIA (không phải TK của công ty ở phần đầu trang). Bỏ "mã định danh / virtual account".
  ['counterName', /^(?!.*(ma dinh danh|virtual)).*(ten tai khoan doi ung|ten tk doi ung|^ten doi ung|correspond\w* name|corresponsive name|ten (don vi|nguoi) (thu huong|chuyen|nhan|huong)|ten doi tac|ten tai khoan (nguoi )?(chuyen|nhan|thu huong)|beneficiary name|remitter name|counter ?party name)/],
  ['counterAccount', /^(?!ten )(?!.*(ma dinh danh|virtual)).*(so tai khoan doi ung|^tai khoan doi ung|so tk doi ung|^tk doi ung|correspond\w* account|corresponsive account|(so )?(tai khoan|tk) (nguoi )?(chuyen|nhan|thu huong|doi tac)|beneficiary account|remitter account|counter ?party account|account no\.? of (beneficiary|remitter))/],
];

/** Tên bên kia trong ô: bỏ dòng quốc gia ("…Viet Nam") và tiền tố "VND-TGTT-" ngân hàng tự thêm. */
function cleanCounterName(raw: string): string {
  const lines = raw.split(/[\r\n]+/).map((line) => line.trim()).filter(Boolean);
  if (lines.length > 1 && /^(viet ?nam|vn)$/i.test(plain(lines[lines.length - 1]))) lines.pop();
  return lines.join(' ').replace(/\s+/g, ' ').replace(/^VND-TGTT-/i, '').trim();
}

/** Ô trong ExcelJS → chữ (kể cả công thức, rich text, ô gộp trống). */
function cellText(cell: ExcelJS.Cell): string {
  try {
    const value = cell.value as unknown;
    if (value instanceof Date) return formatDate(value);
    return cell.text.trim();
  } catch {
    return '';
  }
}

function cellValue(cell: ExcelJS.Cell): unknown {
  const value = cell.value as unknown;
  if (value && typeof value === 'object' && 'result' in (value as object)) return (value as { result: unknown }).result;
  return value;
}

const pad = (value: number) => String(value).padStart(2, '0');
const formatDate = (date: Date) => `${pad(date.getUTCDate())}/${pad(date.getUTCMonth() + 1)}/${date.getUTCFullYear()}`;

/** Ngày dạng Date / số serial Excel / "dd/mm/yyyy[ hh:mm]" / "dd-mm-yyyy" / "yyyy-mm-dd" → DD/MM/YYYY. */
function parseDate(cell: ExcelJS.Cell): string {
  const value = cellValue(cell);
  if (value instanceof Date && !Number.isNaN(value.getTime())) return formatDate(value);
  if (typeof value === 'number' && value > 20000 && value < 80000) {
    return formatDate(new Date(Math.round((value - 25569) * 86400 * 1000)));
  }
  const text = cellText(cell);
  let match = /^(\d{1,2})[/.-](\d{1,2})[/.-](\d{4})/.exec(text);
  if (match) return `${pad(Number(match[1]))}/${pad(Number(match[2]))}/${match[3]}`;
  match = /^(\d{4})[/.-](\d{1,2})[/.-](\d{1,2})/.exec(text);
  if (match) return `${pad(Number(match[3]))}/${pad(Number(match[2]))}/${match[1]}`;
  return '';
}

/** Số tiền: ô số, hoặc chữ "1.234.567" / "1,234,567" / "1.234.567,00" / "(1.000)" / "-1,000". Trống → null. */
export function parseAmount(raw: unknown): number | null {
  if (typeof raw === 'number') return Number.isFinite(raw) ? raw : null;
  let text = String(raw ?? '').trim();
  if (!text || text === '-') return null;
  const negative = /^\(.*\)$/.test(text) || /^-/.test(text) || /-$/.test(text);
  text = text.replace(/[^\d.,]/g, '');
  if (!text) return null;
  const lastDot = text.lastIndexOf('.');
  const lastComma = text.lastIndexOf(',');
  let normalized: string;
  if (lastDot >= 0 && lastComma >= 0) {
    // Dấu xuất hiện sau cùng là dấu thập phân.
    const decimal = lastDot > lastComma ? '.' : ',';
    const thousands = decimal === '.' ? ',' : '.';
    normalized = text.split(thousands).join('').replace(decimal, '.');
  } else {
    const separator = lastDot >= 0 ? '.' : lastComma >= 0 ? ',' : '';
    const parts = separator ? text.split(separator) : [text];
    // Một dấu và sau nó không phải đúng 3 chữ số → dấu thập phân; còn lại là phân cách hàng nghìn.
    normalized = parts.length === 2 && parts[1].length !== 3 ? `${parts[0]}.${parts[1]}` : parts.join('');
  }
  const number = Number(normalized);
  if (!Number.isFinite(number)) return null;
  return negative ? -number : number;
}

const amountOf = (cell: ExcelJS.Cell) => parseAmount(cellValue(cell) ?? cellText(cell));

/** Tìm dòng tiêu đề: có cột ngày + diễn giải + (ghi nợ & ghi có, hoặc số tiền). Tiêu đề 2 tầng ("Số tiền" / "Nợ" "Có") được ghép. */
function findHeader(sheet: ExcelJS.Worksheet): { row: number; columns: Map<Field, number> } | null {
  const last = Math.min(sheet.rowCount, 60);
  const titlesOf = (rowNumber: number) => {
    const titles = new Map<number, string>();
    sheet.getRow(rowNumber).eachCell({ includeEmpty: false }, (cell, column) => {
      const text = plain(cellText(cell));
      if (text) titles.set(column, text);
    });
    return titles;
  };
  const match = (titles: Map<number, string>) => {
    const columns = new Map<Field, number>();
    const used = new Set<number>();
    for (const [field, pattern] of HEADER_PATTERNS) {
      for (const [column, text] of titles) {
        if (used.has(column) || columns.has(field)) continue;
        if (pattern.test(text)) {
          columns.set(field, column);
          used.add(column);
        }
      }
    }
    return columns;
  };
  const enough = (columns: Map<Field, number>) =>
    columns.has('date') && columns.has('description') && ((columns.has('debit') && columns.has('credit')) || columns.has('amount'));

  for (let rowNumber = 1; rowNumber <= last; rowNumber += 1) {
    const titles = titlesOf(rowNumber);
    if (titles.size < 3) continue;
    const columns = match(titles);
    // Tiêu đề 2 tầng ("Số tiền" gộp ở trên, "Nợ" / "Có" ở dưới): ghép với dòng dưới — ưu tiên khi tách được Nợ và Có.
    const below = titlesOf(rowNumber + 1);
    if (below.size && below.size < titles.size + 2) {
      const merged = new Map(titles);
      below.forEach((text, column) => merged.set(column, merged.has(column) && !/^(no|co|debit|credit)$/.test(text) ? `${merged.get(column)} ${text}` : text));
      const twoTier = match(merged);
      if (enough(twoTier) && twoTier.has('debit') && twoTier.has('credit') && !(columns.has('debit') && columns.has('credit'))) {
        return { row: rowNumber + 1, columns: twoTier };
      }
    }
    if (enough(columns)) return { row: rowNumber, columns };
  }
  return null;
}

const BANKS: [RegExp, string][] = [
  [/vietcombank|ngoai thuong/, 'Ngân hàng TMCP Ngoại thương Việt Nam (Vietcombank)'],
  [/vietinbank|cong thuong/, 'Ngân hàng TMCP Công thương Việt Nam (VietinBank)'],
  [/\bbidv\b|dau tu va phat trien/, 'Ngân hàng TMCP Đầu tư và Phát triển Việt Nam (BIDV)'],
  [/agribank|nong nghiep/, 'Ngân hàng Nông nghiệp và Phát triển Nông thôn Việt Nam (Agribank)'],
  [/techcombank|ky thuong/, 'Ngân hàng TMCP Kỹ thương Việt Nam (Techcombank)'],
  [/\bmb ?bank\b|quan doi/, 'Ngân hàng TMCP Quân đội (MB)'],
  [/\bacb\b|a chau/, 'Ngân hàng TMCP Á Châu (ACB)'],
  [/vpbank|viet nam thinh vuong/, 'Ngân hàng TMCP Việt Nam Thịnh Vượng (VPBank)'],
  [/tpbank|tien phong/, 'Ngân hàng TMCP Tiên Phong (TPBank)'],
  [/sacombank|sai gon thuong tin/, 'Ngân hàng TMCP Sài Gòn Thương Tín (Sacombank)'],
  [/hdbank|phat trien thanh pho/, 'Ngân hàng TMCP Phát triển TP.HCM (HDBank)'],
  [/\bvib\b|quoc te viet nam/, 'Ngân hàng TMCP Quốc tế Việt Nam (VIB)'],
  [/\bshb\b|sai gon - ha noi|sai gon ha noi/, 'Ngân hàng TMCP Sài Gòn – Hà Nội (SHB)'],
  [/msb|maritime|hang hai/, 'Ngân hàng TMCP Hàng Hải Việt Nam (MSB)'],
  [/ocb|phuong dong/, 'Ngân hàng TMCP Phương Đông (OCB)'],
  [/seabank|dong nam a/, 'Ngân hàng TMCP Đông Nam Á (SeABank)'],
];

/** Thông tin tài khoản ở các dòng phía trên bảng ("Số tài khoản: …", "Từ ngày … đến ngày …", "Số dư đầu kỳ …"). */
function readTopInfo(sheet: ExcelJS.Worksheet, headerRow: number): Partial<StatementHeader> {
  const header: Partial<StatementHeader> = {};
  const lines: string[][] = [];
  for (let rowNumber = 1; rowNumber < headerRow; rowNumber += 1) {
    const cells: string[] = [];
    sheet.getRow(rowNumber).eachCell({ includeEmpty: false }, (cell) => {
      const text = cellText(cell);
      if (text && cells[cells.length - 1] !== text) cells.push(text); // ô gộp lặp lại cùng chữ
    });
    if (cells.length) lines.push(cells);
  }
  /** Giá trị sau nhãn: phần sau dấu ":" trong cùng ô, hoặc ô kế tiếp. */
  const valueAfter = (pattern: RegExp): string | null => {
    for (const cells of lines) {
      for (let index = 0; index < cells.length; index += 1) {
        const text = plain(cells[index]);
        if (!pattern.test(text)) continue;
        const colon = cells[index].indexOf(':');
        const inline = colon >= 0 ? cells[index].slice(colon + 1).trim() : '';
        const value = inline || cells[index + 1] || '';
        if (value) return value;
      }
    }
    return null;
  };

  const account = valueAfter(/^(so tai khoan|so tk|tai khoan|account (no|number)|account)\b/);
  if (account) header.accountNumber = (account.match(/\d[\d\s.-]{5,}\d/)?.[0] || account).replace(/[\s.-]/g, '');
  const name = valueAfter(/^(ten tai khoan|chu tai khoan|ten chu tai khoan|ten khach hang|khach hang|account name|customer name)\b/);
  if (name) header.accountName = name;
  const address = valueAfter(/^(dia chi|address)\b/);
  if (address) header.address = address;
  const currency = valueAfter(/^(loai tien|tien te|currency|don vi tien)\b/);
  header.currency = currency && /usd|eur|vnd/i.test(currency) ? currency.match(/usd|eur|vnd/i)![0].toUpperCase() : 'VND';
  const cif = valueAfter(/^(cif|ma khach hang)\b/);
  if (cif) header.cif = cif;
  const branch = valueAfter(/^(chi nhanh|branch)\b/);
  if (branch) header.branch = branch;
  const opening = valueAfter(/^(so du dau( ky)?|opening balance|so du dau ngay)\b/);
  if (opening) header.openingBalance = parseAmount(opening);
  // Vd Vietcombank in "Số dư cuối kỳ" ở phần đầu, bảng không có dòng cuối.
  const closing = valueAfter(/^(so du cuoi( ky)?|closing balance|so du cuoi ngay)\b/);
  if (closing) header.closingBalance = parseAmount(closing);

  // Kỳ sao kê: "Từ ngày 01/01/2025 đến ngày 30/06/2025" (cùng ô hoặc ô rời).
  const allText = lines.map((cells) => cells.join(' ')).join(' \n ');
  const period = /\b(tu ngay|tu:|from)[^\d]*(\d{1,2}[/.-]\d{1,2}[/.-]\d{4})[^\d]*(den ngay|den:|to)[^\d]*(\d{1,2}[/.-]\d{1,2}[/.-]\d{4})/.exec(plain(allText));
  if (period) {
    const fix = (value: string) => value.replace(/[.-]/g, '/').replace(/^(\d)\//, '0$1/').replace(/\/(\d)\//, '/0$1/');
    header.periodFrom = fix(period[2]);
    header.periodTo = fix(period[4]);
  }
  // Không ghi "Từ ngày … đến ngày …" thì lấy theo ngày giao dịch đầu / cuối (không đoán từ ngày in sao kê).

  const bank = BANKS.find(([pattern]) => pattern.test(plain(allText) + ' ' + plain(sheet.name)));
  if (bank) header.bankName = bank[1];
  return header;
}

const TOTAL_ROW = /^(tong( cong| so| phat sinh)?|cong( phat sinh)?|total|so du cuoi|closing)/;

/** Đọc một sheet; null nếu không thấy bảng giao dịch. */
function parseSheet(sheet: ExcelJS.Worksheet): ParsedStatement | null {
  const found = findHeader(sheet);
  if (!found) return null;
  const { row: headerRow, columns } = found;
  const header = readTopInfo(sheet, headerRow);
  const cell = (row: ExcelJS.Row, field: Field) => row.getCell(columns.get(field)!);
  const transactions: ParsedStatement['transactions'] = [];

  for (let rowNumber = headerRow + 1; rowNumber <= sheet.rowCount; rowNumber += 1) {
    const row = sheet.getRow(rowNumber);
    const date = parseDate(cell(row, 'date'));
    const description = cellText(cell(row, 'description')).replace(/\s+/g, ' ');
    const firstText = plain(
      [...Array(Math.min(row.cellCount, 12)).keys()].map((index) => cellText(row.getCell(index + 1))).filter(Boolean)[0] || '',
    );

    let debit: number | null = null;
    let credit: number | null = null;
    if (columns.has('debit') && columns.has('credit')) {
      debit = amountOf(cell(row, 'debit'));
      credit = amountOf(cell(row, 'credit'));
    } else {
      const amount = amountOf(cell(row, 'amount'));
      const direction = columns.has('direction') ? plain(cellText(cell(row, 'direction'))) : '';
      if (amount !== null) {
        const isDebit = /^(d|dr|no|ghi no|debit|chi|-)/.test(direction) || (!direction && amount < 0);
        if (isDebit) debit = Math.abs(amount);
        else credit = Math.abs(amount);
      }
    }
    const balance = columns.has('balance') ? amountOf(cell(row, 'balance')) : null;

    if (!date) {
      // Dòng tổng / số dư cuối kỳ dưới bảng.
      if (TOTAL_ROW.test(firstText) || TOTAL_ROW.test(plain(description))) {
        if (/so du cuoi|closing/.test(firstText + ' ' + plain(description))) {
          header.closingBalance = balance ?? credit ?? debit ?? header.closingBalance ?? null;
        } else {
          if (debit !== null) header.totalDebit = debit;
          if (credit !== null) header.totalCredit = credit;
          if (balance !== null) header.closingBalance = balance;
        }
        continue;
      }
      // Diễn giải xuống dòng sang hàng dưới (không ngày, không tiền) → nối vào giao dịch trước.
      if (description && debit === null && credit === null && transactions.length) {
        const previous = transactions[transactions.length - 1];
        previous.description = `${previous.description} ${description}`.trim();
      }
      continue;
    }
    if (debit === null && credit === null) {
      // Dòng "Số dư đầu kỳ" có ngày nhưng không phát sinh.
      if (/so du dau|opening/.test(plain(description)) && balance !== null) header.openingBalance ??= balance;
      continue;
    }
    transactions.push({
      page: 1,
      transactionDate: date,
      documentNo: columns.has('documentNo') ? cellText(cell(row, 'documentNo')) : '',
      description,
      debitAmount: Math.abs(debit ?? 0),
      creditAmount: Math.abs(credit ?? 0),
      balance,
      uncertainFields: [],
      ...(columns.has('counterAccount') && cellText(cell(row, 'counterAccount')) ? { counterAccount: cellText(cell(row, 'counterAccount')).replace(/\s+/g, '') } : {}),
      ...(columns.has('counterName') && cellText(cell(row, 'counterName')) ? { counterName: cleanCounterName(cell(row, 'counterName').text) } : {}),
    });
  }
  if (!transactions.length) return null;

  // Dòng phí đi kèm giao dịch (cùng ngày, cùng diễn giải, ngay dưới) bỏ trống bên kia → lấy của dòng chính.
  for (let index = 1; index < transactions.length; index += 1) {
    const previous = transactions[index - 1];
    const current = transactions[index];
    if (current.counterName || !previous.counterName) continue;
    if (current.transactionDate === previous.transactionDate && current.description === previous.description) {
      current.counterName = previous.counterName;
      if (previous.counterAccount && !current.counterAccount) current.counterAccount = previous.counterAccount;
    }
  }

  // Ngân hàng xuất mới nhất trước → đảo lại theo thời gian.
  const time = (value: string) => {
    const [day, month, year] = value.split('/').map(Number);
    return Date.UTC(year, month - 1, day);
  };
  if (time(transactions[0].transactionDate) > time(transactions[transactions.length - 1].transactionDate)) transactions.reverse();

  // Không có số dư đầu kỳ: suy từ số dư sau giao dịch đầu tiên.
  const first = transactions[0];
  if (header.openingBalance == null && first.balance !== null) {
    header.openingBalance = first.balance - (first.creditAmount || 0) + (first.debitAmount || 0);
  }
  const lastWithBalance = [...transactions].reverse().find((item) => item.balance !== null);
  if (header.closingBalance == null && lastWithBalance) header.closingBalance = lastWithBalance.balance;
  header.periodFrom ??= first.transactionDate;
  header.periodTo ??= transactions[transactions.length - 1].transactionDate;
  return { header, transactions };
}

/** Đọc sheet đầu tiên có bảng giao dịch. null = không nhận ra bảng sao kê. */
/** Dự phòng khi trong file không ghi tên ngân hàng: đoán theo tên tệp, vd "Vietcombank_Account_Statement_T11.xls", "BIDV-T11.xlsx". */
export function bankFromFileName(name: string): string | null {
  // Gạch dưới / gạch nối thành dấu cách để các mẫu có ranh giới từ (\bbidv\b…) khớp được.
  const text = plain(name.replace(/\.[a-z]+$/i, '').replace(/[_\-.]+/g, ' '));
  return BANKS.find(([pattern]) => pattern.test(text))?.[1] ?? null;
}

export function parseStatementWorkbook(workbook: ExcelJS.Workbook): ParsedStatement | null {
  for (const sheet of workbook.worksheets) {
    const parsed = parseSheet(sheet);
    if (parsed) return parsed;
  }
  return null;
}
