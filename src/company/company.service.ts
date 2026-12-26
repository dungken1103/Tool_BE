import { BadRequestException, Injectable, NotFoundException } from '@nestjs/common';
import { ConfigService } from '@nestjs/config';
import ExcelJS from 'exceljs';
import { loadUploadedWorkbook } from '../core/common/excel-file';
import { randomUUID } from 'crypto';
import { promises as fs } from 'fs';
import * as path from 'path';
import {
  AccountingRule,
  BankAccount,
  CatalogItem,
  CatalogObject,
  Company,
  CompanySettings,
  DEFAULT_ALIASES,
  DEFAULT_ALIASES_VERSION,
  DEFAULT_SETTINGS,
  LedgerEntry,
  MAX_TOLERANCE_DAYS,
  NameAlias,
  ObjectKind,
} from './company.types';

type CatalogField = 'code' | 'name' | 'address' | 'taxCode' | 'phone';

/** Nhận diện cột theo tiêu đề của file "Danh sách khách hàng / nhà cung cấp" (thứ tự kiểm tra quan trọng). */
const HEADER_PATTERNS: [CatalogField, RegExp][] = [
  ['taxCode', /^(mã số thuế|mst)/i],
  ['code', /^mã/i],
  ['name', /^(tên|họ (và )?tên)/i],
  ['address', /địa chỉ/i],
  ['phone', /điện thoại/i],
];

type ItemField = 'code' | 'name' | 'unit' | 'altUnit';

/**
 * Tiêu đề cột của mọi kiểu file danh sách hàng hóa (SME, AMIS, ASP, file mẫu nhập): thử lần lượt, người dùng không phải chọn kiểu.
 * SME xuất "ĐVT chính"; AMIS / ASP xuất "Đơn vị tính chính"; file mẫu có thêm dấu "(*)" (đã bỏ trước khi so).
 */
const ITEM_NOUN = '( (vật tư|hàng hóa|hàng|sản phẩm|dịch vụ|vthh|vt|hh)([ ,/]+(vật tư|hàng hóa|dịch vụ))*)?';
const ITEM_PATTERNS: [ItemField, RegExp][] = [
  ['code', new RegExp(`^mã${ITEM_NOUN}$`, 'i')],
  ['name', new RegExp(`^tên${ITEM_NOUN}$`, 'i')],
  ['unit', /^(đơn vị tính|đơn vị|đvt) chính$/i],
  ['unit', /^(đơn vị tính|đvt)$/i],
  ['altUnit', /^(đơn vị( tính)?|đvt) chuyển đổi$/i],
];
/** Tiêu đề về một dạng: bỏ "(*)", khoảng trắng thừa / xuống dòng, dấu tổ hợp. */
const plainTitle = (value: string) => value.normalize('NFC').replace(/\(\s*\*\s*\)|\*/g, '').replace(/\s+/g, ' ').trim();

/** Cột của danh sách hàng hóa trên một dòng tiêu đề; null khi dòng không đủ mã, tên, đơn vị tính. */
function itemColumns(row: ExcelJS.Row): Partial<Record<ItemField, number>> | null {
  const titles: [string, number][] = [];
  row.eachCell((cell, column) => { titles.push([plainTitle(cellText(cell)), column]); });
  const found: Partial<Record<ItemField, number>> = {};
  for (const [field, pattern] of ITEM_PATTERNS) found[field] ??= titles.find(([title]) => pattern.test(title))?.[1];
  return found.code && found.name && found.unit ? found : null;
}

/** Dòng tổng cuối danh mục ("Tổng"); không nhầm với tên "TỔNG CÔNG TY …". */
const TOTAL_ROW = /^tổng( cộng)?$/i;

type LedgerField = 'date' | 'voucherNo' | 'invoiceNo' | 'code' | 'name' | 'total';
export type LedgerKind = 'SALES' | 'PURCHASES';

/** Cột của file "Bán hàng" / "Mua hàng hóa, dịch vụ" xuất từ MISA. */
const LEDGER_PATTERNS: [LedgerField, RegExp][] = [
  ['date', /^ngày hạch toán/i],
  ['voucherNo', /^số chứng từ/i],
  ['invoiceNo', /^số hóa đơn/i],
  // Cột mã (file mới): "Mã khách hàng" / "Mã nhà cung cấp" — dùng làm mã đối tượng khi xuất phiếu.
  ['code', /^mã (khách hàng|nhà cung cấp|ncc|kh|đối tượng)$/i],
  ['name', /^(khách hàng|nhà cung cấp|tên khách hàng|tên nhà cung cấp)$/i],
  ['total', /^tổng tiền thanh toán/i],
];

const plainUpper = (value: string) =>
  value.normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/đ/g, 'd').replace(/Đ/g, 'D').toUpperCase();

const pad = (value: number) => String(value).padStart(2, '0');

const sameCode =(a: string, b: string) => a.trim().toUpperCase() === b.trim().toUpperCase();

/** ExcelJS ném lỗi khi đọc text của ô gộp trống, nên bọc lại. */
const cellText = (cell: ExcelJS.Cell) => {
  try {
    return cell.text.trim();
  } catch {
    return '';
  }
};

/** Ô ngày có thể là Date (UTC) hoặc chuỗi DD/MM/YYYY. */
const cellDate = (cell: ExcelJS.Cell) => {
  const value = cell.value;
  if (value instanceof Date) return `${pad(value.getUTCDate())}/${pad(value.getUTCMonth() + 1)}/${value.getUTCFullYear()}`;
  const match = /^(\d{1,2})\/(\d{1,2})\/(\d{4})$/.exec(cellText(cell));
  return match ? `${pad(Number(match[1]))}/${pad(Number(match[2]))}/${match[3]}` : '';
};

const cellNumber = (cell: ExcelJS.Cell) => {
  const value = cell.value as unknown;
  if (typeof value === 'number') return value;
  if (value && typeof value === 'object' && 'result' in value) return Number((value as { result: unknown }).result) || 0;
  return Number(cellText(cell).replace(/[.,\s]/g, '')) || 0;
};

export interface TaxLookup {
  taxCode: string;
  found: boolean;
  name?: string;
  address?: string;
  status?: string;
  /** Không hỏi được dịch vụ tra cứu (mất mạng…): khác với "không có MST này". */
  unavailable?: boolean;
}

/** Gộp danh sách: dòng mới trùng khóa thay dòng cũ tại chỗ, dòng mới khác khóa thêm vào cuối, dòng cũ còn lại giữ nguyên. */
function mergeBy<T>(existing: T[], incoming: T[], keyOf: (item: T) => string): T[] {
  const fresh = new Map<string, T>();
  for (const item of incoming) {
    const key = keyOf(item);
    if (key && !fresh.has(key)) fresh.set(key, item);
  }
  const used = new Set<string>();
  const merged = existing.map((item) => {
    const key = keyOf(item);
    const replacement = fresh.get(key);
    if (!replacement) return item;
    used.add(key);
    return replacement;
  });
  for (const [key, item] of fresh) if (!used.has(key)) merged.push(item);
  return merged;
}

@Injectable()
export class CompanyService {
  private readonly dataDir: string;
  private writeQueue: Promise<unknown> = Promise.resolve();

  constructor(configService: ConfigService) {
    this.dataDir = path.resolve(configService.get<string>('DATA_DIR') || 'data', 'companies');
  }

  async list() {
    await fs.mkdir(this.dataDir, { recursive: true });
    const files = (await fs.readdir(this.dataDir)).filter((file) => file.endsWith('.json'));
    const companies = await Promise.all(files.map((file) => this.read(path.basename(file, '.json'))));
    return companies
      .sort((a, b) => a.name.localeCompare(b.name, 'vi'))
      .map(({ id, name, taxCode, createdAt, customers, suppliers, rules }) => ({
        id,
        name,
        taxCode: taxCode || '',
        createdAt,
        customerCount: customers.length,
        supplierCount: suppliers.length,
        newObjectCount: [...customers, ...suppliers].filter((item) => item.isNew).length,
        ruleCount: rules.length,
      }));
  }

  async create(name: string, taxCode?: string) {
    if (!name?.trim()) throw new BadRequestException('Vui lòng nhập tên công ty.');
    const code = await this.checkTaxCode('', taxCode);
    const company: Company = {
      id: randomUUID(),
      name: name.trim(),
      ...(code ? { taxCode: code } : {}),
      createdAt: new Date().toISOString(),
      customers: [],
      suppliers: [],
      employees: [],
      bankAccounts: [],
      rules: [],
      settings: structuredClone(DEFAULT_SETTINGS),
      sales: [],
      purchases: [],
      aliases: [],
      preferredCodes: {},
    };
    await this.write(company);
    return company;
  }

  async get(id: string) {
    const company = await this.read(id);
    if ((company.aliasDefaultsVersion || 0) < DEFAULT_ALIASES_VERSION && company.purchases.length) {
      return this.update(id, (current) => void this.applyDefaultAliases(current));
    }
    return company;
  }

  async rename(id: string, name: string) {
    if (!name?.trim()) throw new BadRequestException('Vui lòng nhập tên công ty.');
    return this.update(id, (company) => {
      company.name = name.trim();
    });
  }

  private readonly taxLookupCache = new Map<string, { at: number; value: TaxLookup }>();

  /**
   * Tra tên doanh nghiệp theo MST từ dữ liệu công khai của Cục Thuế (api.vietqr.io, miễn phí, chỉ gửi MST).
   * Có nhớ tạm 12 giờ; mất mạng / dịch vụ lỗi → unavailable (không chặn người dùng).
   */
  async lookupTaxCode(raw: string): Promise<TaxLookup> {
    const taxCode = String(raw || '').replace(/\D/g, '').slice(0, 10);
    if (taxCode.length !== 10) throw new BadRequestException('MST gồm 10 số.');
    const cached = this.taxLookupCache.get(taxCode);
    if (cached && Date.now() - cached.at < 12 * 3600_000) return cached.value;
    try {
      const response = await fetch(`https://api.vietqr.io/v2/business/${taxCode}`, { signal: AbortSignal.timeout(8000), headers: { Accept: 'application/json' } });
      const body = (await response.json()) as { code?: string; data?: { name?: string; address?: string; status?: string } | null };
      const value: TaxLookup = body.code === '00' && body.data?.name
        ? { taxCode, found: true, name: body.data.name, address: body.data.address || '', status: body.data.status || '' }
        : { taxCode, found: false };
      this.taxLookupCache.set(taxCode, { at: Date.now(), value });
      return value;
    } catch {
      return { taxCode, found: false, unavailable: true };
    }
  }

  /** Gắn MST cho công ty (mỗi MST chỉ một công ty). Rỗng = bỏ MST. */
  async setTaxCode(id: string, taxCode: string) {
    const code = await this.checkTaxCode(id, taxCode);
    return this.update(id, (company) => {
      if (code) company.taxCode = code;
      else delete company.taxCode;
    });
  }

  /** Chuẩn hóa + kiểm tra MST (rỗng = không gắn); MST đã thuộc công ty khác (trừ `id`) thì báo lỗi. */
  private async checkTaxCode(id: string, taxCode?: string) {
    const code = String(taxCode || '').replace(/\s/g, '');
    if (code && !/^\d{10}(-\d{3})?$/.test(code)) throw new BadRequestException('MST gồm 10 số (chi nhánh thêm -3 số), ví dụ 0312345678.');
    if (code) {
      const head = code.slice(0, 10);
      const other = (await this.list()).find((company) => company.id !== id && company.taxCode.slice(0, 10) === head);
      if (other) throw new BadRequestException(`MST ${head} đã gắn cho công ty "${other.name}".`);
    }
    return code;
  }

  /** Xóa công ty: chuyển file sang thư mục thùng rác (khôi phục được), không đụng phiên sao kê / hóa đơn hay phân quyền. */
  async remove(id: string) {
    const company = await this.read(id);
    const task = this.writeQueue.then(async () => {
      await fs.mkdir(this.trashDir, { recursive: true });
      await fs.rename(this.filePath(id), path.join(this.trashDir, `${id}.json`));
    });
    this.writeQueue = task.catch(() => undefined);
    await task;
    return { id, name: company.name };
  }

  /** Danh sách công ty đã xóa (mới xóa trước). */
  async listTrash() {
    await fs.mkdir(this.trashDir, { recursive: true });
    const files = (await fs.readdir(this.trashDir)).filter((file) => file.endsWith('.json'));
    const items = await Promise.all(files.map(async (file) => {
      const full = path.join(this.trashDir, file);
      try {
        const company = JSON.parse(await fs.readFile(full, 'utf8')) as Company;
        return { id: company.id, name: company.name, taxCode: company.taxCode || '', deletedAt: (await fs.stat(full)).mtime.toISOString() };
      } catch {
        return null;
      }
    }));
    return items.filter((item) => item !== null).sort((a, b) => b.deletedAt.localeCompare(a.deletedAt));
  }

  /** Khôi phục công ty từ thùng rác; MST đã gắn cho công ty khác trong lúc đó thì bỏ MST (gắn lại sau). */
  async restore(id: string) {
    if (!/^[\w-]+$/.test(id)) throw new NotFoundException('Không tìm thấy công ty.');
    const source = path.join(this.trashDir, `${id}.json`);
    let company: Company;
    try {
      company = JSON.parse(await fs.readFile(source, 'utf8')) as Company;
    } catch {
      throw new NotFoundException('Không tìm thấy công ty trong thùng rác.');
    }
    let droppedTaxCode = '';
    if (company.taxCode) {
      try { await this.checkTaxCode(id, company.taxCode); } catch { droppedTaxCode = company.taxCode; delete company.taxCode; }
    }
    const task = this.writeQueue.then(async () => {
      await this.write(company);
      await fs.unlink(source);
    });
    this.writeQueue = task.catch(() => undefined);
    await task;
    return { id, name: company.name, droppedTaxCode };
  }

  /** Nhập danh mục từ file Excel; đối tượng tự thêm trước đó mà chưa có trong file vẫn được giữ lại. */
  /** Nhập file danh mục. `append`: nhập thêm — trùng mã thì cập nhật dòng cũ, dòng cũ không có trong file giữ nguyên; không thì thay toàn bộ. */
  async importCatalog(id: string, kind: ObjectKind, file: Express.Multer.File, append = false) {
    const imported = await this.parseCatalog(await loadUploadedWorkbook(file), kind);
    return this.update(id, (company) => {
      const key = kind === 'CUSTOMER' ? 'customers' : kind === 'SUPPLIER' ? 'suppliers' : 'employees';
      if (append) {
        company[key] = mergeBy(company[key], imported, (item) => item.code.trim().toUpperCase());
        return;
      }
      const keptNew = company[key].filter(
        (item) => item.isNew && !imported.some((other) => sameCode(other.code, item.code)),
      );
      company[key] = [...imported, ...keptNew];
    });
  }

  /** Nhập "Danh sách hàng hóa, dịch vụ" (mã, tên, ĐVT chính, ĐVT chuyển đổi); thay toàn bộ danh mục cũ. */
  async importItems(id: string, file: Express.Multer.File, append = false) {
    const items = this.parseItems(await loadUploadedWorkbook(file));
    return this.update(id, (company) => {
      company.items = append ? mergeBy(company.items || [], items, (item) => item.code.trim().toUpperCase()) : items;
    });
  }

  /** Thêm đối tượng mới (bỏ qua mã đã tồn tại ở cả hai danh mục). */
  async addObjects(id: string, objects: CatalogObject[]) {
    if (!Array.isArray(objects)) throw new BadRequestException('Danh sách đối tượng không hợp lệ.');
    return this.update(id, (company) => {
      for (const object of objects) {
        if (!object?.code?.trim() || !object.name?.trim()) continue;
        const exists = [...company.customers, ...company.suppliers, ...company.employees].some((item) => sameCode(item.code, object.code));
        if (exists) continue;
        const entry: CatalogObject = {
          code: object.code.trim(),
          name: object.name.trim(),
          address: object.address || '',
          taxCode: object.taxCode || '',
          phone: object.phone || '',
          kind: object.kind === 'SUPPLIER' ? 'SUPPLIER' : 'CUSTOMER',
          isNew: true,
          createdAt: new Date().toISOString(),
        };
        (entry.kind === 'CUSTOMER' ? company.customers : company.suppliers).push(entry);
      }
    });
  }

  /**
   * Lưu danh mục sửa trực tiếp trên bảng (thay toàn bộ danh sách cùng loại). Dòng đối tượng mới thêm tay (mã chưa có trước đó)
   * đánh dấu "mới" để xuất ở mục "Đối tượng mới" tạo trong phần mềm kế toán.
   */
  async saveList(id: string, kind: string, rows: unknown) {
    if (!Array.isArray(rows)) throw new BadRequestException('Danh sách không hợp lệ.');
    const text = (value: unknown) => (typeof value === 'string' ? value : value == null ? '' : String(value)).trim();
    const objectKinds = { customers: 'CUSTOMER', suppliers: 'SUPPLIER', employees: 'EMPLOYEE' } as const;
    return this.update(id, (company) => {
      if (kind in objectKinds) {
        const objectKind = objectKinds[kind as keyof typeof objectKinds];
        const key = objectKind === 'CUSTOMER' ? 'customers' : objectKind === 'SUPPLIER' ? 'suppliers' : 'employees';
        const before = new Map(company[key].map((item) => [item.code.trim().toUpperCase(), item]));
        const others = (['customers', 'suppliers', 'employees'] as const).filter((other) => other !== key).flatMap((other) => company[other]);
        const seen = new Set<string>();
        company[key] = (rows as Record<string, unknown>[]).flatMap((row) => {
          const code = text(row?.code);
          const name = text(row?.name);
          const codeKey = code.toUpperCase();
          if (!code || !name || seen.has(codeKey)) return [];
          if (others.some((other) => sameCode(other.code, code))) throw new BadRequestException(`Mã "${code}" đã dùng ở danh mục khác.`);
          seen.add(codeKey);
          const old = before.get(codeKey);
          const entry: CatalogObject = { code, name, address: text(row.address), taxCode: text(row.taxCode), phone: text(row.phone), kind: objectKind };
          if (old?.isNew) entry.isNew = true;
          if (old?.createdAt) entry.createdAt = old.createdAt;
          if (!old && objectKind !== 'EMPLOYEE') {
            entry.isNew = true;
            entry.createdAt = new Date().toISOString();
          }
          return [entry];
        });
        return;
      }
      if (kind === 'bank-accounts') {
        company.bankAccounts = (rows as Record<string, unknown>[])
          .map((row) => ({ accountNumber: text(row?.accountNumber).replace(/\s+/g, ''), bankName: text(row?.bankName), branch: text(row?.branch), owner: text(row?.owner), status: text(row?.status) }))
          .filter((account) => account.accountNumber && account.bankName);
        return;
      }
      if (kind === 'sales' || kind === 'purchases') {
        const entries = (rows as Record<string, unknown>[])
          .map((row) => {
            const code = text(row?.code);
            const total = Number(String(row?.total ?? '').replace(/[^\d.-]/g, ''));
            return { date: text(row?.date), voucherNo: text(row?.voucherNo), invoiceNo: text(row?.invoiceNo), name: text(row?.name), ...(code ? { code } : {}), total: Number.isFinite(total) ? total : 0 };
          })
          .filter((entry) => entry.name || entry.invoiceNo || entry.voucherNo);
        if (kind === 'sales') company.sales = entries;
        else company.purchases = entries;
        return;
      }
      if (kind === 'items') {
        company.items = (rows as Record<string, unknown>[])
          .map((row) => ({ code: text(row?.code), name: text(row?.name), unit: text(row?.unit), altUnit: text(row?.altUnit) }))
          .filter((item) => item.code && item.name);
        return;
      }
      throw new BadRequestException('Loại danh sách không hợp lệ.');
    });
  }

  async saveRules(id: string, rules: AccountingRule[]) {
    if (!Array.isArray(rules)) throw new BadRequestException('Danh sách quy tắc không hợp lệ.');
    return this.update(id, (company) => {
      company.rules = rules
        // Từ khóa không bắt buộc (trống = quy tắc mặc định); chỉ bỏ dòng trống hẳn.
        .filter((rule) => rule && [rule.keyword, rule.debitAccount, rule.creditAccount, rule.objectCode, rule.reason].some((value) => (value || '').trim()) || rule?.objectSource === 'EMPLOYEE' || (rule?.voucherType && rule.voucherType !== 'AUTO'))
        .map((rule) => ({
          id: rule.id || randomUUID(),
          keyword: (rule.keyword || '').trim(),
          direction: ['IN', 'OUT'].includes(rule.direction) ? rule.direction : 'ANY',
          debitAccount: (rule.debitAccount || '').trim(),
          creditAccount: (rule.creditAccount || '').trim(),
          objectCode: (rule.objectCode || '').trim(),
          reason: (rule.reason || '').trim(),
          voucherType: (['RECEIPT', 'PAYMENT', 'CASH_RECEIPT', 'CASH_PAYMENT'] as const).find((type) => type === rule.voucherType) || 'AUTO',
          objectSource: rule.objectSource === 'EMPLOYEE' ? 'EMPLOYEE' : 'FIXED',
        }));
    });
  }

  /** Nhập "Danh sách tài khoản ngân hàng" của công ty (thay toàn bộ danh sách cũ). */
  async importBankAccounts(id: string, file: Express.Multer.File, append = false) {
    const accounts = this.parseBankAccounts(await loadUploadedWorkbook(file));
    return this.update(id, (company) => {
      company.bankAccounts = append ? mergeBy(company.bankAccounts || [], accounts, (account) => account.accountNumber.replace(/\s+/g, '')) : accounts;
    });
  }

  private parseBankAccounts(workbook: ExcelJS.Workbook): BankAccount[] {
    const sheet = workbook.worksheets[0];
    if (!sheet) throw new BadRequestException('File không có sheet dữ liệu.');
    // Kiểm tra "chi nhánh" trước "ngân hàng" vì cột "Tên chi nhánh ngân hàng" cũng chứa chữ "ngân hàng".
    const patterns: [keyof BankAccount, RegExp][] = [
      ['accountNumber', /^số tài khoản/i],
      ['branch', /chi nhánh/i],
      ['bankName', /^(tên )?ngân hàng/i],
      ['owner', /^chủ tài khoản/i],
      ['status', /^trạng thái/i],
    ];
    let headerRow = 0;
    const columns = new Map<keyof BankAccount, number>();
    for (let rowNumber = 1; rowNumber <= Math.min(sheet.rowCount, 15) && !headerRow; rowNumber += 1) {
      const found = new Map<keyof BankAccount, number>();
      sheet.getRow(rowNumber).eachCell((cell, column) => {
        const match = patterns.find(([, pattern]) => pattern.test(cellText(cell)));
        if (match && !found.has(match[0])) found.set(match[0], column);
      });
      if (found.has('accountNumber') && found.has('bankName')) {
        headerRow = rowNumber;
        found.forEach((column, field) => columns.set(field, column));
      }
    }
    if (!headerRow) throw new BadRequestException('Không tìm thấy dòng tiêu đề có cột "Số tài khoản" và "Tên ngân hàng".');

    const accounts: BankAccount[] = [];
    for (let rowNumber = headerRow + 1; rowNumber <= sheet.rowCount; rowNumber += 1) {
      const row = sheet.getRow(rowNumber);
      const read = (field: keyof BankAccount) => (columns.has(field) ? cellText(row.getCell(columns.get(field)!)) : '');
      const accountNumber = read('accountNumber').replace(/\s+/g, '');
      if (!accountNumber || TOTAL_ROW.test(accountNumber)) continue;
      accounts.push({ accountNumber, bankName: read('bankName'), branch: read('branch'), owner: read('owner'), status: read('status') });
    }
    if (!accounts.length) throw new BadRequestException('File không có tài khoản ngân hàng nào.');
    return accounts;
  }

  /** Nhập danh sách chứng từ Bán hàng / Mua hàng (thay toàn bộ danh sách cũ cùng loại). */
  async importLedger(id: string, kind: LedgerKind, file: Express.Multer.File, append = false) {
    const parsed = await this.parseLedger(await loadUploadedWorkbook(file));
    return this.update(id, (company) => {
      // Nhập thêm sổ: cùng ngày, số chứng từ, số hóa đơn, tên, tiền thì là một dòng (dòng trong file mới thay dòng cũ).
      const ledgerKey = (entry: { date: string; voucherNo: string; invoiceNo: string; name: string; total: number }) =>
        [entry.date, entry.voucherNo, entry.invoiceNo, entry.name, entry.total].join('|').toUpperCase();
      const entries = append ? mergeBy(kind === 'SALES' ? company.sales : company.purchases, parsed, ledgerKey) : parsed;
      if (kind === 'SALES') {
        company.sales = entries;
        return;
      }
      company.purchases = entries;
      company.aliasDefaultsVersion = 0;
      this.applyDefaultAliases(company);
    });
  }

  /**
   * Thêm viết tắt mặc định cho nhà cung cấp có trong sổ mua hàng mà bảng viết tắt chưa có dòng nào trỏ tới.
   * Chỉ chạy một lần cho mỗi phiên bản mặc định, nên dòng người dùng đã xóa không tự quay lại.
   */
  private applyDefaultAliases(company: Company) {
    if ((company.aliasDefaultsVersion || 0) >= DEFAULT_ALIASES_VERSION || !company.purchases.length) return false;
    const suppliers = [...new Set(company.purchases.map((entry) => entry.name))];
    for (const { keyword, nameContains } of DEFAULT_ALIASES) {
      const name = suppliers.find((supplier) => plainUpper(supplier).includes(nameContains));
      if (!name) continue;
      const existing = company.aliases.find((alias) => alias.name === name);
      if (!existing) {
        company.aliases.push({ id: randomUUID(), keyword, name });
        continue;
      }
      // Dòng đã có (người dùng có thể đã sửa): chỉ bổ sung từ khóa mặc định mới, không xóa từ khóa nào.
      const current = existing.keyword.split('|').map((item) => item.trim()).filter(Boolean);
      const added = keyword.split('|').filter((item) => !current.some((value) => value.toLowerCase() === item.toLowerCase()));
      if (added.length) existing.keyword = [...current, ...added].join('|');
    }
    company.aliasDefaultsVersion = DEFAULT_ALIASES_VERSION;
    return true;
  }

  /** Nhớ mã đã chọn cho một tên (code rỗng = bỏ ghi nhớ). */
  async setPreferredCode(id: string, nameKey: string, code: string) {
    const key = (nameKey || '').trim().toUpperCase();
    if (!key) throw new BadRequestException('Thiếu tên đối tượng.');
    return this.update(id, (company) => {
      const exists = [...company.customers, ...company.suppliers].some((item) => sameCode(item.code, code || ''));
      if (code && !exists) throw new BadRequestException(`Mã "${code}" không có trong danh mục.`);
      if (code) company.preferredCodes[key] = code.trim();
      else delete company.preferredCodes[key];
    });
  }

  async saveAliases(id: string, aliases: NameAlias[]) {
    if (!Array.isArray(aliases)) throw new BadRequestException('Danh sách viết tắt không hợp lệ.');
    return this.update(id, (company) => {
      company.aliases = aliases
        .filter((alias) => alias?.keyword?.trim() && alias.name?.trim())
        .map((alias) => ({
          id: alias.id || randomUUID(),
          keyword: alias.keyword.trim(),
          name: alias.name.trim(),
          ...(alias.direction === 'IN' || alias.direction === 'OUT' ? { direction: alias.direction } : {}),
        }));
    });
  }

  async saveSettings(id: string, settings: CompanySettings) {
    return this.update(id, (company) => {
      company.settings = {
        ...DEFAULT_SETTINGS,
        ...settings,
        numbering: { ...DEFAULT_SETTINGS.numbering, ...settings?.numbering },
      };
      const days = Math.round(Number(company.settings.sameDayAmountToleranceDays));
      company.settings.sameDayAmountToleranceDays = Number.isFinite(days)
        ? Math.min(Math.max(days, 0), MAX_TOLERANCE_DAYS)
        : DEFAULT_SETTINGS.sameDayAmountToleranceDays;
      company.settings.dayAmountColumnMode = company.settings.dayAmountColumnMode === 'ALL' ? 'ALL' : 'STRICT';
      company.settings.excludeKeywords = String(company.settings.excludeKeywords ?? '')
        .split(/[|\n]/)
        .map((keyword) => keyword.trim())
        .filter(Boolean)
        .join('|')
        .slice(0, 2000);
    });
  }

  private async parseCatalog(workbook: ExcelJS.Workbook, kind: ObjectKind): Promise<CatalogObject[]> {
    const sheet = workbook.worksheets[0];
    if (!sheet) throw new BadRequestException('File không có sheet dữ liệu.');

    let headerRow = 0;
    const columns = new Map<CatalogField, number>();
    for (let rowNumber = 1; rowNumber <= Math.min(sheet.rowCount, 15) && !headerRow; rowNumber += 1) {
      const row = sheet.getRow(rowNumber);
      const found = new Map<CatalogField, number>();
      row.eachCell((cell, column) => {
        const title = cellText(cell);
        const match = HEADER_PATTERNS.find(([, pattern]) => pattern.test(title));
        if (match && !found.has(match[0])) found.set(match[0], column);
      });
      if (found.has('code') && found.has('name')) {
        headerRow = rowNumber;
        found.forEach((column, field) => columns.set(field, column));
        // Danh sách hàng hóa cũng có "Mã", "Tên": đẩy nhầm chỗ thì báo, không biến mặt hàng thành khách hàng / nhà cung cấp.
        if (!found.has('taxCode') && !found.has('address') && itemColumns(row)) {
          throw new BadRequestException('Đây là danh sách hàng hóa, dịch vụ. Hãy nhập ở mục "Hàng hóa, dịch vụ".');
        }
      }
    }
    if (!headerRow) {
      throw new BadRequestException('Không tìm thấy dòng tiêu đề có cột "Mã …" và "Tên …".');
    }

    const objects: CatalogObject[] = [];
    for (let rowNumber = headerRow + 1; rowNumber <= sheet.rowCount; rowNumber += 1) {
      const row = sheet.getRow(rowNumber);
      const read = (field: CatalogField) => (columns.has(field) ? cellText(row.getCell(columns.get(field)!)) : '');
      const code = read('code');
      const name = read('name');
      if (!code || !name || TOTAL_ROW.test(code) || TOTAL_ROW.test(name)) continue;
      objects.push({ code, name, address: read('address'), taxCode: read('taxCode'), phone: read('phone'), kind });
    }
    if (!objects.length) throw new BadRequestException('File không có dòng đối tượng nào.');
    return objects;
  }

  private parseItems(workbook: ExcelJS.Workbook): CatalogItem[] {
    if (!workbook.worksheets.length) throw new BadRequestException('File không có sheet dữ liệu.');
    let header: { sheet: ExcelJS.Worksheet; row: number; columns: Partial<Record<ItemField, number>> } | undefined;
    for (const sheet of workbook.worksheets) {
      for (let row = 1; row <= Math.min(sheet.rowCount, 20) && !header; row += 1) {
        const columns = itemColumns(sheet.getRow(row));
        if (columns) header = { sheet, row, columns };
      }
      if (header) break;
    }
    if (!header) throw new BadRequestException('Không tìm thấy dòng tiêu đề có cột "Mã", "Tên" và "Đơn vị tính chính" (hoặc "ĐVT chính"). File này có thể không phải danh sách hàng hóa, dịch vụ.');
    const { sheet, row: headerRow, columns } = header;
    const items: CatalogItem[] = [];
    for (let rowNumber = headerRow + 1; rowNumber <= sheet.rowCount; rowNumber += 1) {
      const row = sheet.getRow(rowNumber);
      const read = (column?: number) => (column ? cellText(row.getCell(column)) : '');
      const code = read(columns.code);
      const name = read(columns.name);
      // Dòng tiêu đề thứ hai (ô gộp) trả lại chữ "Mã" / "Tên" của dòng trên.
      if (!code || !name || /^mã$/i.test(code) || TOTAL_ROW.test(code) || TOTAL_ROW.test(name)) continue;
      items.push({ code, name, unit: read(columns.unit), altUnit: read(columns.altUnit) });
    }
    if (!items.length) throw new BadRequestException('File không có dòng hàng hóa nào.');
    return items;
  }

  private async parseLedger(workbook: ExcelJS.Workbook): Promise<LedgerEntry[]> {
    const sheet = workbook.worksheets[0];
    if (!sheet) throw new BadRequestException('File không có sheet dữ liệu.');

    let headerRow = 0;
    const columns = new Map<LedgerField, number>();
    for (let rowNumber = 1; rowNumber <= Math.min(sheet.rowCount, 15) && !headerRow; rowNumber += 1) {
      const found = new Map<LedgerField, number>();
      sheet.getRow(rowNumber).eachCell((cell, column) => {
        const match = LEDGER_PATTERNS.find(([, pattern]) => pattern.test(cellText(cell)));
        if (match && !found.has(match[0])) found.set(match[0], column);
      });
      if (found.has('date') && found.has('name') && found.has('total')) {
        headerRow = rowNumber;
        found.forEach((column, field) => columns.set(field, column));
      }
    }
    if (!headerRow) {
      throw new BadRequestException('Không tìm thấy dòng tiêu đề có cột "Ngày hạch toán", "Khách hàng/Nhà cung cấp", "Tổng tiền thanh toán".');
    }

    const entries: LedgerEntry[] = [];
    for (let rowNumber = headerRow + 1; rowNumber <= sheet.rowCount; rowNumber += 1) {
      const row = sheet.getRow(rowNumber);
      const cell = (field: LedgerField) => row.getCell(columns.get(field) || 0);
      const date = cellDate(cell('date'));
      const name = cellText(cell('name'));
      if (!date || !name) continue;
      entries.push({
        date,
        voucherNo: columns.has('voucherNo') ? cellText(cell('voucherNo')) : '',
        invoiceNo: columns.has('invoiceNo') ? cellText(cell('invoiceNo')) : '',
        name,
        ...(columns.has('code') && cellText(cell('code')) ? { code: cellText(cell('code')) } : {}),
        total: cellNumber(cell('total')),
      });
    }
    if (!entries.length) throw new BadRequestException('File không có dòng chứng từ nào.');
    return entries;
  }

  private async update(id: string, mutate: (company: Company) => void) {
    const task = this.writeQueue.then(async () => {
      const company = await this.read(id);
      mutate(company);
      await this.write(company);
      return company;
    });
    this.writeQueue = task.catch(() => undefined);
    return task;
  }

  private async read(id: string): Promise<Company> {
    if (!/^[\w-]+$/.test(id)) throw new NotFoundException('Không tìm thấy công ty.');
    try {
      const company = JSON.parse(await fs.readFile(this.filePath(id), 'utf8')) as Company;
      company.settings = {
        ...DEFAULT_SETTINGS,
        ...company.settings,
        numbering: { ...DEFAULT_SETTINGS.numbering, ...company.settings?.numbering },
      };
      company.sales ??= [];
      company.purchases ??= [];
      company.aliases ??= [];
      company.employees ??= [];
      company.items ??= [];
      company.bankAccounts ??= [];
      company.preferredCodes ??= {};
      return company;
    } catch (error) {
      if ((error as NodeJS.ErrnoException).code === 'ENOENT') throw new NotFoundException('Không tìm thấy công ty.');
      throw error;
    }
  }

  private async write(company: Company) {
    await fs.mkdir(this.dataDir, { recursive: true });
    const target = this.filePath(company.id);
    await fs.writeFile(`${target}.tmp`, JSON.stringify(company, null, 2), 'utf8');
    await fs.rename(`${target}.tmp`, target);
  }

  private get trashDir() {
    return path.join(path.dirname(this.dataDir), 'companies-trash');
  }

  private filePath(id: string) {
    return path.join(this.dataDir, `${id}.json`);
  }
}
