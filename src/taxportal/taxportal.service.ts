import { BadRequestException, ConflictException, Injectable, NotFoundException } from '@nestjs/common';
import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import { XMLParser } from 'fast-xml-parser';
import { randomUUID } from 'crypto';
import { loadUploadedWorkbook } from '../common/excel-file';

/**
 * Lấy hóa đơn điện tử từ cổng hoadondientu.gdt.gov.vn bằng tài khoản người nộp thuế của chính người dùng.
 * - Captcha do người dùng tự gõ (không vượt captcha).
 * - Mật khẩu chỉ dùng để đăng nhập, không lưu; giữ mã đăng nhập (token) trong bộ nhớ theo tài khoản công cụ.
 * - Gọi lần lượt, có nghỉ giữa các lần, để không làm nặng cổng.
 * API theo mã trang của cổng (tháng 11/2026): /api/captcha, /api/security-taxpayer/authenticate,
 * /api/query/invoices/{purchase|sold}, /api/query/invoices/detail, /api/query/invoices/export-xml.
 */
const BASE = 'https://hoadondientu.gdt.gov.vn/api';
const PAGE_SIZE = 50;
const REQUEST_GAP_MS = 250;
const JOB_TTL_MS = 3 * 60 * 60 * 1000;

export type InvoiceKind = 'purchase' | 'sold';

/** Trạng thái hóa đơn (tthai) — theo cổng. */
export const STATUS_LABELS: Record<number, string> = {
  1: 'Hóa đơn mới',
  2: 'Hóa đơn thay thế',
  3: 'Hóa đơn điều chỉnh',
  4: 'Hóa đơn đã bị thay thế',
  5: 'Hóa đơn đã bị điều chỉnh',
  6: 'Hóa đơn đã bị hủy',
};
/** Kết quả xử lý (ttxly) — các giá trị thường gặp. */
export const PROCESS_LABELS: Record<number, string> = {
  5: 'Đã cấp mã hóa đơn',
  6: 'Cục Thuế đã nhận không mã',
  8: 'Cục Thuế đã nhận hóa đơn có mã khởi tạo từ máy tính tiền',
};

export interface PortalLine {
  stt: number | null;
  /** Tính chất: Hàng hóa, dịch vụ / Khuyến mại / Chiết khấu thương mại / Ghi chú. */
  nature?: string;
  code?: string;
  name: string;
  unit: string;
  quantity: number | null;
  unitPrice: number | null;
  discountRate?: number | null;
  discount: number | null;
  amount: number | null;
  vatRate: string;
  vatAmount: number | null;
  /** Thành tiền sau thuế của dòng (nếu hóa đơn ghi; không thì tính = thành tiền + thuế). */
  totalWithVat?: number | null;
  /** Loại hàng hóa đặc trưng (theo mẫu hóa đơn mới). */
  specialType?: string;
  /** Thông tin khác của dòng (TTKhac) mà nhà cung cấp hóa đơn ghi thêm. */
  note?: string;
}

/** Thông tin thêm đọc từ XML hóa đơn theo chuẩn TT78 (cổng không trả trong danh sách). */
export interface PortalInvoiceExtra {
  templateVersion?: string;
  invoiceName?: string;
  recordCode?: string;
  /** Số / ngày bảng kê (hóa đơn kèm bảng kê). */
  listNo?: string;
  listDate?: string;
  /** Tổng hợp theo từng thuế suất (bảng dưới phần hàng hóa trên hóa đơn). */
  vatSummary?: { rate: string; amount: number | null; vat: number | null }[];
  paymentMethod?: string;
  exchangeRate?: number | null;
  /** MST tổ chức cung cấp giải pháp hóa đơn điện tử. */
  providerTaxCode?: string;
  lookupCode?: string;
  secretCode?: string;
  paymentStatus?: string;
  signerName?: string;
  sellerAddress?: string;
  sellerPhone?: string;
  sellerFax?: string;
  sellerEmail?: string;
  sellerWebsite?: string;
  sellerBankAccount?: string;
  sellerBank?: string;
  sellerStore?: string;
  buyerAddress?: string;
  buyerCode?: string;
  buyerPerson?: string;
  buyerPhone?: string;
  buyerEmail?: string;
  buyerBankAccount?: string;
  buyerBank?: string;
  buyerIdNumber?: string;
  tradeDiscount?: number | null;
  feeTotal?: number | null;
  fees?: string;
  specialTax?: number | null;
  /** Tổng tiền không chịu thuế (TGTKCThue). */
  nonTaxable?: number | null;
  /** Tổng giá trị khác (TGTKhac). */
  otherAmount?: number | null;
  amountInWords?: string;
  /** Tổng hợp theo thuế suất, vd. "8%: 100.800.000 / thuế 8.064.000". */
  vatBreakdown?: string;
  /** Hóa đơn gốc (khi là hóa đơn thay thế / điều chỉnh). */
  relatedInvoice?: string;
  /** Các thông tin khác (TTKhac) còn lại của hóa đơn. */
  otherInfo?: string;
}

export interface PortalInvoice {
  kind: InvoiceKind;
  khmshdon: string;
  khhdon: string;
  shdon: string;
  /** DD/MM/YYYY */
  issueDate: string;
  signDate: string;
  codeDate: string;
  taxAuthorityCode: string;
  sellerTaxCode: string;
  sellerName: string;
  buyerTaxCode: string;
  buyerName: string;
  amountBeforeTax: number | null;
  vatAmount: number | null;
  totalAmount: number | null;
  currency: string;
  status: number | null;
  processResult: number | null;
  /** Cảnh báo kiểm tra ngày lập / ký / cấp mã. */
  dateWarnings: string[];
  lines: PortalLine[];
  detailError?: string;
  hasXml?: boolean;
  extra?: PortalInvoiceExtra;
  /** Theo file danh sách của cổng (nguyên văn). */
  statusText?: string;
  checkText?: string;
  feeTotal?: number | null;
}

export interface PortalJob {
  id: string;
  ownerId: number;
  status: 'RUNNING' | 'DONE' | 'FAILED' | 'CANCELLED';
  phase: string;
  done: number;
  total: number;
  invoices: PortalInvoice[];
  errors: string[];
  error?: string;
  createdAt: number;
  /** "Từ ngày … đến ngày …" cho tiêu đề bảng kê (chung / riêng từng loại theo file danh sách). */
  period?: string;
  periods?: Partial<Record<InvoiceKind, string>>;
  /** invoice.xml theo khóa hóa đơn (khi có chọn tải XML). */
  xml: Map<string, Buffer>;
}

interface PortalSession {
  token: string;
  username: string;
  expiresAt: number;
}

const pad = (value: number) => String(value).padStart(2, '0');
const dmy = (date: Date) => `${pad(date.getDate())}/${pad(date.getMonth() + 1)}/${date.getFullYear()}`;
const sleep = (ms: number) => new Promise((resolve) => setTimeout(resolve, ms));
const num = (value: unknown): number | null => {
  if (value === null || value === undefined || value === '') return null;
  const parsed = Number(value);
  return Number.isFinite(parsed) ? parsed : null;
};
const str = (value: unknown) => (value === null || value === undefined ? '' : String(value).trim());
/** Ngày của cổng (ISO "2026-11-26T00:00:00Z" hoặc "26/11/2026") → DD/MM/YYYY theo giờ Việt Nam. */
const portalDate = (value: unknown): string => {
  const text = str(value);
  if (!text) return '';
  if (/^\d{2}\/\d{2}\/\d{4}/.test(text)) return text.slice(0, 10);
  const date = new Date(text);
  if (Number.isNaN(date.getTime())) return '';
  const vn = new Date(date.getTime() + 7 * 60 * 60 * 1000);
  return `${pad(vn.getUTCDate())}/${pad(vn.getUTCMonth() + 1)}/${vn.getUTCFullYear()}`;
};
/** Thông tin khác mang tính kỹ thuật của phần mềm hóa đơn — không đưa vào bảng kê. */
const TECHNICAL_INFO = /(DecimalDigits|ID$|Id$|TemplateID|MainCurrency|IsTaxReduction|StockTotal|OC$|InWordsByENG|^Total|^Seller|CompanyBankName|AccountObject|SortOrder|RowType|MainConvertRate|MainQuantity|MainUnit|^Amount|^UnitPrice|^VATAmount|DiscountAmount|InventoryItemCategory|^ListStockName$|^NKy$|bằng số)/i;
/** Thẻ đã biết của dòng hàng hóa (HHDVu). */
const LINE_TAGS = new Set(['TChat', 'STT', 'MHHDVu', 'THHDVu', 'DVTinh', 'SLuong', 'DGia', 'TLCKhau', 'STCKhau', 'ThTien', 'TSuat', 'TThue', 'TTKhac',
  'LHHDTrung', 'LHHDTTrung', 'LHHDDTrung', 'LHHDThu', 'LHHDDThu']);
const LINE_NATURE: Record<string, string> = { '1': 'Hàng hóa, dịch vụ', '2': 'Khuyến mại', '3': 'Chiết khấu thương mại', '4': 'Ghi chú, diễn giải' };
const xmlParser = new XMLParser({ ignoreAttributes: true, parseTagValue: false, removeNSPrefix: true, trimValues: true });
const asArray = <T>(value: T | T[] | undefined | null): T[] => (value === undefined || value === null || value === '' ? [] : Array.isArray(value) ? value : [value]);
/** Tìm nút đầu tiên có tên này (duyệt sâu). */
const findNode = (node: unknown, name: string, depth = 0): unknown => {
  if (!node || typeof node !== 'object' || depth > 12) return null;
  const record = node as Record<string, unknown>;
  if (name in record) return record[name];
  for (const value of Object.values(record)) {
    for (const child of asArray(value)) {
      const found = findNode(child, name, depth + 1);
      if (found !== null && found !== undefined) return found;
    }
  }
  return null;
};
/** Khóa ghép danh sách cổng ↔ XML: MST người bán + ký hiệu + số (bỏ số 0 đầu). */
const matchKey = (invoice: Pick<PortalInvoice, 'sellerTaxCode' | 'khhdon' | 'shdon'>) =>
  `${invoice.sellerTaxCode}|${invoice.khhdon.toUpperCase()}|${invoice.shdon.replace(/^0+(?=\d)/, '')}`;
const invoiceKey = (invoice: Pick<PortalInvoice, 'sellerTaxCode' | 'khmshdon' | 'khhdon' | 'shdon'>) =>
  `${invoice.sellerTaxCode}_${invoice.khmshdon}${invoice.khhdon}_${invoice.shdon}`;

@Injectable()
export class TaxPortalService {
  private readonly sessions = new Map<number, PortalSession>();
  private readonly jobs = new Map<string, PortalJob>();

  // ---------- đăng nhập ----------

  async captcha(): Promise<{ key: string; svg: string }> {
    const data = await this.request<{ key: string; content: string }>('GET', '/captcha');
    return { key: data.key, svg: data.content };
  }

  async login(ownerId: number, input: { username?: string; password?: string; ckey?: string; cvalue?: string }) {
    const username = str(input.username);
    if (!username || !input.password || !input.ckey || !str(input.cvalue)) {
      throw new BadRequestException('Nhập đủ tài khoản (MST), mật khẩu và mã captcha.');
    }
    const data = await this.request<{ token?: string; message?: string }>('POST', '/security-taxpayer/authenticate', {
      body: { username, password: input.password, cvalue: str(input.cvalue), ckey: input.ckey },
    });
    if (!data?.token) throw new BadRequestException(data?.message || 'Cổng thuế không trả về mã đăng nhập.');
    this.sessions.set(ownerId, { token: data.token, username, expiresAt: this.tokenExpiry(data.token) });
    return this.status(ownerId);
  }

  status(ownerId: number) {
    const session = this.session(ownerId, false);
    return session ? { loggedIn: true, username: session.username, expiresAt: new Date(session.expiresAt).toISOString() } : { loggedIn: false };
  }

  logout(ownerId: number) {
    this.sessions.delete(ownerId);
    return { loggedIn: false };
  }

  // ---------- lấy hóa đơn ----------

  startSync(ownerId: number, input: { kinds?: InvoiceKind[]; from?: string; to?: string; details?: boolean; xml?: boolean }) {
    const session = this.session(ownerId, true)!;
    const kinds = (input.kinds || []).filter((kind): kind is InvoiceKind => kind === 'purchase' || kind === 'sold');
    if (!kinds.length) throw new BadRequestException('Chọn hóa đơn mua vào và / hoặc bán ra.');
    const from = this.parseDay(input.from);
    const to = this.parseDay(input.to);
    if (!from || !to || from > to) throw new BadRequestException('Khoảng ngày không hợp lệ.');
    if ((to.getTime() - from.getTime()) / 86400000 > 366) throw new BadRequestException('Mỗi lần lấy tối đa 12 tháng.');
    this.cleanup();
    const job: PortalJob = {
      id: randomUUID(), ownerId, status: 'RUNNING', phase: 'Đang lấy danh sách hóa đơn…', done: 0, total: 0,
      invoices: [], errors: [], createdAt: Date.now(), xml: new Map(),
    };
    this.jobs.set(job.id, job);
    void this.runSync(job, session, kinds, from, to, input.details !== false, !!input.xml).catch((error) => {
      job.status = 'FAILED';
      job.error = error instanceof Error ? error.message : 'Lỗi không xác định khi lấy hóa đơn.';
    });
    return this.view(job);
  }

  getJob(ownerId: number, id: string, withInvoices = true) {
    return this.view(this.job(ownerId, id), withInvoices);
  }

  cancel(ownerId: number, id: string) {
    const job = this.job(ownerId, id);
    if (job.status === 'RUNNING') job.status = 'CANCELLED';
    return this.view(job);
  }

  private async runSync(job: PortalJob, session: PortalSession, kinds: InvoiceKind[], from: Date, to: Date, details: boolean, xml: boolean) {
    // 1. Danh sách: chia theo tháng (cổng giới hạn khoảng tìm), lần lượt từng trang.
    const months: [Date, Date][] = [];
    for (let start = new Date(from); start <= to; start = new Date(start.getFullYear(), start.getMonth() + 1, 1)) {
      const end = new Date(start.getFullYear(), start.getMonth() + 1, 0);
      months.push([start, end > to ? to : end]);
    }
    const seen = new Set<string>();
    for (const kind of kinds) {
      // Mua vào: cổng lọc theo kết quả xử lý (đã cấp mã / không mã / máy tính tiền).
      const filters = kind === 'purchase' ? [';ttxly==5', ';ttxly==6', ';ttxly==8'] : [''];
      for (const [start, end] of months) {
        for (const filter of filters) {
          let state = '';
          do {
            if (job.status !== 'RUNNING') return;
            job.phase = `Đang lấy danh sách hóa đơn ${kind === 'purchase' ? 'mua vào' : 'bán ra'} tháng ${pad(start.getMonth() + 1)}/${start.getFullYear()}…`;
            const search = `tdlap=ge=${dmy(start)}T00:00:00;tdlap=le=${dmy(end)}T23:59:59${filter}`;
            const page = await this.request<{ datas?: Record<string, unknown>[]; state?: string; total?: number }>(
              'GET',
              `/query/invoices/${kind}?sort=tdlap:desc,khmshdon:asc,shdon:desc&size=${PAGE_SIZE}${state ? `&state=${encodeURIComponent(state)}` : ''}&search=${search}`,
              { token: session.token },
            );
            for (const row of page.datas || []) {
              const invoice = this.fromList(kind, row);
              const key = `${kind}|${invoiceKey(invoice)}`;
              if (seen.has(key)) continue;
              seen.add(key);
              job.invoices.push(invoice);
            }
            state = page.datas?.length === PAGE_SIZE && page.state ? page.state : '';
            await sleep(REQUEST_GAP_MS);
          } while (state);
        }
      }
    }

    // 2. Chi tiết từng hóa đơn (dòng hàng hóa) và / hoặc XML.
    if (details || xml) {
      job.total = job.invoices.length;
      for (const invoice of job.invoices) {
        if (job.status !== 'RUNNING') return;
        job.phase = `Đang lấy chi tiết hóa đơn ${job.done + 1}/${job.total}…`;
        const params = `nbmst=${encodeURIComponent(invoice.sellerTaxCode)}&khhdon=${encodeURIComponent(invoice.khhdon)}&shdon=${encodeURIComponent(invoice.shdon)}&khmshdon=${encodeURIComponent(invoice.khmshdon)}`;
        if (details) {
          try {
            const detail = await this.request<Record<string, unknown>>('GET', `/query/invoices/detail?${params}`, { token: session.token });
            this.applyDetail(invoice, detail);
          } catch (error) {
            if (error instanceof ConflictException) throw error;
            invoice.detailError = error instanceof Error ? error.message : 'Không lấy được chi tiết.';
            job.errors.push(`${invoice.khhdon}-${invoice.shdon}: ${invoice.detailError}`);
          }
          await sleep(REQUEST_GAP_MS);
        }
        if (xml) {
          try {
            const zipBuffer = await this.request<Buffer>('GET', `/query/invoices/export-xml?${params}`, { token: session.token, binary: true });
            const zip = await JSZip.loadAsync(zipBuffer);
            const entry = Object.values(zip.files).find((file) => !file.dir && /\.xml$/i.test(file.name));
            if (entry) {
              job.xml.set(invoiceKey(invoice), await entry.async('nodebuffer'));
              invoice.hasXml = true;
            }
          } catch (error) {
            if (error instanceof ConflictException) throw error;
            job.errors.push(`${invoice.khhdon}-${invoice.shdon}: không tải được XML (${error instanceof Error ? error.message : 'lỗi'})`);
          }
          await sleep(REQUEST_GAP_MS);
        }
        invoice.dateWarnings = this.dateWarnings(invoice);
        job.done += 1;
      }
    }
    for (const invoice of job.invoices) invoice.dateWarnings = this.dateWarnings(invoice);
    job.invoices.sort((a, b) => this.dayValue(a.issueDate) - this.dayValue(b.issueDate) || a.shdon.localeCompare(b.shdon));
    job.phase = `Xong: ${job.invoices.length} hóa đơn.`;
    job.status = 'DONE';
  }

  /**
   * Đọc hóa đơn từ file người dùng tải trên cổng (không gọi cổng):
   * - file Excel "DANH SÁCH HÓA ĐƠN" do cổng xuất (.xlsx / .xls): làm GỐC — đúng thứ tự, trạng thái, kết quả kiểm tra của cổng;
   * - file gộp của tiện ích Sổ Sách (zip chứa XML), zip lẻ của cổng (invoice.xml + html…), file .xml: ghép chi tiết hàng hóa vào;
   * - (cũ) zip có data.json của tiện ích bản trước.
   * Mua vào / bán ra: MST xuất hiện nhiều nhất (ở cả 2 vai) là doanh nghiệp mình → mình là người mua = mua vào.
   */
  async importFiles(ownerId: number, files: { name: string; buffer: Buffer; kind?: InvoiceKind }[]) {
    if (!files.length) throw new BadRequestException('Chọn file danh sách hóa đơn (.xlsx) và / hoặc file .zip / .xml hóa đơn tải từ cổng.');
    this.cleanup();
    const job: PortalJob = {
      id: randomUUID(), ownerId, status: 'DONE', phase: '', done: 0, total: 0,
      invoices: [], errors: [], createdAt: Date.now(), xml: new Map(),
    };
    // forced: loại do người dùng chọn (ô "Mua vào" / "Bán ra"); không có thì tự nhận theo MST.
    const parsed: { invoice: PortalInvoice; raw: Buffer; forced?: InvoiceKind }[] = [];
    const listed: { invoice: PortalInvoice; forced?: InvoiceKind }[] = [];
    const fromData: PortalInvoice[] = [];

    const walk = async (name: string, buffer: Buffer, depth: number, forced?: InvoiceKind) => {
      if (/\.xml$/i.test(name)) {
        const invoice = this.fromInvoiceXml(buffer);
        if (invoice) parsed.push({ invoice, raw: buffer, forced });
        else if (depth === 0) job.errors.push(`${name}: không phải XML hóa đơn điện tử.`);
        return;
      }
      if (/\.xlsx?$/i.test(name)) {
        try {
          const list = await this.parsePortalList(name, buffer);
          listed.push(...list.invoices.map((invoice) => ({ invoice, forced })));
          if (list.period) {
            if (forced) (job.periods ||= {})[forced] ||= list.period;
            else job.period ||= list.period;
          }
        } catch (error) {
          job.errors.push(`${name}: ${error instanceof Error ? error.message : 'không đọc được file Excel.'}`);
        }
        return;
      }
      if (!/\.zip$/i.test(name) || depth > 3) return;
      let zip: JSZip;
      try {
        zip = await JSZip.loadAsync(buffer);
      } catch {
        job.errors.push(`${name}: không mở được file .zip.`);
        return;
      }
      const dataFile = zip.file('data.json');
      if (dataFile) await this.readExtensionData(zip, await dataFile.async('string'), job, fromData);
      for (const entry of Object.values(zip.files)) {
        if (entry.dir || /(^|\/)__MACOSX\//.test(entry.name) || !/\.(xml|zip)$/i.test(entry.name)) continue;
        if (dataFile && /^xml\//.test(entry.name)) continue; // đã đọc qua data.json
        await walk(entry.name, await entry.async('nodebuffer'), depth + 1, forced);
      }
    };
    for (const file of files) await walk(file.name, file.buffer, 0, file.kind);

    // Doanh nghiệp mình = MST xuất hiện nhiều nhất (hòa → coi mình là người mua).
    const all = [...listed.map((l) => l.invoice), ...parsed.map((p) => p.invoice), ...fromData];
    const counts = new Map<string, number>();
    for (const invoice of all) for (const code of [invoice.buyerTaxCode, invoice.sellerTaxCode]) if (code) counts.set(code, (counts.get(code) || 0) + 1);
    let own = '';
    for (const invoice of all) {
      for (const code of [invoice.buyerTaxCode, invoice.sellerTaxCode]) if (code && (counts.get(code) || 0) > (counts.get(own) || 0)) own = code;
    }
    const kindOf = (invoice: PortalInvoice): InvoiceKind => (own && invoice.sellerTaxCode === own ? 'sold' : 'purchase');

    for (const item of [...listed, ...parsed]) item.invoice.kind = item.forced || kindOf(item.invoice);
    for (const invoice of fromData) invoice.kind ||= kindOf(invoice);
    // Khóa ghép: loại + người bán + ký hiệu + số (danh sách mua vào chỉ ghép với XML mua vào…).
    const kindKey = (invoice: PortalInvoice) => `${invoice.kind}|${matchKey(invoice)}`;

    const xmlByKey = new Map<string, { invoice: PortalInvoice; raw: Buffer }>();
    for (const item of parsed) if (!xmlByKey.has(kindKey(item.invoice))) xmlByKey.set(kindKey(item.invoice), item);

    const seen = new Set<string>();
    const add = (invoice: PortalInvoice, raw?: Buffer) => {
      const key = kindKey(invoice);
      if (seen.has(key)) return;
      seen.add(key);
      if (raw) {
        job.xml.set(invoiceKey(invoice), raw);
        invoice.hasXml = true;
      }
      invoice.dateWarnings = this.dateWarnings(invoice);
      job.invoices.push(invoice);
    };

    // 1. Danh sách của cổng làm gốc, ghép chi tiết từ XML.
    for (const { invoice: row } of listed) {
      const xml = xmlByKey.get(kindKey(row));
      if (xml) {
        const x = xml.invoice;
        row.khmshdon ||= x.khmshdon;
        row.signDate = x.signDate;
        row.codeDate = x.codeDate;
        row.taxAuthorityCode = x.taxAuthorityCode;
        row.lines = x.lines;
        row.extra = { ...x.extra, buyerAddress: row.extra?.buyerAddress || x.extra?.buyerAddress };
        xmlByKey.delete(kindKey(row));
      } else {
        row.detailError = 'Chưa có file XML';
      }
      add(row, xml?.raw);
    }
    // 2. XML không có trong danh sách (hoặc không đưa danh sách) → thêm theo ngày.
    const extraXml = [...xmlByKey.values()].sort((a, b) => this.dayValue(a.invoice.issueDate) - this.dayValue(b.invoice.issueDate) || a.invoice.shdon.localeCompare(b.invoice.shdon, undefined, { numeric: true }));
    for (const { invoice, raw } of extraXml) add(invoice, raw);
    for (const invoice of fromData) add(invoice);

    if (!job.invoices.length && !job.errors.length) job.errors.push('Không tìm thấy hóa đơn nào trong file.');
    if (!job.period && job.invoices.length) {
      const days = job.invoices.map((i) => this.dayValue(i.issueDate)).filter(Boolean);
      const fmt = (v: number) => { const d = new Date(v); return `${pad(d.getUTCDate())}/${pad(d.getUTCMonth() + 1)}/${d.getUTCFullYear()}`; };
      if (days.length) job.period = `Từ ngày ${fmt(Math.min(...days))} đến ngày ${fmt(Math.max(...days))}`;
    }
    job.total = job.done = job.invoices.length;
    const missing = job.invoices.filter((i) => i.detailError === 'Chưa có file XML').length;
    job.phase = `Đã đọc ${job.invoices.length} hóa đơn${listed.length ? ` (theo danh sách của cổng${missing ? `, ${missing} hóa đơn chưa có XML` : ''})` : ''}.`;
    this.jobs.set(job.id, job);
    return this.view(job);
  }

  /** File Excel "DANH SÁCH HÓA ĐƠN" do cổng xuất: tìm dòng tiêu đề, đọc theo tên cột. */
  private async parsePortalList(name: string, buffer: Buffer) {
    const workbook = await loadUploadedWorkbook({ originalname: Buffer.from(name, 'utf8').toString('latin1'), buffer } as Express.Multer.File);
    const text = (value: unknown): string => {
      if (value === null || value === undefined) return '';
      if (value instanceof Date) return `${pad(value.getUTCDate())}/${pad(value.getUTCMonth() + 1)}/${value.getUTCFullYear()}`;
      if (typeof value === 'object') {
        const v = value as { richText?: { text: string }[]; result?: unknown; text?: string };
        if (v.richText) return v.richText.map((t) => t.text).join('').trim();
        if (v.result !== undefined) return text(v.result);
        if (v.text !== undefined) return String(v.text).trim();
      }
      return String(value).trim();
    };
    const norm = (value: string) => value.toLowerCase().replace(/\s+/g, ' ').trim();
    const FIELDS: [string, string][] = [
      ['stt', 'stt'], ['ký hiệu mẫu số', 'khmshdon'], ['ký hiệu hóa đơn', 'khhdon'], ['số hóa đơn', 'shdon'], ['ngày lập', 'issueDate'],
      ['mst người bán', 'sellerTaxCode'], ['tên người bán', 'sellerName'], ['mst người mua', 'buyerTaxCode'], ['tên người mua', 'buyerName'],
      ['địa chỉ người mua', 'buyerAddress'], ['tổng tiền chưa thuế', 'amountBeforeTax'], ['tổng tiền thuế', 'vatAmount'],
      ['tổng tiền chiết khấu', 'tradeDiscount'], ['tổng tiền phí', 'feeTotal'], ['tổng tiền thanh toán', 'totalAmount'],
      ['đơn vị tiền tệ', 'currency'], ['tỷ giá', 'exchangeRate'], ['trạng thái hóa đơn', 'statusText'], ['kết quả kiểm tra', 'checkText'],
    ];
    for (const sheet of workbook.worksheets) {
      let headerRow = 0;
      const col: Record<string, number> = {};
      let period = '';
      for (let r = 1; r <= Math.min(sheet.rowCount, 20) && !headerRow; r += 1) {
        const values = (sheet.getRow(r).values as unknown[]).map(text);
        if (!period) period = values.find((v) => /^từ ngày/i.test(v)) || '';
        if (!values.some((v) => norm(v) === 'số hóa đơn') || !values.some((v) => norm(v).startsWith('ký hiệu hóa đơn'))) continue;
        headerRow = r;
        values.forEach((v, c) => {
          const header = norm(v);
          const field = FIELDS.find(([prefix]) => header === prefix || header.startsWith(`${prefix}/`) || header.startsWith(`${prefix} `) || (prefix.length > 6 && header.startsWith(prefix)));
          if (field && !(field[1] in col)) col[field[1]] = c;
        });
      }
      if (!headerRow) continue;
      const invoices: PortalInvoice[] = [];
      for (let r = headerRow + 1; r <= sheet.rowCount; r += 1) {
        const values = sheet.getRow(r).values as unknown[];
        const get = (field: string) => (col[field] ? values[col[field]] : undefined);
        const shdon = text(get('shdon')).replace(/^0+(?=\d)/, '');
        if (!shdon || !text(get('khhdon'))) continue;
        const statusText = text(get('statusText'));
        const lower = statusText.toLowerCase();
        invoices.push({
          kind: 'purchase',
          khmshdon: text(get('khmshdon')),
          khhdon: text(get('khhdon')),
          shdon,
          issueDate: text(get('issueDate')).slice(0, 10),
          signDate: '',
          codeDate: '',
          taxAuthorityCode: '',
          sellerTaxCode: text(get('sellerTaxCode')),
          sellerName: text(get('sellerName')),
          buyerTaxCode: text(get('buyerTaxCode')),
          buyerName: text(get('buyerName')),
          amountBeforeTax: num(text(get('amountBeforeTax'))),
          vatAmount: num(text(get('vatAmount'))),
          totalAmount: num(text(get('totalAmount'))),
          currency: text(get('currency')) || 'VND',
          status: lower.includes('đã bị hủy') ? 6 : lower.includes('đã bị điều chỉnh') ? 5 : lower.includes('đã bị thay thế') ? 4
            : lower.includes('điều chỉnh') ? 3 : lower.includes('thay thế') ? 2 : statusText ? 1 : null,
          processResult: null,
          dateWarnings: [],
          lines: [],
          statusText,
          checkText: text(get('checkText')),
          feeTotal: num(text(get('feeTotal'))),
          extra: {
            buyerAddress: text(get('buyerAddress')),
            tradeDiscount: num(text(get('tradeDiscount'))),
            exchangeRate: num(text(get('exchangeRate'))),
          },
        });
      }
      return { invoices, period };
    }
    throw new Error('không thấy bảng danh sách hóa đơn (cần cột "Ký hiệu hóa đơn", "Số hóa đơn").');
  }

  /** data.json của tiện ích bản trước (dữ liệu thô của cổng). */
  private async readExtensionData(zip: JSZip, text: string, job: PortalJob, out: PortalInvoice[]) {
    let data: { source?: string; items?: { kind?: string; row?: Record<string, unknown>; detail?: Record<string, unknown>; detailError?: string; xml?: string }[]; errors?: string[] };
    try {
      data = JSON.parse(text);
    } catch {
      job.errors.push('data.json bị hỏng.');
      return;
    }
    if (data.source !== 'so-sach-extension' || !Array.isArray(data.items)) return;
    for (const item of data.items) {
      if (!item?.row || (item.kind !== 'purchase' && item.kind !== 'sold')) continue;
      const invoice = this.fromList(item.kind, item.row);
      if (item.detail) this.applyDetail(invoice, item.detail);
      if (item.detailError) invoice.detailError = item.detailError;
      const xmlFile = item.xml ? zip.file(item.xml) : null;
      if (xmlFile) {
        job.xml.set(invoiceKey(invoice), await xmlFile.async('nodebuffer'));
        invoice.hasXml = true;
      }
      out.push(invoice);
    }
    job.errors.push(...(data.errors || []).map(String));
  }

  /** XML hóa đơn điện tử theo TT78 (HDon > DLHDon > TTChung / NDHDon; MCCQT; DSCKS > NBan / CQT > SigningTime). */
  private fromInvoiceXml(buffer: Buffer): PortalInvoice | null {
    let doc: Record<string, unknown>;
    try {
      doc = xmlParser.parse(buffer.toString('utf8').replace(/^﻿/, ''));
    } catch {
      return null;
    }
    const hdon = findNode(doc, 'HDon') as Record<string, any> | null;
    const dl = hdon?.DLHDon;
    if (!dl?.TTChung || !dl?.NDHDon) return null;
    const tt = dl.TTChung;
    const nd = dl.NDHDon;
    const toan = nd.TToan || {};
    const signing = (role: string) => {
      const node = findNode(hdon?.DSCKS?.[role] || {}, 'SigningTime');
      return typeof node === 'string' ? portalDate(node.length <= 19 ? `${node}+07:00` : node) : '';
    };
    const related = tt.TTHDLQuan || {};
    const relation = num(related.TCHDon); // 1 thay thế, 2 điều chỉnh
    /** Thông tin khác (TTKhac > TTin: TTruong / DLieu) → tra theo nhiều tên, không phân biệt hoa thường. */
    const infoOf = (node: Record<string, any> | undefined) => {
      const map = new Map<string, string>();
      for (const t of asArray(node?.TTKhac?.TTin) as Record<string, any>[]) {
        const key = str(t.TTruong);
        if (key && !map.has(key)) map.set(key, str(t.DLieu));
      }
      const used = new Set<string>();
      const get = (...names: string[]) => {
        for (const name of names) {
          for (const [key, value] of map) {
            if (key.toLowerCase() === name.toLowerCase() && value !== '') { used.add(key); return value; }
          }
        }
        return '';
      };
      /** Các thông tin khác chưa dùng, bỏ trường kỹ thuật (ID, số chữ số thập phân, bản trùng tiền ngoại tệ…). */
      const rest = () => [...map]
        .filter(([key, value]) => !used.has(key) && value !== '' && !TECHNICAL_INFO.test(key))
        .map(([key, value]) => `${key}: ${value}`)
        .join('; ');
      return { get, rest };
    };

    const lines: PortalLine[] = asArray(nd.DSHHDVu?.HHDVu).map((row: Record<string, any>) => {
      const info = infoOf(row);
      // Gọi get trước để đánh dấu đã dùng (không lặp lại trong "thông tin khác").
      const infoVat = info.get('VATAmount', 'tthue', 'Tiền thuế dòng (Tiền thuế GTGT)', 'Tiền thuế GTGT', 'TienThue');
      const infoTotal = info.get('tgtien', 'Thành tiền thanh toán của hàng hóa', 'Thành tiền sau thuế', 'TotalAmountWithVAT');
      const specialType = str(row.LHHDTrung ?? row.LHHDTTrung ?? row.LHHDDTrung ?? row.LHHDThu ?? row.LHHDDThu);
      // Thẻ khác của dòng hàng (chuẩn mới / nhà cung cấp riêng) → không bỏ sót.
      const unknown = Object.entries(row)
        .filter(([tag, value]) => !LINE_TAGS.has(tag) && value !== '' && value !== null && typeof value !== 'object')
        .map(([tag, value]) => `${tag}: ${str(value)}`);
      return {
        stt: num(row.STT),
        nature: LINE_NATURE[str(row.TChat)] || str(row.TChat),
        specialType,
        code: str(row.MHHDVu),
        name: str(row.THHDVu),
        unit: str(row.DVTinh),
        quantity: num(row.SLuong),
        unitPrice: num(row.DGia),
        discountRate: num(row.TLCKhau),
        discount: num(row.STCKhau),
        amount: num(row.ThTien),
        vatRate: str(row.TSuat),
        vatAmount: num(row.TThue ?? (infoVat || null)),
        totalWithVat: num(infoTotal || null),
        note: [...unknown, info.rest()].filter(Boolean).join('; '),
      };
    });

    const money = (value: unknown) => (num(value) ?? 0).toLocaleString('vi-VN');
    const nban = nd.NBan || {};
    const nmua = nd.NMua || {};
    const general = infoOf(tt);
    const invoiceInfo = infoOf(dl);
    const totalInfo = infoOf(toan);
    const sellerInfo = infoOf(nban);
    const buyerInfo = infoOf(nmua);
    const contentInfo = infoOf(nd);
    const anyInfo = (...names: string[]) => general.get(...names) || invoiceInfo.get(...names) || contentInfo.get(...names) || totalInfo.get(...names);
    const infoWords = totalInfo.get('TotalAmountInWordsVN') || contentInfo.get('Tổng tiền thanh toán bằng chữ');
    const fees = asArray(toan.DSLPhi?.LPhi) as Record<string, any>[];
    const feeSum = fees.reduce((sum, fee) => sum + (num(fee.TPhi) || 0), 0);
    const relatedNo = str(related.SHDCLQuan || related.SHDon);
    const relatedDate = str(related.NLHDCLQuan || related.NLHDon);
    const extra: PortalInvoiceExtra = {
      templateVersion: str(tt.PBan),
      invoiceName: str(tt.THDon),
      recordCode: str(tt.MHSo),
      listNo: str(tt.SBKe),
      listDate: str(tt.NBKe) ? portalDate(str(tt.NBKe).length === 10 ? `${str(tt.NBKe)}T00:00:00+07:00` : tt.NBKe) : '',
      vatSummary: asArray(toan.THTTLTSuat?.LTSuat).map((r: Record<string, any>) => ({ rate: str(r.TSuat), amount: num(r.ThTien), vat: num(r.TThue) })),
      paymentMethod: str(tt.HTTToan),
      exchangeRate: num(tt.TGia),
      providerTaxCode: str(tt.MSTTCGP),
      lookupCode: anyInfo('Mã tra cứu', 'MaTraCuu', 'Mã tra cứu hóa đơn', 'LookupCode', 'SearchKey', 'TransactionID'),
      secretCode: anyInfo('Mã số bí mật', 'MaSoBiMat', 'SecretCode'),
      paymentStatus: anyInfo('Trạng thái thanh toán', 'PaymentStatus'),
      signerName: anyInfo('DVKy', 'Đơn vị ký'),
      sellerAddress: str(nban.DChi) || sellerInfo.get('SellerAddress'),
      sellerPhone: str(nban.SDThoai) || sellerInfo.get('SellerPhoneNumber'),
      sellerFax: str(nban.Fax),
      sellerEmail: str(nban.DCTDTu) || sellerInfo.get('SellerEmail'),
      sellerWebsite: str(nban.Website),
      sellerBankAccount: str(nban.STKNHang) || sellerInfo.get('SellerBankAccount'),
      sellerBank: str(nban.TNHang) || sellerInfo.get('SellerBankName', 'CompanyBankNameWithBranch'),
      sellerStore: [str(nban.MCHang), str(nban.TCHang)].filter(Boolean).join(' - '),
      buyerAddress: str(nmua.DChi),
      buyerCode: str(nmua.MKHang),
      buyerPerson: str(nmua.HVTNMHang),
      buyerPhone: str(nmua.SDThoai),
      buyerEmail: str(nmua.DCTDTu),
      buyerBankAccount: str(nmua.STKNHang),
      buyerBank: str(nmua.TNHang),
      buyerIdNumber: str(nmua.CCCDan || nmua.SDDanh),
      tradeDiscount: num(toan.TTCKTMai),
      feeTotal: fees.length ? feeSum : num(totalInfo.get('Tổng tiền phí') || null),
      fees: fees.map((fee) => `${str(fee.TLPhi)}: ${money(fee.TPhi)}`).join('; '),
      specialTax: num(totalInfo.get('Tổng tiền thuế tiêu thụ đặc biệt') || null),
      nonTaxable: num(toan.TGTKCThue),
      otherAmount: num(toan.TGTKhac),
      amountInWords: str(toan.TgTTTBChu) || infoWords,
      vatBreakdown: asArray(toan.THTTLTSuat?.LTSuat)
        .map((r: Record<string, any>) => `${str(r.TSuat)}: ${money(r.ThTien)} / thuế ${money(r.TThue)}`)
        .join('; '),
      relatedInvoice: relatedNo
        ? `${relation === 1 ? 'Thay thế' : relation === 2 ? 'Điều chỉnh' : 'Liên quan'} HĐ ${str(related.KHMSHDCLQuan || related.KHMSHDon)}${str(related.KHHDCLQuan || related.KHHDon)} số ${relatedNo}`
          + `${relatedDate ? ` ngày ${portalDate(relatedDate.length === 10 ? `${relatedDate}T00:00:00+07:00` : relatedDate)}` : ''}${related.GChu ? ` (${str(related.GChu)})` : ''}`
        : '',
      otherInfo: [general.rest(), invoiceInfo.rest(), contentInfo.rest(), totalInfo.rest(), sellerInfo.rest(), buyerInfo.rest()].filter(Boolean).join('; '),
    };
    return {
      kind: 'purchase',
      khmshdon: str(tt.KHMSHDon),
      khhdon: str(tt.KHHDon),
      shdon: str(tt.SHDon).replace(/^0+(?=\d)/, ''),
      issueDate: portalDate(str(tt.NLap).length === 10 ? `${str(tt.NLap)}T00:00:00+07:00` : tt.NLap),
      signDate: signing('NBan'),
      codeDate: signing('CQT'),
      taxAuthorityCode: str(findNode(hdon, 'MCCQT')),
      sellerTaxCode: str(nd.NBan?.MST),
      sellerName: str(nd.NBan?.Ten),
      buyerTaxCode: str(nd.NMua?.MST),
      buyerName: str(nd.NMua?.Ten || nd.NMua?.HVTNMHang),
      amountBeforeTax: num(toan.TgTCThue),
      vatAmount: num(toan.TgTThue),
      totalAmount: num(toan.TgTTTBSo),
      currency: str(tt.DVTTe) || 'VND',
      status: relation === 1 ? 2 : relation === 2 ? 3 : 1,
      processResult: findNode(hdon, 'MCCQT') ? 5 : null,
      dateWarnings: [],
      lines,
      extra,
    };
  }

  // ---------- xuất file ----------

  /**
   * Bảng kê theo đúng mẫu "DANH SÁCH HÓA ĐƠN" của cổng (19 cột, tiêu đề dòng 3–4, đầu bảng dòng 6),
   * thêm các cột chi tiết hàng hóa bên phải. Hóa đơn nhiều dòng hàng → mỗi dòng hàng 1 dòng Excel:
   * thông tin nhận diện hóa đơn lặp lại ở mọi dòng (để lọc), STT và các cột TỔNG TIỀN chỉ ghi ở dòng đầu (cộng cột không bị trùng).
   */
  async excel(ownerId: number, id: string): Promise<Buffer> {
    const job = this.job(ownerId, id);
    const workbook = new ExcelJS.Workbook();
    const FONT = { name: 'Times New Roman', size: 11 };
    const BORDER = { left: { style: 'thin' as const }, right: { style: 'thin' as const }, top: { style: 'thin' as const }, bottom: { style: 'thin' as const } };
    const MONEY = '#,##0;-#,##0;0';
    const QTY = '#,##0.###;-#,##0.###;0';
    const lineVat = (l: PortalLine) => {
      if (l.vatAmount !== null && l.vatAmount !== undefined) return l.vatAmount;
      const rate = /^(\d+(?:[.,]\d+)?)\s*%$/.exec(l.vatRate || '');
      return rate && l.amount !== null ? Math.round((l.amount * Number(rate[1].replace(',', '.'))) / 100) : null;
    };
    type Group = 'list' | 'lines' | 'totals' | 'header' | 'other';
    type Col = { header: string; width: number; group: Group; fmt?: string; align?: 'left' | 'center' | 'right'; first?: boolean; value: (i: PortalInvoice, l?: PortalLine) => unknown };
    const GROUPS: Record<Group, { title: string; color: string }> = {
      list: { title: 'DANH SÁCH HÓA ĐƠN (theo cổng)', color: 'FFFFCC00' },
      lines: { title: 'CHI TIẾT HÀNG HÓA, DỊCH VỤ (như bảng trên hóa đơn)', color: 'FFC6EFCE' },
      totals: { title: 'TỔNG HỢP THUẾ SUẤT VÀ TỔNG TIỀN (như cuối hóa đơn)', color: 'FFDDEBF7' },
      header: { title: 'THÔNG TIN ĐẦU HÓA ĐƠN (người bán, người mua…)', color: 'FFFCE4D6' },
      other: { title: 'CHỮ KÝ, TRA CỨU VÀ THÔNG TIN KHÁC', color: 'FFEDEDED' },
    };
    const lineAmountAfterTax = (l: PortalLine) => l.totalWithVat ?? (l.amount !== null ? l.amount + (lineVat(l) || 0) : null);
    // first: chỉ ghi ở dòng đầu của mỗi hóa đơn (STT, các cột tổng tiền → cộng cột không bị trùng).
    const cols: Col[] = [
      // 1. Đúng 19 cột của file "DANH SÁCH HÓA ĐƠN" cổng xuất.
      { group: 'list', header: 'STT', width: 7.8, first: true, value: (i) => stt.get(i) },
      { group: 'list', header: 'Ký hiệu mẫu số', width: 11.7, value: (i) => i.khmshdon },
      { group: 'list', header: 'Ký hiệu hóa đơn', width: 11.7, value: (i) => i.khhdon },
      { group: 'list', header: 'Số hóa đơn', width: 11.7, value: (i) => i.shdon },
      { group: 'list', header: 'Ngày lập', width: 13, value: (i) => i.issueDate },
      { group: 'list', header: 'MST người bán/MST người xuất hàng', width: 16, value: (i) => i.sellerTaxCode },
      { group: 'list', header: 'Tên người bán/Tên người xuất hàng', width: 31.25, align: 'left', value: (i) => i.sellerName },
      { group: 'list', header: 'MST người mua/MST người nhận hàng', width: 16, value: (i) => i.buyerTaxCode },
      { group: 'list', header: 'Tên người mua/Tên người nhận hàng', width: 31.25, align: 'left', value: (i) => i.buyerName },
      { group: 'list', header: 'Địa chỉ người mua', width: 31.25, align: 'left', value: (i) => i.extra?.buyerAddress },
      { group: 'list', header: 'Tổng tiền chưa thuế', width: 15, fmt: MONEY, align: 'right', first: true, value: (i) => i.amountBeforeTax },
      { group: 'list', header: 'Tổng tiền thuế', width: 14, fmt: MONEY, align: 'right', first: true, value: (i) => i.vatAmount },
      { group: 'list', header: 'Tổng tiền chiết khấu thương mại', width: 15, fmt: MONEY, align: 'right', first: true, value: (i) => i.extra?.tradeDiscount },
      { group: 'list', header: 'Tổng tiền phí', width: 12, fmt: MONEY, align: 'right', first: true, value: (i) => i.feeTotal ?? i.extra?.feeTotal },
      { group: 'list', header: 'Tổng tiền thanh toán', width: 16, fmt: MONEY, align: 'right', first: true, value: (i) => i.totalAmount },
      { group: 'list', header: 'Đơn vị tiền tệ', width: 9, value: (i) => i.currency },
      { group: 'list', header: 'Tỷ giá', width: 8, fmt: '#,##0.##', value: (i) => i.extra?.exchangeRate },
      { group: 'list', header: 'Trạng thái hóa đơn', width: 19.5, align: 'left', value: (i) => i.statusText || STATUS_LABELS[i.status ?? -1] || '' },
      { group: 'list', header: 'Kết quả kiểm tra hóa đơn', width: 24, align: 'left', value: (i) => i.checkText || PROCESS_LABELS[i.processResult ?? -1] || '' },

      // 2. Bảng hàng hóa — đúng các cột trên hóa đơn (mỗi dòng hàng 1 dòng Excel).
      { group: 'lines', header: 'Số bảng kê', width: 11, value: (i) => i.extra?.listNo },
      { group: 'lines', header: 'Ngày bảng kê', width: 11, value: (i) => i.extra?.listDate },
      { group: 'lines', header: 'STT', width: 6, value: (_i, l) => l?.stt },
      { group: 'lines', header: 'Tính chất', width: 13, align: 'left', value: (_i, l) => l?.nature },
      { group: 'lines', header: 'Loại hàng hoá đặc trưng', width: 12, align: 'left', value: (_i, l) => l?.specialType },
      { group: 'lines', header: 'Mã hàng hóa, dịch vụ', width: 14, align: 'left', value: (_i, l) => l?.code },
      { group: 'lines', header: 'Tên hàng hóa, dịch vụ', width: 44, align: 'left', value: (_i, l) => l?.name },
      { group: 'lines', header: 'Đơn vị tính', width: 9, value: (_i, l) => l?.unit },
      { group: 'lines', header: 'Số lượng', width: 10, fmt: QTY, align: 'right', value: (_i, l) => l?.quantity },
      { group: 'lines', header: 'Đơn giá', width: 14, fmt: MONEY, align: 'right', value: (_i, l) => l?.unitPrice },
      { group: 'lines', header: 'Tỷ lệ chiết khấu (%)', width: 9, fmt: '#,##0.##', align: 'right', value: (_i, l) => l?.discountRate },
      { group: 'lines', header: 'Chiết khấu', width: 12, fmt: MONEY, align: 'right', value: (_i, l) => l?.discount },
      { group: 'lines', header: 'Thuế suất', width: 8, value: (_i, l) => l?.vatRate },
      { group: 'lines', header: 'Thành tiền chưa có thuế GTGT', width: 16, fmt: MONEY, align: 'right', value: (_i, l) => l?.amount },
      { group: 'lines', header: 'Tiền thuế GTGT', width: 14, fmt: MONEY, align: 'right', value: (_i, l) => (l ? lineVat(l) : null) },
      { group: 'lines', header: 'Thành tiền sau thuế', width: 16, fmt: MONEY, align: 'right', value: (_i, l) => (l ? lineAmountAfterTax(l) : null) },
      { group: 'lines', header: 'Thông tin khác của dòng hàng', width: 26, align: 'left', value: (_i, l) => l?.note },

      // 3. Cuối hóa đơn: tổng hợp theo thuế suất và tổng tiền.
      { group: 'totals', header: 'Tổng hợp theo thuế suất (Thuế suất: Tổng tiền chưa thuế / Tổng tiền thuế)', width: 34, align: 'left', value: (i) => i.extra?.vatBreakdown },
      { group: 'totals', header: 'Tổng tiền chưa thuế (Tổng cộng thành tiền chưa có thuế)', width: 16, fmt: MONEY, align: 'right', first: true, value: (i) => i.amountBeforeTax },
      { group: 'totals', header: 'Tổng tiền thuế (Tổng cộng tiền thuế)', width: 15, fmt: MONEY, align: 'right', first: true, value: (i) => i.vatAmount },
      { group: 'totals', header: 'Tổng tiền phí', width: 12, fmt: MONEY, align: 'right', first: true, value: (i) => i.feeTotal ?? i.extra?.feeTotal },
      { group: 'totals', header: 'Các khoản phí', width: 22, align: 'left', value: (i) => i.extra?.fees },
      { group: 'totals', header: 'Tổng tiền chiết khấu thương mại', width: 14, fmt: MONEY, align: 'right', first: true, value: (i) => i.extra?.tradeDiscount },
      { group: 'totals', header: 'Tổng tiền không chịu thuế', width: 14, fmt: MONEY, align: 'right', first: true, value: (i) => i.extra?.nonTaxable },
      { group: 'totals', header: 'Tổng tiền thuế tiêu thụ đặc biệt', width: 14, fmt: MONEY, align: 'right', first: true, value: (i) => i.extra?.specialTax },
      { group: 'totals', header: 'Tổng giá trị khác', width: 13, fmt: MONEY, align: 'right', first: true, value: (i) => i.extra?.otherAmount },
      { group: 'totals', header: 'Tổng tiền thanh toán bằng số', width: 16, fmt: MONEY, align: 'right', first: true, value: (i) => i.totalAmount },
      { group: 'totals', header: 'Tổng tiền thanh toán bằng chữ', width: 46, align: 'left', value: (i) => i.extra?.amountInWords },

      // 4. Đầu hóa đơn: thông tin người bán, người mua…
      { group: 'header', header: 'Tên hóa đơn', width: 22, align: 'left', value: (i) => i.extra?.invoiceName },
      { group: 'header', header: 'Mã của cơ quan thuế', width: 36, value: (i) => i.taxAuthorityCode },
      { group: 'header', header: 'Địa chỉ người bán', width: 36, align: 'left', value: (i) => i.extra?.sellerAddress },
      { group: 'header', header: 'Điện thoại người bán', width: 14, value: (i) => i.extra?.sellerPhone },
      { group: 'header', header: 'Fax người bán', width: 12, value: (i) => i.extra?.sellerFax },
      { group: 'header', header: 'Email người bán', width: 24, align: 'left', value: (i) => i.extra?.sellerEmail },
      { group: 'header', header: 'Website người bán', width: 20, align: 'left', value: (i) => i.extra?.sellerWebsite },
      { group: 'header', header: 'Số tài khoản người bán', width: 20, value: (i) => i.extra?.sellerBankAccount },
      { group: 'header', header: 'Ngân hàng người bán', width: 30, align: 'left', value: (i) => i.extra?.sellerBank },
      { group: 'header', header: 'Cửa hàng (mã - tên)', width: 18, align: 'left', value: (i) => i.extra?.sellerStore },
      { group: 'header', header: 'Họ tên người mua hàng', width: 20, align: 'left', value: (i) => i.extra?.buyerPerson },
      { group: 'header', header: 'Mã khách hàng', width: 14, value: (i) => i.extra?.buyerCode },
      { group: 'header', header: 'Điện thoại người mua', width: 14, value: (i) => i.extra?.buyerPhone },
      { group: 'header', header: 'Email người mua', width: 24, align: 'left', value: (i) => i.extra?.buyerEmail },
      { group: 'header', header: 'Số tài khoản người mua', width: 20, value: (i) => i.extra?.buyerBankAccount },
      { group: 'header', header: 'Ngân hàng người mua', width: 26, align: 'left', value: (i) => i.extra?.buyerBank },
      { group: 'header', header: 'CCCD / số định danh người mua', width: 16, value: (i) => i.extra?.buyerIdNumber },
      { group: 'header', header: 'Hình thức thanh toán', width: 14, value: (i) => i.extra?.paymentMethod },

      // 5. Chữ ký, tra cứu, thông tin khác.
      { group: 'other', header: 'Người bán ký ngày', width: 12, value: (i) => i.signDate },
      { group: 'other', header: 'Đơn vị ký', width: 28, align: 'left', value: (i) => i.extra?.signerName },
      { group: 'other', header: 'CQT cấp mã ngày', width: 12, value: (i) => i.codeDate },
      { group: 'other', header: 'Mã tra cứu', width: 18, value: (i) => i.extra?.lookupCode },
      { group: 'other', header: 'Mã số bí mật', width: 18, value: (i) => i.extra?.secretCode },
      { group: 'other', header: 'MST đơn vị cung cấp giải pháp HĐĐT', width: 16, value: (i) => i.extra?.providerTaxCode },
      { group: 'other', header: 'Trạng thái thanh toán', width: 14, value: (i) => i.extra?.paymentStatus },
      { group: 'other', header: 'Hóa đơn liên quan (thay thế / điều chỉnh)', width: 32, align: 'left', value: (i) => i.extra?.relatedInvoice },
      { group: 'other', header: 'Mã hồ sơ', width: 14, value: (i) => i.extra?.recordCode },
      { group: 'other', header: 'Phiên bản XML', width: 9, value: (i) => i.extra?.templateVersion },
      { group: 'other', header: 'Thông tin khác của hóa đơn', width: 40, align: 'left', value: (i) => i.extra?.otherInfo },
      { group: 'other', header: 'Ghi chú', width: 34, align: 'left', value: (i) => [i.detailError, ...i.dateWarnings].filter(Boolean).join('; ') },
    ];
    const stt = new Map<PortalInvoice, number>();
    // Mua vào / bán ra mỗi loại 1 sheet (như cổng xuất riêng 2 danh sách), cùng một mẫu.
    const kinds = (['purchase', 'sold'] as InvoiceKind[]).filter((kind) => job.invoices.some((i) => i.kind === kind));
    for (const kind of kinds.length ? kinds : (['purchase'] as InvoiceKind[])) {
      const invoices = job.invoices.filter((i) => i.kind === kind);
      invoices.forEach((invoice, index) => stt.set(invoice, index + 1));
      const sheet = workbook.addWorksheet(kind === 'purchase' ? 'Mua vào' : 'Bán ra');
      sheet.columns = cols.map((c) => ({ width: c.width }));

      // Tiêu đề (dòng 3–4) như mẫu của cổng.
      const title = (row: number, value: string) => {
        sheet.mergeCells(row, 1, row, cols.length);
        const cell = sheet.getCell(row, 1);
        cell.value = value;
        cell.font = { ...FONT, bold: true };
        cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
      };
      title(3, `DANH SÁCH HÓA ĐƠN ${kind === 'purchase' ? 'MUA VÀO' : 'BÁN RA'}`);
      title(4, job.periods?.[kind] || job.period || '');

      // Dòng 5: tên nhóm cột (gộp ô theo nhóm, cùng màu với đầu cột).
      let start = 0;
      while (start < cols.length) {
        let end = start;
        while (end + 1 < cols.length && cols[end + 1].group === cols[start].group) end += 1;
        if (end > start) sheet.mergeCells(5, start + 1, 5, end + 1);
        const cell = sheet.getCell(5, start + 1);
        cell.value = GROUPS[cols[start].group].title;
        cell.font = { ...FONT, bold: true };
        cell.border = BORDER;
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: GROUPS[cols[start].group].color } };
        cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
        start = end + 1;
      }
      sheet.getRow(5).height = 22;

      // Đầu bảng (dòng 6).
      const head = sheet.getRow(6);
      head.height = 50;
      cols.forEach((c, index) => {
        const cell = head.getCell(index + 1);
        cell.value = c.header;
        cell.font = { ...FONT, bold: true };
        cell.border = BORDER;
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: GROUPS[c.group].color } };
        cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
      });

      // Dữ liệu từ dòng 7.
      let r = 7;
      for (const invoice of invoices) {
        const lines: (PortalLine | undefined)[] = invoice.lines.length ? invoice.lines : [undefined];
        lines.forEach((line, lineIndex) => {
          const row = sheet.getRow(r);
          cols.forEach((c, index) => {
            const cell = row.getCell(index + 1);
            const value = c.first && lineIndex > 0 ? null : c.value(invoice, line);
            cell.value = value === undefined || value === '' ? null : (value as ExcelJS.CellValue);
            cell.font = FONT;
            cell.border = BORDER;
            if (c.fmt) cell.numFmt = c.fmt;
            else cell.numFmt = '@';
            cell.alignment = { horizontal: c.align || 'center', vertical: 'middle', wrapText: !c.fmt };
          });
          r += 1;
        });
      }
      sheet.views = [{ state: 'frozen', ySplit: 6, xSplit: 4 }]; // giữ cột STT, mẫu số, ký hiệu, số khi cuộn ngang
      sheet.autoFilter = { from: { row: 6, column: 1 }, to: { row: 6, column: cols.length } };
    }
    return Buffer.from(await workbook.xlsx.writeBuffer());
  }

  async xmlZip(ownerId: number, id: string): Promise<Buffer> {
    const job = this.job(ownerId, id);
    if (!job.xml.size) throw new BadRequestException('Lần lấy này chưa tải XML (tích "Tải cả file XML" khi lấy hóa đơn).');
    const zip = new JSZip();
    for (const invoice of job.invoices) {
      const data = job.xml.get(invoiceKey(invoice));
      if (!data) continue;
      const folder = invoice.kind === 'purchase' ? 'Mua_vao' : 'Ban_ra';
      zip.file(`${folder}/${invoice.issueDate.split('/').reverse().join('')}_${invoice.sellerTaxCode}_${invoice.khhdon}_${invoice.shdon}.xml`, data);
    }
    return zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
  }

  // ---------- chuyển dữ liệu của cổng ----------

  private fromList(kind: InvoiceKind, row: Record<string, unknown>): PortalInvoice {
    return {
      kind,
      khmshdon: str(row.khmshdon),
      khhdon: str(row.khhdon),
      shdon: str(row.shdon),
      issueDate: portalDate(row.tdlap ?? row.nlap),
      signDate: portalDate(row.nky),
      codeDate: portalDate(row.ncma),
      taxAuthorityCode: str(row.mhdon),
      sellerTaxCode: str(row.nbmst),
      sellerName: str(row.nbten),
      buyerTaxCode: str(row.nmmst),
      buyerName: str(row.nmten),
      amountBeforeTax: num(row.tgtcthue),
      vatAmount: num(row.tgtthue),
      totalAmount: num(row.tgtttbso),
      currency: str(row.dvtte) || 'VND',
      status: num(row.tthai),
      processResult: num(row.ttxly),
      dateWarnings: [],
      lines: [],
    };
  }

  private applyDetail(invoice: PortalInvoice, detail: Record<string, unknown>) {
    invoice.signDate ||= portalDate(detail.nky);
    invoice.codeDate ||= portalDate(detail.ncma);
    invoice.taxAuthorityCode ||= str(detail.mhdon);
    invoice.sellerName ||= str(detail.nbten);
    invoice.buyerName ||= str(detail.nmten);
    invoice.buyerTaxCode ||= str(detail.nmmst);
    const rows = (detail.hdhhdvu || detail.hhdvu || []) as Record<string, unknown>[];
    invoice.lines = (Array.isArray(rows) ? rows : []).map((row) => ({
      stt: num(row.stt),
      name: str(row.ten ?? row.thhdvu),
      unit: str(row.dvtinh),
      quantity: num(row.sluong),
      unitPrice: num(row.dgia),
      discount: num(row.stckhau),
      amount: num(row.thtien),
      vatRate: str(row.ltsuat ?? row.tsuat),
      vatAmount: num(row.tthue),
    }));
  }

  /** Ngày ký / ngày cấp mã khác ngày lập (theo quy định phải cùng ngày hoặc cấp mã ngay sau khi ký). */
  private dateWarnings(invoice: PortalInvoice) {
    const warnings: string[] = [];
    if (invoice.signDate && invoice.issueDate && invoice.signDate !== invoice.issueDate) warnings.push(`Ngày ký ${invoice.signDate} khác ngày lập`);
    if (invoice.codeDate && invoice.issueDate && invoice.codeDate !== invoice.issueDate) warnings.push(`Ngày cấp mã ${invoice.codeDate} khác ngày lập`);
    return warnings;
  }

  // ---------- tiện ích ----------

  private async request<T>(method: 'GET' | 'POST', path: string, options: { token?: string; body?: unknown; binary?: boolean } = {}): Promise<T> {
    for (let attempt = 0; ; attempt += 1) {
      let response: Response;
      try {
        response = await fetch(`${BASE}${path}`, {
          method,
          headers: {
            Accept: options.binary ? '*/*' : 'application/json',
            'Accept-Language': 'vi',
            ...(options.body ? { 'Content-Type': 'application/json' } : {}),
            ...(options.token ? { Authorization: `Bearer ${options.token}` } : {}),
          },
          body: options.body ? JSON.stringify(options.body) : undefined,
          signal: AbortSignal.timeout(60_000),
        });
      } catch (error) {
        if (attempt < 2) {
          await sleep(1500 * (attempt + 1));
          continue;
        }
        throw new BadRequestException(`Không kết nối được cổng hóa đơn điện tử: ${error instanceof Error ? error.message : 'lỗi mạng'}.`);
      }
      if ((response.status === 401 || response.status === 403) && !options.token) {
        // Đăng nhập bị từ chối: sai tài khoản / mật khẩu / captcha — báo đúng lời nhắn của cổng.
        const text = await response.text().catch(() => '');
        let message = '';
        try {
          message = JSON.parse(text).message || '';
        } catch {
          message = text.replace(/<[^>]*>/g, ' ').replace(/\s+/g, ' ').trim().slice(0, 200);
        }
        console.warn(`[tax-portal] đăng nhập bị từ chối (${response.status}): ${message || text.slice(0, 200)}`);
        throw new BadRequestException(`Đăng nhập cổng thuế không thành công${message ? `: ${message}` : ' — kiểm tra tài khoản, mật khẩu và mã captcha'}.`);
      }
      if (response.status === 401 || response.status === 403) {
        throw new ConflictException('Phiên đăng nhập cổng thuế đã hết hạn hoặc không có quyền — đăng nhập lại.');
      }
      if ((response.status === 429 || response.status >= 500) && attempt < 2) {
        await sleep(3000 * (attempt + 1));
        continue;
      }
      if (!response.ok) {
        const text = await response.text().catch(() => '');
        let message = text;
        try {
          message = JSON.parse(text).message || text;
        } catch {
          message = text.replace(/<[^>]*>/g, ' ').replace(/\s+/g, ' ').trim();
        }
        console.warn(`[tax-portal] ${method} ${path.split('?')[0]} → ${response.status}: ${String(message).slice(0, 300)}`);
        throw new BadRequestException(`Cổng thuế báo lỗi (${response.status}): ${String(message).slice(0, 300) || 'không rõ'}`);
      }
      if (options.binary) return Buffer.from(await response.arrayBuffer()) as T;
      return (await response.json()) as T;
    }
  }

  private session(ownerId: number, required: boolean) {
    const session = this.sessions.get(ownerId);
    if (session && session.expiresAt > Date.now()) return session;
    if (session) this.sessions.delete(ownerId);
    if (required) throw new ConflictException('Chưa đăng nhập cổng hóa đơn điện tử (hoặc đã hết hạn).');
    return null;
  }

  /** Hạn của token JWT (trường exp); không đọc được thì coi 4 giờ. */
  private tokenExpiry(token: string) {
    try {
      const payload = JSON.parse(Buffer.from(token.split('.')[1], 'base64url').toString('utf8'));
      if (payload.exp) return payload.exp * 1000 - 60_000;
    } catch {
      /* không phải JWT */
    }
    return Date.now() + 4 * 60 * 60 * 1000;
  }

  private parseDay(value: string | undefined) {
    const match = /^(\d{4})-(\d{2})-(\d{2})$/.exec(value || '');
    return match ? new Date(Number(match[1]), Number(match[2]) - 1, Number(match[3])) : null;
  }

  private dayValue(value: string) {
    const [day, month, year] = value.split('/').map(Number);
    return year ? Date.UTC(year, month - 1, day) : 0;
  }

  private job(ownerId: number, id: string) {
    const job = this.jobs.get(id);
    if (!job || job.ownerId !== ownerId) throw new NotFoundException('Không tìm thấy lần lấy hóa đơn (có thể đã hết hạn).');
    return job;
  }

  private view(job: PortalJob, withInvoices = true) {
    const { xml, ownerId: _owner, ...rest } = job;
    return { ...rest, xmlCount: xml.size, invoices: withInvoices || job.status !== 'RUNNING' ? job.invoices : [], invoiceCount: job.invoices.length };
  }

  private cleanup() {
    const expired = Date.now() - JOB_TTL_MS;
    for (const [id, job] of this.jobs) if (job.createdAt < expired) this.jobs.delete(id);
  }
}
