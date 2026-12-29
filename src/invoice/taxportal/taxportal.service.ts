import { byIssueDate } from './purchase-voucher';
import { BadRequestException, ConflictException, ForbiddenException, Injectable, NotFoundException, ServiceUnavailableException } from '@nestjs/common';
import { DatabaseService } from '../../core/database/database.service';
import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import { XMLParser } from 'fast-xml-parser';
import { randomUUID } from 'crypto';
import { loadUploadedWorkbook } from '../../core/common/excel-file';
import { solveCaptchaSvg } from './captcha-solver';
import { SessionInvoice, laterInvoices, mergeWithChanges } from '../invoice-sessions/invoice-session.logic';
import { isRunnerProgress, runnerVerdict } from './runner-watch';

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
/**
 * Số lượt lấy hóa đơn được chạy CÙNG LÚC trên máy chủ (hàng chờ). Còn chỗ thì chạy ngay (song song);
 * hết chỗ thì xếp hàng, người đang chạy xong mới tới người kế. Đặt số qua biến môi trường TAX_PORTAL_MAX_CONCURRENT,
 * mặc định 2 (số lượng người tính sau — một IP văn phòng dồn nhiều phiên dễ bị cổng chặn).
 */
const MAX_CONCURRENT = Math.max(1, Number(process.env.TAX_PORTAL_MAX_CONCURRENT) || 2);
/** Máy chạy (trang "Máy chạy hóa đơn" trong Chrome trên máy chủ) hỏi việc ~10 giây/lần: quá 3 phút không hỏi = đang tắt
 * (tab ẩn bị Chrome làm chậm hẹn giờ tới 1 lần / phút nên để dư). */
const RUNNER_ONLINE_MS = 3 * 60_000;
// Lượt máy chạy mất liên lạc (RUNNER_LOST_MS 10 phút) / kẹt không tiến triển (RUNNER_STALL_MS 40 phút) / quá giờ
// (RUNNER_MAX_RUN_MS 12 giờ) → báo lỗi, nhả hàng: xem runner-watch.ts (lý do chọn từng giá trị ghi ở đó).
/**
 * Lấy danh sách gọi thẳng cổng: tối đa chừng này trang / tháng / loại (50 hóa đơn/trang → 20.000 hóa đơn).
 * Cổng lỗi trả mãi cùng "state" thì không lặp vô hạn.
 */
const MAX_LIST_PAGES = 400;
/** Lượt đang chờ / đang chạy được giữ tối đa 24 giờ (chạy qua đêm); lượt đã xong giữ JOB_TTL_MS kể từ lúc xong / lần dùng cuối. */
const ACTIVE_TTL_MS = 24 * 60 * 60_000;
/** Sắp đổi bản: ngừng nhận lượt mới tối đa chừng này (sao lưu + tắt web); đổi xong web khởi động lại là hết. */
const UPDATE_HOLD_MS = 20 * 60_000;

/** Việc giao cho máy chạy: thông số + MẬT KHẨU (chỉ trong RAM, giao xong là xóa). */
interface RunnerTask { password: string; kinds: InvoiceKind[]; from: string; to: string; check: string; fetchMode?: FetchMode; fresh?: boolean }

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
  /** Số lô / hạn sử dụng (thuốc, thực phẩm…). */
  lotNo?: string;
  expiry?: string;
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
  /** Trang tra cứu hóa đơn của nhà cung cấp giải pháp (ghi trong XML, không có thì theo MST nhà cung cấp). */
  lookupUrl?: string;
  creator?: string;
  deliveryAddress?: string;
  vehicleNo?: string;
  buyerCitizenId?: string;
  buyerPassport?: string;
  billCode?: string;
  /** Ghi chú trên XML hóa đơn (GChu / "Ghi chú"). */
  xmlNote?: string;
  /** Hóa đơn liên quan: "Mẫu/Ký hiệu/Số ngày …" và ghi chú lý do thay thế / điều chỉnh. */
  relatedRef?: string;
  relatedNote?: string;
  /** Hóa đơn gốc tách sẵn từng phần (TTHDLQuan) để nối hóa đơn thay thế / điều chỉnh với hóa đơn gốc trong phiên. */
  relationType?: 1 | 2;
  relatedKhmshdon?: string;
  relatedKhhdon?: string;
  relatedShdon?: string;
  relatedDate?: string;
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
  /** Đã lấy chi tiết ở màn "Xem hóa đơn" của cổng (không có XML) — kể cả hóa đơn không có dòng hàng nào. */
  detailFetched?: boolean;
  extra?: PortalInvoiceExtra;
  /** Theo file danh sách của cổng (nguyên văn). */
  statusText?: string;
  checkText?: string;
  feeTotal?: number | null;
  /** Chỉ đọc từ file XML, không có dòng danh sách của cổng → trạng thái / kết quả kiểm tra là suy ra, không phải của cổng. */
  fromXmlOnly?: boolean;
}

export interface PortalJob {
  id: string;
  ownerId: number;
  status: 'QUEUED' | 'RUNNING' | 'DONE' | 'FAILED' | 'CANCELLED';
  phase: string;
  done: number;
  total: number;
  invoices: PortalInvoice[];
  /**
   * Dòng chỉ-danh-sách: hóa đơn phiên đã có XML nên tiện ích không tải lại, chỉ gửi dòng danh sách cổng (trạng thái mới…).
   * Không nằm trong invoices (bảng không hiện như hóa đơn mới); khi lưu vào phiên chỉ cập nhật các trường so sánh.
   */
  listOnly?: PortalInvoice[];
  errors: string[];
  error?: string;
  createdAt: number;
  /** Lúc thật sự bắt đầu chạy (ra khỏi hàng chờ) — để ước tính và hiển thị. */
  startedAt?: number;
  /** Mã đăng nhập cổng của RIÊNG lượt này (mật khẩu đổi thành token xong là bỏ; token KHÔNG lộ ra view). */
  token?: string;
  /** Tài khoản cổng (MST) + tên công ty + người đẩy — để hiện trong danh sách hàng chờ cho mọi nhân viên. */
  username?: string;
  companyName?: string;
  submittedBy?: string;
  /** Phiên để lưu kết quả về (máy chủ tự lưu khi xong, không cần trình duyệt nhân viên mở). */
  companyId?: string;
  year?: number;
  /** "Từ ngày … đến ngày …" cho tiêu đề bảng kê (chung / riêng từng loại theo file danh sách). */
  period?: string;
  periods?: Partial<Record<InvoiceKind, string>>;
  /** invoice.xml theo khóa hóa đơn (khi có chọn tải XML). */
  xml: Map<string, Buffer>;
  /** Lượt do máy chạy (Chrome thật + tiện ích trên máy chủ) làm, không gọi thẳng cổng. */
  runner?: boolean;
  /** Lần cuối máy chạy báo về lượt này. */
  lastSeen?: number;
  /** Lần cuối lượt máy chạy có tiến triển (dòng tiến độ đổi / thêm hóa đơn) — để cắt lượt kẹt (runner-watch.ts). */
  lastProgressAt?: number;
  /** Máy chạy: số lần đã gửi hóa đơn về (0 = chưa lưu gì vào phiên → xong lượt không chụp bản). */
  imported?: number;
  /** Máy chạy: khoảng ngày, cách lấy, có bỏ qua hóa đơn đã lấy — ghi vào bản của phiên khi xong lượt. */
  rangeText?: string;
  fetchMode?: FetchMode;
  /** Khoảng ngày / hóa đơn lượt này chưa lấy được (máy chạy báo lúc xong) — trang Đồng bộ hiện ở bảng "Chưa lấy được". */
  missing?: RunMissing;
  skipFetched?: boolean;
  /** Đã chụp bản cho lượt này (chỉ chụp 1 lần dù vừa báo xong vừa bị cắt). */
  versioned?: boolean;
  /**
   * Nhật ký của lượt máy chạy: các dòng thanh đồng bộ hiện (máy chạy gửi kèm nhịp báo) + việc máy chủ làm (nhận, lưu, xong / lỗi).
   * Ai mở trang Máy chạy ở tab / máy khác cũng xem được; xong lượt thì lưu kèm bản của phiên. Giữ tối đa RUNNER_LOG_MAX dòng cuối.
   */
  log?: { at: number; text: string }[];
  /** Số dòng đầu đã bỏ (vượt RUNNER_LOG_MAX) — số thứ tự dòng = logBase + vị trí. */
  logBase?: number;
  /** Lúc lượt kết thúc (xong / lỗi / bị dừng / bị cắt). */
  finishedAt?: number;
  /** Lần cuối người dùng mở / xuất từ lượt này: lượt đang dùng thì không bị dọn. */
  usedAt?: number;
}

/** Cách lấy: tải file XML / chỉ xem chi tiết / chỉ danh sách tổng hợp. */
export type FetchMode = 'xml' | 'detail' | 'list';
export const FETCH_MODE_TEXT: Record<FetchMode, string> = { xml: 'tải XML', detail: 'chỉ xem chi tiết', list: 'chỉ tải tổng hợp' };
const fetchModeOf = (value: unknown): FetchMode | undefined => (value === 'xml' || value === 'detail' || value === 'list' ? value : undefined);

export interface RunMissing {
  ranges: { kind: InvoiceKind; check?: string; from: string; to: string; reason: string }[];
  invoices: { kind: InvoiceKind; label: string }[];
}
/** Phần "chưa lấy được" máy chạy gửi lên: chỉ giữ đúng trường cần, có trần số dòng. */
function cleanMissing(value: unknown): RunMissing | undefined {
  if (!value || typeof value !== 'object') return undefined;
  const list = (items: unknown) => (Array.isArray(items) ? items : []).filter((item): item is Record<string, unknown> => !!item && typeof item === 'object');
  const kind = (item: Record<string, unknown>): InvoiceKind => (item.kind === 'sold' ? 'sold' : 'purchase');
  const input = value as Record<string, unknown>;
  return {
    ranges: list(input.ranges).slice(0, 200).map((item) => ({
      kind: kind(item), check: str(item.check).slice(0, 5) || undefined, from: str(item.from).slice(0, 10), to: str(item.to).slice(0, 10), reason: str(item.reason).slice(0, 300),
    })),
    invoices: list(input.invoices).slice(0, 5000).map((item) => ({ kind: kind(item), label: str(item.label).slice(0, 300) })),
  };
}

/** Nhật ký một lượt máy chạy giữ tối đa chừng này dòng (bỏ dòng cũ nhất). */
const RUNNER_LOG_MAX = 5000;

/** Lượt máy chạy kết thúc (xong / lỗi / bị cắt) mà đã lưu hóa đơn vào phiên → phiên chụp một bản. */
export interface RunFinished { ok: boolean; summary: string; fetchMode?: string; skipFetched?: boolean; log?: string }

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
/** Thuế suất cổng trả về: "8%" giữ nguyên; số 8 / 0.08 → "8%"; chữ (KCT, KKKNT, KHAC:5%) giữ nguyên. */
const portalRate = (value: unknown) => {
  const text = str(value);
  if (!/^\d+(?:[.,]\d+)?$/.test(text)) return text;
  const number = Number(text.replace(',', '.'));
  return `${number > 0 && number < 1 ? Math.round(number * 10000) / 100 : number}%`;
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
const LINE_TAGS = new Set(['SLo', 'HSDung', 'HanSD', 'TChat', 'STT', 'MHHDVu', 'THHDVu', 'DVTinh', 'SLuong', 'DGia', 'TLCKhau', 'STCKhau', 'ThTien', 'TSuat', 'TThue', 'TTKhac',
  'LHHDTrung', 'LHHDTTrung', 'LHHDDTrung', 'LHHDThu', 'LHHDDThu']);
/** Trang tra cứu theo MST tổ chức cung cấp giải pháp hóa đơn (MSTTCGP) khi XML không ghi đường dẫn. */
const PROVIDER_LOOKUP: Record<string, string> = {
  '0101243150': 'https://www.meinvoice.vn/tra-cuu/', // MISA meInvoice
  '0106026495': 'https://tracuuhoadon.minvoice.vn/', // M-Invoice
  '0100686209': 'https://tracuuhoadon.mobifoneinvoice.vn/', // MobiFone
  '0100109106': 'https://vinvoice.viettel.vn/utilities/invoice-search', // Viettel
};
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
export const invoiceKey = (invoice: Pick<PortalInvoice, 'sellerTaxCode' | 'khmshdon' | 'khhdon' | 'shdon'>) =>
  `${invoice.sellerTaxCode}_${invoice.khmshdon}${invoice.khhdon}_${invoice.shdon}`;

@Injectable()
export class TaxPortalService {
  private readonly sessions = new Map<number, PortalSession>();
  private readonly jobs = new Map<string, PortalJob>();
  // Hàng chờ lấy hóa đơn: running = các lượt đang chạy; waiting = id các lượt đang xếp hàng (đúng thứ tự tới trước chạy trước);
  // starters = việc chạy thật của từng lượt (giữ lại để khi tới lượt thì gọi).
  private readonly running = new Set<string>();
  private readonly waiting: string[] = [];
  private readonly starters = new Map<string, () => Promise<void>>();
  private readonly runnerTasks = new Map<string, RunnerTask>();
  /** Hóa đơn đã có XML mà máy chạy đã gửi về, theo lượt (để lần chạy lại bỏ qua): id lượt → loại → khóa. */
  private readonly runnerKeys = new Map<string, Record<InvoiceKind, Set<string>>>();
  /** Lượt máy chạy lấy bằng "chỉ xem chi tiết" (hóa đơn đã xem được chi tiết cũng tính là đã lấy). */
  private readonly runnerDetail = new Set<string>();
  private runnerSeenAt = 0;
  private updateHoldUntil = 0;
  /** Số hóa đơn phiên công ty đã có XML lúc máy chạy nhận lượt (để job.done chỉ đếm phần lấy thêm). */
  private readonly runnerBase = new Map<string, number>();
  /** Xong một lượt (có công ty + năm) → tự lưu kết quả vào phiên. InvoiceSessionsService đăng ký hàm này lúc bật máy
   * (dùng callback thay vì import trực tiếp để tránh phụ thuộc vòng). */
  private onJobComplete?: (job: PortalJob) => Promise<void>;
  setCompletionHandler(handler: (job: PortalJob) => Promise<void>) {
    this.onJobComplete = handler;
  }
  /** Hóa đơn đã có XML trong phiên công ty-năm (khóa MST|ký hiệu|số theo loại) — đăng ký giống onJobComplete. */
  private sessionKeys?: (companyId: string, year: number, detail: boolean) => Promise<{ purchase: string[]; sold: string[] }>;
  setSessionKeysHandler(handler: (companyId: string, year: number, detail: boolean) => Promise<{ purchase: string[]; sold: string[] }>) {
    this.sessionKeys = handler;
  }

  /** Lượt máy chạy kết thúc (đã lưu hóa đơn) → InvoiceSessionsService chụp một bản của phiên. Đăng ký giống onJobComplete. */
  private onRunFinished?: (job: PortalJob, outcome: RunFinished) => Promise<void>;
  setRunFinishedHandler(handler: (job: PortalJob, outcome: RunFinished) => Promise<void>) {
    this.onRunFinished = handler;
  }
  /** Dòng nhật ký máy chạy gửi: chữ, hoặc { at: giờ máy chạy (ms), text } — giờ lệch quá 10 phút thì lấy giờ máy chủ. */
  private addLogItem(job: PortalJob, item: unknown) {
    if (typeof item === 'string') return this.addLog(job, item);
    const line = item as { at?: unknown; text?: unknown } | null;
    if (!line || typeof line.text !== 'string') return;
    const at = Number(line.at);
    this.addLog(job, line.text, Number.isFinite(at) && Math.abs(at - Date.now()) < 10 * 60_000 ? at : undefined);
  }

  /** Thêm dòng vào nhật ký lượt máy chạy. */
  private addLog(job: PortalJob, text: string, at = Date.now()) {
    const line = text.replace(/\s+$/g, '').slice(0, 1000);
    if (!line) return;
    job.log = job.log || [];
    job.log.push({ at, text: line });
    if (job.log.length > RUNNER_LOG_MAX) {
      const drop = job.log.length - RUNNER_LOG_MAX;
      job.log.splice(0, drop);
      job.logBase = (job.logBase || 0) + drop;
    }
  }

  /** Nhật ký lượt dạng chữ (giờ Việt Nam + nội dung) — để lưu kèm bản của phiên. */
  runnerLogText(job: PortalJob) {
    const time = (at: number) => new Date(at + 7 * 3600_000).toISOString().slice(11, 19);
    return (job.logBase ? `(… bỏ ${job.logBase} dòng đầu)\n` : '') + (job.log || []).map((line) => `${time(line.at)}  ${line.text}`).join('\n');
  }

  /**
   * Xem nhật ký một lượt máy chạy (đang chạy / chờ / vừa xong) từ dòng số after trở đi. Ai mở trang Máy chạy ở tab / máy
   * khác cũng xem được, không phụ thuộc trang đang chạy lượt (F5 trang đó cũng không mất).
   */
  runnerLog(id: string, after = 0, viewer?: { id: number; staff: boolean }) {
    const job = this.jobs.get(id);
    if (!job || !job.runner) throw new NotFoundException('Không tìm thấy lượt (có thể đã hết hạn — lượt xong giữ 3 giờ; nhật ký vẫn lưu kèm bản của phiên).');
    // Nhật ký có tên người bán / số hóa đơn → chỉ quản trị, quản lý và người đẩy lượt xem.
    if (viewer && !viewer.staff && job.ownerId !== viewer.id) throw new ForbiddenException('Chỉ quản trị, quản lý hoặc người đẩy lượt này xem được nhật ký.');
    const base = job.logBase || 0;
    const log = job.log || [];
    const from = Math.max(0, Math.floor(Number(after) || 0) - base);
    return {
      id: job.id,
      status: job.status,
      phase: job.phase,
      companyName: job.companyName || '',
      username: job.username || '',
      startedAt: job.startedAt ? new Date(job.startedAt).toISOString() : undefined,
      finishedAt: job.finishedAt ? new Date(job.finishedAt).toISOString() : undefined,
      skippedLines: Math.max(0, base - (Math.floor(Number(after) || 0))),
      lines: log.slice(from).map((line, index) => ({ n: base + from + index, at: new Date(line.at).toISOString(), text: line.text })),
      next: base + log.length,
    };
  }

  /** Gọi chụp bản đúng 1 lần cho lượt máy chạy (chỉ khi đã gửi hóa đơn về); lỗi chụp không làm hỏng việc báo xong. */
  private versionRunnerJob(job: PortalJob, ok: boolean, detail: string) {
    if (job.versioned || !job.imported || !this.onRunFinished || !job.companyId || job.year == null) return;
    job.versioned = true;
    const mode = FETCH_MODE_TEXT[job.fetchMode || 'xml'];
    const result = /^(Xong|Lỗi)\b/.test(detail) ? detail : `${ok ? 'Xong' : 'Lỗi'}: ${detail}`; // câu của máy chạy đã có "Xong: …"
    const summary = [job.rangeText, mode, job.skipFetched === false ? 'lấy lại hết' : '', result].filter(Boolean).join(' · ');
    void this.onRunFinished(job, { ok, summary, fetchMode: job.fetchMode, skipFetched: job.skipFetched, log: this.runnerLogText(job) }).catch(() => undefined);
  }

  constructor(private readonly database: DatabaseService) {}

  // ---------- thông báo lượt xong cho tài khoản đẩy ----------

  /** Lượt máy chạy vừa kết thúc → để lại thông báo cho ĐÚNG tài khoản đẩy (lưu CSDL: tắt máy, đổi bản vẫn còn). */
  private notifyOwner(job: PortalJob, ok: boolean, message: string) {
    if (!job.runner) return;
    const payload = {
      ok, companyName: job.companyName || '', year: job.year ?? null, range: job.rangeText || '', message: message.slice(0, 1000),
      missingRanges: job.missing?.ranges.length || 0, missingInvoices: job.missing?.invoices.length || 0,
    };
    void (async () => {
      await this.database.pool.query(
        'INSERT INTO invoice_run_notices (id, user_id, payload) VALUES ($1, $2, $3) ON CONFLICT (id) DO NOTHING', [job.id, job.ownerId, JSON.stringify(payload)]);
      await this.database.pool.query(`DELETE FROM invoice_run_notices WHERE created_at < now() - interval '7 days'`);
    })().catch(() => undefined); // không lưu được thông báo thì lượt vẫn xong bình thường
  }

  /** Thông báo chưa xem của một tài khoản, cũ trước. */
  async notices(userId: number) {
    const { rows } = await this.database.pool.query<{ id: string; payload: Record<string, unknown> }>(
      'SELECT id, payload FROM invoice_run_notices WHERE user_id = $1 ORDER BY created_at LIMIT 20', [userId]);
    return rows.map((row) => ({ ...row.payload, id: row.id }));
  }

  /** Đã bấm OK / X: chỉ xóa được thông báo của chính mình. */
  async noticeSeen(userId: number, id: string) {
    await this.database.pool.query('DELETE FROM invoice_run_notices WHERE id = $1 AND user_id = $2', [id, userId]);
    return { ok: true };
  }

  // ---------- chế độ lấy hóa đơn ----------
  // Hai chế độ, admin chuyển: 'client' = mở trình duyệt trên máy nhân viên (tiện ích); 'server' = máy chủ tự chạy.
  // Mặc định 'client' (cách đã chạy ổn) vì chế độ máy chủ còn phải thử tài khoản thật xem cổng có chặn (F5) không.

  async getSyncMode(): Promise<'client' | 'server'> {
    try {
      const { rows } = await this.database.pool.query<{ value: string }>(`SELECT value FROM app_settings WHERE key = 'invoiceSyncMode'`);
      return rows[0]?.value === 'server' ? 'server' : 'client';
    } catch {
      return 'client'; // bảng chưa dựng xong lúc khởi động → mặc định an toàn
    }
  }

  // Cách MÁY CHẠY HÓA ĐƠN lấy dữ liệu, admin chuyển: 'xml' = tải file XML (mặc định, như cũ);
  // 'detail' = chỉ xem chi tiết hóa đơn (nhanh hơn, cổng ít chặn hơn, nhưng KHÔNG có file XML gốc).
  async getFetchMode(): Promise<'xml' | 'detail'> {
    try {
      const { rows } = await this.database.pool.query<{ value: string }>(`SELECT value FROM app_settings WHERE key = 'invoiceFetchMode'`);
      return rows[0]?.value === 'detail' ? 'detail' : 'xml';
    } catch {
      return 'xml';
    }
  }

  async setFetchMode(value: unknown): Promise<{ mode: 'xml' | 'detail' }> {
    const mode = value === 'detail' ? 'detail' : 'xml';
    await this.database.pool.query(
      `INSERT INTO app_settings (key, value) VALUES ('invoiceFetchMode', $1) ON CONFLICT (key) DO UPDATE SET value = EXCLUDED.value, updated_at = now()`,
      [mode],
    );
    return { mode };
  }

  // Bỏ qua hóa đơn phiên công ty ĐÃ lấy từ trước (admin bật / tắt, mặc định bật như cũ). Tắt = lấy lại hết từ cổng rồi
  // GỘP vào phiên như mọi lượt (KHÔNG xóa gì): so với bản đã có, trường nào khác thì ghi Lịch sử thay đổi. Lâu hơn, cổng dễ
  // chặn hơn. Bật thì hóa đơn bị bỏ qua vẫn được cập nhật trạng thái (thay thế / điều chỉnh / hủy…), kết quả kiểm tra, tiền…
  // theo dòng danh sách cổng và ghi lịch sử. Lần chạy lại TRONG cùng một lượt vẫn luôn bỏ qua phần lượt đó vừa lấy.
  async getSkipFetched(): Promise<boolean> {
    try {
      const { rows } = await this.database.pool.query<{ value: string }>(`SELECT value FROM app_settings WHERE key = 'invoiceSkipFetched'`);
      return rows[0]?.value !== 'off';
    } catch {
      return true;
    }
  }

  async setSkipFetched(value: unknown): Promise<{ skip: boolean }> {
    const skip = value !== false;
    await this.database.pool.query(
      `INSERT INTO app_settings (key, value) VALUES ('invoiceSkipFetched', $1) ON CONFLICT (key) DO UPDATE SET value = EXCLUDED.value, updated_at = now()`,
      [skip ? 'on' : 'off'],
    );
    return { skip };
  }

  /** Thẻ "Không có XML" có hiện với nhân viên không (admin luôn thấy). Mặc định hiện; lỗi đọc → hiện như cũ. */
  async getShowNoXml(): Promise<boolean> {
    try {
      const { rows } = await this.database.pool.query<{ value: string }>(`SELECT value FROM app_settings WHERE key = 'invoiceShowNoXml'`);
      return rows[0]?.value !== 'off';
    } catch {
      return true;
    }
  }

  async setShowNoXml(value: unknown): Promise<{ show: boolean }> {
    const show = value !== false;
    await this.database.pool.query(
      `INSERT INTO app_settings (key, value) VALUES ('invoiceShowNoXml', $1) ON CONFLICT (key) DO UPDATE SET value = EXCLUDED.value, updated_at = now()`,
      [show ? 'on' : 'off'],
    );
    return { show };
  }

  async setSyncMode(value: unknown): Promise<{ mode: 'client' | 'server' }> {
    const mode = value === 'server' ? 'server' : 'client';
    await this.database.pool.query(
      `INSERT INTO app_settings (key, value) VALUES ('invoiceSyncMode', $1) ON CONFLICT (key) DO UPDATE SET value = EXCLUDED.value, updated_at = now()`,
      [mode],
    );
    return { mode };
  }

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

  startSync(ownerId: number, input: { kinds?: InvoiceKind[]; from?: string; to?: string; details?: boolean; xml?: boolean; check?: string }) {
    const session = this.session(ownerId, true)!;
    const kinds = (input.kinds || []).filter((kind): kind is InvoiceKind => kind === 'purchase' || kind === 'sold');
    if (!kinds.length) throw new BadRequestException('Chọn hóa đơn mua vào và / hoặc bán ra.');
    const from = this.parseDay(input.from);
    const to = this.parseDay(input.to);
    if (!from || !to || from > to) throw new BadRequestException('Khoảng ngày không hợp lệ.');
    if ((to.getTime() - from.getTime()) / 86400000 > 366) throw new BadRequestException('Mỗi lần lấy tối đa 12 tháng.');
    this.assertNotUpdating();
    this.cleanup();
    const job: PortalJob = {
      id: randomUUID(), ownerId, status: 'QUEUED', phase: 'Đang xếp hàng chờ tới lượt…', done: 0, total: 0,
      invoices: [], errors: [], createdAt: Date.now(), xml: new Map(),
    };
    job.token = session.token;
    job.username = session.username;
    this.jobs.set(job.id, job);
    // Vào hàng chờ: còn chỗ thì chạy ngay, hết chỗ thì đợi người trước xong.
    this.enqueue(job, () => this.runSync(job, kinds, from, to, input.details !== false, !!input.xml, str(input.check) || 'all'));
    return this.view(job);
  }

  /**
   * Nhân viên đẩy từ máy mình: MST + tên công ty + MẬT KHẨU + khoảng ngày. Máy chủ tự giải captcha, đăng nhập
   * ngay để đổi lấy mã đăng nhập (token) rồi BỎ mật khẩu — không lưu. Token gắn theo từng lượt nên một người
   * đẩy được nhiều công ty. Lượt vào hàng chờ như startSync.
   */
  async pushSync(
    user: { id: number; name?: string },
    input: { username?: string; password?: string; companyName?: string; companyId?: string; year?: number; kinds?: InvoiceKind[]; from?: string; to?: string; details?: boolean; xml?: boolean; check?: string; fetchMode?: string; fresh?: boolean },
  ) {
    if ((await this.getSyncMode()) !== 'server') {
      throw new ForbiddenException('Chế độ "máy chủ tự lấy" đang tắt. Dùng tiện ích trên máy, hoặc nhờ quản trị bật chế độ máy chủ.');
    }
    const username = str(input.username);
    const password = str(input.password);
    if (!username || !password) throw new BadRequestException('Nhập tài khoản (MST) và mật khẩu cổng thuế.');
    const kinds = (input.kinds || []).filter((kind): kind is InvoiceKind => kind === 'purchase' || kind === 'sold');
    if (!kinds.length) throw new BadRequestException('Chọn hóa đơn mua vào và / hoặc bán ra.');
    const from = this.parseDay(input.from);
    const to = this.parseDay(input.to);
    if (!from || !to || from > to) throw new BadRequestException('Khoảng ngày không hợp lệ.');
    if ((to.getTime() - from.getTime()) / 86400000 > 366) throw new BadRequestException('Mỗi lần lấy tối đa 12 tháng.');
    if (!/^\d{10}(-\d{3})?$/.test(username)) throw new BadRequestException('Tài khoản HĐĐT phải là MST (10 số, chi nhánh thêm -3 số) — có thể trình duyệt đã tự điền email vào ô này.');
    if (!str(input.companyId) || !Number.isInteger(input.year)) throw new BadRequestException('Chọn công ty (và năm) để máy chủ lưu kết quả vào phiên.');
    this.assertNotUpdating();
    // Cổng chặn đăng nhập gọi thẳng từ chương trình (F5, thử 15/12/2026) → KHÔNG đăng nhập ở đây.
    // Lượt xếp hàng chờ MÁY CHẠY: trang web mở trong Chrome thật trên máy chủ (có tiện ích đồng bộ) nhận về chạy
    // y như nhân viên bấm Đồng bộ. Mật khẩu chỉ nằm trong RAM tới lúc giao cho máy chạy, giao xong là xóa.
    this.cleanup();
    const job: PortalJob = {
      id: randomUUID(), ownerId: user.id, status: 'QUEUED', phase: '', done: 0, total: 0,
      invoices: [], errors: [], createdAt: Date.now(), xml: new Map(), runner: true, lastSeen: Date.now(),
      username, companyName: str(input.companyName) || undefined, submittedBy: str(user.name) || undefined,
      companyId: str(input.companyId), year: input.year,
    };
    job.phase = this.runnerOnline() ? 'Đang xếp hàng chờ máy chạy…' : 'Đang chờ — máy chạy trên máy chủ chưa bật (nhờ quản trị hoặc quản lý mở trang "Máy chạy hóa đơn").';
    this.jobs.set(job.id, job);
    this.runnerTasks.set(job.id, { password, kinds, from: str(input.from), to: str(input.to), check: str(input.check) || 'all',
      fetchMode: fetchModeOf(input.fetchMode), fresh: typeof input.fresh === 'boolean' ? input.fresh : undefined });
    this.waiting.push(job.id);
    this.addLog(job, `[Máy chủ] ${job.submittedBy || 'Nhân viên'} đẩy lượt: ${job.companyName || `MST ${username}`} · ${kinds.map((kind) => (kind === 'purchase' ? 'mua vào' : 'bán ra')).join(' + ')} · ${str(input.from)} → ${str(input.to)}. ${job.phase}`);
    return this.view(job);
  }

  /** Tự lấy captcha + giải + đăng nhập; trả token. Mật khẩu chỉ dùng tại đây, không giữ lại. */
  private async loginAutoCaptcha(username: string, password: string): Promise<string> {
    let lastMessage = '';
    for (let attempt = 0; attempt < 4; attempt += 1) {
      const cap = await this.request<{ key: string; content: string }>('GET', '/captcha');
      const cvalue = solveCaptchaSvg(cap.content);
      if (!cvalue) { lastMessage = 'Captcha có chữ lạ'; continue; } // thử captcha khác
      try {
        const data = await this.request<{ token?: string; message?: string }>('POST', '/security-taxpayer/authenticate', {
          body: { username, password, cvalue, ckey: cap.key },
        });
        if (data?.token) return data.token;
        lastMessage = data?.message || 'Cổng thuế không trả về mã đăng nhập';
        if (/captcha|mã kiểm tra/i.test(lastMessage)) continue; // sai captcha → thử lại
        break; // sai tài khoản / mật khẩu → dừng
      } catch (error) {
        lastMessage = error instanceof Error ? error.message : String(error);
        if (/captcha|mã kiểm tra/i.test(lastMessage)) continue;
        throw error instanceof BadRequestException ? error : new BadRequestException(lastMessage);
      }
    }
    throw new BadRequestException(`Đăng nhập cổng thuế không thành công: ${lastMessage || 'thử lại captcha nhiều lần vẫn lỗi'}.`);
  }

  /** Danh sách hàng chờ cho MỌI nhân viên thấy: lượt đang chạy + đang chờ (không kèm mật khẩu / hóa đơn). */
  queueList() {
    this.cleanup();
    const active = [...this.jobs.values()].filter((job) => job.status === 'RUNNING' || job.status === 'QUEUED');
    // Đang chạy trước (theo lúc bắt đầu), rồi đang chờ (đúng thứ tự hàng).
    const rank = (job: PortalJob) => (job.status === 'RUNNING' ? -1 : this.waiting.indexOf(job.id));
    active.sort((a, b) => rank(a) - rank(b));
    return {
      runningCount: this.running.size,
      waitingCount: this.waiting.length,
      maxConcurrent: MAX_CONCURRENT,
      runnerOnline: this.runnerOnline(),
      jobs: active.map((job) => ({
        id: job.id,
        companyName: job.companyName || '',
        username: job.username || '',
        submittedBy: job.submittedBy || '',
        status: job.status,
        queueAhead: job.status === 'QUEUED' ? Math.max(0, this.waiting.indexOf(job.id)) : undefined,
        phase: job.phase,
        done: job.done,
        total: job.total,
        createdAt: new Date(job.createdAt).toISOString(),
        startedAt: job.startedAt ? new Date(job.startedAt).toISOString() : undefined,
        logLines: (job.logBase || 0) + (job.log?.length || 0),
      })),
      // Lượt máy chạy vừa kết thúc (giữ 3 giờ trong bộ nhớ) — để bấm xem lại nhật ký; mới nhất trước.
      recent: [...this.jobs.values()]
        .filter((job) => job.runner && job.status !== 'RUNNING' && job.status !== 'QUEUED')
        .sort((a, b) => (b.finishedAt || b.lastSeen || b.createdAt) - (a.finishedAt || a.lastSeen || a.createdAt))
        .slice(0, 20)
        .map((job) => ({
          id: job.id,
          companyName: job.companyName || '',
          username: job.username || '',
          submittedBy: job.submittedBy || '',
          status: job.status,
          phase: job.phase,
          done: job.done,
          startedAt: job.startedAt ? new Date(job.startedAt).toISOString() : undefined,
          finishedAt: new Date(job.finishedAt || job.lastSeen || job.createdAt).toISOString(),
          logLines: (job.logBase || 0) + (job.log?.length || 0),
        })),
    };
  }

  getJob(ownerId: number, id: string, withInvoices = true) {
    return this.view(this.job(ownerId, id), withInvoices);
  }

  /** Hóa đơn + XML gốc của một lượt (để gộp vào phiên hóa đơn). */
  rawJob(ownerId: number, id: string) {
    const { invoices, listOnly, xml, period, periods } = this.job(ownerId, id);
    // listOnly: dòng chỉ-danh-sách (hóa đơn phiên đã có XML) — gộp vào phiên chỉ cập nhật trạng thái… và ghi lịch sử.
    return { invoices, listOnly, xml, period, periods };
  }

  /**
   * Tạo lượt mới (đã xong) từ hóa đơn có sẵn — dùng cho phiên hóa đơn gom nhiều tháng: mọi nút tải / xem của lượt
   * (Excel chi tiết, XML, chứng từ, PDF gốc) chạy trên toàn bộ phiên. xml theo invoiceKey.
   */
  /** Bỏ một lượt khỏi bộ nhớ (lượt cũ của phiên hóa đơn khi đã dựng lượt mới). */
  dropJob(ownerId: number, id: string) {
    if (this.jobs.get(id)?.ownerId === ownerId) this.jobs.delete(id);
  }

  registerJob(ownerId: number, invoices: PortalInvoice[], xml: Map<string, Buffer>, phase: string) {
    this.cleanup();
    const job: PortalJob = {
      id: randomUUID(), ownerId, status: 'DONE', phase, done: invoices.length, total: invoices.length,
      invoices, errors: [], createdAt: Date.now(), xml,
    };
    const days = invoices.map((invoice) => this.dayValue(invoice.issueDate)).filter(Boolean);
    const fmt = (v: number) => { const d = new Date(v); return `${pad(d.getUTCDate())}/${pad(d.getUTCMonth() + 1)}/${d.getUTCFullYear()}`; };
    if (days.length) job.period = `Từ ngày ${fmt(Math.min(...days))} đến ngày ${fmt(Math.max(...days))}`;
    this.jobs.set(job.id, job);
    return this.view(job);
  }

  cancel(ownerId: number, id: string) {
    const job = this.job(ownerId, id);
    if (job.status === 'QUEUED') {
      // Đang xếp hàng mà hủy: rút khỏi hàng, nhường chỗ cho người sau.
      this.dequeue(id);
      job.status = 'CANCELLED';
      job.phase = 'Đã hủy khi đang chờ.';
      job.finishedAt = Date.now();
      if (job.runner) this.addLog(job, '[Máy chủ] Người đẩy đã hủy lượt khi đang chờ.');
    } else if (job.status === 'RUNNING') {
      job.status = 'CANCELLED'; // runSync tự dừng ở mốc kiểm tra kế tiếp; chỗ chạy được nhả khi nó kết thúc.
      job.finishedAt = Date.now();
      if (job.runner) this.addLog(job, '[Máy chủ] Người đẩy đã hủy lượt — máy chạy tự dừng ở nhịp báo kế tiếp (≤ 30 giây).');
    }
    return this.view(job);
  }

  /**
   * Quản trị viên DỪNG một lượt bất kỳ trong hàng (kẹt / nghẽn hàng). Đang chờ: rút khỏi hàng.
   * Đang chạy ở máy chạy: nhả chỗ chạy NGAY cho lượt sau; máy chạy nhận 'cancelled' ở nhịp báo kế tiếp → tự bấm Dừng, đóng cửa sổ cổng.
   * Đang chạy trên máy chủ: runSync tự dừng ở mốc kiểm tra kế tiếp.
   */
  adminStop(id: string) {
    const job = this.jobs.get(id);
    if (!job) throw new NotFoundException('Không tìm thấy lượt (có thể đã xong / hết hạn).');
    if (job.status !== 'QUEUED' && job.status !== 'RUNNING') return this.view(job);
    const reason = 'Quản trị viên đã dừng lượt này.';
    if (job.status === 'QUEUED') this.dequeue(id);
    const wasRunning = job.status === 'RUNNING';
    job.status = 'CANCELLED';
    job.error = reason;
    job.phase = reason;
    job.finishedAt = Date.now();
    this.notifyOwner(job, false, reason);
    if (job.runner) this.addLog(job, `[Máy chủ] ${reason}${wasRunning ? ' Máy chạy tự dừng ở nhịp báo kế tiếp (≤ 30 giây).' : ''}`);
    if (job.runner) {
      this.running.delete(id);
      this.runnerKeys.delete(id); this.runnerBase.delete(id); this.runnerDetail.delete(id);
    }
    this.pump();
    return this.view(job);
  }

  // ---------- hàng chờ ----------

  /** Xếp một lượt vào hàng chờ rồi chạy nếu còn chỗ. */
  private enqueue(job: PortalJob, starter: () => Promise<void>) {
    this.starters.set(job.id, starter);
    this.waiting.push(job.id);
    this.pump();
  }

  /** Lấp đầy các chỗ trống bằng những lượt đang chờ (tới trước chạy trước). */
  private pump() {
    for (const id of [...this.waiting]) {
      if (this.running.size >= MAX_CONCURRENT) break;
      const job = this.jobs.get(id);
      if (job?.runner && job.status === 'QUEUED') continue; // máy chạy tự nhận
      const index = this.waiting.indexOf(id);
      if (index >= 0) this.waiting.splice(index, 1);
      const starter = this.starters.get(id);
      this.starters.delete(id);
      if (!job || !starter || job.status !== 'QUEUED') continue; // đã hủy / hết hạn khi còn chờ
      this.launch(job, starter);
    }
  }

  // ---------- máy chạy: Chrome thật + tiện ích đồng bộ trên máy chủ ----------

  private runnerOnline() {
    return Date.now() - this.runnerSeenAt < RUNNER_ONLINE_MS;
  }

  private runnerJob(id: string) {
    const job = this.jobs.get(id);
    if (!job || !job.runner) throw new NotFoundException('Không tìm thấy lượt (có thể đã hết hạn).');
    this.runnerSeenAt = Date.now();
    job.lastSeen = Date.now();
    return job;
  }

  /**
   * Tự cập nhật (server-update.ps1 -Action auto) hỏi: còn lượt nào đang chạy / đang chờ không. Hàng chờ chỉ nằm trong bộ nhớ,
   * đổi bản là mất → phải chờ hết. hold = sắp đổi bản: nếu đang rảnh thì ngừng nhận lượt mới một lúc (web khởi động lại là hết;
   * đổi bản không thành thì tự hết hạn).
   */
  runnerBusy(hold = false) {
    this.cleanup();
    const running = this.running.size;
    const waiting = this.waiting.filter((id) => this.jobs.get(id)?.status === 'QUEUED').length;
    const busy = running + waiting > 0;
    if (hold && !busy) this.updateHoldUntil = Date.now() + UPDATE_HOLD_MS;
    return { busy, running, waiting };
  }

  private assertNotUpdating() {
    if (Date.now() < this.updateHoldUntil) throw new ServiceUnavailableException('Máy chủ đang cập nhật phần mềm, chờ vài phút rồi đẩy lại lượt này.');
  }

  /** Có lượt chờ máy chạy mà máy chạy đang tắt → trình canh trên máy chủ nên mở Chrome. */
  runnerNeed() {
    this.cleanup();
    const waiting = this.waiting.some((id) => this.jobs.get(id)?.runner && this.runnerTasks.has(id));
    return { need: waiting && !this.runnerOnline(), waiting, runnerOnline: this.runnerOnline() };
  }

  /**
   * Máy chạy hỏi việc: giao lượt chờ lâu nhất (kèm mật khẩu — xóa khỏi máy chủ ngay sau khi giao).
   * Cách lấy + tải mới / gộp phiên cũ do người đẩy chọn cho từng lượt (web cũ không gửi thì theo cài đặt chung + tham số detail).
   * detail = máy chạy lấy bằng "chỉ xem chi tiết": hóa đơn đã xem được chi tiết cũng tính là đã lấy (bỏ qua như hóa đơn có XML).
   */
  async runnerClaim(detailDefault = false) {
    this.runnerSeenAt = Date.now();
    this.cleanup();
    for (const id of this.waiting) {
      const job = this.jobs.get(id);
      const task = this.runnerTasks.get(id);
      if (!job || !task || !job.runner || job.status !== 'QUEUED') continue;
      this.dequeue(id); // cũng xóa mật khẩu khỏi runnerTasks
      this.running.add(id);
      job.status = 'RUNNING';
      job.startedAt = Date.now();
      job.lastSeen = Date.now();
      job.lastProgressAt = Date.now();
      job.phase = 'Máy chạy đã nhận, đang mở cổng thuế…';
      // Bắt đầu từ các hóa đơn phiên công ty ĐÃ lấy (có XML; chế độ chi tiết: cả đã xem chi tiết) → máy chạy bỏ qua, chỉ lấy phần thiếu.
      const keys = { purchase: new Set<string>(), sold: new Set<string>() };
      const mode: FetchMode = task.fetchMode || (detailDefault ? 'detail' : 'xml');
      const detail = mode === 'detail';
      if (detail) this.runnerDetail.add(id);
      const skipFetched = task.fresh === undefined ? await this.getSkipFetched() : !task.fresh;
      // Ghi vào bản của phiên khi xong lượt: khoảng ngày, loại, cách lấy, có bỏ qua hóa đơn đã lấy không.
      const day = (iso: string) => iso.split('-').reverse().join('/');
      const kinds = task.kinds.map((kind) => (kind === 'purchase' ? 'mua vào' : 'bán ra')).join(' + ');
      job.rangeText = `${kinds} ${day(task.from)} – ${day(task.to)}`;
      job.fetchMode = mode;
      job.skipFetched = skipFetched;
      job.imported = 0;
      // Admin tắt "bỏ qua hóa đơn đã lấy" → danh sách bỏ qua để trống: lấy lại hết rồi gộp + so với bản cũ trong phiên
      // (không xóa gì). Lần chạy lại trong lượt vẫn bỏ qua phần lượt này vừa lấy.
      if (this.sessionKeys && job.companyId && job.year != null && skipFetched && mode !== 'list') {
        try {
          const have = await this.sessionKeys(job.companyId, job.year, detail);
          for (const key of have.purchase) keys.purchase.add(key);
          for (const key of have.sold) keys.sold.add(key);
        } catch { /* không đọc được phiên → lấy lại hết, như trước */ }
      }
      this.runnerKeys.set(id, keys);
      this.runnerBase.set(id, keys.purchase.size + keys.sold.size);
      job.done = 0;
      this.addLog(job, `[Máy chủ] Máy chạy đã nhận lượt: ${job.companyName || `MST ${job.username || '?'}`} · ${job.rangeText} · ${FETCH_MODE_TEXT[mode]}`
        + ` · ${mode === 'list' ? (skipFetched ? 'gộp vào phiên cũ' : 'tải mới') : skipFetched ? `bỏ qua ${keys.purchase.size + keys.sold.size} hóa đơn phiên đã lấy` : 'lấy lại hết (không bỏ qua hóa đơn đã lấy)'}.`);
      return { job: { id, username: job.username || '', companyName: job.companyName || '', ...task, fetchMode: mode }, skip: this.runnerSkip(id) };
    }
    return { job: null };
  }

  /** Máy chạy báo tiến độ (cũng là "còn sống"); trả cancelled = người đẩy đã bấm hủy. */
  runnerProgress(id: string, input: { phase?: string; done?: number; total?: number; lines?: unknown }) {
    const job = this.runnerJob(id); // làm mới lastSeen TRƯỚC khi xét → máy chạy đang báo thì không bị coi là mất liên lạc
    // Các dòng nhật ký mới của thanh đồng bộ (kể cả lúc lượt vừa bị dừng — dòng "Đã dừng." vẫn ghi).
    if (Array.isArray(input?.lines)) {
      for (const line of input.lines.slice(-3000)) this.addLogItem(job, line);
    }
    this.cleanup(); // nhịp báo sống cũng là lúc xét lượt kẹt / quá giờ (kể cả của chính lượt này)
    if (job.status === 'RUNNING') {
      if (typeof input?.phase === 'string' && input.phase.trim()) {
        const phase = input.phase.trim().slice(0, 300);
        if (isRunnerProgress(job.phase, phase, job.done, job.done)) job.lastProgressAt = Date.now();
        job.phase = phase;
      }
      if (Number.isFinite(input?.total)) job.total = Number(input.total);
    }
    // reason: lý do máy chủ đã cắt lượt (kẹt / quá giờ / mất liên lạc) để máy chạy ghi vào lịch sử.
    return { cancelled: job.status !== 'RUNNING', reason: job.status === 'RUNNING' ? undefined : job.error };
  }

  /**
   * Máy chạy gửi hóa đơn vừa lấy (giống trang Hóa đơn điện tử gửi lên /import) → đọc như thường rồi LƯU NGAY vào phiên
   * công ty (tắt giữa chừng vẫn giữ phần đã lấy). Trả các khóa hóa đơn đã có XML để lần chạy lại bỏ qua.
   */
  async runnerImport(id: string, files: { name: string; buffer: Buffer; kind?: InvoiceKind }[]) {
    const job = this.runnerJob(id);
    if (!files.length) return { skip: this.runnerSkip(id), saved: job.done };
    const read = await this.importFiles(job.ownerId, files);
    const temp = this.jobs.get(read.id as string);
    this.jobs.delete(read.id as string);
    if (!temp) return { skip: this.runnerSkip(id), saved: job.done };
    if (this.onJobComplete) await this.onJobComplete({ ...temp, ownerId: job.ownerId, companyId: job.companyId, year: job.year });
    job.imported = (job.imported || 0) + 1; // đã lưu vào phiên → xong lượt sẽ chụp bản
    const keys = this.runnerKeys.get(id);
    const detail = this.runnerDetail.has(id);
    for (const invoice of temp.invoices) {
      // Đã lấy = có XML; lượt "chỉ xem chi tiết" thì cả hóa đơn đã xem được chi tiết (kể cả hóa đơn không có dòng hàng).
      const got = job.fetchMode === 'list' || temp.xml.has(invoiceKey(invoice)) || (detail && (invoice.lines.length > 0 || !!invoice.detailFetched));
      if (!got || !keys) continue;
      keys[invoice.kind].add(`${invoice.sellerTaxCode}|${invoice.khhdon}|${invoice.shdon}`);
    }
    // Chỉ đếm hóa đơn lượt này lấy thêm (không tính phần phiên đã có từ trước).
    const before = job.done;
    job.done = keys ? keys.purchase.size + keys.sold.size - (this.runnerBase.get(id) || 0) : job.done;
    if (isRunnerProgress(job.phase, job.phase, before, job.done)) job.lastProgressAt = Date.now();
    this.addLog(job, `[Máy chủ] Đã lưu vào phiên công ty${temp.invoices.length ? ` ${temp.invoices.length} hóa đơn` : ''}${temp.listOnly?.length ? `${temp.invoices.length ? ',' : ''} ${temp.listOnly.length} dòng cập nhật trạng thái` : ''} — lượt này đã lấy thêm ${job.done} hóa đơn.`);
    return { skip: this.runnerSkip(id), saved: job.done };
  }

  private runnerSkip(id: string) {
    const keys = this.runnerKeys.get(id);
    return { purchase: keys ? [...keys.purchase] : [], sold: keys ? [...keys.sold] : [] };
  }

  /** Máy chạy xong một lượt (được / lỗi). */
  runnerFinish(id: string, input: { ok?: boolean; error?: string; summary?: string; lines?: unknown; missing?: unknown }) {
    const job = this.runnerJob(id);
    job.missing = cleanMissing(input?.missing);
    // Các dòng nhật ký cuối chưa kịp gửi theo nhịp báo.
    if (Array.isArray(input?.lines)) {
      for (const line of input.lines.slice(-3000)) this.addLogItem(job, line);
    }
    this.running.delete(id);
    this.runnerKeys.delete(id);
    this.runnerBase.delete(id);
    this.runnerDetail.delete(id);
    if (job.status === 'RUNNING') {
      job.status = input?.ok ? 'DONE' : 'FAILED';
      if (!input?.ok) job.error = str(input?.error).slice(0, 500) || 'Máy chạy báo lỗi.';
      job.phase = str(input?.summary).slice(0, 300) || (input?.ok ? `Xong — đã lưu ${job.done} hóa đơn vào phiên công ty.` : `Lỗi — phần đã lấy (${job.done} hóa đơn) vẫn đã lưu vào phiên.`);
      job.finishedAt = Date.now();
      this.notifyOwner(job, !!input?.ok, input?.ok ? str(input?.summary) || job.phase : `${job.error}${job.done ? `\nPhần đã lấy (${job.done} hóa đơn) vẫn đã lưu vào phiên công ty.` : ''}`);
      this.addLog(job, input?.ok
        ? `[Máy chủ] Máy chạy báo XONG — lượt này lấy thêm ${job.done} hóa đơn.${input?.summary ? `\n${str(input.summary)}` : ''}`
        : `[Máy chủ] Máy chạy báo LỖI — phần đã lấy (${job.done} hóa đơn) vẫn đã lưu vào phiên.\n${job.error}`);
    }
    // Lượt đã lưu hóa đơn vào phiên → phiên chụp một bản (kể cả lượt lỗi / bị dừng: phần đã lấy vẫn nằm trong phiên).
    const detail = (input?.ok ? str(input?.summary) : str(input?.error)).split('\n')[0] || (input?.ok ? 'Xong' : 'Máy chạy báo lỗi');
    this.versionRunnerJob(job, !!input?.ok, detail.slice(0, 300));
    this.pump();
    return { ok: true };
  }

  /** Chạy thật một lượt; xong (kể cả lỗi) thì nhả chỗ và gọi người kế trong hàng. */
  private launch(job: PortalJob, starter: () => Promise<void>) {
    this.running.add(job.id);
    job.status = 'RUNNING';
    job.startedAt = Date.now();
    job.phase = 'Đang lấy danh sách hóa đơn…';
    void starter()
      .catch((error) => {
        job.status = 'FAILED';
        job.error = error instanceof Error ? error.message : 'Lỗi không xác định khi lấy hóa đơn.';
      })
      .finally(() => {
        job.finishedAt = job.finishedAt || Date.now();
        this.running.delete(job.id);
        this.pump();
      });
  }

  /** Rút một id khỏi hàng chờ (khi hủy hoặc dọn lượt hết hạn). */
  private dequeue(id: string) {
    const index = this.waiting.indexOf(id);
    if (index >= 0) this.waiting.splice(index, 1);
    this.starters.delete(id);
    this.runnerTasks.delete(id); // mật khẩu của lượt chưa giao → bỏ
  }

  private async runSync(job: PortalJob, kinds: InvoiceKind[], from: Date, to: Date, details: boolean, xml: boolean, check = 'all') {
    // 1. Danh sách: chia theo tháng (cổng giới hạn khoảng tìm), lần lượt từng trang.
    const months: [Date, Date][] = [];
    for (let start = new Date(from); start <= to; start = new Date(start.getFullYear(), start.getMonth() + 1, 1)) {
      const end = new Date(start.getFullYear(), start.getMonth() + 1, 0);
      months.push([start, end > to ? to : end]);
    }
    const seen = new Set<string>();
    for (const kind of kinds) {
      // Mua vào: cổng lọc theo kết quả xử lý (đã cấp mã / không mã / máy tính tiền).
      // check = '5' | '6' | '8' lấy đúng 1 loại; 'all' (hoặc giá trị lạ) lấy cả 3, chạy lần lượt.
      const all = [';ttxly==5', ';ttxly==6', ';ttxly==8'];
      const filters = kind === 'purchase'
        ? (['5', '6', '8'].includes(check) ? [`;ttxly==${check}`] : all)
        : [''];
      for (const [start, end] of months) {
        for (const filter of filters) {
          let state = '';
          let pages = 0;
          do {
            pages += 1;
            if (pages > MAX_LIST_PAGES) throw new BadRequestException(`Cổng trả quá ${MAX_LIST_PAGES} trang danh sách cho 1 tháng — dừng để không lặp vô hạn.`);
            if (job.status !== 'RUNNING') return;
            job.phase = `Đang lấy danh sách hóa đơn ${kind === 'purchase' ? 'mua vào' : 'bán ra'} tháng ${pad(start.getMonth() + 1)}/${start.getFullYear()}…`;
            const search = `tdlap=ge=${dmy(start)}T00:00:00;tdlap=le=${dmy(end)}T23:59:59${filter}`;
            const page = await this.request<{ datas?: Record<string, unknown>[]; state?: string; total?: number }>(
              'GET',
              `/query/invoices/${kind}?sort=tdlap:desc,khmshdon:asc,shdon:desc&size=${PAGE_SIZE}${state ? `&state=${encodeURIComponent(state)}` : ''}&search=${search}`,
              { token: job.token },
            );
            for (const row of page.datas || []) {
              const invoice = this.fromList(kind, row);
              const key = `${kind}|${invoiceKey(invoice)}`;
              if (seen.has(key)) continue;
              seen.add(key);
              job.invoices.push(invoice);
            }
            // Cổng trả lại đúng "state" vừa gửi = không sang trang được → dừng, không gọi mãi cùng một trang.
            const nextState = page.datas?.length === PAGE_SIZE && page.state ? page.state : '';
            state = nextState && nextState !== state ? nextState : '';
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
            const detail = await this.request<Record<string, unknown>>('GET', `/query/invoices/detail?${params}`, { token: job.token });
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
            const zipBuffer = await this.request<Buffer>('GET', `/query/invoices/export-xml?${params}`, { token: job.token, binary: true });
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
    job.invoices.sort(byIssueDate);
    job.status = 'DONE';
    job.phase = `Xong: ${job.invoices.length} hóa đơn.`;
    // Máy chủ tự lưu kết quả vào phiên của công ty (không cần trình duyệt nhân viên mở): nhân viên tắt máy vẫn còn.
    if (job.companyId && job.year != null && this.onJobComplete) {
      try {
        await this.onJobComplete(job);
        job.phase = `Xong: ${job.invoices.length} hóa đơn — đã lưu vào phiên công ty.`;
      } catch (error) {
        job.errors.push(`Lưu vào phiên không thành công: ${error instanceof Error ? error.message : 'lỗi'}`);
      }
    }
  }

  /**
   * Đọc hóa đơn từ file người dùng tải trên cổng (không gọi cổng):
   * - file Excel "DANH SÁCH HÓA ĐƠN" do cổng xuất (.xlsx / .xls): làm GỐC — đúng thứ tự, trạng thái, kết quả kiểm tra của cổng;
   * - file gộp của tiện ích Sổ Sách (zip chứa XML), zip lẻ của cổng (invoice.xml + html…), file .xml: ghép chi tiết hàng hóa vào;
   * - (cũ) zip có data.json của tiện ích bản trước.
   * Mua vào / bán ra: MST xuất hiện nhiều nhất (ở cả 2 vai) là doanh nghiệp mình → mình là người mua = mua vào.
   */
  async importFiles(ownerId: number, files: { name: string; buffer: Buffer; kind?: InvoiceKind }[], into?: string) {
    if (!files.length) throw new BadRequestException('Chọn file danh sách hóa đơn (.xlsx) và / hoặc file .zip / .xml hóa đơn tải từ cổng.');
    this.cleanup();
    // into = nối thêm vào lần lấy đang có (đồng bộ đẩy dần từng hóa đơn): giữ nguyên id, hóa đơn đã có thì cập nhật.
    const base = into ? this.jobs.get(into) : undefined;
    if (base && base.ownerId !== ownerId) throw new NotFoundException('Không tìm thấy lần lấy hóa đơn (có thể đã hết hạn).');
    const job: PortalJob = {
      id: base ? base.id : randomUUID(), ownerId, status: 'DONE', phase: '', done: 0, total: 0,
      invoices: [], errors: [], createdAt: Date.now(), xml: new Map(),
    };
    // forced: loại do người dùng chọn (ô "Mua vào" / "Bán ra"); không có thì tự nhận theo MST.
    const parsed: { invoice: PortalInvoice; raw: Buffer; forced?: InvoiceKind }[] = [];
    const listed: { invoice: PortalInvoice; forced?: InvoiceKind }[] = [];
    const fromData: PortalInvoice[] = [];
    const listOnly: PortalInvoice[] = [];

    const walk =async (name: string, buffer: Buffer, depth: number, forced?: InvoiceKind) => {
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
      if (/\.json$/i.test(name) && depth === 0) {
        // Danh sách hóa đơn do tiện ích đồng bộ gửi thẳng từ web → làm danh sách gốc (như file Excel danh sách),
        // các file XML gửi kèm được ghép vào theo người bán + ký hiệu + số.
        try {
          const data = JSON.parse(buffer.toString('utf8')) as { source?: string; items?: { kind?: string; row?: Record<string, unknown>; detail?: Record<string, unknown>; listOnly?: boolean }[] };
          if (data.source !== 'so-sach-extension' || !Array.isArray(data.items)) throw new Error('sai dạng');
          for (const item of data.items) {
            if (!item?.row || (item.kind !== 'purchase' && item.kind !== 'sold')) continue;
            const invoice = this.fromList(item.kind, item.row);
            // Dòng chỉ-danh-sách (hóa đơn phiên đã có XML, tiện ích không tải lại): để riêng, không ghép / không thêm như hóa đơn mới.
            if (item.listOnly) {
              invoice.kind = forced || item.kind;
              listOnly.push(invoice);
              continue;
            }
            // Chi tiết lấy ở màn "xem hóa đơn" (hóa đơn cổng không cho tải XML).
            if (item.detail) this.applyDetail(invoice, item.detail);
            listed.push({ invoice, forced: forced || item.kind });
          }
        } catch {
          job.errors.push(`${name}: danh sách hóa đơn đồng bộ bị hỏng.`);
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
    // Hóa đơn đã có trong lần lấy cũ mà chưa có XML: cho vào cuối danh sách gốc → gặp XML mới về thì ghép chi tiết vào.
    if (base) for (const old of base.invoices) if (!base.xml.has(invoiceKey(old))) listed.push({ invoice: old, forced: old.kind });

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
        // Khách mua lẻ: danh sách của cổng để trống tên người mua, chỉ XML có "Họ tên người mua hàng".
        row.buyerName ||= x.buyerName;
        row.buyerTaxCode ||= x.buyerTaxCode;
        row.lines = x.lines;
        // XML không ghi hóa đơn gốc thì giữ thông tin đó của danh sách cổng.
        const original = x.extra?.relatedShdon ? {} : Object.fromEntries(Object.entries(row.extra || {}).filter(([name]) => name.startsWith('related') || name === 'relationType'));
        row.extra = { ...x.extra, ...original, buyerAddress: row.extra?.buyerAddress || x.extra?.buyerAddress };
        xmlByKey.delete(kindKey(row));
      } else if (base?.xml.has(invoiceKey(row))) {
        // Lần lấy đang có đã giữ XML của hóa đơn này: dòng không kèm XML chỉ cập nhật trạng thái / tiền, không đè mất XML.
        listOnly.push(row);
        continue;
      } else {
        // Đã lấy được dòng hàng ở màn "xem hóa đơn" thì ghi rõ nguồn, không coi là thiếu.
        // Kể cả hóa đơn không có dòng hàng (vd phí ngân hàng): chi tiết đã lấy là đủ như màn "Xem hóa đơn" của cổng.
        row.detailError = row.lines.length || row.detailFetched ? 'Không có XML — chi tiết lấy từ màn xem hóa đơn' : 'Chưa có file XML';
      }
      add(row, xml?.raw);
    }
    // 2. XML không có trong danh sách (hoặc không đưa danh sách) → thêm theo ngày.
    const extraXml = [...xmlByKey.values()].sort((a, b) => this.dayValue(a.invoice.issueDate) - this.dayValue(b.invoice.issueDate) || a.invoice.shdon.localeCompare(b.invoice.shdon, undefined, { numeric: true }));
    for (const { invoice, raw } of extraXml) { invoice.fromXmlOnly = true; add(invoice, raw); }
    for (const invoice of fromData) add(invoice);
    // Nối thêm: hóa đơn cũ đã có XML (và không bị lượt này ghi đè) giữ nguyên.
    if (base) {
      for (const old of base.invoices) {
        const data = base.xml.get(invoiceKey(old));
        if (data && !seen.has(kindKey(old))) { seen.add(kindKey(old)); job.xml.set(invoiceKey(old), data); job.invoices.push(old); }
      }
      job.period ||= base.period;
      job.periods = { ...(base.periods || {}), ...(job.periods || {}) };
      job.errors = [...base.errors, ...job.errors];
    }
    // Dòng chỉ-danh-sách: nối vào lần lấy đang có (không có phiên) → cập nhật trạng thái… của hóa đơn đã có, giữ chi tiết XML;
    // lần lấy mới (có phiên) → để riêng, lúc gộp vào phiên mới so và ghi lịch sử (invoice-sessions).
    if (listOnly.length) {
      if (base) job.invoices = mergeWithChanges(job.invoices as unknown as SessionInvoice[], listOnly.map((invoice) => ({ ...invoice, listOnly: true })) as unknown as SessionInvoice[]).invoices as unknown as PortalInvoice[];
      else job.listOnly = listOnly;
    }
    // Bảng hiện từ ngày cũ nhất đến mới nhất; cùng ngày thì theo ký hiệu rồi số hóa đơn.
    job.invoices.sort(byIssueDate);

    if (!job.invoices.length && !job.listOnly?.length && !job.errors.length) job.errors.push('Không tìm thấy hóa đơn nào trong file.');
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
      const lotNo = str(row.SLo) || info.get('Số lô', 'SoLo', 'LotNo', 'Lô');
      const expiry = str(row.HSDung ?? row.HanSD) || info.get('Hạn sử dụng', 'HanSuDung', 'HSD', 'ExpiryDate');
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
        lotNo,
        expiry,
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
      lookupCode: anyInfo('Mã tra cứu', 'MaTraCuu', 'Mã tra cứu hóa đơn', 'Mã tra cứu HĐ', 'LookupCode', 'SearchKey', 'TransactionID'),
      lookupUrl: anyInfo('Link tra cứu', 'Website tra cứu', 'Trang tra cứu', 'Địa chỉ tra cứu', 'URL tra cứu', 'LinkTraCuu', 'LookupUrl', 'SearchUrl', 'PortalLink')
        || PROVIDER_LOOKUP[str(tt.MSTTCGP).split('-')[0]] || '',
      creator: anyInfo('Người lập', 'Người lập hóa đơn', 'NguoiLap', 'CreatedBy'),
      deliveryAddress: anyInfo('Địa chỉ giao hàng', 'Địa chỉ nhận hàng', 'DiaChiGiaoHang', 'DeliveryAddress') || buyerInfo.get('Địa chỉ giao hàng', 'DeliveryAddress'),
      vehicleNo: str(tt.PTVChuyen ?? nd.PTVChuyen) || anyInfo('Số phương tiện', 'Biển số xe', 'Biển kiểm soát', 'Phương tiện vận chuyển', 'SoPhuongTien', 'VehicleNo'),
      buyerCitizenId: str(nmua.CCCDan) || buyerInfo.get('Căn cước công dân', 'CCCD'),
      buyerPassport: str(nmua.SHChieu) || buyerInfo.get('Số hộ chiếu', 'Hộ chiếu'),
      billCode: anyInfo('Mã bill', 'MaBill', 'BillCode', 'Số bill'),
      xmlNote: str(tt.GChu ?? nd.GChu ?? dl.GChu) || anyInfo('Ghi chú', 'GhiChu', 'Note'),
      relatedRef: relatedNo
        ? [str(related.KHMSHDCLQuan || related.KHMSHDon), str(related.KHHDCLQuan || related.KHHDon), relatedNo].filter(Boolean).join('/')
          + (relatedDate ? ` ngày ${portalDate(relatedDate.length === 10 ? `${relatedDate}T00:00:00+07:00` : relatedDate)}` : '')
          + (relation === 1 ? ' (thay thế)' : relation === 2 ? ' (điều chỉnh)' : '')
        : '',
      relatedNote: str(related.GChu),
      relationType: relation === 1 || relation === 2 ? relation : undefined,
      relatedKhmshdon: relatedNo ? str(related.KHMSHDCLQuan || related.KHMSHDon) : undefined,
      relatedKhhdon: relatedNo ? str(related.KHHDCLQuan || related.KHHDon) : undefined,
      relatedShdon: relatedNo ? relatedNo.replace(/^0+(?=\d)/, '') : undefined,
      relatedDate: relatedNo && relatedDate ? portalDate(relatedDate.length === 10 ? `${relatedDate}T00:00:00+07:00` : relatedDate) : undefined,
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
   * File chi tiết hóa đơn theo mẫu "mua_chi_tiet / ban_chi_tiet" (49 cột, đầu bảng dòng 1): mỗi dòng hàng 1 dòng Excel,
   * thông tin hóa đơn lặp lại ở mọi dòng; tổng chiết khấu / phí / thanh toán, link và mã tra cứu, ghi chú XML chỉ ở dòng đầu.
   */
  async excelDetail(ownerId: number, id: string, kind: InvoiceKind): Promise<{ buffer: Buffer; filename: string }> {
    const job = this.job(ownerId, id);
    const toDay = (value: string) => {
      const match = /^(\d{2})\/(\d{2})\/(\d{4})$/.exec(value || '');
      return match ? Number(match[3] + match[2] + match[1]) : 0;
    };
    const invoices = job.invoices
      .filter((invoice) => invoice.kind === kind)
      .sort(byIssueDate);
    const lineVat = (l: PortalLine) => {
      if (l.vatAmount !== null && l.vatAmount !== undefined) return l.vatAmount;
      const rate = /^(\d+(?:[.,]\d+)?)\s*%$/.exec(l.vatRate || '');
      return rate && l.amount !== null ? Math.round((l.amount * Number(rate[1].replace(',', '.'))) / 100) : null;
    };
    const asNumber = (value: string) => (/^\d+$/.test(value) ? Number(value) : value || null);
    const replacedBy = laterInvoices(invoices);
    type Col = { header: string; width: number; text?: boolean; numFmt?: string; first?: boolean; value: (i: PortalInvoice, l?: PortalLine) => unknown };
    const cols: Col[] = [
      { header: 'Ký hiệu mẫu số', width: 16, value: (i) => asNumber(i.khmshdon) },
      { header: 'Ký hiệu hóa đơn', width: 16, value: (i) => i.khhdon },
      { header: 'Số hóa đơn', width: 16, numFmt: '00000000', value: (i) => asNumber(i.shdon) },
      { header: 'Ngày lập', width: 16, value: (i) => i.issueDate },
      { header: 'Ngày người bán ký số', width: 16, value: (i) => i.signDate },
      { header: 'MCCQT', width: 16, value: (i) => i.taxAuthorityCode },
      { header: 'Ngày CQT ký số', width: 16, value: (i) => i.codeDate },
      { header: 'Đơn vị tiền tệ', width: 16, value: (i) => i.currency },
      { header: 'Tỷ giá', width: 16, value: (i) => i.extra?.exchangeRate ?? (i.currency === 'VND' ? 1 : null) },
      { header: 'Tên người bán/Tên người xuất hàng', width: 35, value: (i) => i.sellerName },
      { header: 'Người lập', width: 25, value: (i) => i.extra?.creator },
      { header: 'Điểm bán hàng', width: 16, value: (i) => i.extra?.sellerStore },
      { header: 'MST người bán/MST người xuất hàng', width: 16, text: true, value: (i) => i.sellerTaxCode },
      { header: 'Địa chỉ người bán', width: 40, value: (i) => i.extra?.sellerAddress },
      { header: 'Tên người mua/Tên người nhận hàng', width: 35, value: (i) => i.buyerName },
      { header: 'Họ tên người mua', width: 25, value: (i) => i.extra?.buyerPerson },
      { header: 'MST người mua/MST người nhận hàng', width: 16, text: true, value: (i) => i.buyerTaxCode },
      { header: 'Địa chỉ người mua', width: 40, value: (i) => i.extra?.buyerAddress },
      { header: 'Địa chỉ giao hàng', width: 40, value: (i) => i.extra?.deliveryAddress },
      { header: 'Số phương tiện', width: 16, value: (i) => i.extra?.vehicleNo },
      { header: 'Mã khách hàng', width: 16, value: (i) => i.extra?.buyerCode },
      { header: 'Căn cước công dân', width: 16, text: true, value: (i) => i.extra?.buyerCitizenId },
      { header: 'Số hộ chiếu', width: 16, text: true, value: (i) => i.extra?.buyerPassport },
      { header: 'Hình thức thanh toán', width: 20, value: (i) => i.extra?.paymentMethod },
      { header: 'Tính chất', width: 25, value: (_i, l) => l?.nature },
      { header: 'Mã vật tư', width: 16, value: (_i, l) => l?.code },
      { header: 'Số lô', width: 16, value: (_i, l) => l?.lotNo },
      { header: 'Hạn sử dụng', width: 16, value: (_i, l) => l?.expiry },
      { header: 'Tên hàng hóa, dịch vụ', width: 40, value: (_i, l) => l?.name },
      { header: 'Mã bill', width: 24, text: true, value: (i) => i.extra?.billCode },
      { header: 'Đơn vị tính', width: 16, value: (_i, l) => l?.unit },
      { header: 'Số lượng', width: 16, value: (_i, l) => l?.quantity },
      { header: 'Đơn giá', width: 16, value: (_i, l) => l?.unitPrice },
      { header: 'Chiết khấu', width: 16, value: (_i, l) => (l ? l.discount ?? 0 : null) },
      { header: 'Thuế suất', width: 16, value: (_i, l) => l?.vatRate },
      { header: 'Thành tiền chưa thuế', width: 16, value: (_i, l) => l?.amount },
      { header: 'Tiền thuế', width: 16, value: (_i, l) => (l ? lineVat(l) : null) },
      { header: 'Tổng tiền mặt hàng', width: 16, value: (_i, l) => (l ? l.totalWithVat ?? (l.amount !== null ? l.amount + (lineVat(l) || 0) : null) : null) },
      { header: 'Tổng tiền chiết khấu thương mại', width: 16, first: true, value: (i) => i.extra?.tradeDiscount ?? 0 },
      { header: 'Tổng tiền phí', width: 16, first: true, value: (i) => i.feeTotal ?? i.extra?.feeTotal },
      { header: 'Tổng tiền thanh toán', width: 16, first: true, value: (i) => i.totalAmount },
      { header: 'Trạng thái hóa đơn', width: 20, value: (i) => i.statusText || STATUS_LABELS[i.status ?? -1] || '' },
      { header: 'Hóa đơn liên quan', width: 16, value: (i) => [i.extra?.relatedRef, ...(replacedBy.get(i) || [])].filter(Boolean).join('; ') },
      { header: 'Thông tin liên quan', width: 60, value: (i) => i.extra?.relatedNote },
      { header: 'Kết quả kiểm tra hóa đơn', width: 25, value: (i) => i.checkText || PROCESS_LABELS[i.processResult ?? -1] || '' },
      { header: 'Link tra cứu', width: 45, first: true, value: (i) => (i.extra?.lookupUrl ? { text: i.extra.lookupUrl, hyperlink: i.extra.lookupUrl } : null) },
      { header: 'Mã tra cứu', width: 16, first: true, value: (i) => i.extra?.lookupCode || i.extra?.secretCode },
      { header: 'Ghi chú XML', width: 16, first: true, value: (i) => [i.hasXml === false ? 'Chưa có file XML' : '', i.extra?.xmlNote, i.detailError].filter(Boolean).join('; ') },
      { header: 'Thông tin thêm', width: 16, value: (i) => i.extra?.otherInfo },
    ];

    const workbook = new ExcelJS.Workbook();
    const sheet = workbook.addWorksheet('Sheet1');
    sheet.columns = cols.map((c) => ({ width: c.width }));
    const head = sheet.getRow(1);
    cols.forEach((c, index) => {
      const cell = head.getCell(index + 1);
      cell.value = c.header;
      cell.font = { bold: true, name: 'Calibri' };
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFDE047' } };
      cell.alignment = { horizontal: 'center', vertical: 'middle' };
    });
    let r = 2;
    for (const invoice of invoices) {
      const lines: (PortalLine | undefined)[] = invoice.lines.length ? invoice.lines : [undefined];
      lines.forEach((line, lineIndex) => {
        const row = sheet.getRow(r);
        cols.forEach((c, index) => {
          const value = c.first && lineIndex > 0 ? null : c.value(invoice, line);
          const cell = row.getCell(index + 1);
          cell.value = value === undefined || value === '' ? null : (value as ExcelJS.CellValue);
          if (c.text) cell.numFmt = '@';
          if (c.numFmt) cell.numFmt = c.numFmt;
          if (value && typeof value === 'object') cell.font = { color: { argb: 'FF0563C1' }, underline: true };
        });
        r += 1;
      });
    }
    sheet.views = [{ state: 'frozen', ySplit: 1 }];

    // Tên file như mẫu: mua_chi_tiet_<từ ngày>_<đến ngày>_<MST công ty>.xlsx
    const days = invoices.map((invoice) => toDay(invoice.issueDate)).filter(Boolean);
    const iso = (day: number) => (day ? `${String(day).slice(0, 4)}-${String(day).slice(4, 6)}-${String(day).slice(6, 8)}` : '');
    const periodDays = /từ ngày\s*(\d{2}\/\d{2}\/\d{4}).*đến ngày\s*(\d{2}\/\d{2}\/\d{4})/i.exec(job.periods?.[kind] || job.period || '');
    const from = periodDays ? toDay(periodDays[1]) : days.length ? Math.min(...days) : 0;
    const to = periodDays ? toDay(periodDays[2]) : days.length ? Math.max(...days) : 0;
    const counts = new Map<string, number>();
    for (const invoice of invoices) {
      const own = kind === 'purchase' ? invoice.buyerTaxCode : invoice.sellerTaxCode;
      if (own) counts.set(own, (counts.get(own) || 0) + 1);
    }
    const ownTaxCode = [...counts].sort((a, b) => b[1] - a[1])[0]?.[0] || '';
    const filename = [kind === 'purchase' ? 'mua_chi_tiet' : 'ban_chi_tiet', iso(from), iso(to), ownTaxCode].filter(Boolean).join('_') + '.xlsx';
    return { buffer: Buffer.from(await workbook.xlsx.writeBuffer()), filename };
  }

  /**
   * File 2 trang đúng như bảng kết quả trên web: "Tổng hợp" (mỗi hóa đơn 1 dòng, mua và bán chung),
   * "Chi tiết" (mỗi dòng hàng 1 dòng). Khác với excelDetail() ở trên (49 cột, tách riêng mua/bán,
   * theo đúng mẫu import của cổng) — file này gọn hơn, để xem nhanh / gửi người khác.
   */
  async excelOverview(ownerId: number, id: string, only?: "summary" | "detail"): Promise<{ buffer: Buffer; filename: string }> {
    const job = this.job(ownerId, id);
    const invoices = [...job.invoices].sort(byIssueDate);
    const head = (row: ExcelJS.Row, headers: string[]) => {
      headers.forEach((text, index) => {
        const cell = row.getCell(index + 1);
        cell.value = text;
        cell.font = { bold: true, name: 'Calibri' };
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFDE047' } };
        cell.alignment = { horizontal: 'center', vertical: 'middle' };
      });
    };
    const kindText = (kind: InvoiceKind) => (kind === 'purchase' ? 'Mua vào' : 'Bán ra');
    const statusOf = (i: PortalInvoice) => i.statusText || STATUS_LABELS[i.status ?? -1] || '';
    const checkOf = (i: PortalInvoice) => i.checkText || PROCESS_LABELS[i.processResult ?? -1] || '';

    const workbook = new ExcelJS.Workbook();

    const summarySheet = workbook.addWorksheet('Tổng hợp');
    const summaryCols = [
      { header: 'Loại', width: 10 }, { header: 'Ký hiệu mẫu số', width: 14 }, { header: 'Ký hiệu hóa đơn', width: 12 },
      { header: 'Số hóa đơn', width: 14 }, { header: 'Ngày lập', width: 13 }, { header: 'Người bán', width: 32 },
      { header: 'MST người bán', width: 16 }, { header: 'Người mua', width: 32 }, { header: 'MST người mua', width: 16 },
      { header: 'Chưa thuế', width: 16 }, { header: 'Thuế', width: 14 }, { header: 'Tổng tiền', width: 16 },
      { header: 'Trạng thái', width: 20 }, { header: 'Kết quả kiểm tra', width: 25 }, { header: 'Dòng hàng', width: 10 },
      { header: 'Cảnh báo ngày', width: 25 },
    ];
    summarySheet.columns = summaryCols.map((c) => ({ width: c.width }));
    head(summarySheet.getRow(1), summaryCols.map((c) => c.header));
    invoices.forEach((invoice, index) => {
      const row = summarySheet.getRow(index + 2);
      row.values = [
        kindText(invoice.kind), invoice.khmshdon, invoice.khhdon, invoice.shdon, invoice.issueDate,
        invoice.sellerName, invoice.sellerTaxCode, invoice.buyerName, invoice.buyerTaxCode,
        invoice.amountBeforeTax, invoice.vatAmount, invoice.totalAmount,
        statusOf(invoice), checkOf(invoice), invoice.detailError || invoice.lines.length, invoice.dateWarnings.join('; '),
      ];
      [7, 9].forEach((col) => (row.getCell(col).numFmt = '@'));
    });
    summarySheet.views = [{ state: 'frozen', ySplit: 1 }];

    const detailSheet = workbook.addWorksheet('Chi tiết');
    const detailCols = [
      { header: 'Loại', width: 10 }, { header: 'Ký hiệu mẫu số', width: 14 }, { header: 'Ký hiệu hóa đơn', width: 12 },
      { header: 'Số hóa đơn', width: 14 }, { header: 'Ngày lập', width: 13 }, { header: 'Người bán', width: 32 },
      { header: 'MST người bán', width: 16 }, { header: 'Người mua', width: 32 }, { header: 'MST người mua', width: 16 },
      { header: 'Mã hàng', width: 14 }, { header: 'Tên hàng hóa, dịch vụ', width: 36 }, { header: 'ĐVT', width: 10 },
      { header: 'Số lượng', width: 12 }, { header: 'Đơn giá', width: 14 }, { header: 'Thành tiền', width: 16 },
      { header: 'Thuế suất', width: 12 }, { header: 'Tiền thuế', width: 14 }, { header: 'Chiết khấu', width: 14 },
      { header: 'Tổng tiền hóa đơn', width: 16 }, { header: 'Trạng thái', width: 20 },
    ];
    detailSheet.columns = detailCols.map((c) => ({ width: c.width }));
    head(detailSheet.getRow(1), detailCols.map((c) => c.header));
    let r = 2;
    for (const invoice of invoices) {
      const lines = invoice.lines.length ? invoice.lines : [null];
      for (const line of lines) {
        const row = detailSheet.getRow(r);
        row.values = [
          kindText(invoice.kind), invoice.khmshdon, invoice.khhdon, invoice.shdon, invoice.issueDate,
          invoice.sellerName, invoice.sellerTaxCode, invoice.buyerName, invoice.buyerTaxCode,
          line?.code || '', line?.name || invoice.detailError || '', line?.unit || '', line?.quantity ?? null,
          line?.unitPrice ?? null, line?.amount ?? null, line?.vatRate || '', line?.vatAmount ?? null, line?.discount ?? null,
          invoice.totalAmount, statusOf(invoice),
        ];
        [7, 9].forEach((col) => (row.getCell(col).numFmt = '@'));
        r += 1;
      }
    }
    detailSheet.views = [{ state: 'frozen', ySplit: 1 }];
    if (only === 'summary') workbook.removeWorksheet(detailSheet.id);
    if (only === 'detail') workbook.removeWorksheet(summarySheet.id);

    const days = invoices.map((invoice) => (/^(\d{2})\/(\d{2})\/(\d{4})$/.exec(invoice.issueDate || '') ? invoice.issueDate.split('/').reverse().join('-') : '')).filter(Boolean);
    const range = days.length ? `${days[0]}_${days[days.length - 1]}` : '';
    const filename = [only === 'summary' ? 'Tong_hop_hoa_don' : only === 'detail' ? 'Chi_tiet_hoa_don' : 'Bang_ke_hoa_don', range].filter(Boolean).join('_') + '.xlsx';
    return { buffer: Buffer.from(await workbook.xlsx.writeBuffer()), filename };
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
    // Ngoại tệ: danh sách cổng có tỷ giá → quy đổi được tiền thuế dù chưa tải chi tiết.
    const extra = { ...(str(row.dvtte) && str(row.dvtte) !== 'VND' && num(row.tgia) ? { exchangeRate: num(row.tgia) } : {}), ...this.originalOf(row) };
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
      buyerName: str(row.nmten || row.nmtnmua),
      amountBeforeTax: num(row.tgtcthue),
      vatAmount: num(row.tgtthue),
      totalAmount: num(row.tgtttbso),
      currency: str(row.dvtte) || 'VND',
      status: num(row.tthai),
      processResult: num(row.ttxly),
      dateWarnings: [],
      lines: [],
      ...(Object.keys(extra).length ? { extra: extra as PortalInvoiceExtra } : {}),
    };
  }

  /**
   * Chi tiết hóa đơn của cổng (dữ liệu của nút "Xem hóa đơn", /query/invoices/detail) → điền như khi đọc XML,
   * để khung xem hóa đơn / Excel đầy đủ dù không có file XML. Tên trường của cổng = tên thẻ XML viết thường
   * (NBan.DChi → nbdchi, TToan.TgTTTBChu → tgtttbchu…); mỗi ô thử vài tên vì cổng không công bố tài liệu.
   */
  private applyDetail(invoice: PortalInvoice, detail: Record<string, unknown>) {
    const pick = (record: Record<string, unknown>, ...names: string[]) => {
      for (const name of names) { const value = str(record[name]); if (value) return value; }
      return '';
    };
    const get = (...names: string[]) => pick(detail, ...names);
    const amount = (...names: string[]) => num(get(...names) || null);
    /** Thông tin khác (ttkhac: [{ ttruong, dlieu }]) của hóa đơn / dòng hàng. */
    const infoOf = (value: unknown) => {
      const map = new Map<string, string>();
      for (const t of (Array.isArray(value) ? value : []) as Record<string, unknown>[]) {
        const key = str(t.ttruong ?? t.TTruong);
        if (key && !map.has(key)) map.set(key, str(t.dlieu ?? t.DLieu));
      }
      const used = new Set<string>();
      const read = (...names: string[]) => {
        for (const name of names) for (const [key, val] of map) if (key.toLowerCase() === name.toLowerCase() && val) { used.add(key); return val; }
        return '';
      };
      const rest = () => [...map].filter(([key, val]) => !used.has(key) && val && !TECHNICAL_INFO.test(key)).map(([key, val]) => `${key}: ${val}`).join('; ');
      return { read, rest };
    };
    const info = infoOf(detail.ttkhac);

    invoice.detailFetched = true;
    invoice.signDate ||= portalDate(detail.nky);
    invoice.codeDate ||= portalDate(detail.ncma);
    invoice.taxAuthorityCode ||= get('mhdon', 'mccqt');
    invoice.sellerTaxCode ||= get('nbmst');
    invoice.sellerName ||= get('nbten');
    invoice.buyerName ||= get('nmten', 'nmtnmua');
    invoice.buyerTaxCode ||= get('nmmst');
    if (invoice.amountBeforeTax === null || invoice.amountBeforeTax === undefined) invoice.amountBeforeTax = amount('tgtcthue');
    if (invoice.vatAmount === null || invoice.vatAmount === undefined) invoice.vatAmount = amount('tgtthue');
    if (invoice.totalAmount === null || invoice.totalAmount === undefined) invoice.totalAmount = amount('tgtttbso');
    invoice.currency ||= get('dvtte') || 'VND';

    const rows = (detail.hdhhdvu || detail.hhdvu || []) as Record<string, unknown>[];
    invoice.lines = (Array.isArray(rows) ? rows : []).map((row) => {
      const lineInfo = infoOf(row.ttkhac);
      const vat = num(pick(row, 'tthue') || lineInfo.read('VATAmount', 'tthue', 'Tiền thuế dòng (Tiền thuế GTGT)', 'Tiền thuế GTGT', 'TienThue') || null);
      return {
        stt: num(row.stt),
        nature: LINE_NATURE[str(row.tchat)] || str(row.tchat),
        code: pick(row, 'mhhdvu'),
        name: pick(row, 'ten', 'thhdvu'),
        unit: pick(row, 'dvtinh'),
        quantity: num(row.sluong),
        unitPrice: num(row.dgia),
        discountRate: num(row.tlckhau),
        discount: num(row.stckhau),
        amount: num(row.thtien),
        vatRate: portalRate(row.ltsuat ?? row.tsuat),
        vatAmount: vat,
        totalWithVat: num(lineInfo.read('tgtien', 'Thành tiền thanh toán của hàng hóa', 'Thành tiền sau thuế', 'TotalAmountWithVAT') || null),
        note: lineInfo.rest(),
        lotNo: pick(row, 'slo') || lineInfo.read('Số lô', 'SoLo', 'LotNo', 'Lô'),
        expiry: pick(row, 'hsdung', 'hansd') || lineInfo.read('Hạn sử dụng', 'HanSuDung', 'HSD', 'ExpiryDate'),
      };
    });

    const money = (value: unknown) => (num(value) ?? 0).toLocaleString('vi-VN');
    const rates = (Array.isArray(detail.thttltsuat) ? detail.thttltsuat : []) as Record<string, unknown>[];
    const old = invoice.extra || ({} as PortalInvoiceExtra);
    const keep = <K extends keyof PortalInvoiceExtra>(key: K, value: PortalInvoiceExtra[K]) => (old[key] !== undefined && old[key] !== '' && old[key] !== null ? old[key] : value);
    invoice.extra = {
      ...old,
      invoiceName: keep('invoiceName', get('thdon')),
      templateVersion: keep('templateVersion', get('pban')),
      paymentMethod: keep('paymentMethod', get('htttoan', 'thtttoan')),
      exchangeRate: keep('exchangeRate', amount('tgia')),
      providerTaxCode: keep('providerTaxCode', get('msttcgp')),
      vatSummary: keep('vatSummary', rates.map((r) => ({ rate: portalRate(r.tsuat ?? r.ltsuat), amount: num(r.thtien), vat: num(r.tthue) }))),
      vatBreakdown: keep('vatBreakdown', rates.map((r) => `${portalRate(r.tsuat ?? r.ltsuat)}: ${money(r.thtien)} / thuế ${money(r.tthue)}`).join('; ')),
      lookupCode: keep('lookupCode', info.read('Mã tra cứu', 'MaTraCuu', 'Mã tra cứu hóa đơn', 'LookupCode', 'SearchKey', 'TransactionID')),
      lookupUrl: keep('lookupUrl', info.read('Link tra cứu', 'Website tra cứu', 'Trang tra cứu', 'LinkTraCuu', 'LookupUrl', 'SearchUrl', 'PortalLink') || PROVIDER_LOOKUP[get('msttcgp').split('-')[0]] || ''),
      sellerAddress: keep('sellerAddress', get('nbdchi')),
      sellerPhone: keep('sellerPhone', get('nbsdthoai')),
      sellerFax: keep('sellerFax', get('nbfax')),
      sellerEmail: keep('sellerEmail', get('nbdctdtu')),
      sellerWebsite: keep('sellerWebsite', get('nbwebsite')),
      sellerBankAccount: keep('sellerBankAccount', get('nbstkhoan', 'nbstknhang')),
      sellerBank: keep('sellerBank', get('nbtnhang')),
      sellerStore: keep('sellerStore', [get('nbmchang'), get('nbtchang')].filter(Boolean).join(' - ')),
      buyerAddress: keep('buyerAddress', get('nmdchi')),
      buyerCode: keep('buyerCode', get('nmmkhang', 'mkhang')),
      buyerPerson: keep('buyerPerson', get('nmhvtnmhang', 'nmtnmua')),
      buyerPhone: keep('buyerPhone', get('nmsdthoai')),
      buyerEmail: keep('buyerEmail', get('nmdctdtu')),
      buyerBankAccount: keep('buyerBankAccount', get('nmstkhoan', 'nmstknhang')),
      buyerBank: keep('buyerBank', get('nmtnhang')),
      buyerCitizenId: keep('buyerCitizenId', get('nmcccdan', 'nmcmnd')),
      buyerPassport: keep('buyerPassport', get('nmshchieu')),
      tradeDiscount: keep('tradeDiscount', amount('ttcktmai')),
      nonTaxable: keep('nonTaxable', amount('tgtkcthue')),
      otherAmount: keep('otherAmount', amount('tgtkhac')),
      amountInWords: keep('amountInWords', get('tgtttbchu') || info.read('TotalAmountInWordsVN', 'Tổng tiền thanh toán bằng chữ')),
      xmlNote: keep('xmlNote', get('gchu') || info.read('Ghi chú', 'GhiChu', 'Note')),
      creator: keep('creator', info.read('Người lập', 'Người lập hóa đơn', 'NguoiLap', 'CreatedBy')),
      otherInfo: keep('otherInfo', info.rest()),
    };
    if (!invoice.extra.relatedShdon) Object.assign(invoice.extra, this.originalOf(detail));
  }

  /**
   * Hóa đơn gốc mà hóa đơn này thay thế / điều chỉnh, có cả ở dòng danh sách lẫn chi tiết của cổng.
   * Tên trường lấy từ chính mã giao diện của cổng (29/12/2026): khmshdgoc, khhdgoc, shdgoc, tdlhdgoc, lddctthe (lý do); tchat 2 = thay thế, 3 = điều chỉnh.
   */
  private originalOf(row: Record<string, unknown>): Partial<PortalInvoiceExtra> {
    const number = str(row.shdgoc);
    const series = str(row.khhdgoc);
    if (!number || !series) return {};
    const form = str(row.khmshdgoc);
    const day = str(row.tdlhdgoc);
    const date = day ? portalDate(day.length === 10 ? `${day}T00:00:00+07:00` : row.tdlhdgoc) : '';
    const kind = [num(row.tchat), num(row.tthai)].find((value) => value === 2 || value === 3);
    const note = str(row.lddctthe);
    return {
      relationType: kind === 2 ? 1 : kind === 3 ? 2 : undefined,
      relatedKhmshdon: form,
      relatedKhhdon: series,
      relatedShdon: number.replace(/^0+(?=\d)/, ''),
      relatedDate: date,
      relatedNote: note,
      relatedRef: [form, series, number].filter(Boolean).join('/') + (date ? ` ngày ${date}` : '') + (kind === 2 ? ' (thay thế)' : kind === 3 ? ' (điều chỉnh)' : ''),
      relatedInvoice: `${kind === 2 ? 'Thay thế' : kind === 3 ? 'Điều chỉnh' : 'Liên quan'} HĐ ${form}${series} số ${number}${date ? ` ngày ${date}` : ''}${note ? ` (${note})` : ''}`,
    };
  }

  /** Ngày ký / ngày cấp mã khác ngày lập (theo quy định phải cùng ngày hoặc cấp mã ngay sau khi ký). */
  private dateWarnings(invoice: PortalInvoice) {
    const warnings: string[] = [];
    /** Lệch so với ngày lập: "(2 ngày sau)" / "(1 ngày trước)"; không đọc được ngày thì bỏ phần trong ngoặc. */
    const offset = (date: string) => {
      const from = this.dayValue(invoice.issueDate), to = this.dayValue(date);
      if (!from || !to) return '';
      const days = Math.round((to - from) / 86_400_000);
      return days ? ` (${Math.abs(days)} ngày ${days > 0 ? 'sau' : 'trước'})` : '';
    };
    if (invoice.signDate && invoice.issueDate && invoice.signDate !== invoice.issueDate) warnings.push(`Ngày ký ${invoice.signDate} khác ngày lập${offset(invoice.signDate)}`);
    if (invoice.codeDate && invoice.issueDate && invoice.codeDate !== invoice.issueDate) warnings.push(`Ngày cấp mã ${invoice.codeDate} khác ngày lập${offset(invoice.codeDate)}`);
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
    job.usedAt = Date.now();
    return job;
  }

  private view(job: PortalJob, withInvoices = true) {
    // token KHÔNG bao giờ ra ngoài; nhật ký (tới 5.000 dòng) xem riêng qua queue/:id/log — không gửi kèm mỗi lần hỏi tiến độ.
    const { xml, ownerId: _owner, token: _token, log: _log, logBase: _logBase, usedAt: _usedAt, ...rest } = job;
    // Đang xếp hàng: cho biết còn mấy người trước mình (0 = sắp tới lượt) và đang có mấy lượt chạy.
    const queueAhead = job.status === 'QUEUED' ? Math.max(0, this.waiting.indexOf(job.id)) : undefined;
    return {
      ...rest,
      xmlCount: xml.size,
      invoices: withInvoices || job.status !== 'RUNNING' ? job.invoices : [],
      invoiceCount: job.invoices.length,
      queueAhead,
      runningCount: this.running.size,
      maxConcurrent: MAX_CONCURRENT,
      runnerOnline: this.runnerOnline(),
    };
  }

  private cleanup() {
    const now = Date.now();
    let released = false;
    for (const [id, job] of this.jobs) {
      const active = job.status === 'QUEUED' || job.status === 'RUNNING';
      // Lượt máy chạy mất liên lạc / kẹt không tiến triển / quá giờ → báo lỗi (nói rõ lý do), nhả hàng cho lượt kế.
      // Máy chạy còn sống thì nhịp báo sống kế tiếp nhận cancelled → tự bấm Dừng và nhận lượt mới.
      const verdict = runnerVerdict(job, now);
      if (verdict) {
        job.status = 'FAILED';
        job.error = verdict;
        job.phase = verdict.slice(0, 300);
        job.finishedAt = now;
        this.addLog(job, `[Máy chủ] Cắt lượt: ${verdict}`);
        this.notifyOwner(job, false, verdict);
        this.versionRunnerJob(job, false, verdict.split('\n')[0].slice(0, 300)); // phần đã lấy vẫn trong phiên → chụp bản
        this.running.delete(id);
        this.runnerKeys.delete(id); this.runnerBase.delete(id); this.runnerDetail.delete(id);
        released = true;
      }
      if (active ? (job.lastSeen || job.createdAt) < now - ACTIVE_TTL_MS : Math.max(job.finishedAt || 0, job.usedAt || 0, job.createdAt) < now - JOB_TTL_MS) {
        this.jobs.delete(id);
        this.dequeue(id); // lỡ còn trong hàng chờ thì bỏ ra
        this.running.delete(id);
        this.runnerKeys.delete(id); this.runnerBase.delete(id); this.runnerDetail.delete(id);
      }
    }
    // Vừa nhả chỗ chạy của lượt máy chạy bị cắt → gọi người kế trong hàng (pump không gọi lại cleanup, không lặp).
    if (released) this.pump();
  }
}
