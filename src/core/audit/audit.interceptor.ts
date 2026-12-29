import { CallHandler, ExecutionContext, HttpException, Injectable, NestInterceptor } from '@nestjs/common';
import { ConfigService } from '@nestjs/config';
import type { Response } from 'express';
import * as path from 'path';
import { Observable, catchError, from, switchMap, tap, throwError } from 'rxjs';
import type { AuthRequest, UserView } from '../auth/auth.types';
import { CompanySnapshot, aliasLabel, countChange, diffById, diffSettings, preview, readCompany, ruleLabel } from './audit-changes';
import { AuditService } from './audit.service';
import { describeAgent, lookupDevice } from './device-lookup';

interface Described {
  action: string;
  summary: string;
  entityType?: string;
  entityId?: string;
  /** Lưu liên tục (tự lưu phiên) → gộp thành một dòng. */
  coalesce?: boolean;
  /** Gộp trong bao nhiêu phút (mặc định 10). */
  coalesceMinutes?: number;
}

/**
 * MÁY CHẠY HÓA ĐƠN: mỗi lượt chỉ 1 dòng nhật ký (trước đây mỗi lần báo tiến độ / gửi hóa đơn về là 1 dòng → chạy
 * 1000 hóa đơn trôi hết nhật ký). Nhận lượt → ghi dòng; gửi hóa đơn về / xong → cập nhật CHÍNH dòng đó (khóa = mã lượt).
 * Tên công ty + khoảng ngày nhớ lúc nhận lượt (máy chủ khởi động lại giữa lượt thì chỉ còn mã lượt).
 */
const RUNNER_ACTION = 'invoice_sync.runner';
const RUNNER_COALESCE_MINUTES = 24 * 60;
const runnerLabels = new Map<string, string>();
const runnerLabel = (id: string) => runnerLabels.get(id) || `lượt #${id}`;
function rememberRunner(id: string, label: string) {
  runnerLabels.set(id, label);
  if (runnerLabels.size > 500) runnerLabels.delete(runnerLabels.keys().next().value as string); // giữ gọn bộ nhớ
}
const firstLine = (value: unknown) => String(value || '').split('\n')[0].slice(0, 200);

type Body = Record<string, unknown> | undefined;

/** Dữ liệu thêm để mô tả cụ thể: công ty trước / sau khi sửa, tên file trả về. */
interface Context {
  before: CompanySnapshot | null;
  after: CompanySnapshot | null;
  /** Tên file máy chủ trả về (header Content-Disposition) khi xuất / tải file. */
  download: string;
}

const CATALOG_LABELS: Record<string, string> = { customers: 'khách hàng', suppliers: 'nhà cung cấp', employees: 'nhân viên' };
const LIST_LABELS: Record<string, string> = {
  customers: 'danh mục khách hàng', suppliers: 'danh mục nhà cung cấp', employees: 'danh mục nhân viên', 'bank-accounts': 'danh sách tài khoản ngân hàng',
  sales: 'sổ bán hàng', purchases: 'sổ mua hàng', items: 'danh sách hàng hóa, dịch vụ',
};
const EXPORT_LABELS: Record<string, string> = {
  receipts: 'Phiếu thu tiền gửi',
  payments: 'Phiếu chi tiền gửi',
  'cash-receipts': 'Phiếu thu tiền mặt',
  'cash-payments': 'Phiếu chi tiền mặt',
  'new-objects': 'Danh sách đối tượng mới',
  statement: 'Sao kê chi tiết',
  all: 'Sao kê + chứng từ (.zip)',
  'purchase-voucher': 'Chứng từ mua hàng',
  'purchase-voucher-sme': 'Chứng từ mua hàng (.zip)',
  'sales-voucher': 'Chứng từ bán hàng',
  rows: 'Bảng kê',
  'catalog-templates': 'Danh mục mới (.zip)',
};
const FEATURE_LABELS: Record<string, string> = { statement: 'Sao kê ngân hàng', invoices: 'Hóa đơn điện tử', invoiceSync: 'Đồng bộ hóa đơn', labor: 'Thông tin người lao động', stockIssue: 'Phiếu xuất kho PDF → Excel', compare: 'So sánh file hóa đơn', debt: 'Đối soát công nợ' };
const CONTROL_LABELS: Record<string, string> = { pause: 'Tạm dừng', resume: 'Tiếp tục', cancel: 'Hủy' };
const INVOICE_KINDS: Record<string, string> = { purchase: 'mua vào', sold: 'bán ra' };
const UPLOAD_GROUPS: Record<string, string> = { purchase: 'mua vào', sold: 'bán ra', files: '' };

/** Tệp tải lên: FileInterceptor (file), FilesInterceptor (mảng) hoặc FileFieldsInterceptor (nhóm theo tên ô). */
function uploads(request: AuthRequest): { name: string; group: string }[] {
  const decode = (file: Express.Multer.File) => Buffer.from(file.originalname, 'latin1').toString('utf8');
  const list: { name: string; group: string }[] = request.file ? [{ name: decode(request.file), group: '' }] : [];
  const files = request.files as Express.Multer.File[] | Record<string, Express.Multer.File[]> | undefined;
  if (Array.isArray(files)) list.push(...files.map((file) => ({ name: decode(file), group: '' })));
  else if (files) for (const [group, items] of Object.entries(files)) list.push(...(items || []).map((file) => ({ name: decode(file), group })));
  return list;
}

const fileNames = (request: AuthRequest) => preview(uploads(request).map((file) => file.name), 8);
const count = (value: unknown) => (Array.isArray(value) ? value.length : 0);

/** "12 tệp (10 .xml, 1 .json, 1 .xlsx)". */
function fileStats(request: AuthRequest) {
  const files = uploads(request);
  const byExt = new Map<string, number>();
  for (const { name } of files) {
    const ext = path.extname(name).toLowerCase() || '(không đuôi)';
    byExt.set(ext, (byExt.get(ext) || 0) + 1);
  }
  const groups = [...new Set(files.map((file) => UPLOAD_GROUPS[file.group] ?? file.group).filter(Boolean))];
  return `${files.length} tệp (${[...byExt].map(([ext, n]) => `${n} ${ext}`).join(', ')})${groups.length ? ` · ô ${groups.join(', ')}` : ''}`;
}

function exportSummary(kind: string, body: Body, download: string) {
  const file = download || EXPORT_LABELS[kind] || kind;
  const rows = count(body?.rows);
  if (kind === 'new-objects') return `Xuất file ${file} (${count(body?.objects)} đối tượng)`;
  if (kind === 'statement') {
    const report = body as { accountNumber?: string; periodFrom?: string; periodTo?: string; transactions?: unknown[] } | undefined;
    return `Xuất file ${file} (${count(report?.transactions)} giao dịch, TK ${report?.accountNumber || '?'}, kỳ ${report?.periodFrom || '?'} – ${report?.periodTo || '?'})`;
  }
  if (kind === 'all') {
    const bundle = body as { statement?: { transactions?: unknown[] }; receipts?: unknown[]; payments?: unknown[]; cashReceipts?: unknown[]; cashPayments?: unknown[]; newObjects?: unknown[] } | undefined;
    const parts = [
      bundle?.statement && `sao kê chi tiết ${count(bundle.statement.transactions)} giao dịch`,
      count(bundle?.receipts) && `phiếu thu tiền gửi ${count(bundle?.receipts)} dòng`,
      count(bundle?.payments) && `phiếu chi tiền gửi ${count(bundle?.payments)} dòng`,
      count(bundle?.cashReceipts) && `phiếu thu tiền mặt ${count(bundle?.cashReceipts)} dòng`,
      count(bundle?.cashPayments) && `phiếu chi tiền mặt ${count(bundle?.cashPayments)} dòng`,
      count(bundle?.newObjects) && `đối tượng mới ${count(bundle?.newObjects)}`,
    ].filter(Boolean);
    return `Xuất file ${file} gồm: ${parts.join(', ') || '(trống)'}`;
  }
  if (kind === 'purchase-voucher-sme') return `Xuất file ${file} (nhập kho ${count(body?.stockRows)} dòng, không qua kho ${count(body?.noStockRows)} dòng)`;
  if (kind === 'catalog-templates') return `Xuất file ${file} (${count(body?.suppliers)} nhà cung cấp, ${count(body?.customers)} khách hàng, ${count(body?.items)} hàng hóa)`;
  return `Xuất file ${file} (${rows} dòng)`;
}

/**
 * POST chỉ ĐỌC (tính dòng để hiển thị, đọc file người dùng chọn rồi trả về, chưa lưu gì): không ghi nhật ký.
 * Nhật ký chỉ giữ thao tác thay đổi dữ liệu (+ xuất file, gọi AI tốn lượt).
 */
const READ_ONLY = new Set([
  'POST /tax-portal/sync/:id/sales-rows',
  'POST /tax-portal/sync/:id/purchase-rows',
  'POST /companies/rules/import',
  'POST /compare/parse',
  'POST /statement/transfers',
  'POST /system-update/check',
  'POST /stock-issue/excel-layout',
  'POST /stock-issue/excel-sample',
  'POST /stock-issue/doc-prompt',
]);

/** Mô tả thao tác theo method + đường dẫn route. Trả null = không ghi (vd GET). Không bao giờ đọc mật khẩu / token. */
export function describe(method: string, routePath: string, request: AuthRequest, body: Body, result: unknown, context: Context): Described | null {
  const params = Object.fromEntries(
    Object.entries(request.params || {}).map(([key, value]) => [key, Array.isArray(value) ? value.join('/') : String(value)]),
  ) as Record<string, string>;
  const route = `${method} ${routePath.replace(/^\/api/, '')}`;
  if (READ_ONLY.has(route)) return null;
  const company = { entityType: 'company', entityId: params.id };
  const { before, after, download } = context;
  const resultUser = result as Partial<UserView> | undefined;
  switch (route) {
    case 'POST /auth/login': return { action: 'auth.login', summary: `Đăng nhập (${String(body?.email || '')})` };
    case 'POST /auth/register': return { action: 'auth.register', summary: `Đăng ký tài khoản ${String(body?.email || '')}`, entityType: 'user', entityId: resultUser?.id ? String(resultUser.id) : undefined };
    case 'POST /auth/logout': return { action: 'auth.logout', summary: 'Đăng xuất' };
    case 'POST /auth/logout-all': return { action: 'auth.logout_all', summary: 'Đăng xuất tất cả thiết bị' };
    case 'POST /auth/change-password': return { action: 'auth.change_password', summary: 'Tự đổi mật khẩu' };
    case 'POST /auth/users': return { action: 'user.create', summary: `Tạo tài khoản ${String(body?.email || '')} (${String(body?.role || 'USER')})`, entityType: 'user' };
    case 'PATCH /auth/users/:id': {
      const changes = [body?.role && `quyền ${body.role}`, body?.status && `trạng thái ${body.status}`, body?.name && `tên "${body.name}"`].filter(Boolean).join(', ');
      return { action: 'user.update', summary: `Cập nhật người dùng #${params.id}: ${changes}`, entityType: 'user', entityId: params.id };
    }
    case 'PATCH /auth/users/:id/password': return { action: 'user.reset_password', summary: `Đặt lại mật khẩu người dùng #${params.id}`, entityType: 'user', entityId: params.id };
    case 'POST /auth/users/:id/logout': return { action: 'user.force_logout', summary: `Buộc đăng xuất người dùng #${params.id}`, entityType: 'user', entityId: params.id };
    case 'PUT /auth/access/:id': return { action: 'user.company_access', summary: `Phân ${count(body?.companyIds)} công ty cho người dùng #${params.id}`, entityType: 'user', entityId: params.id };
    case 'DELETE /auth/users/:id': return { action: 'user.delete', summary: `Xóa người dùng #${params.id}`, entityType: 'user', entityId: params.id };

    case 'POST /statement/extract': return { action: 'statement.extract', summary: `Bóc tách sao kê: ${fileNames(request)}${body?.force === 'true' ? ' (đọc lại bằng AI)' : ''}` };
    case 'POST /statement/extract/:jobId/:action': return { action: `statement.${params.action}`, summary: `${CONTROL_LABELS[params.action] || params.action} bóc tách` };
    case 'POST /invoices/extract': return { action: 'invoice.extract', summary: `Đọc hóa đơn: ${fileNames(request)}` };

    case 'POST /companies': return { action: 'company.create', summary: `Tạo công ty "${String(body?.name || '')}"`, entityType: 'company', entityId: (result as { id?: string })?.id };
    case 'PUT /companies/:id/tax-code': return { action: 'company.tax_code', summary: `Gắn MST ${String(body?.taxCode || '(bỏ)')} cho công ty "${before?.name || '?'}"`, ...company };
    case 'PATCH /companies/:id': return { action: 'company.rename', summary: `Đổi tên công ty "${before?.name || '?'}" → "${String(body?.name || '')}"`, ...company };
    case 'DELETE /companies/:id': return { action: 'company.delete', summary: `Xóa công ty "${before?.name || (result as { name?: string })?.name || '?'}" (vào thùng rác, khôi phục được)`, ...company };
    case 'POST /companies/trash/:id/restore': return { action: 'company.restore', summary: `Khôi phục công ty "${(result as { name?: string })?.name || '?'}" từ thùng rác`, ...company };
    case 'PUT /companies/:id/lists/:kind': return { action: 'company.list_save', summary: `Sửa ${LIST_LABELS[params.kind] || params.kind} trên bảng (${count(body?.rows)} dòng)`, ...company };
    case 'POST /companies/:id/catalog/:kind': {
      const key = params.kind as 'customers' | 'suppliers' | 'employees';
      const label = CATALOG_LABELS[params.kind] || params.kind;
      return { action: 'company.catalog', summary: `Nhập danh mục ${label} từ file ${fileNames(request)}${after ? `: ${countChange(before?.[key], after[key], label)}` : ''}`, ...company };
    }
    case 'POST /companies/:id/catalog-items':
      return { action: 'company.catalog_items', summary: `Nhập danh sách hàng hóa, dịch vụ từ file ${fileNames(request)}${after ? `: ${countChange(before?.items, after.items, 'mặt hàng')}` : ''}`, ...company };
    case 'POST /companies/:id/bank-accounts':
      return { action: 'company.bank_accounts', summary: `Nhập danh sách tài khoản ngân hàng từ file ${fileNames(request)}${after ? `: ${countChange(before?.bankAccounts, after.bankAccounts, 'tài khoản')}` : ''}`, ...company };
    case 'POST /companies/:id/ledger/:kind': {
      const sales = params.kind === 'sales';
      const rows = after ? `: ${countChange(sales ? before?.sales : before?.purchases, sales ? after.sales : after.purchases, 'dòng')}` : '';
      return { action: 'company.ledger', summary: `Nhập sổ ${sales ? 'bán hàng' : 'mua hàng'} từ file ${fileNames(request)}${rows}`, ...company };
    }
    case 'POST /companies/:id/objects': {
      const names = ((body?.objects as { code?: string; name?: string }[]) || []).map((item) => `${item.code || ''} ${item.name || ''}`.trim());
      return { action: 'company.objects', summary: `Thêm ${names.length} đối tượng mới vào danh mục: ${preview(names)}`, ...company };
    }
    case 'PUT /companies/:id/rules':
      return { action: 'company.rules', summary: `Lưu quy tắc hạch toán — ${after ? diffById(before?.rules, after.rules, ruleLabel) : '?'} (tổng ${count(after?.rules ?? body?.rules)} quy tắc)`, ...company };
    case 'PUT /companies/:id/settings':
      return { action: 'company.settings', summary: `Lưu cài đặt công ty — ${after ? diffSettings(before?.settings, after.settings) : '?'}`, ...company };
    case 'PUT /companies/:id/aliases':
      return { action: 'company.aliases', summary: `Lưu bảng viết tắt — ${after ? diffById(before?.aliases, after.aliases, aliasLabel) : '?'} (tổng ${count(after?.aliases ?? body?.aliases)} dòng)`, ...company };
    case 'PUT /companies/:id/preferred-codes':
      return { action: 'company.preferred_code', summary: body?.code ? `Ghi nhớ mã đối tượng ${String(body.code)} cho tên "${String(body?.nameKey || '')}"` : `Bỏ mã đã nhớ cho tên "${String(body?.nameKey || '')}"`, ...company };
    case 'POST /companies/rules/export': return { action: 'company.rules_export', summary: `Xuất file ${download || 'Quy_tac_hach_toan.xlsx'} (${count(body?.rules)} quy tắc)` };

    case 'POST /export/:kind':
    case 'POST /export/receipts':
    case 'POST /export/payments':
    case 'POST /export/cash-receipts':
    case 'POST /export/cash-payments':
    case 'POST /export/new-objects':
    case 'POST /export/statement':
    case 'POST /export/all':
    case 'POST /export/purchase-voucher':
    case 'POST /export/purchase-voucher-sme':
    case 'POST /export/sales-voucher':
    case 'POST /export/rows':
    case 'POST /export/catalog-templates': {
      const kind = params.kind || routePath.split('/').pop() || '';
      return { action: `export.${kind}`, summary: exportSummary(kind, body, download) };
    }

    case 'POST /tax-portal/login': return { action: 'taxportal.login', summary: `Đăng nhập cổng hóa đơn điện tử (MST ${String(body?.username || '?')})` };
    case 'POST /tax-portal/logout': return { action: 'taxportal.logout', summary: 'Đăng xuất cổng hóa đơn điện tử' };
    case 'POST /tax-portal/sync': {
      const kinds = ((body?.kinds as string[]) || []).map((kind) => INVOICE_KINDS[kind] || kind).join(', ') || '?';
      return { action: 'taxportal.sync', summary: `Đồng bộ hóa đơn ${kinds} từ ${String(body?.from || '?')} đến ${String(body?.to || '?')}` };
    }
    case 'POST /tax-portal/sync/:id/cancel': return { action: 'taxportal.cancel', summary: 'Hủy đồng bộ hóa đơn' };
    case 'POST /tax-portal/import': return { action: 'taxportal.import', summary: `Nhập hóa đơn tải từ cổng thuế: ${fileStats(request)} — ${fileNames(request)}` };
    case 'POST /tax-portal/sync/:id/purchase-voucher': return { action: 'taxportal.purchase_voucher', summary: `Xuất file ${download || 'Mua_hang_trong_nuoc.xlsx'} (chứng từ mua hàng)` };
    case 'POST /tax-portal/pdf-zip': return { action: 'taxportal.pdf_zip', summary: `Tải gói PDF hóa đơn gốc ${download || 'Hoa_don_PDF_goc.zip'} (${uploads(request).length} tệp PDF)` };

    // Không ghi tên / số CCCD vào nhật ký: chỉ số ảnh, số người.
    case 'PUT /labor/settings': return { action: 'labor.settings', summary: `Đổi cài đặt thẻ người lao động: tự đặt tên file Word = ${body?.customWordName === true ? 'bật' : 'tắt'}` };
    case 'POST /labor/read': return { action: 'labor.read', summary: `Đọc ảnh CCCD bằng AI: ${uploads(request).length} ảnh` };
    case 'POST /labor/surnames': return { action: 'labor.surname_add', summary: `Thêm họ "${String(body?.name || '')}" vào bảng họ`, entityType: 'labor_surname' };
    case 'DELETE /labor/surnames/:id': return { action: 'labor.surname_delete', summary: `Xóa họ #${params.id} khỏi bảng họ`, entityType: 'labor_surname', entityId: params.id };
    case 'PUT /stock-issue/forms/:companyId': return { action: 'stock_issue.form_save', summary: `Lưu mẫu đọc phiếu xuất kho PDF (${String(body?.source || 'manual')}${body?.sampleName ? `, phiếu mẫu ${String(body.sampleName)}` : ''})`, entityType: 'company', entityId: params.companyId };
    case 'DELETE /stock-issue/forms/:companyId': return { action: 'stock_issue.form_delete', summary: 'Xóa mẫu đọc phiếu xuất kho PDF', entityType: 'company', entityId: params.companyId };
    case 'PUT /debt/forms/:companyId': return { action: 'debt.form_save', summary: `Lưu mẫu cột ${body?.kind === 'sales' ? 'danh sách hóa đơn bán ra' : 'sao kê'} của Đối soát công nợ (${String(body?.sampleName || '')})`, entityType: 'company', entityId: params.companyId };
    case 'DELETE /debt/forms/:companyId/:id': return { action: 'debt.form_delete', summary: 'Xóa mẫu cột của Đối soát công nợ', entityType: 'company', entityId: params.companyId };
    case 'POST /stock-issue/learn': return { action: 'stock_issue.learn', summary: `AI đọc phiếu xuất kho mẫu để lập mẫu đọc (${count(body?.lines)} dòng chữ)` };
    case 'POST /stock-issue/export': return { action: 'stock_issue.export', summary: `Xuất file ${download || 'Phieu_Xuat_Kho.xlsx'} (${count(body?.slips)} phiếu xuất kho)` };
    case 'POST /stock-issue/learn-doc': return { action: 'stock_issue.learn_doc', summary: 'AI đọc PDF mẫu + Excel mẫu để lập mẫu đọc tổng quát' };
    case 'POST /stock-issue/learn-scan': return { action: 'stock_issue.learn_scan', summary: 'AI đọc phiếu mẫu ảnh chụp để lập mẫu đọc' };
    case 'POST /stock-issue/read-scan': return { action: 'stock_issue.read_scan', summary: `Đọc trang giấy tờ ảnh chụp bằng AI: ${uploads(request).length} trang`, entityType: 'company', entityId: String(body?.companyId || '') };
    case 'POST /stock-issue/export-doc': return { action: 'stock_issue.export_doc', summary: `Xuất file ${download || 'Tong_hop.xlsx'} (mẫu tổng quát)` };
    case 'POST /labor/export': return { action: 'labor.export', summary: `Xuất file ${download || 'THONG_TIN_NGUOI_LAO_DONG.xlsx'} (${count(body?.rows)} người lao động)` };

    case 'POST /sessions': return { action: 'session.create', summary: `Tạo phiên làm việc "${String(body?.name || '')}"`, entityType: 'session', entityId: (result as { id?: string })?.id };
    case 'PUT /sessions/:id': return { action: 'session.save', summary: `Lưu phiên làm việc "${String(body?.name || '')}"`, entityType: 'session', entityId: params.id, coalesce: true };
    case 'DELETE /sessions/:id': return { action: 'session.delete', summary: 'Xóa phiên làm việc', entityType: 'session', entityId: params.id };

    // Phiên hóa đơn gom nhiều tháng. "open" chỉ đọc phiên → không ghi.
    case 'POST /invoice-sessions/open': return null;
    case 'POST /invoice-sessions/append': {
      const total = (result as { session?: { invoiceCount?: number } } | undefined)?.session?.invoiceCount;
      return { action: 'invoice_session.append', summary: `Gộp hóa đơn vào phiên năm ${String(body?.year || '?')}${total !== undefined ? ` (phiên có ${total} hóa đơn)` : ''}`, entityType: 'company', entityId: String(body?.companyId || '') };
    }
    case 'DELETE /invoice-sessions/:sessionId/month/:month': return { action: 'invoice_session.remove_month', summary: `Bỏ hóa đơn tháng ${params.month} khỏi phiên hóa đơn`, entityType: 'invoice_session', entityId: params.sessionId };
    case 'POST /invoice-sessions/versions': return null; // chụp bản sau lần lấy (đã ghi ở lần gộp)
    case 'PATCH /invoice-sessions/versions/:versionId': {
      const parts = [body?.starred === true && 'gắn sao (không tự xóa)', body?.starred === false && 'bỏ sao', typeof body?.note === 'string' && 'sửa ghi chú'].filter(Boolean).join(', ');
      return { action: 'invoice_session.version_update', summary: `Bản phiên hóa đơn: ${parts || 'cập nhật'}`, entityType: 'invoice_session_version', entityId: params.versionId };
    }
    case 'DELETE /invoice-sessions/versions/:versionId': return { action: 'invoice_session.version_delete', summary: 'Xóa một bản của phiên hóa đơn', entityType: 'invoice_session_version', entityId: params.versionId };
    case 'POST /invoice-sessions/versions/:versionId/restore': return { action: 'invoice_session.version_restore', summary: 'Dùng lại một bản của phiên hóa đơn (bảng phiên trở về bản đó)', entityType: 'invoice_session_version', entityId: params.versionId };
    case 'DELETE /invoice-sessions/:sessionId': return { action: 'invoice_session.delete', summary: 'Xóa phiên hóa đơn', entityType: 'invoice_session', entityId: params.sessionId };
    case 'PUT /invoice-sessions/settings': return { action: 'invoice_session.settings', summary: `Đặt tự xóa phiên hóa đơn sau ${String(body?.keepDays || '?')} ngày không sửa` };
    // Nhân viên đẩy lượt cho máy chủ chạy (KHÔNG ghi mật khẩu).
    case 'POST /tax-portal/push': {
      const kinds = ((body?.kinds as string[]) || []).map((kind) => INVOICE_KINDS[kind] || kind).join(', ') || '?';
      // Tên công ty lấy từ lượt máy chủ đã nhận (đã kiểm theo companyId); tên trình duyệt gửi lên không tin được. Lỗi thì câu báo lỗi đã nêu rõ.
      const company = (result as { companyName?: string } | undefined)?.companyName;
      return { action: 'invoice_sync.push', summary: `Đẩy lượt lấy hóa đơn ${kinds} lên máy chủ chạy: ${company ? `${company} ` : ''}(MST ${String(body?.username || '?')}), ${String(body?.from || '?')} → ${String(body?.to || '?')}`, entityType: 'company', entityId: String(body?.companyId || '') || undefined };
    }
    // Máy chạy hỏi việc mỗi 10 giây / báo tiến độ mỗi 30 giây: không ghi (lượt đã có 1 dòng riêng, cập nhật bên dưới).
    case 'POST /tax-portal/runner/claim': {
      const job = (result as { job?: { id?: string; companyName?: string; username?: string; from?: string; to?: string } | null } | undefined)?.job;
      if (!job?.id) return null;
      const label = `${job.companyName || `MST ${job.username || '?'}`} (${job.from || '?'} → ${job.to || '?'})`;
      rememberRunner(String(job.id), label);
      return { action: RUNNER_ACTION, summary: `Máy chạy hóa đơn: ${label} — đang chạy`, entityType: 'runner_job', entityId: String(job.id), coalesce: true, coalesceMinutes: RUNNER_COALESCE_MINUTES };
    }
    case 'POST /tax-portal/runner/:id/progress': return null;
    case 'POST /tax-portal/notices/:id/seen': return null; // bấm OK bảng báo lượt xong
    case 'POST /tax-portal/runner/:id/import': {
      const saved = (result as { saved?: number } | undefined)?.saved;
      return { action: RUNNER_ACTION, summary: `Máy chạy hóa đơn: ${runnerLabel(params.id)} — đang chạy${saved !== undefined ? `, đã lưu ${saved} hóa đơn vào phiên` : ''}`, entityType: 'runner_job', entityId: params.id, coalesce: true, coalesceMinutes: RUNNER_COALESCE_MINUTES };
    }
    case 'POST /tax-portal/runner/:id/finish': {
      const outcome = body?.ok ? `XONG${body?.summary ? `: ${firstLine(body.summary)}` : ''}` : `LỖI: ${firstLine(body?.error) || 'không rõ'}`;
      return { action: RUNNER_ACTION, summary: `Máy chạy hóa đơn: ${runnerLabel(params.id)} — ${outcome}`, entityType: 'runner_job', entityId: params.id, coalesce: true, coalesceMinutes: RUNNER_COALESCE_MINUTES };
    }
    case 'POST /tax-portal/queue/:id/stop': return { action: 'invoice_sync.stop', summary: `Dừng lượt lấy hóa đơn trong hàng chờ: ${runnerLabel(params.id)}`, entityType: 'runner_job', entityId: params.id };
    case 'PUT /tax-portal/fetch-mode': return { action: 'invoice_sync.fetch_mode', summary: `Đổi cách máy chạy lấy hóa đơn sang ${body?.mode === 'detail' ? 'chỉ xem chi tiết (không tải XML)' : 'tải XML'}` };
    case 'PUT /tax-portal/show-no-xml': return { action: 'invoice_sync.show_no_xml', summary: body?.show === false ? 'Ẩn thẻ "Không có XML" với nhân viên' : 'Hiện thẻ "Không có XML" với nhân viên' };
    case 'PUT /tax-portal/skip-fetched': return { action: 'invoice_sync.skip_fetched', summary: body?.skip === false ? 'Tắt bỏ qua hóa đơn đã lấy (lấy lại hết từ cổng)' : 'Bật bỏ qua hóa đơn đã lấy' };
    case 'PUT /tax-portal/mode': return { action: 'invoice_sync.mode', summary: `Chuyển chế độ lấy hóa đơn sang ${body?.mode === 'server' ? 'máy chủ tự chạy' : 'tiện ích trên máy nhân viên'}` };

    case 'PUT /features/admin/:id': return { action: 'feature.visibility_admin', summary: `${body?.visible ? 'Hiện' : 'Ẩn'} card "${FEATURE_LABELS[params.id] || params.id}" với tài khoản quản trị`, entityType: 'feature', entityId: params.id };
    case 'PUT /features/:id': return { action: 'feature.visibility', summary: `${body?.visible ? 'Hiện' : 'Ẩn'} card "${FEATURE_LABELS[params.id] || params.id}" trên trang chủ`, entityType: 'feature', entityId: params.id };

    case 'POST /extensions/:slot': return { action: 'extension.upload', summary: `Đẩy tệp tiện ích (${params.slot}): ${fileNames(request)}`, entityType: 'extension', entityId: params.slot };
    case 'DELETE /extensions/:slot': return { action: 'extension.remove', summary: `Bỏ tệp tiện ích đã đẩy (${params.slot})`, entityType: 'extension', entityId: params.slot };

    case 'PUT /system-update/schedule': return { action: 'system.update.schedule', summary: `Đổi cài đặt tự cập nhật máy chủ: ${body?.enabled === false ? 'TẮT' : `BẬT lúc ${body?.time}`}` };
    case 'POST /system-update/start': return { action: 'system.update', summary: 'Bấm cập nhật phần mềm máy chủ lên bản mới nhất' };


    case 'POST /keys': return { action: 'key.add', summary: 'Thêm API key Gemini', entityType: 'key' };
    case 'PATCH /keys/:id': return { action: 'key.update', summary: `Sửa API key #${params.id}${body?.status ? ` (${body.status})` : ''}`, entityType: 'key', entityId: params.id };
    case 'DELETE /keys/:id': return { action: 'key.delete', summary: `Xóa API key #${params.id}`, entityType: 'key', entityId: params.id };
  }
  if (method === 'GET') return null;
  return { action: 'other', summary: `Thao tác khác: ${route}` };
}

/** Thao tác sửa một công ty: đọc tệp công ty trước và sau để ghi rõ thêm / sửa / xóa gì. */
const COMPANY_CHANGE = /^\/api\/companies\/:id(\/|$)/;

/** Ghi nhật ký mọi thao tác thay đổi dữ liệu (thành công lẫn thất bại), kèm người làm, IP, đối tượng. */
@Injectable()
export class AuditInterceptor implements NestInterceptor {
  private readonly dataDir: string;

  constructor(
    private readonly audit: AuditService,
    config: ConfigService,
  ) {
    this.dataDir = path.resolve(config.get<string>('DATA_DIR') || 'data');
  }

  intercept(context: ExecutionContext, next: CallHandler): Observable<unknown> {
    if (context.getType() !== 'http') return next.handle();
    const request = context.switchToHttp().getRequest<AuthRequest>();
    const response = context.switchToHttp().getResponse<Response>();
    const method = request.method.toUpperCase();
    // Chỉ ghi thao tác thay đổi dữ liệu và xuất file; bỏ GET (xem, thăm dò tiến độ bóc tách…).
    if (method === 'GET' || method === 'HEAD' || method === 'OPTIONS') return next.handle();
    const routePath = (request.route?.path as string | undefined) || request.path;
    const body = request.body as Body;
    const companyId = COMPANY_CHANGE.test(routePath) ? String(request.params?.id || '') : '';

    const write = async (success: boolean, result: unknown, before: CompanySnapshot | null, error?: string) => {
      try {
        const after = success && companyId ? await readCompany(this.dataDir, companyId) : null;
        const disposition = String(response.getHeader('Content-Disposition') || '');
        const download = decodeURIComponent(/filename\*=UTF-8''([^;]+)/i.exec(disposition)?.[1] || '') || /filename="([^"]+)"/i.exec(disposition)?.[1] || '';
        const described = describe(method, routePath, request, body, result, { before, after, download });
        if (!described) return;
        // Đăng nhập / đăng ký: chưa có request.user, lấy người dùng từ kết quả trả về.
        const user = request.user || (success ? (result as UserView | undefined) : undefined);
        // IP + MAC + tên máy thực hiện (tra trong mạng nội bộ, có bộ nhớ tạm; không tra được thì để trống).
        const device = await lookupDevice(request.ip);
        await this.audit.record(
          {
            userId: user?.id ?? null,
            userEmail: user?.email ?? (typeof body?.email === 'string' ? body.email.toLowerCase() : null),
            action: described.action,
            summary: success ? described.summary : `${described.summary} — THẤT BẠI: ${error || 'lỗi'}`,
            entityType: described.entityType ?? null,
            entityId: described.entityId ?? null,
            ip: device.ip || null,
            mac: device.mac,
            // Tên máy (nếu mạng trả lời) + hệ điều hành · trình duyệt, vd "KETOAN-01 · Windows · Chrome".
            device: [device.device, describeAgent(request.headers['user-agent'])].filter(Boolean).join(' · ') || null,
            success,
          },
          { coalesce: success && described.coalesce, coalesceMinutes: described.coalesceMinutes },
        );
      } catch {
        // Lỗi ghi nhật ký không làm hỏng thao tác chính.
      }
    };

    const run = (before: CompanySnapshot | null) =>
      next.handle().pipe(
        tap((result) => void write(true, result, before)),
        catchError((error: unknown) => {
          const message = error instanceof HttpException || error instanceof Error ? error.message : String(error);
          void write(false, undefined, before, message.slice(0, 200));
          return throwError(() => error);
        }),
      );
    return companyId ? from(readCompany(this.dataDir, companyId)).pipe(switchMap(run)) : run(null);
  }
}
