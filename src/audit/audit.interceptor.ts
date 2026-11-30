import { CallHandler, ExecutionContext, HttpException, Injectable, NestInterceptor } from '@nestjs/common';
import { Observable, catchError, tap, throwError } from 'rxjs';
import type { AuthRequest, UserView } from '../auth/auth.types';
import { AuditService } from './audit.service';

interface Described {
  action: string;
  summary: string;
  entityType?: string;
  entityId?: string;
  /** Lưu liên tục (tự lưu phiên) → gộp thành một dòng. */
  coalesce?: boolean;
}

type Body = Record<string, unknown> | undefined;

const CATALOG_LABELS: Record<string, string> = { customers: 'khách hàng', suppliers: 'nhà cung cấp', employees: 'nhân viên' };
const EXPORT_LABELS: Record<string, string> = {
  receipts: 'Phiếu thu tiền gửi',
  payments: 'Phiếu chi tiền gửi',
  'cash-receipts': 'Phiếu thu tiền mặt',
  'cash-payments': 'Phiếu chi tiền mặt',
  'new-objects': 'Danh sách đối tượng mới',
  statement: 'Sao kê chi tiết',
  all: 'Tất cả (.zip)',
};
const CONTROL_LABELS: Record<string, string> = { pause: 'Tạm dừng', resume: 'Tiếp tục', cancel: 'Hủy' };

const fileNames = (request: AuthRequest) => {
  const files = [request.file, ...((request.files as Express.Multer.File[] | undefined) || [])].filter(Boolean) as Express.Multer.File[];
  return files.map((file) => Buffer.from(file.originalname, 'latin1').toString('utf8')).join(', ');
};
const count = (value: unknown) => (Array.isArray(value) ? value.length : 0);

/** Mô tả thao tác theo method + đường dẫn route. Trả null = không ghi (vd GET). Không bao giờ đọc mật khẩu / token. */
function describe(method: string, path: string, request: AuthRequest, body: Body, result: unknown): Described | null {
  const params = Object.fromEntries(
    Object.entries(request.params || {}).map(([key, value]) => [key, Array.isArray(value) ? value.join('/') : String(value)]),
  ) as Record<string, string>;
  const route = `${method} ${path.replace(/^\/api/, '')}`;
  const company = { entityType: 'company', entityId: params.id };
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
    case 'PATCH /companies/:id': return { action: 'company.rename', summary: `Đổi tên công ty thành "${String(body?.name || '')}"`, ...company };
    case 'POST /companies/:id/catalog/:kind': return { action: 'company.catalog', summary: `Nhập danh mục ${CATALOG_LABELS[params.kind] || params.kind}: ${fileNames(request)}`, ...company };
    case 'POST /companies/:id/bank-accounts': return { action: 'company.bank_accounts', summary: `Nhập danh sách tài khoản ngân hàng: ${fileNames(request)}`, ...company };
    case 'POST /companies/:id/ledger/:kind': return { action: 'company.ledger', summary: `Nhập sổ ${params.kind === 'sales' ? 'bán hàng' : 'mua hàng'}: ${fileNames(request)}`, ...company };
    case 'POST /companies/:id/objects': return { action: 'company.objects', summary: `Thêm ${count(body?.objects)} đối tượng mới vào danh mục`, ...company };
    case 'PUT /companies/:id/rules': return { action: 'company.rules', summary: `Lưu quy tắc hạch toán (${count(body?.rules)} quy tắc)`, ...company };
    case 'PUT /companies/:id/settings': return { action: 'company.settings', summary: 'Lưu cài đặt công ty', ...company };
    case 'PUT /companies/:id/aliases': return { action: 'company.aliases', summary: `Lưu bảng viết tắt (${count(body?.aliases)} dòng)`, ...company };
    case 'PUT /companies/:id/preferred-codes': return { action: 'company.preferred_code', summary: `Ghi nhớ mã đối tượng ${String(body?.code || '(bỏ)')}`, ...company };
    case 'POST /companies/rules/import': return { action: 'company.rules_import', summary: `Đọc quy tắc từ Excel: ${fileNames(request)}` };
    case 'POST /companies/rules/export': return { action: 'company.rules_export', summary: 'Xuất quy tắc ra Excel' };

    case 'POST /export/:kind':
      return { action: `export.${params.kind}`, summary: `Xuất file ${EXPORT_LABELS[params.kind] || params.kind}` };

    case 'POST /sessions': return { action: 'session.create', summary: `Tạo phiên làm việc "${String(body?.name || '')}"`, entityType: 'session', entityId: (result as { id?: string })?.id };
    case 'PUT /sessions/:id': return { action: 'session.save', summary: `Lưu phiên làm việc "${String(body?.name || '')}"`, entityType: 'session', entityId: params.id, coalesce: true };
    case 'DELETE /sessions/:id': return { action: 'session.delete', summary: 'Xóa phiên làm việc', entityType: 'session', entityId: params.id };

    case 'POST /keys': return { action: 'key.add', summary: 'Thêm API key Gemini', entityType: 'key' };
    case 'PATCH /keys/:id': return { action: 'key.update', summary: `Sửa API key #${params.id}${body?.status ? ` (${body.status})` : ''}`, entityType: 'key', entityId: params.id };
    case 'DELETE /keys/:id': return { action: 'key.delete', summary: `Xóa API key #${params.id}`, entityType: 'key', entityId: params.id };
  }
  if (method === 'GET') return null;
  return { action: 'other', summary: route };
}

/** Ghi nhật ký mọi thao tác thay đổi dữ liệu (thành công lẫn thất bại), kèm người làm, IP, đối tượng. */
@Injectable()
export class AuditInterceptor implements NestInterceptor {
  constructor(private readonly audit: AuditService) {}

  intercept(context: ExecutionContext, next: CallHandler): Observable<unknown> {
    if (context.getType() !== 'http') return next.handle();
    const request = context.switchToHttp().getRequest<AuthRequest>();
    const method = request.method.toUpperCase();
    // Chỉ ghi thao tác thay đổi dữ liệu và xuất file; bỏ GET (xem, thăm dò tiến độ bóc tách…).
    if (method === 'GET' || method === 'HEAD' || method === 'OPTIONS') return next.handle();
    const path = (request.route?.path as string | undefined) || request.path;
    const body = request.body as Body;

    const write = (success: boolean, result: unknown, error?: string) => {
      const described = describe(method, path, request, body, result);
      if (!described) return;
      // Đăng nhập / đăng ký: chưa có request.user, lấy người dùng từ kết quả trả về.
      const user = request.user || (success ? (result as UserView | undefined) : undefined);
      void this.audit.record(
        {
          userId: user?.id ?? null,
          userEmail: user?.email ?? (typeof body?.email === 'string' ? body.email.toLowerCase() : null),
          action: described.action,
          summary: success ? described.summary : `${described.summary} — THẤT BẠI: ${error || 'lỗi'}`,
          entityType: described.entityType ?? null,
          entityId: described.entityId ?? null,
          ip: request.ip || null,
          success,
        },
        { coalesce: success && described.coalesce },
      );
    };

    return next.handle().pipe(
      tap((result) => write(true, result)),
      catchError((error: unknown) => {
        const message = error instanceof HttpException || error instanceof Error ? error.message : String(error);
        write(false, undefined, message.slice(0, 200));
        return throwError(() => error);
      }),
    );
  }
}
