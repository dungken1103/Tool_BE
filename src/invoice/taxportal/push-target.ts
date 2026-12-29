import { BadRequestException, ForbiddenException, NotFoundException } from '@nestjs/common';

/** Công ty nhân viên chọn khi đẩy lượt (chỉ phần cần kiểm). */
export interface PushCompany { id: string; name: string; taxCode?: string }

/** 10 số đầu của MST: chi nhánh (-001…) dùng chung MST gốc (cùng quy tắc với giao diện: lib/invoice/periods.ts). */
const taxRoot = (taxCode?: string) => String(taxCode || '').replace(/\D/g, '').slice(0, 10);

/**
 * Trước khi nhận lượt "máy chủ lấy hóa đơn": kết quả tự lưu vào phiên của công ty đã chọn, nên phải chắc
 *  1. người đẩy được phân công ty đó (allowed = null: quản trị / quản lý, mọi công ty);
 *  2. tài khoản cổng thuế đúng MST công ty đã gắn (so 10 số đầu, chi nhánh dùng chung MST gốc) — sai thì hóa đơn công ty này
 *     nằm lẫn trong phiên công ty khác. Công ty chưa gắn MST thì chưa so được, cho qua như ở chế độ tiện ích.
 */
export function assertPushTarget(allowed: Set<string> | null, companies: PushCompany[], companyId: unknown, username: unknown): PushCompany {
  const id = String(companyId || '').trim();
  if (!id) throw new BadRequestException('Chọn công ty (và năm) để máy chủ lưu kết quả vào phiên.');
  if (allowed && !allowed.has(id)) throw new ForbiddenException('Bạn chưa được phân quyền với công ty này.');
  const company = companies.find((item) => item.id === id);
  if (!company) throw new NotFoundException('Không tìm thấy công ty đã chọn (có thể đã bị xóa) — tải lại trang rồi chọn lại.');
  const login = String(username || '').trim();
  const wanted = taxRoot(company.taxCode);
  if (login && wanted && taxRoot(login) !== wanted) {
    throw new BadRequestException(`Tài khoản ${login} không phải MST của "${company.name}" (${company.taxCode}). Chọn đúng công ty hoặc sửa lại MST đăng nhập.`);
  }
  return company;
}
