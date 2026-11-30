import type { Request } from 'express';

/** ADMIN: toàn quyền; MANAGER (quản lý): thấy mọi công ty, thêm công ty, phân quyền công ty cho tài khoản; USER: chỉ công ty được phân. */
export type UserRole = 'ADMIN' | 'MANAGER' | 'USER';
export const USER_ROLES: UserRole[] = ['ADMIN', 'MANAGER', 'USER'];
/** Admin hoặc quản lý: thấy mọi công ty. */
export const isStaff = (user: { role: UserRole } | undefined | null) => user?.role === 'ADMIN' || user?.role === 'MANAGER';
/** PENDING: đã đăng ký, chờ admin duyệt; DISABLED: bị khóa. */
export type UserStatus = 'PENDING' | 'ACTIVE' | 'DISABLED';

export interface UserView {
  id: number;
  email: string;
  name: string;
  role: UserRole;
  status: UserStatus;
  /** Cách đăng nhập đã liên kết. */
  hasPassword: boolean;
  hasGoogle: boolean;
  createdAt: string;
  lastLoginAt: string | null;
}

export interface AuthRequest extends Request {
  user?: UserView;
  sessionToken?: string;
}

export const SESSION_COOKIE = 'sid';
