import {
  BadRequestException,
  ConflictException,
  ForbiddenException,
  HttpException,
  HttpStatus,
  Injectable,
  Logger,
  NotFoundException,
  OnModuleDestroy,
  OnModuleInit,
  UnauthorizedException,
} from '@nestjs/common';
import { ConfigService } from '@nestjs/config';
import { createHash, randomBytes, scrypt, timingSafeEqual } from 'crypto';
import { Pool } from 'pg';
import { promisify } from 'util';
import { databaseUrl } from '../database/database-url';
import { USER_ROLES, UserRole, UserStatus, UserView, isStaff } from './auth.types';

const scryptAsync = promisify(scrypt) as (password: string, salt: Buffer, keylen: number) => Promise<Buffer>;

const SESSION_DAYS = 30;
const MIN_PASSWORD = 8;
/** Sai mật khẩu quá số lần trong cửa sổ thời gian → khóa đăng nhập tạm thời (theo email và theo IP). */
const MAX_FAILS_PER_EMAIL = 5;
/** Trên NAS, Docker có thể làm mọi máy hiện chung một IP → docker-compose đặt ngưỡng cao hơn. Đọc lúc dùng vì .env nạp sau. */
const maxFailsPerIp = () => Math.max(Number(process.env.LOGIN_MAX_FAILS_PER_IP) || 20, MAX_FAILS_PER_EMAIL);
const FAIL_WINDOW_MS = 15 * 60 * 1000;
const LOCK_MS = 15 * 60 * 1000;

/** Mật khẩu: ≥ 8 ký tự, có cả chữ và số, không trùng email. Trả thông báo lỗi hoặc null. */
export function passwordProblem(password: string, email = '') {
  if ((password || '').length < MIN_PASSWORD) return `Mật khẩu cần ít nhất ${MIN_PASSWORD} ký tự.`;
  if (password.length > 200) return 'Mật khẩu quá dài.';
  // Chỉ chữ không dấu, số, ký hiệu bàn phím: chữ có dấu gõ bằng bộ gõ tiếng Việt dễ khác nhau giữa các máy → không đăng nhập được.
  if (/[^\x20-\x7E]/.test(password)) return 'Mật khẩu không dùng chữ có dấu tiếng Việt (tắt bộ gõ Unikey/EVKey khi nhập).';
  if (!/[A-Za-z]/.test(password) || !/\d/.test(password)) return 'Mật khẩu cần có cả chữ và số.';
  const local = email.split('@')[0]?.toLowerCase();
  if (local && password.toLowerCase().includes(local) && local.length >= 4) return 'Mật khẩu không được chứa tên email.';
  return null;
}

interface FailRecord {
  count: number;
  firstAt: number;
  lockedUntil: number;
}

interface UserRow {
  id: number;
  email: string;
  name: string;
  password_hash: string | null;
  google_id: string | null;
  role: UserRole;
  status: UserStatus;
  created_at: Date;
  last_login_at: Date | null;
}

const toView = (row: UserRow): UserView => ({
  id: row.id,
  email: row.email,
  name: row.name,
  role: row.role,
  status: row.status,
  hasPassword: !!row.password_hash,
  hasGoogle: !!row.google_id,
  createdAt: row.created_at.toISOString(),
  lastLoginAt: row.last_login_at ? row.last_login_at.toISOString() : null,
});

const normalizeEmail = (email: string) => (email || '').trim().toLowerCase();
/** Chỉ lưu băm của token phiên: lộ CSDL cũng không dùng lại được phiên. */
const hashToken = (token: string) => createHash('sha256').update(token).digest('hex');

async function hashPassword(password: string) {
  const salt = randomBytes(16);
  const hash = await scryptAsync(password, salt, 64);
  return `scrypt$${salt.toString('hex')}$${hash.toString('hex')}`;
}

async function verifyPassword(password: string, stored: string | null) {
  const [scheme, saltHex, hashHex] = (stored || '').split('$');
  if (scheme !== 'scrypt' || !saltHex || !hashHex) return false;
  const expected = Buffer.from(hashHex, 'hex');
  const actual = await scryptAsync(password, Buffer.from(saltHex, 'hex'), expected.length);
  return timingSafeEqual(actual, expected);
}

@Injectable()
export class AuthService implements OnModuleInit, OnModuleDestroy {
  private readonly logger = new Logger(AuthService.name);
  private readonly pool: Pool;
  private readonly adminEmail: string;
  private readonly adminPassword: string;

  constructor(configService: ConfigService) {
    this.pool = new Pool({ connectionString: databaseUrl(configService) });
    this.adminEmail = normalizeEmail(configService.get<string>('ADMIN_EMAIL') || '');
    this.adminPassword = configService.get<string>('ADMIN_PASSWORD') || '';
  }

  async onModuleInit() {
    try {
      await this.pool.query(`
        CREATE TABLE IF NOT EXISTS users (
          id SERIAL PRIMARY KEY,
          email TEXT NOT NULL UNIQUE,
          name TEXT NOT NULL DEFAULT '',
          password_hash TEXT,
          google_id TEXT UNIQUE,
          role TEXT NOT NULL DEFAULT 'USER',
          status TEXT NOT NULL DEFAULT 'PENDING',
          created_at TIMESTAMPTZ NOT NULL DEFAULT now(),
          last_login_at TIMESTAMPTZ
        );
        CREATE TABLE IF NOT EXISTS sessions (
          token_hash TEXT PRIMARY KEY,
          user_id INTEGER NOT NULL REFERENCES users(id) ON DELETE CASCADE,
          created_at TIMESTAMPTZ NOT NULL DEFAULT now(),
          expires_at TIMESTAMPTZ NOT NULL
        );
        CREATE TABLE IF NOT EXISTS company_access (
          user_id INTEGER NOT NULL REFERENCES users(id) ON DELETE CASCADE,
          company_id TEXT NOT NULL,
          PRIMARY KEY (user_id, company_id)
        );
        DELETE FROM sessions WHERE expires_at < now();
      `);
      await this.ensureEnvAdmin();
    } catch (error) {
      this.logger.error(
        `Không tạo được bảng người dùng (kiểm tra DATABASE_URL trong backend/.env): ${error instanceof Error ? error.message : error}`,
      );
    }
  }

  async onModuleDestroy() {
    await this.pool.end();
  }

  /**
   * Tài khoản admin khai báo trong .env (ADMIN_EMAIL / ADMIN_PASSWORD): tạo nếu chưa có; nếu đã có thì
   * đảm bảo là admin đang hoạt động và mật khẩu khớp .env (đổi mật khẩu admin bằng cách sửa .env rồi khởi động lại).
   */
  private async ensureEnvAdmin() {
    if (!this.adminEmail && !this.adminPassword) return;
    if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(this.adminEmail) || this.adminPassword.length < MIN_PASSWORD) {
      this.logger.warn(`ADMIN_EMAIL / ADMIN_PASSWORD trong .env không hợp lệ (email đúng dạng, mật khẩu ≥ ${MIN_PASSWORD} ký tự) — bỏ qua.`);
      return;
    }
    const { rows } = await this.pool.query<UserRow>('SELECT * FROM users WHERE email = $1', [this.adminEmail]);
    const existing = rows[0];
    if (!existing) {
      await this.pool.query(
        `INSERT INTO users (email, name, password_hash, role, status) VALUES ($1, 'Quản trị viên', $2, 'ADMIN', 'ACTIVE')`,
        [this.adminEmail, await hashPassword(this.adminPassword)],
      );
      this.logger.log(`Đã tạo tài khoản admin ${this.adminEmail} từ .env.`);
      return;
    }
    const passwordChanged = !(await verifyPassword(this.adminPassword, existing.password_hash));
    await this.pool.query(
      `UPDATE users SET role = 'ADMIN', status = 'ACTIVE', password_hash = COALESCE($2, password_hash) WHERE id = $1`,
      [existing.id, passwordChanged ? await hashPassword(this.adminPassword) : null],
    );
    // Đổi mật khẩu → đăng xuất các phiên cũ của admin.
    if (passwordChanged) await this.pool.query('DELETE FROM sessions WHERE user_id = $1', [existing.id]);
  }

  /** Tài khoản đầu tiên tự là admin đã duyệt (khi .env không khai báo admin); các tài khoản sau chờ admin duyệt. */
  private async firstUserDefaults(): Promise<{ role: UserRole; status: UserStatus }> {
    const { rows } = await this.pool.query<{ count: string }>('SELECT count(*) FROM users');
    return Number(rows[0].count) === 0 ? { role: 'ADMIN', status: 'ACTIVE' } : { role: 'USER', status: 'PENDING' };
  }

  async register(emailInput: string, password: string, nameInput: string) {
    const email = normalizeEmail(emailInput);
    if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) throw new BadRequestException('Email không hợp lệ.');
    const problem = passwordProblem(password, email);
    if (problem) throw new BadRequestException(problem);
    const existing = await this.pool.query<UserRow>('SELECT * FROM users WHERE email = $1', [email]);
    if (existing.rows[0]) {
      throw new ConflictException(
        existing.rows[0].google_id && !existing.rows[0].password_hash
          ? 'Email này đã có tài khoản nhưng chưa có mật khẩu (trước đây đăng nhập bằng Google) — nhờ quản trị viên đặt mật khẩu.'
          : 'Email này đã được đăng ký.',
      );
    }
    const { role, status } = await this.firstUserDefaults();
    const { rows } = await this.pool.query<UserRow>(
      'INSERT INTO users (email, name, password_hash, role, status) VALUES ($1, $2, $3, $4, $5) RETURNING *',
      [email, (nameInput || '').trim() || email.split('@')[0], await hashPassword(password), role, status],
    );
    return toView(rows[0]);
  }

  /** Lần đăng nhập sai gần đây theo email / IP (trong bộ nhớ; khởi động lại máy chủ thì đếm lại). */
  private readonly failures = new Map<string, FailRecord>();

  private assertNotLocked(key: string) {
    const record = this.failures.get(key);
    if (record && record.lockedUntil > Date.now()) {
      const minutes = Math.ceil((record.lockedUntil - Date.now()) / 60000);
      throw new HttpException(`Đăng nhập sai quá nhiều lần. Thử lại sau ${minutes} phút.`, HttpStatus.TOO_MANY_REQUESTS);
    }
  }

  private recordFailure(key: string, limit: number) {
    const now = Date.now();
    const record = this.failures.get(key);
    const fresh = !record || now - record.firstAt > FAIL_WINDOW_MS;
    const next: FailRecord = fresh ? { count: 1, firstAt: now, lockedUntil: 0 } : { ...record!, count: record!.count + 1 };
    if (next.count >= limit) next.lockedUntil = now + LOCK_MS;
    this.failures.set(key, next);
    // Dọn bản ghi cũ để bộ nhớ không phình.
    if (this.failures.size > 5000) {
      for (const [entry, value] of this.failures) if (now - value.firstAt > FAIL_WINDOW_MS && value.lockedUntil < now) this.failures.delete(entry);
    }
  }

  async login(emailInput: string, password: string, ip = '') {
    const email = normalizeEmail(emailInput);
    const emailKey = `email:${email}`;
    const ipKey = `ip:${ip}`;
    this.assertNotLocked(emailKey);
    if (ip) this.assertNotLocked(ipKey);
    const { rows } = await this.pool.query<UserRow>('SELECT * FROM users WHERE email = $1', [email]);
    const user = rows[0];
    if (!user || !(await verifyPassword(password || '', user.password_hash))) {
      this.recordFailure(emailKey, MAX_FAILS_PER_EMAIL);
      if (ip) this.recordFailure(ipKey, maxFailsPerIp());
      throw new UnauthorizedException('Email hoặc mật khẩu không đúng.');
    }
    this.failures.delete(emailKey);
    return this.checkCanLogin(user);
  }

  /** Tự đổi mật khẩu (cần mật khẩu hiện tại nếu đã có); đăng xuất các thiết bị khác, giữ phiên đang dùng. */
  async changePassword(userId: number, currentPassword: string, newPassword: string, keepToken?: string) {
    const { rows } = await this.pool.query<UserRow>('SELECT * FROM users WHERE id = $1', [userId]);
    const user = rows[0];
    if (!user) throw new NotFoundException('Không tìm thấy người dùng.');
    this.assertNotEnvAdmin(user.email);
    if (user.password_hash && !(await verifyPassword(currentPassword || '', user.password_hash))) {
      throw new BadRequestException('Mật khẩu hiện tại không đúng.');
    }
    const problem = passwordProblem(newPassword, user.email);
    if (problem) throw new BadRequestException(problem);
    await this.pool.query('UPDATE users SET password_hash = $1 WHERE id = $2', [await hashPassword(newPassword), userId]);
    await this.logoutAll(userId, keepToken);
    return { ok: true };
  }

  /** Đăng xuất mọi phiên của một người (trừ phiên đang dùng nếu truyền vào). */
  async logoutAll(userId: number, exceptToken?: string) {
    await this.pool.query('DELETE FROM sessions WHERE user_id = $1 AND token_hash <> $2', [userId, exceptToken ? hashToken(exceptToken) : '']);
  }

  /** Admin tạo tài khoản dùng được ngay (không cần duyệt). */
  async createUser(emailInput: string, nameInput: string, password: string, role: UserRole) {
    const email = normalizeEmail(emailInput);
    if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) throw new BadRequestException('Email không hợp lệ.');
    const problem = passwordProblem(password, email);
    if (problem) throw new BadRequestException(problem);
    const existing = await this.pool.query('SELECT 1 FROM users WHERE email = $1', [email]);
    if (existing.rowCount) throw new ConflictException('Email này đã có tài khoản.');
    await this.pool.query(
      `INSERT INTO users (email, name, password_hash, role, status) VALUES ($1, $2, $3, $4, 'ACTIVE')`,
      [email, (nameInput || '').trim() || email.split('@')[0], await hashPassword(password), USER_ROLES.includes(role) ? role : 'USER'],
    );
    return this.listUsers();
  }

  /** Admin đặt lại mật khẩu cho người khác → người đó bị đăng xuất mọi thiết bị. */
  async resetPassword(actorId: number, id: number, newPassword: string) {
    if (id === actorId) throw new BadRequestException('Đổi mật khẩu của chính mình ở mục "Tài khoản của tôi".');
    const { rows } = await this.pool.query<UserRow>('SELECT * FROM users WHERE id = $1', [id]);
    const user = rows[0];
    if (!user) throw new NotFoundException('Không tìm thấy người dùng.');
    this.assertNotEnvAdmin(user.email);
    const problem = passwordProblem(newPassword, user.email);
    if (problem) throw new BadRequestException(problem);
    await this.pool.query('UPDATE users SET password_hash = $1 WHERE id = $2', [await hashPassword(newPassword), id]);
    await this.logoutAll(id);
    return this.listUsers();
  }

  /** Admin buộc một người đăng xuất mọi thiết bị. */
  async forceLogout(actorId: number, id: number) {
    if (id === actorId) throw new BadRequestException('Dùng nút "Đăng xuất tất cả thiết bị" cho tài khoản của mình.');
    await this.logoutAll(id);
    return this.listUsers();
  }

  /** Tài khoản bị khóa không đăng nhập được; tài khoản chờ duyệt vẫn đăng nhập để thấy thông báo chờ duyệt. */
  private checkCanLogin(user: UserRow) {
    if (user.status === 'DISABLED') throw new ForbiddenException('Tài khoản đã bị khóa. Liên hệ quản trị viên.');
    return toView(user);
  }

  async createSession(userId: number) {
    const token = randomBytes(32).toString('hex');
    await this.pool.query(
      `INSERT INTO sessions (token_hash, user_id, expires_at) VALUES ($1, $2, now() + interval '${SESSION_DAYS} days')`,
      [hashToken(token), userId],
    );
    await this.pool.query('UPDATE users SET last_login_at = now() WHERE id = $1', [userId]);
    return { token, maxAgeMs: SESSION_DAYS * 24 * 60 * 60 * 1000 };
  }

  async userForSession(token: string | undefined) {
    if (!token) return null;
    const { rows } = await this.pool.query<UserRow>(
      `SELECT u.* FROM sessions s JOIN users u ON u.id = s.user_id
       WHERE s.token_hash = $1 AND s.expires_at > now()`,
      [hashToken(token)],
    );
    return rows[0] ? toView(rows[0]) : null;
  }

  async logout(token: string | undefined) {
    if (token) await this.pool.query('DELETE FROM sessions WHERE token_hash = $1', [hashToken(token)]);
  }

  async listUsers() {
    const { rows } = await this.pool.query<UserRow & { active_sessions: string }>(
      `SELECT u.*, (SELECT count(*) FROM sessions s WHERE s.user_id = u.id AND s.expires_at > now()) AS active_sessions
       FROM users u ORDER BY CASE status WHEN 'PENDING' THEN 0 WHEN 'ACTIVE' THEN 1 ELSE 2 END, created_at`,
    );
    return rows.map((row) => ({ ...toView(row), activeSessions: Number(row.active_sessions), isEnvAdmin: !!this.adminEmail && row.email === this.adminEmail }));
  }

  /** Admin duyệt / khóa / đổi quyền / đổi tên. Không cho tự hạ quyền hay tự khóa. */
  async updateUser(actorId: number, id: number, patch: { role?: UserRole; status?: UserStatus; name?: string }) {
    if (patch.name !== undefined && patch.role === undefined && patch.status === undefined) {
      const name = patch.name.trim().slice(0, 100);
      if (!name) throw new BadRequestException('Tên không được để trống.');
      const result = await this.pool.query('UPDATE users SET name = $1 WHERE id = $2', [name, id]);
      if (!result.rowCount) throw new NotFoundException('Không tìm thấy người dùng.');
      return this.listUsers();
    }
    const { rows } = await this.pool.query<UserRow>('SELECT * FROM users WHERE id = $1', [id]);
    const user = rows[0];
    if (!user) throw new NotFoundException('Không tìm thấy người dùng.');
    this.assertNotEnvAdmin(user.email);
    const role = patch.role ?? user.role;
    const status = patch.status ?? user.status;
    if (id === actorId && (role !== 'ADMIN' || status !== 'ACTIVE')) {
      throw new BadRequestException('Không thể tự hạ quyền hoặc tự khóa tài khoản của mình.');
    }
    await this.pool.query('UPDATE users SET role = $1, status = $2 WHERE id = $3', [role, status, id]);
    // Khóa tài khoản → đăng xuất mọi phiên của tài khoản đó.
    if (status === 'DISABLED') await this.pool.query('DELETE FROM sessions WHERE user_id = $1', [id]);
    return this.listUsers();
  }

  private assertNotEnvAdmin(email: string) {
    if (this.adminEmail && email === this.adminEmail) {
      throw new BadRequestException('Đây là tài khoản admin khai báo trong backend/.env — sửa trong .env thay vì trên web.');
    }
  }

  async removeUser(actorId: number, id: number) {
    if (id === actorId) throw new BadRequestException('Không thể tự xóa tài khoản của mình.');
    const { rows } = await this.pool.query<UserRow>('SELECT * FROM users WHERE id = $1', [id]);
    if (rows[0]) this.assertNotEnvAdmin(rows[0].email);
    const result = await this.pool.query('DELETE FROM users WHERE id = $1', [id]);
    if (!result.rowCount) throw new NotFoundException('Không tìm thấy người dùng.');
    return this.listUsers();
  }

  /** Công ty tài khoản được phân; null = thấy tất cả (admin, quản lý). */
  async companyIdsFor(user: UserView): Promise<Set<string> | null> {
    if (isStaff(user)) return null;
    const { rows } = await this.pool.query<{ company_id: string }>('SELECT company_id FROM company_access WHERE user_id = $1', [user.id]);
    return new Set(rows.map((row) => row.company_id));
  }

  async listCompanyAccess() {
    const { rows } = await this.pool.query<UserRow & { company_ids: string[] | null }>(
      `SELECT u.*, (SELECT array_agg(a.company_id) FROM company_access a WHERE a.user_id = u.id) AS company_ids
       FROM users u ORDER BY CASE role WHEN 'ADMIN' THEN 0 WHEN 'MANAGER' THEN 1 ELSE 2 END, name`,
    );
    return rows.map((row) => ({ ...toView(row), companyIds: row.company_ids || [] }));
  }

  /** Thay toàn bộ danh sách công ty được phân cho một tài khoản. */
  async setCompanyAccess(userId: number, companyIds: string[]) {
    const { rows } = await this.pool.query<UserRow>('SELECT * FROM users WHERE id = $1', [userId]);
    if (!rows[0]) throw new NotFoundException('Không tìm thấy người dùng.');
    const ids = [...new Set((companyIds || []).filter((id) => /^[\w-]+$/.test(id)))];
    const client = await this.pool.connect();
    try {
      await client.query('BEGIN');
      await client.query('DELETE FROM company_access WHERE user_id = $1', [userId]);
      if (ids.length) await client.query('INSERT INTO company_access (user_id, company_id) SELECT $1, unnest($2::text[])', [userId, ids]);
      await client.query('COMMIT');
    } catch (error) {
      await client.query('ROLLBACK');
      throw error;
    } finally {
      client.release();
    }
    return this.listCompanyAccess();
  }
}
