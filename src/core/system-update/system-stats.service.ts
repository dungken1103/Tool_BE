import { Injectable } from '@nestjs/common';
import { ConfigService } from '@nestjs/config';
import { promises as fs } from 'fs';
import * as os from 'os';
import * as path from 'path';
import { DatabaseService } from '../database/database.service';
import { SystemUpdateService } from './system-update.service';

export type HealthStatus = 'ok' | 'warn' | 'error';
export interface HealthItem { key: string; label: string; status: HealthStatus; detail: string }

/** Số liệu máy chủ cho bảng điều khiển quản trị: máy, bộ nhớ, ổ đĩa, CSDL, người dùng, hoạt động. */
@Injectable()
export class SystemStatsService {
  private readonly dataDir: string;
  private readonly backupDir: string;

  constructor(config: ConfigService, private readonly database: DatabaseService, private readonly updates: SystemUpdateService) {
    this.dataDir = path.resolve(config.get<string>('DATA_DIR') || 'data');
    this.backupDir = path.resolve(config.get<string>('BACKUP_DIR') || 'backups');
  }

  /** Tình trạng hệ thống: mỗi mục ok / warn (cần để ý) / error (cần xử lý), kèm câu giải thích. */
  private async health(input: {
    cpu: number;
    disk: { totalGB: number; freeGB: number } | null;
    memory: { totalMB: number; freeMB: number };
    audit: { today: number; failedToday: number };
    users: { pending: number };
  }): Promise<HealthItem[]> {
    const items: HealthItem[] = [];
    const add = (key: string, label: string, status: HealthStatus, detail: string) => items.push({ key, label, status, detail });

    // CSDL: kết nối được không, nhanh hay chậm.
    const started = Date.now();
    try {
      await this.database.pool.query('SELECT 1');
      const ms = Date.now() - started;
      add('db', 'Cơ sở dữ liệu', ms > 500 ? 'warn' : 'ok', ms > 500 ? `Kết nối được nhưng chậm (${ms} ms).` : `Kết nối tốt (${ms} ms).`);
    } catch (error) {
      add('db', 'Cơ sở dữ liệu', 'error', `Không kết nối được: ${error instanceof Error ? error.message : error}`);
    }

    if (input.disk) {
      const pct = (input.disk.freeGB / Math.max(0.1, input.disk.totalGB)) * 100;
      const status: HealthStatus = input.disk.freeGB < 5 || pct < 5 ? 'error' : input.disk.freeGB < 15 || pct < 15 ? 'warn' : 'ok';
      add('disk', 'Ổ đĩa', status, `Còn trống ${input.disk.freeGB} GB (${Math.round(pct)}%).${status !== 'ok' ? ' Nên dọn bớt để còn chỗ cho dữ liệu và bản sao lưu.' : ''}`);
    } else {
      add('disk', 'Ổ đĩa', 'warn', 'Không đọc được dung lượng ổ đĩa.');
    }

    const memFree = (input.memory.freeMB / Math.max(1, input.memory.totalMB)) * 100;
    add('memory', 'Bộ nhớ (RAM)', memFree < 5 ? 'error' : memFree < 15 ? 'warn' : 'ok', `Còn trống ${Math.round(memFree)}% (${Math.round(input.memory.freeMB)} MB).`);
    add('cpu', 'CPU', input.cpu >= 90 ? 'warn' : 'ok', input.cpu >= 90 ? `Đang bận ${input.cpu}% — web có thể chậm.` : `Đang dùng ${input.cpu}%.`);

    // Ghi được vào thư mục dữ liệu (công ty, tiện ích…) không.
    try {
      const probe = path.join(this.dataDir, `.health-${process.pid}`);
      await fs.writeFile(probe, 'ok');
      await fs.unlink(probe);
      add('data', 'Thư mục dữ liệu', 'ok', 'Ghi được bình thường.');
    } catch (error) {
      add('data', 'Thư mục dữ liệu', 'error', `Không ghi được vào ${this.dataDir}: ${error instanceof Error ? error.message : error}`);
    }

    add('backup', 'Sao lưu', ...(await this.backupHealth()));

    // API key Gemini còn dùng được bao nhiêu.
    try {
      const { rows } = await this.database.pool.query(
        `SELECT count(*) FILTER (WHERE status = 'ACTIVE') AS active,
                count(*) FILTER (WHERE status = 'ACTIVE' AND (exhausted_until IS NULL OR exhausted_until < now())) AS usable
           FROM api_keys`,
      );
      const active = Number(rows[0]?.active || 0), usable = Number(rows[0]?.usable || 0);
      add('keys', 'API key Gemini', usable === 0 ? 'error' : usable < active ? 'warn' : 'ok',
        usable === 0 ? (active ? `Cả ${active} key đang hết lượt — tính năng AI tạm không chạy.` : 'Chưa có key nào đang bật — tính năng AI không chạy.')
          : `${usable}/${active} key dùng được${usable < active ? `, ${active - usable} key đang hết lượt` : ''}.`);
    } catch {
      add('keys', 'API key Gemini', 'warn', 'Không đọc được danh sách key.');
    }

    // Tự cập nhật (chỉ có trên máy chủ cài bằng bộ cài).
    try {
      const status = await this.updates.status();
      if (!status.available) add('update', 'Tự cập nhật', 'ok', 'Máy này không cài bằng bộ cài máy chủ — bỏ qua.');
      else {
        const schedule = await this.updates.schedule();
        const failed = status.state?.state === 'error' || schedule.last?.result === 'error';
        add('update', 'Tự cập nhật', failed ? 'warn' : 'ok',
          failed ? `Lần cập nhật gần nhất lỗi: ${status.state?.state === 'error' ? status.state.message : schedule.last?.message}`
            : schedule.enabled ? `Bật, chạy lúc ${schedule.time} hằng ngày.` : 'Đang tắt (cập nhật bằng tay).');
      }
    } catch {
      add('update', 'Tự cập nhật', 'warn', 'Không đọc được trạng thái cập nhật.');
    }

    const { today, failedToday } = input.audit;
    const rate = today ? failedToday / today : 0;
    add('errors', 'Thao tác lỗi hôm nay', today >= 20 && rate > 0.2 ? 'warn' : 'ok',
      `${failedToday}/${today} thao tác lỗi (${Math.round(rate * 100)}%).`);
    if (input.users.pending) add('pending', 'Tài khoản chờ duyệt', 'warn', `${input.users.pending} tài khoản mới đang chờ duyệt.`);
    return items;
  }

  /** Bản sao lưu gần nhất: thư mục dạng 20261212-083000 có manifest.json; có tệp lỗi sao lưu thì báo lỗi. */
  private async backupHealth(): Promise<[HealthStatus, string]> {
    try {
      const errorText = await fs.readFile(path.join(this.backupDir, 'loi-sao-luu.txt'), 'utf8').catch(() => '');
      const names = (await fs.readdir(this.backupDir)).filter((n) => /^\d{8}-\d{6}$/.test(n)).sort().reverse();
      let latest = '';
      for (const name of names) {
        if (await fs.stat(path.join(this.backupDir, name, 'manifest.json')).then(() => true, () => false)) { latest = name; break; }
      }
      if (errorText.trim()) return ['error', `Lần sao lưu gần nhất bị lỗi: ${errorText.trim().slice(0, 200)}`];
      if (!latest) return ['warn', 'Chưa có bản sao lưu nào.'];
      const at = Date.UTC(+latest.slice(0, 4), +latest.slice(4, 6) - 1, +latest.slice(6, 8), +latest.slice(9, 11), +latest.slice(11, 13), +latest.slice(13, 15));
      const hours = (Date.now() - at) / 3600000;
      const when = new Date(at).toLocaleString('vi-VN', { timeZone: 'Asia/Ho_Chi_Minh' });
      return [hours > 72 ? 'error' : hours > 26 ? 'warn' : 'ok', `Bản gần nhất lúc ${when} (${hours < 1 ? 'dưới 1 giờ' : hours < 48 ? `${Math.round(hours)} giờ` : `${Math.round(hours / 24)} ngày`} trước), ${names.length} bản đang giữ.`];
    } catch {
      return ['warn', 'Chưa có thư mục sao lưu trên máy này.'];
    }
  }

  async stats() {
    const [cpu, disk, db, version, companies] = await Promise.all([
      this.cpuUsage(),
      this.disk(),
      this.db(),
      this.version(),
      this.countFiles(path.join(this.dataDir, 'companies'), '.json'),
    ]);
    const mem = process.memoryUsage();
    const memory = { totalMB: mb(os.totalmem()), freeMB: mb(os.freemem()), appMB: mb(mem.rss) };
    const health = await this.health({ cpu, disk, memory, audit: db.audit, users: db.users });
    return {
      at: new Date().toISOString(),
      health,
      server: {
        hostname: os.hostname(),
        os: `${os.type()} ${os.release()}`,
        node: process.version,
        version,
        uptimeSec: Math.round(os.uptime()),
        appUptimeSec: Math.round(process.uptime()),
      },
      cpu: { model: os.cpus()[0]?.model?.trim() || '', cores: os.cpus().length, usagePct: cpu },
      memory,
      disk,
      companies,
      ...db,
    };
  }

  /** % CPU cả máy, đo trong 400 ms (Windows không có loadavg). */
  private async cpuUsage(): Promise<number> {
    const snap = () => os.cpus().reduce((acc, c) => {
      const t = c.times;
      acc.idle += t.idle;
      acc.total += t.user + t.nice + t.sys + t.irq + t.idle;
      return acc;
    }, { idle: 0, total: 0 });
    const a = snap();
    await new Promise((resolve) => setTimeout(resolve, 400));
    const b = snap();
    const total = b.total - a.total;
    return total > 0 ? Math.round((1 - (b.idle - a.idle) / total) * 100) : 0;
  }

  private async disk() {
    try {
      const s = await fs.statfs(this.dataDir);
      return { path: path.parse(this.dataDir).root || this.dataDir, totalGB: gb(s.blocks * s.bsize), freeGB: gb(s.bavail * s.bsize) };
    } catch {
      return null;
    }
  }

  private async version(): Promise<string> {
    try {
      const text = await fs.readFile(path.join(path.dirname(this.dataDir), 'app', 'version.json'), 'utf8');
      return String(JSON.parse(text.replace(/^﻿/, '')).version || '');
    } catch {
      return '';
    }
  }

  private async countFiles(dir: string, ext: string): Promise<number> {
    try {
      return (await fs.readdir(dir)).filter((f) => f.endsWith(ext)).length;
    } catch {
      return 0;
    }
  }

  /** Mỗi truy vấn tự bắt lỗi: bảng chưa có (tính năng chưa dùng lần nào) thì bỏ qua, không làm hỏng cả trang. */
  private async db() {
    const q = async <T>(sql: string, fallback: T, map: (rows: Record<string, unknown>[]) => T): Promise<T> => {
      try {
        return map((await this.database.pool.query(sql)).rows);
      } catch {
        return fallback;
      }
    };
    const n = (v: unknown) => Number(v || 0);
    const [sizeMB, tables, users, online, invoices, audit, activity, recentErrors] = await Promise.all([
      q('SELECT pg_database_size(current_database()) AS s', 0, (r) => mb(n(r[0]?.s))),
      q(`SELECT relname AS name, pg_total_relation_size(c.oid) AS bytes, c.reltuples AS rows
           FROM pg_class c JOIN pg_namespace ns ON ns.oid = c.relnamespace
          WHERE c.relkind = 'r' AND ns.nspname = 'public'
          ORDER BY bytes DESC LIMIT 8`, [] as { name: string; sizeMB: number; rows: number }[],
        (r) => r.map((x) => ({ name: String(x.name), sizeMB: mb(n(x.bytes)), rows: Math.max(0, Math.round(n(x.rows))) }))),
      q(`SELECT count(*) AS total,
                count(*) FILTER (WHERE status = 'PENDING') AS pending,
                count(*) FILTER (WHERE status = 'ACTIVE') AS active,
                count(*) FILTER (WHERE last_login_at > now() - interval '1 day') AS today
           FROM users`, { total: 0, pending: 0, active: 0, today: 0 },
        (r) => ({ total: n(r[0]?.total), pending: n(r[0]?.pending), active: n(r[0]?.active), today: n(r[0]?.today) })),
      q(`SELECT count(DISTINCT user_id) AS c FROM sessions WHERE expires_at > now()`, 0, (r) => n(r[0]?.c)),
      q(`SELECT count(*) AS sessions, COALESCE(sum(jsonb_array_length(invoices)), 0) AS invoices,
                (SELECT count(*) FROM invoice_session_xml) AS xmls
           FROM invoice_sessions`, { sessions: 0, invoices: 0, xmls: 0 },
        (r) => ({ sessions: n(r[0]?.sessions), invoices: n(r[0]?.invoices), xmls: n(r[0]?.xmls) })),
      q(`SELECT count(*) FILTER (WHERE at > date_trunc('day', now())) AS today,
                count(*) FILTER (WHERE at > date_trunc('day', now()) AND NOT success) AS failed_today
           FROM audit_logs`, { today: 0, failedToday: 0 },
        (r) => ({ today: n(r[0]?.today), failedToday: n(r[0]?.failed_today) })),
      q(`SELECT to_char(d, 'YYYY-MM-DD') AS day, count(a.id) AS c
           FROM generate_series(date_trunc('day', now()) - interval '13 day', date_trunc('day', now()), interval '1 day') d
           LEFT JOIN audit_logs a ON a.at >= d AND a.at < d + interval '1 day'
          GROUP BY d ORDER BY d`, [] as { day: string; count: number }[],
        (r) => r.map((x) => ({ day: String(x.day), count: n(x.c) }))),
      q(`SELECT at, user_email, summary FROM audit_logs WHERE NOT success ORDER BY at DESC LIMIT 5`,
        [] as { at: string; user: string; summary: string }[],
        (r) => r.map((x) => ({ at: new Date(String(x.at)).toISOString(), user: String(x.user_email || ''), summary: String(x.summary) }))),
    ]);
    return { database: { sizeMB, tables }, users: { ...users, online }, invoices, audit, activity, recentErrors };
  }
}

const mb = (bytes: number) => Math.round((bytes / 1048576) * 10) / 10;
const gb = (bytes: number) => Math.round((bytes / 1073741824) * 10) / 10;
