import { BadRequestException, ConflictException, Injectable } from '@nestjs/common';
import { ConfigService } from '@nestjs/config';
import { execFile } from 'child_process';
import * as fs from 'fs/promises';
import * as path from 'path';

/** Tác vụ Windows "cập nhật theo lệnh web" do bộ cài đăng ký (deploy/windows/server-common.ps1). */
const WEB_TASK = 'ToolSaoKeCapNhatWeb';
/** Đang "chạy" quá lâu mà không báo gì → coi là đã chết (tránh khóa nút mãi). */
const STALE_MS = 40 * 60 * 1000;

export interface UpdateState {
  state: 'running' | 'ok' | 'none' | 'error';
  message: string;
  startedAt: string;
  finishedAt?: string;
  from?: string;
  to?: string;
  by?: string;
}

export interface UpdateSchedule {
  enabled: boolean;
  /** HH:mm, giờ hằng ngày máy chủ tự kiểm tra và cập nhật (ngoài lúc bật máy). */
  time: string;
  /** Kết quả lần tự cập nhật gần nhất (máy chủ ghi). */
  last: { at: string; result: string; message: string } | null;
}

export interface UpdateStatus {
  /** Web đang chạy trên máy chủ cài bằng bộ cài (Windows) → mới có nút cập nhật. */
  available: boolean;
  reason?: string;
  current: string;
  state: UpdateState | null;
}

export interface UpdateCheck {
  current: string;
  latest: { version: string; sizeMB: number; newer: boolean } | null;
  hasToken: boolean;
  problem: string;
}

function run(file: string, args: string[], timeout: number): Promise<{ stdout: string; stderr: string }> {
  return new Promise((resolve, reject) => {
    execFile(file, args, { timeout, windowsHide: true, encoding: 'utf8', maxBuffer: 4 * 1024 * 1024 }, (error, stdout, stderr) => {
      if (error) reject(Object.assign(error, { stdout, stderr }));
      else resolve({ stdout, stderr });
    });
  });
}

/**
 * Cập nhật phần mềm ngay từ web (admin): web chỉ RA LỆNH, việc tải / sao lưu / đổi bản do tác vụ Windows riêng
 * (SYSTEM) làm bằng server-update.ps1 -Action web — tách khỏi web để sống qua lúc web bị tắt đổi bản.
 * Thư mục cài = thư mục cha của DATA_DIR (…\ToolSaoKe\data), có config.env.
 */
@Injectable()
export class SystemUpdateService {
  private readonly home: string;

  constructor(config: ConfigService) {
    this.home = path.dirname(path.resolve(config.get<string>('DATA_DIR') || 'data'));
  }

  private get stateFile() {
    return path.join(this.home, 'cap-nhat-web.json');
  }

  private async installed(): Promise<string | null> {
    if (process.platform !== 'win32') return 'Chỉ dùng được trên máy chủ Windows đã cài bằng bộ cài.';
    try {
      await fs.access(path.join(this.home, 'config.env'));
      await fs.access(path.join(this.home, 'setup', 'server-update.ps1'));
      return null;
    } catch {
      return 'Bản đang chạy không phải máy chủ cài bằng bộ cài (ví dụ bản chạy thử trên máy làm việc), nên không có nút cập nhật.';
    }
  }

  private async currentVersion() {
    try {
      const info = JSON.parse(await fs.readFile(path.join(this.home, 'app', 'version.json'), 'utf8').then((text) => text.replace(/^﻿/, '')));
      return String(info.version || '');
    } catch {
      return '';
    }
  }

  private async readState(): Promise<UpdateState | null> {
    try {
      const state = JSON.parse((await fs.readFile(this.stateFile, 'utf8')).replace(/^﻿/, '')) as UpdateState;
      if (state.state === 'running' && Date.now() - Date.parse(state.startedAt) > STALE_MS) {
        return { ...state, state: 'error', message: 'Lần cập nhật trước không báo kết quả (có thể máy bị tắt giữa chừng). Xem logs\\tu-cap-nhat.log trên máy chủ.' };
      }
      return state;
    } catch {
      return null;
    }
  }

  async status(): Promise<UpdateStatus> {
    const reason = await this.installed();
    return { available: !reason, reason: reason || undefined, current: await this.currentVersion(), state: reason ? null : await this.readState() };
  }

  private get scheduleFile() {
    return path.join(this.home, 'cap-nhat-lich.json');
  }

  async schedule(): Promise<UpdateSchedule> {
    let enabled = true;
    let time = '13:00';
    try {
      const saved = JSON.parse((await fs.readFile(this.scheduleFile, 'utf8')).replace(/^﻿/, ''));
      if (saved.enabled === false) enabled = false;
      if (/^([01]\d|2[0-3]):[0-5]\d$/.test(String(saved.time))) time = String(saved.time);
    } catch { /* chưa chỉnh → mặc định */ }
    let last: UpdateSchedule['last'] = null;
    try {
      const auto = JSON.parse((await fs.readFile(path.join(this.home, 'tu-cap-nhat.json'), 'utf8')).replace(/^﻿/, ''));
      if (auto.last) last = { at: String(auto.last.at), result: String(auto.last.result), message: String(auto.last.message) };
    } catch { /* chưa tự chạy lần nào */ }
    return { enabled, time, last };
  }

  /** Bật / tắt tự cập nhật và đổi giờ: ghi cài đặt rồi nhờ script đăng ký lại tác vụ Windows. */
  async setSchedule(enabled: boolean, time: string): Promise<UpdateSchedule> {
    const reason = await this.installed();
    if (reason) throw new BadRequestException(reason);
    if (!/^([01]\d|2[0-3]):[0-5]\d$/.test(time)) throw new BadRequestException('Giờ không hợp lệ (dạng 13:00).');
    const before = await fs.readFile(this.scheduleFile, 'utf8').catch(() => null);
    await fs.writeFile(this.scheduleFile, JSON.stringify({ enabled: !!enabled, time }), 'utf8');
    try {
      await run('powershell.exe', ['-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', path.join(this.home, 'setup', 'server-update.ps1'), '-Action', 'schedule'], 60_000);
    } catch (error) {
      if (before === null) await fs.rm(this.scheduleFile, { force: true });
      else await fs.writeFile(this.scheduleFile, before, 'utf8');
      throw new BadRequestException(`Không áp dụng được vào máy chủ (cần cập nhật máy chủ lên bản mới có tính năng này trước): ${String((error as { stdout?: string }).stdout || (error as Error).message).slice(-300)}`);
    }
    return this.schedule();
  }

  /** Hỏi GitHub bản mới nhất (script check đã có token của máy chủ). Mất vài giây. */
  async check(): Promise<UpdateCheck> {
    const reason = await this.installed();
    if (reason) throw new BadRequestException(reason);
    let output: string;
    try {
      ({ stdout: output } = await run('powershell.exe', ['-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', path.join(this.home, 'setup', 'server-update.ps1'), '-Action', 'check'], 90_000));
    } catch (error) {
      throw new BadRequestException(`Không hỏi được bản mới nhất: ${(error as Error).message}`);
    }
    const line = output.split(/\r?\n/).find((item) => item.startsWith('@@JSON '));
    if (!line) throw new BadRequestException('Không đọc được kết quả kiểm tra bản mới.');
    const data = JSON.parse(line.slice(7));
    return { current: String(data.current || ''), latest: data.latest || null, hasToken: !!data.hasToken, problem: String(data.problem || '') };
  }

  /** Ra lệnh cập nhật: ghi "đang bắt đầu" rồi bật tác vụ riêng. Trả về ngay, tiến độ đọc ở status(). */
  async start(by: string): Promise<UpdateStatus> {
    const reason = await this.installed();
    if (reason) throw new BadRequestException(reason);
    const old = await this.readState();
    if (old?.state === 'running') throw new ConflictException('Đang có một lần cập nhật chạy, chờ nó xong.');
    try {
      await run('schtasks.exe', ['/Query', '/TN', WEB_TASK], 20_000);
    } catch {
      throw new BadRequestException('Máy chủ chưa có tác vụ cập nhật theo lệnh web. Cập nhật máy chủ lên bản này một lần bằng nút trong cửa sổ máy chủ, sau đó dùng được nút trên web.');
    }
    const state: UpdateState = { state: 'running', message: 'Đang bắt đầu', startedAt: new Date().toISOString(), by };
    await fs.writeFile(this.stateFile, JSON.stringify(state), 'utf8');
    try {
      await run('schtasks.exe', ['/Run', '/TN', WEB_TASK], 20_000);
    } catch (error) {
      await fs.rm(this.stateFile, { force: true });
      throw new BadRequestException(`Không bật được việc cập nhật: ${(error as Error).message}`);
    }
    return this.status();
  }
}
