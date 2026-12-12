import { BadRequestException, Injectable, NotFoundException } from '@nestjs/common';
import { ConfigService } from '@nestjs/config';
import * as crypto from 'crypto';
import * as fs from 'fs/promises';
import JSZip from 'jszip';
import * as path from 'path';

/** Hai tiện ích web đang phát cho người dùng; `name` = một đoạn tên trong manifest để khỏi đẩy nhầm tệp của tiện ích kia. */
export const EXTENSION_SLOTS = {
  sync: { file: 'SoSach-DongBo.zip', title: 'Đồng bộ HĐĐT', name: /đồng bộ/i },
  invoice: { file: 'so-sach-hoa-don.zip', title: 'Tải hóa đơn', name: /tải hóa đơn/i },
} as const;
export type ExtensionSlot = keyof typeof EXTENSION_SLOTS;

/** signed: zip có update.json + update.sig đúng chữ ký máy phát hành → các máy tự cập nhật theo bản này (chỉ tiện ích đồng bộ). */
export interface UploadedExtension { version: string; size: number; uploadedAt: string; uploadedBy: string; signed?: boolean }

// Khóa CÔNG KHAI của máy phát hành (giống extension-sync/updater.mjs). Máy chủ chỉ kiểm, không ký được.
const SIGN_PUBLIC_KEY = { kty: 'EC', crv: 'P-256', x: 'Uhzm7VH0h6VrPXtcoQgUq4wIjKzcHAWtl7eU3am48H8', y: 'arNOy5kg12kvKHLLl5J2C7XyHi3hU46iDaiHpzrrCDk' };
const SAFE_NAME = /^[A-Za-z0-9][A-Za-z0-9._-]*$/;

/** `a` mới hơn `b` (so từng số: 0.13.10 > 0.13.9). */
function isNewer(a: string | undefined, b: string | undefined) {
  if (!a || !b) return !!a;
  const left = a.split('.').map(Number);
  const right = b.split('.').map(Number);
  for (let i = 0; i < Math.max(left.length, right.length); i += 1) {
    const diff = (left[i] || 0) - (right[i] || 0);
    if (diff) return diff > 0;
  }
  return false;
}

const MAX_UNPACKED = 40 * 1024 * 1024;

/**
 * Tệp tiện ích admin đẩy lên (lưu trong DATA_DIR/extensions nên còn nguyên khi cập nhật app).
 * Chưa đẩy thì web dùng bản đi kèm app (frontend/public/extensions).
 */
@Injectable()
export class ExtensionsService {
  private readonly dir: string;
  private readonly webDist: string;

  constructor(config: ConfigService) {
    this.dir = path.resolve(config.get<string>('DATA_DIR') || 'data', 'extensions');
    this.webDist = process.env.WEB_DIST ? path.resolve(process.env.WEB_DIST) : '';
  }

  /** Thư mục tệp tự cập nhật của bản đồng bộ đã đẩy lên (đã kiểm chữ ký lúc đẩy). */
  private get syncFiles() {
    return path.join(this.dir, 'sync-files');
  }

  /**
   * Tệp tự cập nhật tiện ích đồng bộ (/extensions/sync/<tên>): bản admin đẩy lên nếu đã ký và không cũ hơn bản đi kèm web;
   * null → dùng bản đi kèm web (tệp tĩnh).
   */
  async syncUpdateFile(name: string): Promise<string | null> {
    if (!SAFE_NAME.test(name)) return null;
    const own = await this.info('sync');
    if (!own?.signed) return null;
    let bundled: string | undefined;
    try {
      if (this.webDist) bundled = (JSON.parse(await fs.readFile(path.join(this.webDist, 'extensions', 'sync', 'update.json'), 'utf8')) as { version?: string }).version;
    } catch { /* web không kèm bản tự cập nhật */ }
    if (isNewer(bundled, own.version)) return null;
    const file = path.join(this.syncFiles, name);
    try {
      await fs.access(file);
      return file;
    } catch {
      return null;
    }
  }

  private slotOf(slot: string): ExtensionSlot {
    if (!Object.prototype.hasOwnProperty.call(EXTENSION_SLOTS, slot)) throw new NotFoundException('Không có tiện ích này.');
    return slot as ExtensionSlot;
  }

  private async info(slot: ExtensionSlot): Promise<UploadedExtension | null> {
    try {
      return JSON.parse(await fs.readFile(path.join(this.dir, `${slot}.json`), 'utf8')) as UploadedExtension;
    } catch {
      return null;
    }
  }

  async list(): Promise<Record<ExtensionSlot, UploadedExtension | null>> {
    return { sync: await this.info('sync'), invoice: await this.info('invoice') };
  }

  async file(slot: string) {
    const key = this.slotOf(slot);
    if (!(await this.info(key))) throw new NotFoundException('Chưa có tệp tiện ích nào được đẩy lên.');
    return { path: path.join(this.dir, `${key}.zip`), name: EXTENSION_SLOTS[key].file };
  }

  async save(slot: string, buffer: Buffer | undefined, uploadedBy: string) {
    const key = this.slotOf(slot);
    if (!buffer?.length) throw new BadRequestException('Chọn tệp .zip của tiện ích.');
    const { zip, version, signedFiles } = await this.check(key, buffer);
    await fs.mkdir(this.dir, { recursive: true });
    const info: UploadedExtension = { version, size: zip.length, uploadedAt: new Date().toISOString(), uploadedBy, signed: !!signedFiles };
    // Ghi tệp tự cập nhật TRƯỚC thông tin (info chỉ báo signed khi tệp đã đủ).
    if (key === 'sync') {
      await fs.rm(path.join(this.dir, `${key}.json`), { force: true });
      await fs.rm(this.syncFiles, { recursive: true, force: true });
      if (signedFiles) {
        await fs.mkdir(this.syncFiles, { recursive: true });
        for (const [name, content] of Object.entries(signedFiles)) await fs.writeFile(path.join(this.syncFiles, name), content);
      }
    }
    await fs.writeFile(path.join(this.dir, `${key}.zip`), zip);
    await fs.writeFile(path.join(this.dir, `${key}.json`), JSON.stringify(info));
    return this.list();
  }

  async remove(slot: string) {
    const key = this.slotOf(slot);
    await fs.rm(path.join(this.dir, `${key}.json`), { force: true });
    await fs.rm(path.join(this.dir, `${key}.zip`), { force: true });
    if (key === 'sync') await fs.rm(this.syncFiles, { recursive: true, force: true });
    return this.list();
  }

  /** Đọc manifest, kiểm đúng tiện ích; tệp nén cả thư mục ("Send to → Compressed") thì đóng lại để manifest nằm ở gốc. */
  private async check(slot: ExtensionSlot, buffer: Buffer): Promise<{ zip: Buffer; version: string; signedFiles: Record<string, Buffer> | null }> {
    const source = await JSZip.loadAsync(buffer).catch(() => {
      throw new BadRequestException('Tệp không phải .zip hợp lệ.');
    });
    const manifests = Object.keys(source.files).filter((name) => /^([^/]+\/)?manifest\.json$/.test(name));
    if (manifests.length !== 1) throw new BadRequestException('Trong .zip không thấy tệp manifest.json của tiện ích.');
    const root = manifests[0].slice(0, -'manifest.json'.length);
    let manifest: { manifest_version?: number; name?: string; version?: string };
    try {
      manifest = JSON.parse((await source.files[manifests[0]].async('string')).replace(/^﻿/, ''));
    } catch {
      throw new BadRequestException('manifest.json bị lỗi, không đọc được.');
    }
    if (!manifest.manifest_version || !/^\d+(\.\d+){0,3}$/.test(manifest.version || '')) throw new BadRequestException('manifest.json thiếu manifest_version hoặc version.');
    if (!EXTENSION_SLOTS[slot].name.test((manifest.name || '').normalize('NFC'))) {
      throw new BadRequestException(`Đây là tiện ích "${manifest.name || '?'}", không phải "${EXTENSION_SLOTS[slot].title}".`);
    }

    const out = new JSZip();
    const contents: Record<string, Buffer> = {};
    let total = 0;
    for (const [name, entry] of Object.entries(source.files)) {
      if (entry.dir || !name.startsWith(root)) continue;
      const content = await entry.async('nodebuffer');
      total += content.length;
      if (total > MAX_UNPACKED) throw new BadRequestException('Tiện ích giải nén ra quá lớn (hơn 40 MB).');
      out.file(name.slice(root.length), content);
      contents[name.slice(root.length)] = content;
    }
    const signedFiles = slot === 'sync' ? this.signedFiles(contents, manifest.version!) : null;
    return { zip: await out.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' }), version: manifest.version!, signedFiles };
  }

  /**
   * Zip tạo bằng "Dong goi tien ich.bat" kèm update.json + update.sig: đúng chữ ký, sha256 từng tệp khớp, đúng phiên bản
   * → trả về các tệp để phát tự cập nhật. Thiếu / sai → null (zip vẫn dùng được để cài tay).
   */
  private signedFiles(contents: Record<string, Buffer>, version: string): Record<string, Buffer> | null {
    const index = contents['update.json'];
    const sig = contents['update.sig'];
    if (!index || !sig) return null;
    const key = crypto.createPublicKey({ key: SIGN_PUBLIC_KEY, format: 'jwk' });
    const ok = crypto.verify('sha256', index, { key, dsaEncoding: 'ieee-p1363' }, Buffer.from(sig.toString('utf8').trim(), 'base64'));
    if (!ok) throw new BadRequestException('Chữ ký trong zip không đúng (zip bị sửa sau khi tạo?). Tạo lại bằng "Dong goi tien ich.bat".');
    let parsed: { version?: string; files?: Record<string, string> };
    try {
      parsed = JSON.parse(index.toString('utf8'));
    } catch {
      throw new BadRequestException('update.json trong zip bị hỏng.');
    }
    if (parsed.version !== version || !parsed.files) throw new BadRequestException('update.json không khớp phiên bản trong manifest.json.');
    const files: Record<string, Buffer> = { 'update.json': index, 'update.sig': sig };
    for (const [name, hash] of Object.entries(parsed.files)) {
      const content = contents[name];
      if (!SAFE_NAME.test(name) || !content || crypto.createHash('sha256').update(content).digest('hex') !== hash) {
        throw new BadRequestException(`Tệp ${name} trong zip không khớp chữ ký. Tạo lại bằng "Dong goi tien ich.bat".`);
      }
      files[name] = content;
    }
    return files;
  }
}
