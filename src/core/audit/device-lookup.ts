import { execFile } from 'child_process';
import { promises as dns } from 'dns';
import { promises as fs } from 'fs';
import * as os from 'os';

/**
 * Tìm địa chỉ MAC và tên thiết bị của máy gửi yêu cầu, theo IP — cho nhật ký thao tác.
 * Trình duyệt không cho web đọc MAC / tên máy, nên máy chủ tự tra trong mạng nội bộ:
 *   - MAC: bảng ARP của máy chủ (máy vừa kết nối tới thì có sẵn). Chỉ có khi cùng mạng LAN với máy chủ;
 *     qua router / Internet / Docker không cùng mạng thì để trống (bảng ARP không có IP đó).
 *   - Tên máy: tra ngược DNS (modem thường có), không được thì hỏi NetBIOS (Windows: nbtstat).
 *   - IPv6 (mở web bằng TÊN máy chủ thì máy Windows hay đi đường IPv6 "fe80::…%7"): MAC lấy ở bảng hàng xóm IPv6,
 *     rồi từ MAC tìm IPv4 của cùng máy trong bảng ARP để hỏi tên máy như trên.
 * Kết quả (kể cả không tìm được) giữ CACHE_MINUTES phút để không tra lại ở mỗi thao tác.
 */
export interface DeviceInfo {
  ip: string;
  mac: string | null;
  device: string | null;
}

const CACHE_MINUTES = 10;
const TIMEOUT_MS = 3000;
const cache = new Map<string, { at: number; info: Promise<DeviceInfo> }>();

/** "::ffff:192.168.1.5" → "192.168.1.5". */
export function normalizeIp(ip: string | null | undefined) {
  return String(ip || '').replace(/^::ffff:/i, '').trim();
}
/** "fe80::1%7" → "fe80::1" (bỏ số card mạng sau dấu %), chữ thường. */
const bareIp = (ip: string) => ip.replace(/%.*$/, '').toLowerCase();
const isIpv6 = (ip: string) => ip.includes(':');
const NEWLINE = /\r?\n/;
const SPACES = /\s+/;

/**
 * Chạy lệnh, trả về chữ in ra. GIỮ chữ in ra cả khi lệnh báo lỗi: nbtstat in đúng tên máy nhưng vẫn thoát mã lỗi.
 * (Nhật ký ghi ngầm sau khi trả lời người dùng nên chờ lâu không làm chậm thao tác.)
 */
function run(command: string, args: string[], timeout = TIMEOUT_MS) {
  return new Promise<string>((resolve) => {
    execFile(command, args, { timeout, windowsHide: true }, (_error, stdout) => resolve(String(stdout || '')));
  });
}

const formatMac = (mac: string) => mac.toUpperCase().replace(/-/g, ':');
const isLoopback = (ip: string) => ip === '::1' || ip.startsWith('127.');
/** IP là của chính máy chủ (mở web trên máy chủ bằng tên máy / IP LAN, không phải localhost). */
const isOwnAddress = (ip: string) =>
  Object.values(os.networkInterfaces()).flat().some((item) => !!item && bareIp(item.address) === bareIp(ip));

/** Card mạng ảo (Hyper-V, WSL, VirtualBox, VMware, Docker…): MAC của nó không phải của máy. */
const VIRTUAL_NAME = /vethernet|virtual|vmware|vbox|wsl|docker|hyper-v|loopback|tailscale|zerotier|vpn/i;
const VIRTUAL_MAC = /^(00:15:5d|08:00:27|0a:00:27|00:50:56|00:0c:29|00:05:69|00:1c:14|02:42)/i;

/** MAC + tên của chính máy chủ (người dùng mở web ngay trên máy chủ): card mạng thật đang có IP LAN. */
function selfInfo(ip: string): DeviceInfo {
  const nic = Object.entries(os.networkInterfaces())
    .filter(([name]) => !VIRTUAL_NAME.test(name))
    .flatMap(([, items]) => items || [])
    .find((item) => !item.internal && item.family === 'IPv4' && item.mac !== '00:00:00:00:00:00' && !VIRTUAL_MAC.test(item.mac));
  return { ip, mac: nic ? formatMac(nic.mac) : null, device: `${os.hostname()} (máy chủ)` };
}

/** MAC của địa chỉ IPv6 trong bảng hàng xóm (neighbor) của máy chủ. */
async function findMacIpv6(ip: string): Promise<string | null> {
  const target = bareIp(ip);
  if (process.platform === 'win32') {
    // Dòng: "fe80::8d55:bf08:4976:bf80   aa-bb-cc-dd-ee-ff   Reachable"
    for (const line of (await run('netsh', ['interface', 'ipv6', 'show', 'neighbors'])).split(NEWLINE)) {
      const [address, mac] = line.trim().split(SPACES);
      if (!address || bareIp(address) !== target || !/^[0-9a-f]{2}(-[0-9a-f]{2}){5}$/i.test(mac || '')) continue;
      if (/^(00-){5}00$|^(ff-){5}ff$|^33-33-/i.test(mac)) continue; // rỗng / quảng bá / đa hướng
      return formatMac(mac);
    }
    return null;
  }
  // Linux (NAS): "fe80::1 dev eth0 lladdr aa:bb:cc:dd:ee:ff REACHABLE"
  const line = (await run('ip', ['-6', 'neigh', 'show'])).split(NEWLINE).find((row) => bareIp(row.trim().split(SPACES)[0] || '') === target);
  const match = line ? /lladdr\s+([0-9a-f:]{17})/i.exec(line) : null;
  return match ? formatMac(match[1]) : null;
}

/** IPv4 của máy có MAC này (bảng ARP) — để hỏi tên máy khi máy đó kết nối bằng IPv6. */
async function ipv4OfMac(mac: string): Promise<string | null> {
  const wanted = mac.toLowerCase().replace(/[-:]/g, '');
  if (process.platform === 'win32') {
    for (const line of (await run('arp', ['-a'])).split(NEWLINE)) {
      const [address, physical] = line.trim().split(SPACES);
      if (/^\d+\.\d+\.\d+\.\d+$/.test(address || '') && (physical || '').toLowerCase().replace(/-/g, '') === wanted) return address;
    }
    return null;
  }
  try {
    const line = (await fs.readFile('/proc/net/arp', 'utf8')).split(NEWLINE)
      .find((row) => (row.split(SPACES)[3] || '').toLowerCase().replace(/:/g, '') === wanted);
    return line ? line.split(SPACES)[0] : null;
  } catch {
    return null;
  }
}

async function findMac(ip: string): Promise<string | null> {
  if (isIpv6(ip)) return findMacIpv6(ip);
  if (process.platform === 'win32') {
    const match = /([0-9a-f]{2}(?:-[0-9a-f]{2}){5})/i.exec(await run('arp', ['-a', ip]));
    return match ? formatMac(match[1]) : null;
  }
  // Linux (NAS): /proc/net/arp — cột 1 là IP, cột 4 là MAC.
  try {
    const line = (await fs.readFile('/proc/net/arp', 'utf8')).split('\n').find((row) => row.split(/\s+/)[0] === ip);
    const mac = line?.split(/\s+/)[3];
    return mac && mac !== '00:00:00:00:00:00' ? formatMac(mac) : null;
  } catch {
    return null;
  }
}

async function findName(ip: string): Promise<string | null> {
  try {
    const [name] = await Promise.race([
      dns.reverse(ip),
      new Promise<string[]>((_, reject) => setTimeout(() => reject(new Error('timeout')), TIMEOUT_MS)),
    ]);
    if (name) return name.replace(/\.$/, '');
  } catch {
    // Không có bản ghi DNS ngược → thử NetBIOS.
  }
  if (process.platform === 'win32' && !isIpv6(ip)) {
    // Dòng "TEN-MAY  <00>  UNIQUE  Registered" của nbtstat là tên máy.
    // nbtstat hỏi máy kia qua mạng, thường mất ~5 giây.
    const match = /^\s*([^\s<]+)\s*<00>\s+UNIQUE/im.exec(await run('nbtstat', ['-A', ip], 10000));
    if (match) return match[1];
  }
  return null;
}

async function lookup(ip: string): Promise<DeviceInfo> {
  if (isLoopback(ip) || isOwnAddress(ip)) return selfInfo(ip);
  if (isIpv6(ip)) {
    // Tên máy theo IPv6 hầu như không tra được → qua MAC tìm IPv4 của cùng máy rồi hỏi tên theo IPv4.
    const mac = await findMac(ip);
    const ipv4 = mac ? await ipv4OfMac(mac) : null;
    const device = (ipv4 ? await findName(ipv4) : null) || (await findName(bareIp(ip)));
    return { ip, mac, device };
  }
  const [mac, device] = await Promise.all([findMac(ip), findName(ip)]);
  return { ip, mac, device };
}

/** MAC + tên thiết bị theo IP (có bộ nhớ tạm). Không bao giờ ném lỗi. */
export function lookupDevice(rawIp: string | null | undefined): Promise<DeviceInfo> {
  const ip = normalizeIp(rawIp);
  if (!ip) return Promise.resolve({ ip: '', mac: null, device: null });
  const now = Date.now();
  const cached = cache.get(ip);
  if (cached && now - cached.at < CACHE_MINUTES * 60_000) return cached.info;
  const info = lookup(ip).catch(() => ({ ip, mac: null, device: null }));
  cache.set(ip, { at: now, info });
  if (cache.size > 500) for (const [key, value] of cache) if (now - value.at >= CACHE_MINUTES * 60_000) cache.delete(key);
  return info;
}

/** "Windows · Chrome", "Android · Cốc Cốc"… từ User-Agent: luôn có, kể cả khi không hỏi được tên máy. */
export function describeAgent(userAgent: string | undefined) {
  const ua = String(userAgent || '');
  if (!ua) return '';
  const system = /Windows/i.test(ua) ? 'Windows' : /Android/i.test(ua) ? 'Android' : /iPhone|iPad|iPod/i.test(ua) ? 'iOS'
    : /Mac OS X|Macintosh/i.test(ua) ? 'macOS' : /CrOS/i.test(ua) ? 'ChromeOS' : /Linux/i.test(ua) ? 'Linux' : '';
  const browser = /coc_coc|CocCoc/i.test(ua) ? 'Cốc Cốc' : /Edg\//i.test(ua) ? 'Edge' : /OPR\/|Opera/i.test(ua) ? 'Opera'
    : /Firefox\//i.test(ua) ? 'Firefox' : /Chrome\//i.test(ua) ? 'Chrome' : /Safari\//i.test(ua) ? 'Safari' : '';
  return [system, browser].filter(Boolean).join(' · ');
}
