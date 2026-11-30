/**
 * Sao lưu toàn bộ dữ liệu của công cụ:
 *   1. PostgreSQL (tài khoản, nhật ký, API key, kết quả AI, phiên làm việc) — pg_dump định dạng custom → db.dump.
 *   2. Tệp sao kê gốc — chỉ chép tệp MỚI vào kho chung backups/files/<SHA-256> (tệp không bao giờ đổi nên chỉ lưu một lần);
 *      files.json trong mỗi bản ghi lại bản đó gồm những tệp nào.
 *   3. Thư mục DATA_DIR (danh mục, sổ bán / mua, quy tắc, cài đặt từng công ty) — nén zip → data.zip.
 * Mỗi lần chạy tạo backups/<thời gian>/ kèm manifest.json (SHA-256 để kiểm tra). Ghi vào thư mục tạm rồi mới đổi tên,
 * nên bản sao lưu dở dang không bao giờ bị tính là bản tốt.
 *
 * Giữ lại: BACKUP_KEEP bản mới nhất (mặc định 14), cộng bản cuối của mỗi ngày / tuần / tháng gần đây
 * (BACKUP_KEEP_DAILY / _WEEKLY / _MONTHLY, mặc định 0). Có BACKUP_COPY_DIR thì chép thêm sang đó.
 *
 * Chạy: npm run backup (đọc cấu hình từ backend/.env). Khôi phục: npm run restore.
 * Không sao lưu .env (chứa mật khẩu, API key) — cất .env riêng ở nơi an toàn.
 */
const { spawn } = require('child_process');
const fs = require('fs');
const path = require('path');
const { pipeline } = require('stream/promises');
const JSZip = require('jszip');
const { Client } = require('pg');
const { findPgTool, listBackups, settings, sha256, stampTime } = require('./lib');

const PARTIAL = '.dang-ghi-';
/** Thư mục tạm cũ hơn mức này chắc chắn là của lần sao lưu bị ngắt giữa chừng. */
const STALE_PARTIAL_MS = 6 * 3600 * 1000;

/**
 * Chạy lệnh, ghi stdout thẳng vào tệp. Không truyền đường dẫn tệp cho pg_dump vì pg_dump trên Windows
 * không mở được đường dẫn có dấu tiếng Việt ("Dịch vụ kế toán").
 */
async function runToFile(command, args, file, env) {
  const child = spawn(command, args, { stdio: ['ignore', 'pipe', 'pipe'], env });
  let stderr = '';
  child.stderr.on('data', (chunk) => (stderr += chunk));
  const exited = new Promise((resolve, reject) => {
    child.on('error', (error) => reject(new Error(`${path.basename(command)}: ${error.message} (cài PostgreSQL client hoặc đặt PG_DUMP trong .env)`)));
    child.on('close', resolve);
  });
  // Chờ cả lệnh kết thúc lẫn tệp ghi xong xuống đĩa.
  const [code] = await Promise.all([exited, pipeline(child.stdout, fs.createWriteStream(file))]);
  if (code !== 0) throw new Error(`${path.basename(command)}: ${stderr.trim() || `mã lỗi ${code}`}`);
}

async function zipDirectory(source, target) {
  const zip = new JSZip();
  const walk = (dir, prefix) => {
    for (const entry of fs.readdirSync(dir, { withFileTypes: true })) {
      const full = path.join(dir, entry.name);
      // Bỏ tệp tạm đang ghi dở (.tmp) của kho JSON và thư mục ẩn (dữ liệu cũ giữ lại khi khôi phục).
      if (entry.name.startsWith('.') || entry.name.endsWith('.tmp')) continue;
      if (entry.isDirectory()) walk(full, `${prefix}${entry.name}/`);
      else zip.file(`${prefix}${entry.name}`, fs.readFileSync(full));
    }
  };
  if (fs.existsSync(source)) walk(source, '');
  fs.writeFileSync(target, await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' }));
}

/** Chép các tệp sao kê gốc chưa có vào kho chung; trả về danh sách tệp (không kèm nội dung) và số tệp mới. */
async function exportStatementFiles(databaseUrl, store) {
  fs.mkdirSync(store, { recursive: true });
  const client = new Client({ connectionString: databaseUrl });
  await client.connect();
  try {
    const exists = await client.query(`SELECT to_regclass('public.statement_files') AS name`);
    if (!exists.rows[0].name) return { files: [], added: 0 };
    const { rows: files } = await client.query(
      // ::text giữ đủ micro giây (kiểu Date của JS chỉ tới mili giây).
      'SELECT hash, name, mime_type, size, page_count, created_at::text AS created_at FROM statement_files ORDER BY statement_files.created_at',
    );
    let added = 0;
    for (const { hash, size } of files) {
      if (!/^[0-9a-f]{64}$/.test(hash)) throw new Error(`Mã tệp sao kê không hợp lệ: ${hash}`);
      const target = path.join(store, hash);
      if (fs.existsSync(target) && fs.statSync(target).size === size) continue;
      // Từng tệp một để không nạp hết vào bộ nhớ.
      const { rows } = await client.query('SELECT data FROM statement_files WHERE hash = $1', [hash]);
      if (!rows[0]) continue;
      const temporary = `${target}.${process.pid}.tmp`;
      fs.writeFileSync(temporary, rows[0].data);
      fs.renameSync(temporary, target);
      added += 1;
    }
    return { files, added };
  } finally {
    await client.end();
  }
}

/** Các bản được giữ: `keep` bản mới nhất + bản cuối cùng của mỗi ngày / tuần / tháng gần nhất. */
function keptBackups(stamps, keep, daily, weekly, monthly) {
  const newestFirst = [...stamps].sort().reverse();
  const kept = new Set(newestFirst.slice(0, keep));
  // Ngày / tuần / tháng tính theo giờ Việt Nam (UTC+7); tuần bắt đầu từ thứ Hai.
  const day = (stamp) => Math.floor((stampTime(stamp) + 7 * 3600 * 1000) / 86400000);
  const month = (stamp) => new Date(day(stamp) * 86400000).toISOString().slice(0, 7);
  const periods = [
    [daily, day],
    [weekly, (stamp) => Math.floor((day(stamp) + 3) / 7)],
    [monthly, month],
  ];
  for (const [limit, periodOf] of periods) {
    const seen = new Set();
    for (const stamp of newestFirst) {
      if (seen.size >= limit) break;
      const period = periodOf(stamp);
      if (seen.has(period)) continue;
      seen.add(period);
      kept.add(stamp);
    }
  }
  return kept;
}

function prune(dir, env) {
  const count = (name, fallback) => {
    const value = Number.parseInt(env[name] || '', 10);
    return Number.isFinite(value) && value >= 0 ? value : fallback;
  };
  const stamps = listBackups(dir);
  const kept = keptBackups(
    stamps,
    Math.max(count('BACKUP_KEEP', 14), 1),
    count('BACKUP_KEEP_DAILY', 0),
    count('BACKUP_KEEP_WEEKLY', 0),
    count('BACKUP_KEEP_MONTHLY', 0),
  );
  const removed = stamps.filter((stamp) => !kept.has(stamp));
  for (const stamp of removed) fs.rmSync(path.join(dir, stamp), { recursive: true, force: true });
  for (const name of fs.readdirSync(dir).filter((entry) => entry.startsWith(PARTIAL))) {
    const full = path.join(dir, name);
    if (Date.now() - fs.statSync(full).mtimeMs > STALE_PARTIAL_MS) fs.rmSync(full, { recursive: true, force: true });
  }
  return { removed: removed.length, remaining: kept.size };
}

/** Chép một bản (và các tệp sao kê còn thiếu) sang nơi khác, cũng qua thư mục tạm. */
function copyBackup(backupRoot, copyRoot, stamp, files) {
  const store = path.join(copyRoot, 'files');
  fs.mkdirSync(store, { recursive: true });
  for (const { hash, size } of files) {
    const target = path.join(store, hash);
    if (fs.existsSync(target) && fs.statSync(target).size === size) continue;
    fs.copyFileSync(path.join(backupRoot, 'files', hash), `${target}.tmp`);
    fs.renameSync(`${target}.tmp`, target);
  }
  const partial = path.join(copyRoot, PARTIAL + stamp);
  fs.cpSync(path.join(backupRoot, stamp), partial, { recursive: true });
  fs.renameSync(partial, path.join(copyRoot, stamp));
}

async function main() {
  const { env, databaseUrl, dataDir, backupRoot } = settings();
  const stamp = new Date().toISOString().replace(/[-:]/g, '').replace('T', '-').slice(0, 15);
  const partial = path.join(backupRoot, PARTIAL + stamp);
  const target = path.join(backupRoot, stamp);
  fs.mkdirSync(partial, { recursive: true });

  let manifest;
  let exported;
  try {
    const dbFile = path.join(partial, 'db.dump');
    // Kết nối truyền qua biến môi trường để mật khẩu không hiện trong danh sách tiến trình.
    const url = new URL(databaseUrl);
    const connection = {
      PGHOST: url.hostname,
      PGPORT: url.port || '5432',
      PGUSER: decodeURIComponent(url.username),
      PGPASSWORD: decodeURIComponent(url.password),
      PGDATABASE: decodeURIComponent(url.pathname.slice(1)),
    };
    await runToFile(
      findPgTool(env, 'pg_dump'),
      ['--format=custom', '--no-owner', '--no-privileges', '--exclude-table-data=public.statement_files'],
      dbFile,
      { ...env, ...connection },
    );
    // Lấy danh sách tệp SAU khi dump: mọi tệp mà dữ liệu trong dump nhắc tới chắc chắn đã có trong danh sách.
    exported = await exportStatementFiles(databaseUrl, path.join(backupRoot, 'files'));
    const filesFile = path.join(partial, 'files.json');
    fs.writeFileSync(filesFile, JSON.stringify(exported.files, null, 1));
    const dataFile = path.join(partial, 'data.zip');
    await zipDirectory(dataDir, dataFile);

    manifest = { createdAt: new Date().toISOString(), files: [], restore: 'Xem README.md, mục "Sao lưu & khôi phục".' };
    for (const file of [dbFile, filesFile, dataFile]) {
      manifest.files.push({ name: path.basename(file), bytes: fs.statSync(file).size, sha256: await sha256(file) });
    }
    fs.writeFileSync(path.join(partial, 'manifest.json'), JSON.stringify(manifest, null, 2));
    fs.renameSync(partial, target);
  } catch (error) {
    fs.rmSync(partial, { recursive: true, force: true });
    throw error;
  }

  if (env.BACKUP_COPY_DIR) {
    const copyRoot = path.resolve(__dirname, '..', env.BACKUP_COPY_DIR);
    copyBackup(backupRoot, copyRoot, stamp, exported.files);
    prune(copyRoot, env);
    console.log(`Đã chép thêm sang ${path.join(copyRoot, stamp)}`);
  }
  const { removed, remaining } = prune(backupRoot, env);

  console.log(`Đã sao lưu vào ${target}`);
  for (const file of manifest.files) console.log(`  ${file.name.padEnd(10)} ${(file.bytes / 1024).toFixed(0).padStart(8)} KB  sha256 ${file.sha256.slice(0, 16)}…`);
  console.log(`  Tệp sao kê gốc: ${exported.files.length} tệp, chép mới ${exported.added} tệp.`);
  if (removed) console.log(`Đã xóa ${removed} bản cũ (còn ${remaining} bản).`);
}

if (require.main === module) {
  main().catch((error) => {
    console.error(`Sao lưu THẤT BẠI: ${error.message}`);
    process.exit(1);
  });
}

module.exports = { keptBackups };
