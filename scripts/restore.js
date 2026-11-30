/**
 * Khôi phục từ một bản sao lưu. PHẢI dừng backend trước.
 *   npm run restore                       → liệt kê các bản sao lưu
 *   npm run restore -- <bản|latest> --yes → khôi phục
 *
 * An toàn: kiểm tra SHA-256 → dựng CSDL MỚI bên cạnh → chỉ khi dựng xong hoàn chỉnh mới đổi chỗ.
 * Dữ liệu trước khi khôi phục được giữ lại (một bản): CSDL "<tên>_truoc_khoi_phuc" và thư mục DATA_DIR/.truoc-khoi-phuc.
 */
const { spawn } = require('child_process');
const fs = require('fs');
const path = require('path');
const { pipeline } = require('stream/promises');
const JSZip = require('jszip');
const { Client } = require('pg');
const { findPgTool, listBackups, settings, sha256 } = require('./lib');

const PREVIOUS_DIR = '.truoc-khoi-phuc';
const STAGING_DIR = '.dang-khoi-phuc';
const quote = (name) => `"${name.replace(/"/g, '""')}"`;

async function withClient(connectionString, work) {
  const client = new Client({ connectionString });
  await client.connect();
  try {
    return await work(client);
  } finally {
    await client.end();
  }
}

/** Đưa tệp qua stdin: pg_restore trên Windows không mở được đường dẫn có dấu tiếng Việt. */
async function pgRestore(env, connection, section, file) {
  const command = findPgTool(env, 'pg_restore');
  const args = ['--exit-on-error', '--no-owner', '--no-privileges', `--section=${section}`, `--dbname=${connection.PGDATABASE}`];
  const child = spawn(command, args, { stdio: ['pipe', 'inherit', 'pipe'], env: { ...env, ...connection } });
  let stderr = '';
  child.stderr.on('data', (chunk) => (stderr += chunk));
  const exited = new Promise((resolve, reject) => {
    child.on('error', (error) => reject(new Error(`${path.basename(command)}: ${error.message}`)));
    child.on('close', resolve);
  });
  // pg_restore có thể đóng stdin sớm khi đã đọc đủ phần cần; kết quả xét theo mã thoát.
  const [code] = await Promise.all([exited, pipeline(fs.createReadStream(file), child.stdin).catch(() => {})]);
  if (code !== 0) throw new Error(`pg_restore (${section}): ${stderr.trim() || `mã lỗi ${code}`}`);
}

async function verify(dir, store) {
  const manifest = JSON.parse(fs.readFileSync(path.join(dir, 'manifest.json'), 'utf8'));
  for (const { name, sha256: expected } of manifest.files) {
    if ((await sha256(path.join(dir, name))) !== expected) throw new Error(`Bản sao lưu bị hỏng: ${name} sai mã SHA-256. Hãy chọn bản khác.`);
  }
  // Bản sao lưu kiểu cũ không có files.json (tệp gốc nằm luôn trong db.dump).
  const listFile = path.join(dir, 'files.json');
  const files = fs.existsSync(listFile) ? JSON.parse(fs.readFileSync(listFile, 'utf8')) : [];
  for (const { hash, name } of files) {
    const file = path.join(store, hash);
    if (!fs.existsSync(file)) throw new Error(`Thiếu tệp sao kê "${name}" trong ${store}. Cần chép cả thư mục "files" của nơi sao lưu.`);
    if ((await sha256(file)) !== hash) throw new Error(`Tệp sao kê "${name}" trong ${store} bị hỏng.`);
  }
  return files;
}

/** Giải nén data.zip vào thư mục tạm bên trong DATA_DIR (cùng ổ, để đổi chỗ bằng rename). */
async function stageData(zipFile, dataDir) {
  const staging = path.join(dataDir, STAGING_DIR);
  fs.rmSync(staging, { recursive: true, force: true });
  fs.mkdirSync(staging, { recursive: true });
  const zip = await JSZip.loadAsync(fs.readFileSync(zipFile));
  for (const entry of Object.values(zip.files)) {
    const target = path.resolve(staging, entry.name);
    if (target !== staging && !target.startsWith(staging + path.sep)) throw new Error(`Đường dẫn lạ trong data.zip: ${entry.name}`);
    if (entry.dir) {
      fs.mkdirSync(target, { recursive: true });
    } else {
      fs.mkdirSync(path.dirname(target), { recursive: true });
      fs.writeFileSync(target, await entry.async('nodebuffer'));
    }
  }
  return staging;
}

function swapData(staging, dataDir) {
  const previous = path.join(dataDir, PREVIOUS_DIR);
  fs.rmSync(previous, { recursive: true, force: true });
  fs.mkdirSync(previous);
  for (const name of fs.readdirSync(dataDir)) {
    if (!name.startsWith('.')) fs.renameSync(path.join(dataDir, name), path.join(previous, name));
  }
  for (const name of fs.readdirSync(staging)) fs.renameSync(path.join(staging, name), path.join(dataDir, name));
  fs.rmSync(staging, { recursive: true, force: true });

  // Trong container, khôi phục chạy bằng root còn backend thì không → trả quyền về chủ của DATA_DIR.
  if (process.getuid && process.getuid() === 0) {
    const { uid, gid } = fs.statSync(dataDir);
    const chown = (target) => {
      fs.lchownSync(target, uid, gid);
      if (fs.lstatSync(target).isDirectory()) for (const name of fs.readdirSync(target)) chown(path.join(target, name));
    };
    for (const name of fs.readdirSync(dataDir)) chown(path.join(dataDir, name));
  }
}

async function main() {
  const { env, databaseUrl, dataDir, backupRoot } = settings();
  const backups = listBackups(backupRoot);
  const [choice, confirmation] = process.argv.slice(2);
  if (!choice) {
    console.log(`Các bản sao lưu trong ${backupRoot} (mới nhất ở cuối):`);
    for (const stamp of backups) {
      const { createdAt } = JSON.parse(fs.readFileSync(path.join(backupRoot, stamp, 'manifest.json'), 'utf8'));
      console.log(`  ${stamp}   ${new Date(createdAt).toLocaleString('vi-VN', { timeZone: 'Asia/Ho_Chi_Minh' })}`);
    }
    console.log('Khôi phục: dừng backend rồi chạy  npm run restore -- <tên bản | latest> --yes');
    return;
  }
  const stamp = choice === 'latest' ? backups[backups.length - 1] : choice;
  if (!stamp || !backups.includes(stamp)) throw new Error(`Không có bản sao lưu "${choice}".`);
  if (confirmation !== '--yes') throw new Error('Khôi phục sẽ THAY dữ liệu hiện tại. Thêm --yes để xác nhận.');

  const dir = path.join(backupRoot, stamp);
  const store = path.join(backupRoot, 'files');
  console.log(`Kiểm tra bản ${stamp}…`);
  const files = await verify(dir, store);

  const url = new URL(databaseUrl);
  const database = decodeURIComponent(url.pathname.slice(1));
  const building = `${database}_dang_khoi_phuc`;
  const previous = `${database}_truoc_khoi_phuc`;
  const urlFor = (name) => {
    const other = new URL(databaseUrl);
    other.pathname = `/${encodeURIComponent(name)}`;
    return other.toString();
  };
  const connection = {
    PGHOST: url.hostname,
    PGPORT: url.port || '5432',
    PGUSER: decodeURIComponent(url.username),
    PGPASSWORD: decodeURIComponent(url.password),
    PGDATABASE: building,
  };

  // CSDL "postgres" chỉ để ra lệnh tạo / đổi tên CSDL khác.
  await withClient(urlFor('postgres'), async (admin) => {
    const isOpen = async () =>
      (await admin.query('SELECT count(*)::int AS n FROM pg_stat_activity WHERE datname = $1', [database])).rows[0].n > 0;
    if (await isOpen()) throw new Error('Còn chương trình đang dùng cơ sở dữ liệu. Dừng backend (và cửa sổ pgAdmin nếu có) rồi chạy lại.');

    console.log('Dựng cơ sở dữ liệu mới từ bản sao lưu…');
    await admin.query(`DROP DATABASE IF EXISTS ${quote(building)}`);
    await admin.query(`CREATE DATABASE ${quote(building)} TEMPLATE template0 ENCODING 'UTF8'`);
    const dump = path.join(dir, 'db.dump');
    await pgRestore(env, connection, 'pre-data', dump);
    await pgRestore(env, connection, 'data', dump);
    // Nạp tệp gốc trước "post-data" (khóa ngoại): kết quả AI tham chiếu tới bảng tệp gốc.
    await withClient(urlFor(building), async (client) => {
      for (const file of files) {
        await client.query(
          `INSERT INTO public.statement_files (hash, name, mime_type, size, page_count, data, created_at) VALUES ($1, $2, $3, $4, $5, $6, $7)`,
          [file.hash, file.name, file.mime_type, file.size, file.page_count, fs.readFileSync(path.join(store, file.hash)), file.created_at],
        );
      }
    });
    await pgRestore(env, connection, 'post-data', dump);
    const staging = await stageData(path.join(dir, 'data.zip'), dataDir);

    console.log('Đổi sang dữ liệu vừa khôi phục…');
    if (await isOpen()) throw new Error('Có chương trình vừa mở lại cơ sở dữ liệu nên chưa đổi gì. Dừng backend rồi chạy lại.');
    await admin.query(`DROP DATABASE IF EXISTS ${quote(previous)}`);
    const exists = (await admin.query('SELECT 1 FROM pg_database WHERE datname = $1', [database])).rows.length > 0;
    // Hai lần đổi tên trong một giao dịch: hoặc đổi cả hai, hoặc không đổi gì.
    await admin.query('BEGIN');
    try {
      if (exists) await admin.query(`ALTER DATABASE ${quote(database)} RENAME TO ${quote(previous)}`);
      await admin.query(`ALTER DATABASE ${quote(building)} RENAME TO ${quote(database)}`);
      swapData(staging, dataDir);
      await admin.query('COMMIT');
    } catch (error) {
      await admin.query('ROLLBACK').catch(() => {});
      throw error;
    }
  });

  console.log(`Đã khôi phục bản ${stamp} (${files.length} tệp sao kê gốc). Giờ có thể bật lại backend.`);
  console.log(`Dữ liệu trước đó vẫn còn ở CSDL "${previous}" và thư mục ${path.join(dataDir, PREVIOUS_DIR)}.`);
}

main().catch((error) => {
  console.error(`Khôi phục THẤT BẠI: ${error.message}`);
  process.exit(1);
});
