/** Phần dùng chung của backup.js, backup-loop.js, restore.js, wait-db.js. */
const crypto = require('crypto');
const fs = require('fs');
const path = require('path');

const ROOT = path.resolve(__dirname, '..');
/** Tên thư mục một bản sao lưu: YYYYMMDD-HHMMSS (giờ UTC). */
const STAMP = /^\d{8}-\d{6}$/;

function readEnv() {
  const env = { ...process.env };
  const file = path.join(ROOT, '.env');
  if (fs.existsSync(file)) {
    for (const line of fs.readFileSync(file, 'utf8').split(/\r?\n/)) {
      const match = /^\s*([A-Z0-9_]+)\s*=\s*(.*)\s*$/.exec(line);
      if (match && env[match[1]] === undefined) env[match[1]] = match[2].replace(/^["']|["']$/g, '');
    }
  }
  return env;
}

function settings() {
  const env = readEnv();
  if (!env.DATABASE_URL) throw new Error('Thiếu DATABASE_URL (xem backend/.env.example).');
  return {
    env,
    databaseUrl: env.DATABASE_URL,
    dataDir: path.resolve(ROOT, env.DATA_DIR || 'data'),
    backupRoot: path.resolve(ROOT, env.BACKUP_DIR || 'backups'),
  };
}

/** pg_dump / pg_restore: biến PG_DUMP / PG_RESTORE, hoặc bản cài mặc định của PostgreSQL trên Windows, hoặc trong PATH. */
function findPgTool(env, name) {
  const override = env[name.toUpperCase()];
  if (override) return override;
  if (process.platform === 'win32') {
    const base = 'C:\\Program Files\\PostgreSQL';
    if (fs.existsSync(base)) {
      const versions = fs.readdirSync(base).filter((entry) => /^\d+$/.test(entry)).sort((a, b) => Number(b) - Number(a));
      for (const version of versions) {
        const candidate = path.join(base, version, 'bin', `${name}.exe`);
        if (fs.existsSync(candidate)) return candidate;
      }
    }
  }
  return name;
}

/** Băm theo luồng để không nạp cả tệp lớn vào bộ nhớ. */
async function sha256(file) {
  const hash = crypto.createHash('sha256');
  for await (const chunk of fs.createReadStream(file)) hash.update(chunk);
  return hash.digest('hex');
}

/** Các bản sao lưu hoàn chỉnh (có manifest.json), cũ → mới. */
function listBackups(dir) {
  if (!fs.existsSync(dir)) return [];
  return fs.readdirSync(dir).filter((name) => STAMP.test(name) && fs.existsSync(path.join(dir, name, 'manifest.json'))).sort();
}

const stampTime = (stamp) =>
  Date.UTC(+stamp.slice(0, 4), +stamp.slice(4, 6) - 1, +stamp.slice(6, 8), +stamp.slice(9, 11), +stamp.slice(11, 13), +stamp.slice(13, 15));

module.exports = { ROOT, STAMP, findPgTool, listBackups, settings, sha256, stampTime };
