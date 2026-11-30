/**
 * Tự sao lưu, dành cho máy không bật 24/7 (chạy trong container "backup"):
 *   - Vừa bật máy: bản gần nhất cũ hơn BACKUP_EVERY_HOURS (mặc định 4) giờ thì sao lưu ngay.
 *   - Trong lúc bật: cứ BACKUP_EVERY_HOURS giờ sao lưu một lần.
 * Lỗi thì ghi backups/loi-sao-luu.txt (app điều khiển đọc để cảnh báo) và thử lại sau 10 phút; thành công thì xóa tệp đó.
 */
const { spawn } = require('child_process');
const fs = require('fs');
const path = require('path');
const { listBackups, settings, stampTime } = require('./lib');
const { waitForDatabase } = require('./wait-db');

const CHECK_MS = 60 * 1000;
const RETRY_MS = 10 * 60 * 1000;
const sleep = (ms) => new Promise((resolve) => setTimeout(resolve, ms));

function runBackup() {
  return new Promise((resolve) => {
    const child = spawn(process.execPath, [path.join(__dirname, 'backup.js')], { stdio: ['ignore', 'inherit', 'pipe'] });
    let stderr = '';
    child.stderr.on('data', (chunk) => {
      stderr += chunk;
      process.stderr.write(chunk);
    });
    child.on('error', (error) => resolve(error.message));
    child.on('close', (code) => resolve(code === 0 ? '' : stderr.trim() || `mã lỗi ${code}`));
  });
}

async function main() {
  const { env, backupRoot } = settings();
  const everyMs = Math.max(Number(env.BACKUP_EVERY_HOURS) || 4, 0.25) * 3600 * 1000;
  const errorFile = path.join(backupRoot, 'loi-sao-luu.txt');
  await waitForDatabase();
  console.log(`Tự sao lưu mỗi ${everyMs / 3600000} giờ vào ${backupRoot}`);

  for (;;) {
    const latest = listBackups(backupRoot).pop();
    const age = latest ? Date.now() - stampTime(latest) : Infinity;
    // age âm = đồng hồ máy bị lùi: cũng sao lưu để không bị ngừng sao lưu.
    if (age >= 0 && age < everyMs) {
      // Bản mới (kể cả bản do bấm nút) đã thành công → hết lỗi.
      if (fs.existsSync(errorFile) && fs.statSync(errorFile).mtimeMs < stampTime(latest)) fs.rmSync(errorFile, { force: true });
      await sleep(CHECK_MS);
      continue;
    }
    const error = await runBackup();
    try {
      if (error) fs.writeFileSync(errorFile, `${new Date().toISOString()} ${error}\n`);
      else fs.rmSync(errorFile, { force: true });
    } catch (writeError) {
      console.error(`Không ghi được ${errorFile}: ${writeError.message}`);
    }
    await sleep(error || age < 0 ? RETRY_MS : CHECK_MS);
  }
}

main().catch((error) => {
  console.error(error.message);
  process.exit(1);
});
