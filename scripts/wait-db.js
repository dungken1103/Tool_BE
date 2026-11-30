/**
 * Chờ PostgreSQL sẵn sàng rồi mới thoát. Cần khi NAS vừa bật: Docker khởi động các container cùng lúc,
 * không theo thứ tự, mà backend tạo bảng / tài khoản admin ngay lúc khởi động.
 */
const { Client } = require('pg');
const { settings } = require('./lib');

async function waitForDatabase() {
  const { databaseUrl } = settings();
  for (let attempt = 1; ; attempt += 1) {
    const client = new Client({ connectionString: databaseUrl, connectionTimeoutMillis: 5000 });
    // Kết nối rớt giữa chừng (CSDL đang khởi động) thì thử lại, không làm dừng chương trình.
    client.on('error', () => {});
    try {
      await client.connect();
      await client.query('SELECT 1');
      return;
    } catch (error) {
      if (attempt === 1 || attempt % 15 === 0) console.log(`Đang chờ cơ sở dữ liệu… (${error.message || error.code})`);
      await new Promise((resolve) => setTimeout(resolve, 2000));
    } finally {
      await client.end().catch(() => {});
    }
  }
}

if (require.main === module) {
  waitForDatabase().catch((error) => {
    console.error(error.message);
    process.exit(1);
  });
}

module.exports = { waitForDatabase };
