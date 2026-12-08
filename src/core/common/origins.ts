/**
 * Địa chỉ web của công cụ được phép gọi API (CORS + chống CSRF), lấy từ FRONTEND_ORIGIN.
 * Nhiều địa chỉ cách nhau bằng dấu phẩy, vd: http://localhost:5173,https://abc-5173.asse.devtunnels.ms
 */
export function frontendOrigins(value: string | undefined): string[] {
  const list = (value || '')
    .split(',')
    .map((origin) => origin.trim().replace(/\/+$/, ''))
    .filter(Boolean);
  return list.length ? [...new Set(list)] : ['http://localhost:5173'];
}

/** Mọi địa chỉ đều là https → cookie đặt cờ Secure, bật HSTS. Có địa chỉ http (localhost) thì không, để cookie vẫn dùng được. */
export const allHttps = (origins: string[]) => origins.every((origin) => origin.startsWith('https://'));

/** Origin của trình duyệt trùng đúng địa chỉ (tên / IP + cổng) mà yêu cầu gửi tới. */
export function isSameOrigin(origin: string, host: string | undefined) {
  try {
    return !!host && new URL(origin).host === host.toLowerCase();
  } catch {
    return false;
  }
}
