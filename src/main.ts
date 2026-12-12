import { ValidationPipe } from '@nestjs/common';
import { NestFactory } from '@nestjs/core';
import { NestExpressApplication } from '@nestjs/platform-express';
import type { NextFunction, Request, Response } from 'express';
import { AppModule } from './app.module';
import * as path from 'path';
import { allHttps, frontendOrigins, isSameOrigin } from './core/common/origins';
import { ExtensionsService } from './core/extensions/extensions.service';

async function bootstrap() {
  const app = await NestFactory.create<NestExpressApplication>(AppModule, {
    bodyParser: true,
  });
  // Có thể nhiều địa chỉ (localhost + dev tunnel…), cách nhau bằng dấu phẩy.
  const origins = frontendOrigins(process.env.FRONTEND_ORIGIN);
  // Chạy trên NAS / máy chủ: backend phục vụ luôn giao diện đã build, web và API chung một địa chỉ.
  const webDist = process.env.WEB_DIST ? path.resolve(process.env.WEB_DIST) : '';
  // Chạy sau proxy (nginx…) thì bật để lấy đúng IP người dùng cho chặn đăng nhập sai / nhật ký.
  if (process.env.TRUST_PROXY) app.set('trust proxy', process.env.TRUST_PROXY === 'true' ? 1 : process.env.TRUST_PROXY);
  // Không lộ tên / phiên bản máy chủ.
  app.disable('x-powered-by');

  app.use((request: Request, response: Response, next: NextFunction) => {
    // Header bảo mật cơ bản (thay cho helmet): không cho nhúng trang vào iframe, không đoán kiểu tệp, không gửi đường dẫn ra ngoài.
    response.setHeader('X-Content-Type-Options', 'nosniff');
    response.setHeader('X-Frame-Options', 'DENY');
    response.setHeader('Referrer-Policy', 'no-referrer');
    response.setHeader('Cross-Origin-Opener-Policy', 'same-origin');
    response.setHeader('Permissions-Policy', 'camera=(), microphone=(), geolocation=()');
    if (allHttps(origins)) response.setHeader('Strict-Transport-Security', 'max-age=31536000; includeSubDomains');
    // API trả dữ liệu riêng tư: trình duyệt / proxy không lưu lại.
    if (request.path.startsWith('/api/') && !request.path.startsWith('/api/statement/files/')) response.setHeader('Cache-Control', 'no-store');

    // Chống CSRF: thao tác thay đổi dữ liệu gửi từ trình duyệt phải đến từ đúng trang web của công cụ.
    const method = request.method.toUpperCase();
    const origin = request.headers.origin;
    // Web và API chung địa chỉ thì trang của chính máy chủ luôn hợp lệ → đổi IP / tên NAS không phải sửa FRONTEND_ORIGIN.
    const allowed = !origin || origins.includes(origin) || (!!webDist && isSameOrigin(origin, request.headers.host));
    if (!['GET', 'HEAD', 'OPTIONS'].includes(method) && !allowed) {
      response.status(403).json({ statusCode: 403, message: 'Yêu cầu không đến từ trang web của công cụ.' });
      return;
    }
    next();
  });

  // Tiện ích đồng bộ tự cập nhật: bản admin đẩy lên (zip đã ký) thay cho bản đi kèm web nếu không cũ hơn.
  const extensions = app.get(ExtensionsService);
  app.use('/extensions/sync', (request: Request, response: Response, next: NextFunction) => {
    if (request.method !== 'GET' && request.method !== 'HEAD') return next();
    extensions.syncUpdateFile(decodeURIComponent(request.path.replace(/^\//, '')))
      .then((file) => {
        if (!file) return next();
        response.setHeader('Cache-Control', 'no-store');
        response.sendFile(file, { dotfiles: 'deny' });
      })
      .catch(next);
  });
  if (webDist) app.useStaticAssets(webDist);

  app.enableCors({
    origin: origins,
    // Cookie phiên đăng nhập (httpOnly) gửi kèm từ frontend.
    credentials: true,
    // Cho trình duyệt đọc tên file máy chủ đặt khi tải về (vd mua_chi_tiet_<từ>_<đến>_<MST>.xlsx).
    exposedHeaders: ['Content-Disposition'],
  });
  app.useGlobalPipes(
    new ValidationPipe({
      whitelist: true,
      transform: true,
    }),
  );
  app.setGlobalPrefix('api');
  app.useBodyParser('json', { limit: '50mb' });
  app.useBodyParser('urlencoded', { limit: '50mb', extended: true });

  await app.listen(process.env.PORT || 3000);
}

void bootstrap();
