import { Injectable, InternalServerErrorException, Logger } from '@nestjs/common';
import { ConfigService } from '@nestjs/config';
import { GoogleGenAI, Part, Schema, ThinkingLevel } from '@google/genai';
import { ActiveKey, KeysService } from '../keys/keys.service';

const MAX_ATTEMPTS = 3;
/** Model quá tải (503 / 500 / UNAVAILABLE): mỗi lần thử đều bị Google tính vào hạn mức ngày, nên chỉ thử lại 1 lần (chờ ≈ 8 giây) rồi chuyển model dự phòng. */
const OVERLOAD_ATTEMPTS = 2;
const OVERLOAD_DELAYS = [8000];
/** Model dự phòng chỉ thử 1 lần rồi chuyển model kế tiếp (tốn ít lượt, người dùng không phải đợi lâu). */
const FALLBACK_OVERLOAD_ATTEMPTS = 1;
/** Mặc định khi GEMINI_FALLBACK_MODEL để trống: cùng dòng 3.x, đã gọi thử được bằng key của công ty (22/12/2026). */
const DEFAULT_FALLBACK_MODELS = 'gemini-3.5-flash,gemini-3.1-flash-lite';

/** Model mới không nhận mức suy nghĩ đang đặt (vd MINIMAL) → gọi lại không kèm mức suy nghĩ. */
const isThinkingUnsupported = (error: unknown) => statusOf(error) === 400 && /thinking level/i.test(messageOf(error));

const sleep = (ms: number) => new Promise((resolve) => setTimeout(resolve, ms));

const statusOf = (error: unknown) =>
  error && typeof error === 'object' && 'status' in error ? Number((error as { status: unknown }).status) : NaN;

const messageOf = (error: unknown) => (error instanceof Error ? error.message : '');

const isDailyQuota = (error: unknown) => statusOf(error) === 429 && /per ?day/i.test(messageOf(error));

/** Key sai, bị thu hồi hoặc project bị khóa: key này không dùng được nữa, nhưng key khác có thể vẫn tốt. */
const isBadKey = (error: unknown) =>
  [401, 403].includes(statusOf(error)) || /API key not valid|API_KEY_INVALID|suspended/i.test(messageOf(error));

/** Google báo model đang quá tải / tạm không phục vụ: chờ rồi thử lại, hoặc chuyển model dự phòng. */
const isOverloaded = (error: unknown) =>
  [500, 503].includes(statusOf(error)) || /overloaded|UNAVAILABLE|high demand|try again later/i.test(messageOf(error));

/** Lỗi key / quyền / yêu cầu sai / hết hạn mức ngày: thử lại cùng key cũng không qua. */
const isPermanent = (error: unknown) =>
  [400, 401, 403, 404].includes(statusOf(error)) || isDailyQuota(error) || isBadKey(error);

/** Nhật ký một lần gọi Gemini (một lần thử của một model). */
export interface GeminiTrace {
  model: string;
  /** Lần thử thứ mấy của model này (bắt đầu từ 1). */
  attempt: number;
  /** Thời gian chờ Google trả lời, mili-giây. */
  ms: number;
  result: 'ok' | 'quá tải' | 'lỗi khác';
  /** Mã lỗi HTTP (nếu có) hoặc tên lỗi. */
  code?: number | string;
  /** Tên (nhãn) của API key đã dùng. */
  key?: string;
}

const errorCode = (error: unknown): number | string | undefined => {
  const status = statusOf(error);
  if (Number.isFinite(status)) return status;
  return error instanceof Error ? error.name : undefined;
};

const shorten = (text: string) => (text.length > 300 ? `${text.slice(0, 300)}…` : text);

function describeError(error: unknown) {
  const status = statusOf(error);
  const raw = messageOf(error);
  if (error instanceof SyntaxError) return 'Không đọc được phản hồi có cấu trúc từ Gemini.';
  if (status === 429) return 'Gemini báo vượt hạn mức (429). Đợi một lúc hoặc giảm GEMINI_CONCURRENCY.';
  if (isOverloaded(error)) return 'Gemini đang quá tải (phía Google), đã chờ, thử lại và thử cả model dự phòng vẫn chưa được. Đợi vài phút rồi bấm lại.';
  if (status === 404) return `Không tìm thấy model Gemini — kiểm tra GEMINI_MODEL. (${raw})`;
  return raw || 'Lỗi dịch vụ Gemini.';
}

@Injectable()
export class GeminiService {
  private readonly logger = new Logger(GeminiService.name);
  private readonly clients = new Map<string, GoogleGenAI>();
  readonly model: string;
  /** Các model dự phòng, thử lần lượt khi model chính quá tải (GEMINI_FALLBACK_MODEL, cách nhau dấu phẩy; "none" = không dùng). */
  private readonly fallbackModels: string[];
  readonly concurrency: number;
  /** Mức "suy nghĩ" của Gemini 3.x; đọc sao kê là việc chép số, suy nghĩ nhiều chỉ làm chậm. */
  private readonly thinkingLevel?: ThinkingLevel;

  constructor(
    configService: ConfigService,
    private readonly keys: KeysService,
  ) {
    this.model = configService.get<string>('GEMINI_MODEL') || 'gemini-3.6-flash';
    const fallback = (configService.get<string>('GEMINI_FALLBACK_MODEL') || '').trim() || DEFAULT_FALLBACK_MODELS;
    this.fallbackModels = /^(none|off|khong)$/i.test(fallback) ? [] : [...new Set(fallback.split(',').map((name) => name.trim()).filter((name) => name && name !== this.model))];
    this.concurrency = Number(configService.get<string>('GEMINI_CONCURRENCY')) || 4;
    const level = (configService.get<string>('GEMINI_THINKING_LEVEL') || '').trim().toUpperCase();
    this.thinkingLevel = level && level in ThinkingLevel ? ThinkingLevel[level as keyof typeof ThinkingLevel] : undefined;
  }

  /** Báo lỗi sớm khi không còn key nào dùng được — các chức năng không cần AI (danh mục, xuất file) vẫn chạy. */
  async assertConfigured() {
    if (!(await this.keys.acquire())) throw new InternalServerErrorException(await this.noKeyMessage());
  }

  private async noKeyMessage() {
    return (await this.keys.hasKeys())
      ? 'Tất cả API key đã hết hạn mức hoặc không dùng được. Thêm key mới ở mục "API key" trên trang web.'
      : 'Chưa có API key. Thêm key ở mục "API key" trên trang web hoặc đặt GEMINI_API_KEY trong backend/.env.';
  }

  private clientFor(apiKey: string) {
    let client = this.clients.get(apiKey);
    if (!client) {
      client = new GoogleGenAI({ apiKey });
      this.clients.set(apiKey, client);
    }
    return client;
  }

  /**
   * Gọi Gemini trả về JSON theo schema. Key hết hạn mức ngày hoặc không hợp lệ được đánh dấu trong DB
   * (kèm nhật ký) rồi tự chuyển sang key kế tiếp; lỗi mạng hoặc JSON hỏng thì thử lại tối đa 3 lần.
   * trace (tùy chọn): mỗi lần gọi Google được ghi thêm một mục (model, lần thử, số mili-giây, kết quả).
   */
  async generateJson<T>(parts: Part[], schema: Schema, systemInstruction: string, trace?: GeminiTrace[]): Promise<T> {
    for (;;) {
      const key = await this.keys.acquire();
      if (!key) throw new Error(await this.noKeyMessage());
      try {
        try {
          return await this.callWithRetry<T>(key, parts, schema, systemInstruction, this.model, OVERLOAD_ATTEMPTS, trace);
        } catch (error) {
          // Model chính vẫn quá tải sau khi chờ: thử model dự phòng (nếu có cài) trước khi báo lỗi.
          if (!isOverloaded(error) || !this.fallbackModels.length) throw error;
          let lastError = error;
          for (const model of this.fallbackModels) {
            try {
              return await this.callWithRetry<T>(key, parts, schema, systemInstruction, model, FALLBACK_OVERLOAD_ATTEMPTS, trace);
            } catch (fallbackError) {
              // Model dự phòng không có / không dùng được với key này thì bỏ qua, thử model kế tiếp.
              if (!isOverloaded(fallbackError) && !(statusOf(fallbackError) === 404) && !(statusOf(fallbackError) === 400)) throw fallbackError;
              lastError = isOverloaded(fallbackError) ? fallbackError : lastError;
            }
          }
          throw lastError;
        }
      } catch (error) {
        if (isDailyQuota(error)) {
          await this.keys.markExhausted(key.id, shorten(messageOf(error)));
        } else if (isBadKey(error)) {
          await this.keys.markInvalid(key.id, shorten(messageOf(error)));
        } else {
          throw new Error(describeError(error));
        }
      }
    }
  }

  /** Chờ giữa các lần thử (tách riêng để test thay bằng chờ 0 giây). */
  protected wait(ms: number) {
    return sleep(ms);
  }

  /** Ghi nhật ký một lần gọi: thêm vào trace (nếu có) và log 1 dòng. */
  private note(trace: GeminiTrace[] | undefined, entry: GeminiTrace) {
    trace?.push(entry);
    const code = entry.code !== undefined ? ` (${entry.code})` : '';
    const line = `Gemini ${entry.model} lần ${entry.attempt}: ${entry.result}${code} sau ${entry.ms} ms${entry.key ? ` [key ${entry.key}]` : ''}`;
    if (entry.result === 'ok') this.logger.log(line);
    else this.logger.warn(line);
  }

  private async callWithRetry<T>(key: ActiveKey, parts: Part[], schema: Schema, systemInstruction: string, model: string, overloadAttempts = OVERLOAD_ATTEMPTS, trace?: GeminiTrace[]): Promise<T> {
    let lastError: unknown;
    let withThinking = !!this.thinkingLevel;
    for (let attempt = 1; ; attempt += 1) {
      const started = Date.now();
      try {
        await this.keys.recordCall(key.id);
        const result = await this.clientFor(key.apiKey).models.generateContent({
          model,
          contents: [{ role: 'user', parts }],
          config: {
            systemInstruction,
            responseMimeType: 'application/json',
            responseSchema: schema,
            temperature: 0,
            maxOutputTokens: 65536,
            ...(withThinking && this.thinkingLevel ? { thinkingConfig: { thinkingLevel: this.thinkingLevel } } : {}),
          },
        });
        const text = result.text;
        if (!text) {
          throw new Error('Gemini không trả về nội dung.');
        }
        const parsed = JSON.parse(text) as T;
        this.note(trace, { model, attempt, ms: Date.now() - started, result: 'ok', ...(key.label ? { key: key.label } : {}) });
        return parsed;
      } catch (error) {
        lastError = error;
        const code = errorCode(error);
        this.note(trace, {
          model, attempt, ms: Date.now() - started, result: isOverloaded(error) ? 'quá tải' : 'lỗi khác',
          ...(code !== undefined ? { code } : {}), ...(key.label ? { key: key.label } : {}),
        });
        if (withThinking && isThinkingUnsupported(error)) { withThinking = false; continue; }
        if (isPermanent(error)) break;
        if (isOverloaded(error)) {
          if (attempt >= overloadAttempts) break;
          // Thêm ngẫu nhiên tới 1 giây để các lời gọi song song không cùng lúc dội lại.
          await this.wait(OVERLOAD_DELAYS[attempt - 1] + Math.random() * 1000);
        } else {
          if (attempt >= MAX_ATTEMPTS) break;
          await this.wait(2000 * attempt);
        }
      }
    }
    throw lastError;
  }
}
