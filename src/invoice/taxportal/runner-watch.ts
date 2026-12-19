/**
 * Canh chừng lượt đang chạy trên MÁY CHẠY (Chrome thật + tiện ích đồng bộ trên máy chủ).
 * Tách riêng (hàm thuần, thời gian truyền vào) để thử tự động được: backend/test/runner-watch.test.mjs.
 *
 * Máy chạy báo "còn sống" mỗi 30 giây (RunnerPanel BEAT_MS) kèm dòng tiến độ cuối cùng của tiện ích (phase),
 * và gửi hóa đơn về (import) mỗi khi tải xong — mỗi lần gọi đều làm mới lastSeen.
 */

/**
 * Im lặng quá 10 phút = mất liên lạc (tắt Chrome / tắt máy / mất mạng). Nhịp báo sống 30 giây; tab ẩn lâu bị Chrome
 * làm chậm hẹn giờ còn ~1 lần / phút → 10 phút là dư ~9 nhịp, không cắt nhầm lượt đang chạy thật.
 */
export const RUNNER_LOST_MS = 10 * 60_000;
/**
 * Vẫn báo sống nhưng KHÔNG tiến triển (dòng tiến độ không đổi, không thêm hóa đơn) quá 40 phút = trang máy chạy bị kẹt
 * (lời hứa không bao giờ xong…). Khoảng lặng dài nhất có chủ ý của web: nghỉ trước lần chạy lại 15 phút (RETRY_WAITS_S)
 * + tiện ích tự cắt lượt kẹt sau 10 phút (STALL_MS) → 40 phút là dư, không cắt nhầm.
 */
export const RUNNER_STALL_MS = 40 * 60_000;
/**
 * Một lượt máy chạy (cả năm của 1 công ty: tối đa 12 tháng × 4 loại) tối đa 12 giờ. Số liệu thật (17/12/2026): vài trăm hóa đơn
 * mua vào cả năm ≈ 1 giờ; công ty vài nghìn hóa đơn ≈ vài giờ → 12 giờ là dư. Quá thì cắt để hàng chờ không đứng mãi; phần đã lấy
 * đã lưu vào phiên, đẩy lại lượt thì bỏ qua phần đó và lấy tiếp. Nhỏ hơn ACTIVE_TTL_MS (24 giờ) của service nên không bị dọn trước.
 */
export const RUNNER_MAX_RUN_MS = 12 * 60 * 60_000;

export interface RunnerWatchJob {
  status: string;
  runner?: boolean;
  createdAt: number;
  startedAt?: number;
  lastSeen?: number;
  /** Lần cuối lượt có tiến triển (dòng tiến độ đổi / thêm hóa đơn). */
  lastProgressAt?: number;
  phase?: string;
}

const minutes = (ms: number) => Math.round(ms / 60_000);

/**
 * Lượt máy chạy đang chạy có phải cắt không. Trả lời lỗi ghi cho người đẩy (nói rõ lý do + đã chờ bao lâu), hoặc null.
 * Thứ tự: mất liên lạc → kẹt không tiến triển → quá giờ tối đa.
 */
export function runnerVerdict(job: RunnerWatchJob, now: number): string | null {
  if (!job.runner || job.status !== 'RUNNING') return null;
  const seen = job.lastSeen || job.startedAt || job.createdAt;
  if (now - seen > RUNNER_LOST_MS) {
    return `Máy chạy trên máy chủ mất liên lạc ${minutes(now - seen)} phút (quá ${minutes(RUNNER_LOST_MS)} phút — tắt Chrome / tắt máy?). Phần đã lấy vẫn đã lưu vào phiên.`;
  }
  const progressed = job.lastProgressAt || job.startedAt || job.createdAt;
  if (now - progressed > RUNNER_STALL_MS) {
    const step = (job.phase || '').trim().slice(0, 160) || 'không rõ';
    return `Máy chạy bị kẹt: ${minutes(now - progressed)} phút không có tiến triển (quá ${minutes(RUNNER_STALL_MS)} phút), dừng ở bước "${step}". Đã cắt lượt để chạy lượt kế; phần đã lấy vẫn đã lưu vào phiên — đẩy lại lượt này để lấy tiếp.`;
  }
  const started = job.startedAt || job.createdAt;
  if (now - started > RUNNER_MAX_RUN_MS) {
    return `Lượt chạy quá ${minutes(RUNNER_MAX_RUN_MS) / 60} giờ (tối đa cho 1 lượt) — đã cắt để chạy lượt kế; phần đã lấy vẫn đã lưu vào phiên.`;
  }
  return null;
}

/**
 * Nhịp báo sống mang dòng tiến độ mới: tiến triển nếu dòng đổi (bỏ phần đếm ngược "còn N giây" — đếm ngược không phải
 * tiến triển) hoặc số hóa đơn đã lưu tăng. Trả true nếu có tiến triển.
 */
export function isRunnerProgress(prevPhase: string | undefined, nextPhase: string | undefined, prevDone: number, nextDone: number): boolean {
  if (nextDone > prevDone) return true;
  const clean = (text: string | undefined) => String(text || '').replace(/\(còn \d+ giây\)/g, '').trim();
  return !!clean(nextPhase) && clean(nextPhase) !== clean(prevPhase);
}
