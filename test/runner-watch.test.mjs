// Canh chừng lượt MÁY CHẠY: mất liên lạc / kẹt không tiến triển / quá giờ → FAILED kèm lý do, nhả hàng, nhịp báo sống
// kế tiếp nhận cancelled. Dùng bản build dist/ (không cần CSDL).
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';

const require = createRequire(import.meta.url);
require('reflect-metadata');
const watch = require('../dist/invoice/taxportal/runner-watch.js');
const { TaxPortalService } = require('../dist/invoice/taxportal/taxportal.service.js');
const { runnerVerdict, isRunnerProgress, RUNNER_LOST_MS, RUNNER_STALL_MS, RUNNER_MAX_RUN_MS } = watch;

const MIN = 60_000;
const T0 = 1_000_000_000_000;
const running = (over = {}) => ({ status: 'RUNNING', runner: true, createdAt: T0, startedAt: T0, lastSeen: T0, lastProgressAt: T0, phase: 'XML: Trang 1/2 · hóa đơn 3/50', ...over });

test('hằng số: mất liên lạc 10 phút, kẹt 40 phút, tối đa 12 giờ', () => {
  assert.equal(RUNNER_LOST_MS, 10 * MIN);
  assert.equal(RUNNER_STALL_MS, 40 * MIN);
  assert.equal(RUNNER_MAX_RUN_MS, 12 * 60 * MIN);
});

test('runnerVerdict: đang báo sống + có tiến triển → không cắt', () => {
  assert.equal(runnerVerdict(running(), T0 + 9 * MIN), null);
  assert.equal(runnerVerdict(running({ lastSeen: T0 + 50 * MIN, lastProgressAt: T0 + 30 * MIN }), T0 + 60 * MIN), null);
});

test('runnerVerdict: im lặng quá 10 phút → mất liên lạc (nói số phút)', () => {
  const v = runnerVerdict(running(), T0 + 11 * MIN);
  assert.match(v, /mất liên lạc 11 phút/);
});

test('runnerVerdict: còn báo sống nhưng 41 phút không tiến triển → kẹt, nói rõ bước và số phút', () => {
  const v = runnerVerdict(running({ lastSeen: T0 + 41 * MIN }), T0 + 41 * MIN);
  assert.match(v, /kẹt: 41 phút không có tiến triển/);
  assert.match(v, /Trang 1\/2 · hóa đơn 3\/50/);
});

test('runnerVerdict: đúng 40 phút chưa cắt (ranh giới)', () => {
  assert.equal(runnerVerdict(running({ lastSeen: T0 + 40 * MIN }), T0 + 40 * MIN), null);
});

test('runnerVerdict: chạy quá 12 giờ dù vẫn tiến triển → cắt; đúng 12 giờ thì chưa', () => {
  const now = T0 + 12 * 60 * MIN + MIN;
  const v = runnerVerdict(running({ lastSeen: now, lastProgressAt: now }), now);
  assert.match(v, /quá 12 giờ/);
  const edge = T0 + 12 * 60 * MIN;
  assert.equal(runnerVerdict(running({ lastSeen: edge, lastProgressAt: edge }), edge), null);
  const before = T0 + 11 * 60 * MIN; // 11 giờ vẫn tiến triển: không cắt (lượt công ty lớn chạy dài hợp lệ)
  assert.equal(runnerVerdict(running({ lastSeen: before, lastProgressAt: before }), before), null);
});

test('runnerVerdict: lượt không phải máy chạy / không RUNNING → bỏ qua', () => {
  assert.equal(runnerVerdict(running({ runner: false }), T0 + 99 * MIN), null);
  assert.equal(runnerVerdict(running({ status: 'DONE' }), T0 + 99 * MIN), null);
});

test('isRunnerProgress: dòng đổi / thêm hóa đơn là tiến triển; chỉ đếm ngược "còn N giây" thì không', () => {
  assert.equal(isRunnerProgress('A', 'B', 0, 0), true);
  assert.equal(isRunnerProgress('A', 'A', 0, 1), true);
  assert.equal(isRunnerProgress('A', 'A', 1, 1), false);
  assert.equal(isRunnerProgress('nghỉ rồi làm tiếp (còn 45 giây)', 'nghỉ rồi làm tiếp (còn 30 giây)', 2, 2), false);
  assert.equal(isRunnerProgress('A', '', 0, 0), false);
});

/** Service với 1 lượt máy chạy đang chạy (không cần CSDL: đặt thẳng vào bộ nhớ như runnerClaim làm). */
function serviceWithRunning(over = {}) {
  const service = new TaxPortalService({});
  const now = Date.now();
  const job = { id: 'j1', ownerId: 1, status: 'RUNNING', phase: 'XML: hóa đơn 1/9', done: 0, total: 0, invoices: [], errors: [], createdAt: now, startedAt: now, xml: new Map(), runner: true, lastSeen: now, lastProgressAt: now, ...over };
  service.jobs.set(job.id, job);
  service.running.add(job.id);
  return { service, job };
}

test('service: lượt kẹt (vẫn báo sống, 41 phút không đổi) → nhịp báo sống trả cancelled + lý do, nhả chỗ chạy', () => {
  const { service, job } = serviceWithRunning();
  job.lastProgressAt = Date.now() - 41 * MIN;
  job.startedAt = Date.now() - 50 * MIN;
  const reply = service.runnerProgress('j1', { phase: 'XML: hóa đơn 1/9' }); // cùng dòng → không tính tiến triển
  assert.equal(reply.cancelled, true);
  assert.match(reply.reason, /kẹt/);
  assert.equal(job.status, 'FAILED');
  assert.equal(service.running.has('j1'), false);
  // Máy chạy báo xong sau đó (bấm Dừng): không ghi đè lý do kẹt.
  service.runnerFinish('j1', { ok: false, error: 'Đã dừng.' });
  assert.match(job.error, /kẹt/);
});

test('service: dòng tiến độ đổi → làm mới mốc tiến triển, không cắt', () => {
  const { service, job } = serviceWithRunning();
  job.lastProgressAt = Date.now() - 39 * MIN;
  const reply = service.runnerProgress('j1', { phase: 'XML: hóa đơn 2/9' });
  assert.equal(reply.cancelled, false);
  assert.ok(Date.now() - job.lastProgressAt < 5000);
  assert.equal(job.status, 'RUNNING');
});

test('service: báo sống mà dòng tiến độ KHÔNG đổi → không làm mới mốc tiến triển (lặp mãi vẫn bị cắt sau 40 phút)', () => {
  const { service, job } = serviceWithRunning();
  const stale = Date.now() - 30 * MIN;
  job.lastProgressAt = stale;
  const reply = service.runnerProgress('j1', { phase: 'XML: hóa đơn 1/9' }); // y như dòng cũ
  assert.equal(reply.cancelled, false);
  assert.equal(job.lastProgressAt, stale);
  service.runnerProgress('j1', { phase: 'XML: hóa đơn 1/9' });
  assert.equal(job.lastProgressAt, stale);
});

test('service: im lặng quá 10 phút → hàng chờ (queueList) tự nhả lượt, báo mất liên lạc', () => {
  const { service, job } = serviceWithRunning();
  job.lastSeen = Date.now() - 11 * MIN;
  const q = service.queueList();
  assert.equal(job.status, 'FAILED');
  assert.match(job.error, /mất liên lạc/);
  assert.equal(q.runningCount, 0);
});

test('service: cắt lượt máy chạy xong thì gọi pump() cho người kế trong hàng', () => {
  const { service, job } = serviceWithRunning();
  job.lastSeen = Date.now() - 11 * MIN;
  let pumped = 0;
  const original = service.pump.bind(service);
  service.pump = () => { pumped += 1; return original(); };
  service.queueList();
  assert.equal(job.status, 'FAILED');
  assert.equal(pumped, 1);
  service.queueList(); // không còn gì để nhả → không gọi thêm
  assert.equal(pumped, 1);
});

test('service: máy chạy báo lại sau khi im 11 phút (vd. mạng chập chờn) → vẫn sống nếu có tiến triển gần đây', () => {
  const { service, job } = serviceWithRunning();
  job.lastSeen = Date.now() - 11 * MIN;
  const reply = service.runnerProgress('j1', { phase: 'dòng mới' });
  assert.equal(reply.cancelled, false);
  assert.equal(job.status, 'RUNNING');
});
