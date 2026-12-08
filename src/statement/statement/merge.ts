import { parseVnDate } from '../../core/common/values';
import { ExtractedTransaction, StatementFileResult } from './statement.types';

/**
 * Gộp giao dịch của nhiều tệp sao kê:
 * - Cùng tài khoản (cùng số TK; không đọc được số TK thì cùng ngân hàng) → một danh sách, sắp theo ngày.
 *   Khác tài khoản / ngân hàng → nhóm riêng, nhóm nào có kỳ sớm hơn đứng trước.
 * - Trộn theo ngày nhưng GIỮ NGUYÊN thứ tự dòng trong từng tệp (đối chiếu số dư từng dòng vẫn đúng);
 *   cùng ngày thì dòng của tệp có kỳ sớm hơn đứng trước.
 * - (Đang tắt — DETECT_DUPLICATES) Giao dịch trùng giữa các tệp cùng nhóm (kỳ chồng nhau, tải cả PDF lẫn Excel một kỳ…): đánh dấu duplicateOf,
 *   không xuất phiếu; người dùng bỏ đánh dấu được.
 * - Cảnh báo thiếu kỳ / chồng kỳ giữa các tệp cùng nhóm.
 */
/** Tạm tắt xét trùng giữa các tệp (theo yêu cầu) — bật lại bằng true. */
const DETECT_DUPLICATES = false;

export function mergeStatements(files: StatementFileResult[], transactionsByFile: ExtractedTransaction[][]) {
  const warnings: string[] = [];
  const digits = (value: string | null) => (value || '').replace(/\D/g, '');
  const plain = (value: string | null) =>
    (value || '').normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/đ/gi, 'd').toLowerCase().replace(/[^a-z0-9]/g, '');
  const groupKey = (file: StatementFileResult) =>
    digits(file.header.accountNumber).length >= 6
      ? `tk:${digits(file.header.accountNumber)}`
      : plain(file.header.bankName)
        ? `nh:${plain(file.header.bankName)}`
        : `tep:${file.index}`;
  const time = (value: string | null) => parseVnDate(value)?.getTime() ?? Number.POSITIVE_INFINITY;
  const fileStart = (file: StatementFileResult) =>
    Math.min(time(file.header.periodFrom), time(transactionsByFile[file.index][0]?.transactionDate ?? null));

  // Nhóm tệp; trong nhóm xếp theo kỳ; các nhóm xếp theo kỳ sớm nhất.
  const groups = new Map<string, StatementFileResult[]>();
  for (const file of files) {
    const key = groupKey(file);
    groups.set(key, [...(groups.get(key) || []), file]);
  }
  const orderedGroups = [...groups.values()]
    .map((group) => [...group].sort((a, b) => fileStart(a) - fileStart(b) || a.index - b.index))
    .sort((a, b) => fileStart(a[0]) - fileStart(b[0]) || a[0].index - b[0].index);

  const orderedFiles: StatementFileResult[] = [];
  const transactions: ExtractedTransaction[] = [];
  let duplicateCount = 0;

  for (const group of orderedGroups) {
    orderedFiles.push(...group);

    // Trộn k tệp theo ngày, giữ thứ tự trong từng tệp. Dòng không đọc được ngày đi theo dòng trước nó.
    const cursors = group.map(() => 0);
    const lastTime = group.map((file) => fileStart(file));
    const merged: ExtractedTransaction[] = [];
    for (;;) {
      let pick = -1;
      let pickTime = Number.POSITIVE_INFINITY;
      group.forEach((file, position) => {
        const next = transactionsByFile[file.index][cursors[position]];
        if (!next) return;
        const nextTime = parseVnDate(next.transactionDate)?.getTime() ?? lastTime[position];
        if (pick < 0 || nextTime < pickTime) {
          pick = position;
          pickTime = nextTime;
        }
      });
      if (pick < 0) break;
      const item = transactionsByFile[group[pick].index][cursors[pick]];
      cursors[pick] += 1;
      lastTime[pick] = pickTime;
      merged.push(item);
    }

    // Trùng giữa các tệp: cùng ngày, cùng số tiền nợ / có, cùng số chứng từ (không có thì cùng diễn giải).
    if (DETECT_DUPLICATES && group.length > 1) {
      const seen = new Map<string, ExtractedTransaction>();
      for (const item of merged) {
        const reference = plain(item.documentNo) || plain(item.description).slice(0, 60);
        const key = `${item.transactionDate}|${item.debitAmount ?? ''}|${item.creditAmount ?? ''}|${reference}`;
        const first = seen.get(key);
        if (first && first.sourceFileIndex !== item.sourceFileIndex) {
          item.duplicateOf = first.id;
          duplicateCount += 1;
        } else if (!first) {
          seen.set(key, item);
        }
      }
    }
    transactions.push(...merged);

    // Thiếu kỳ / chồng kỳ giữa các tệp liền nhau trong nhóm.
    for (let position = 1; position < group.length; position += 1) {
      const previous = group[position - 1];
      const current = group[position];
      const previousEnd = parseVnDate(previous.header.periodTo);
      const currentStart = parseVnDate(current.header.periodFrom);
      if (!previousEnd || !currentStart) continue;
      const dayMs = 24 * 60 * 60 * 1000;
      const gapDays = Math.round((currentStart.getTime() - previousEnd.getTime()) / dayMs);
      if (gapDays > 1) {
        const from = new Date(previousEnd.getTime() + dayMs);
        const to = new Date(currentStart.getTime() - dayMs);
        const show = (date: Date) => `${String(date.getUTCDate()).padStart(2, '0')}/${String(date.getUTCMonth() + 1).padStart(2, '0')}/${date.getUTCFullYear()}`;
        warnings.push(`Có thể thiếu sao kê từ ${show(from)} đến ${show(to)} (giữa "${previous.name}" và "${current.name}").`);
      } else if (gapDays < 1) {
        warnings.push(`Kỳ của "${previous.name}" và "${current.name}" chồng nhau — kiểm tra giao dịch có bị lặp ở cả hai tệp không.`);
      }
    }
  }

  if (groups.size > 1) {
    warnings.push(`Các tệp thuộc ${groups.size} tài khoản / ngân hàng khác nhau: mỗi tài khoản được gộp và sắp theo ngày riêng.`);
  }
  if (duplicateCount) {
    warnings.push(`${duplicateCount} giao dịch trùng giữa các tệp (cùng ngày, số tiền, số chứng từ) — đã đánh dấu "Trùng", không xuất phiếu. Bỏ đánh dấu ở dòng đó nếu là giao dịch thật.`);
  }
  return { files: orderedFiles, transactions, warnings };
}
