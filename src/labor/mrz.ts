/**
 * Dải ký tự máy đọc (MRZ) ở mặt sau thẻ căn cước. AI chỉ chép nguyên văn từng dòng; số CCCD, ngày sinh, tên
 * được tách và kiểm tra bằng mã (số kiểm tra theo chuẩn ICAO: trọng số 7-3-1), không để AI tự "tính".
 *
 *   dòng 1: IDVNM + 9 số + 1 số kiểm tra + 12 số định danh (9 số đầu chính là 9 số cuối của số định danh)
 *   dòng 2: ngày sinh YYMMDD + kiểm tra + giới tính + ngày hết hạn YYMMDD + kiểm tra + VNM…
 *   dòng 3: HỌ<<TÊN<ĐỆM<TÊN (không dấu)
 */
export interface MrzResult {
  /** Có dòng 1 dạng IDVNM… (dù số có đúng hay không). */
  hasId: boolean;
  /** Số định danh 12 số, chỉ khi dòng 1 qua kiểm tra. */
  idNumber: string | null;
  /** dd/mm/yyyy, chỉ khi dòng 2 qua kiểm tra và biết được thế kỷ. */
  dateOfBirth: string | null;
  /** Họ tên không dấu, viết hoa. */
  name: string | null;
}

const clean = (line: unknown) => (typeof line === 'string' ? line.toUpperCase().replace(/«/g, '<').replace(/[^A-Z0-9<]/g, '') : '');

/** Số kiểm tra ICAO: tổng (giá trị × 7, 3, 1 lặp lại) chia 10 lấy dư; "<" tính là 0. */
export function checkDigit(text: string) {
  const weights = [7, 3, 1];
  return [...text].reduce((sum, char, index) => sum + (char === '<' ? 0 : Number(char)) * weights[index % 3], 0) % 10;
}

export function parseMrz(lines: unknown[]): MrzResult {
  const [one, two, three] = lines.map(clean);
  const result: MrzResult = { hasId: false, idNumber: null, dateOfBirth: null, name: null };

  const first = /^I[D<]VNM(\d{9})(\d)(\d{12})/.exec(one);
  if (first) {
    result.hasId = true;
    const [, short, check, full] = first;
    if (checkDigit(short) === Number(check) && full.slice(3) === short) result.idNumber = full;
  }

  const second = /^(\d{2})(\d{2})(\d{2})(\d)[MF<](\d{6})(\d)/.exec(two);
  if (second && result.idNumber) {
    const [, yy, mm, dd, check] = second;
    // Chữ số thứ 4 của số định danh: 0/1 sinh thế kỷ 20, 2/3 thế kỷ 21, 4/5 thế kỷ 22…
    const century = 19 + Math.floor(Number(result.idNumber[3]) / 2);
    const year = century * 100 + Number(yy);
    const date = new Date(Date.UTC(year, Number(mm) - 1, Number(dd)));
    const valid = checkDigit(`${yy}${mm}${dd}`) === Number(check)
      && date.getUTCFullYear() === year && date.getUTCMonth() === Number(mm) - 1 && date.getUTCDate() === Number(dd);
    if (valid) result.dateOfBirth = `${dd}/${mm}/${year}`;
  }

  const words = three.split('<').filter(Boolean);
  if (words.length >= 2 && /^[A-Z]+$/.test(words.join(''))) result.name = words.join(' ');
  return result;
}

/** Bỏ dấu, đ → d, viết hoa, bỏ ký tự lạ — để so họ tên có dấu với tên trong dải máy đọc. */
export const plainName = (name: string) => name.normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/[đĐ]/g, 'D').toUpperCase().replace(/[^A-Z]/g, '');

/** Hai tên không dấu khớp nhau (dải máy đọc cắt bớt khi tên quá dài nên chấp nhận một bên là phần đầu của bên kia). */
export function sameName(a: string, b: string) {
  const [x, y] = [plainName(a), plainName(b)];
  if (!x || !y) return true;
  return x === y || (Math.min(x.length, y.length) >= 24 && (x.startsWith(y) || y.startsWith(x)));
}
