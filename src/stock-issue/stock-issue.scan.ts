import { Schema, Type } from '@google/genai';

/**
 * Đọc trang giấy tờ là ẢNH CHỤP / SCAN (thường viết tay) bằng AI nhìn ảnh. Web tự nhận ra trang nào là ảnh; trang có chữ thật
 * không bao giờ đi qua đây. Danh sách thông tin cần đọc (spec) lấy từ mẫu đọc của công ty nên Excel ra đúng bố cục đã lưu.
 */

export type ScanValueType = 'text' | 'number' | 'percent' | 'date';
export interface ScanField { key: string; label: string; type: ScanValueType }
export interface ScanSpec { title: string; fields: ScanField[]; items: ScanField[] }
/** Giá trị gửi về web: số là number, còn lại là chữ. uncertain: "f.<key>" hoặc "i.<dòng từ 0>.<key>". */
export type ScanValue = string | number | null;
export interface ScanPageResult { index: number; found: boolean; fields: Record<string, ScanValue>; items: Record<string, ScanValue>[]; uncertain: string[] }

const KEY = /^[A-Za-z][A-Za-z0-9_]{0,40}$/;
const TYPES: ScanValueType[] = ['text', 'number', 'percent', 'date'];

export function cleanSpec(raw: unknown): ScanSpec {
  const source = (raw && typeof raw === 'object' ? raw : {}) as Record<string, unknown>;
  const list = (value: unknown, max: number): ScanField[] => {
    const seen = new Set<string>();
    return (Array.isArray(value) ? value : [])
      .map((item) => (item && typeof item === 'object' ? item : {}) as Record<string, unknown>)
      .filter((item) => typeof item.key === 'string' && KEY.test(item.key) && !seen.has(item.key) && !!seen.add(item.key))
      .slice(0, max)
      .map((item) => ({
        key: item.key as string,
        label: (typeof item.label === 'string' ? item.label : '').replace(/\s+/g, ' ').trim().slice(0, 200) || (item.key as string),
        type: TYPES.includes(item.type as ScanValueType) ? (item.type as ScanValueType) : 'text',
      }));
  };
  return { title: (typeof source.title === 'string' ? source.title : '').replace(/\s+/g, ' ').trim().slice(0, 150), fields: list(source.fields, 60), items: list(source.items, 40) };
}

const describe = (field: ScanField) =>
  field.type === 'date' ? `${field.label} — dd/mm/yyyy`
    : field.type === 'number' ? `${field.label} — số`
      : field.type === 'percent' ? `${field.label} — phần trăm (10% ghi 10)`
        : field.label;

const properties = (fields: ScanField[]): Record<string, Schema> =>
  Object.fromEntries(fields.map((field) => [field.key, {
    type: field.type === 'number' || field.type === 'percent' ? Type.NUMBER : Type.STRING, nullable: true, description: describe(field),
  }]));

export function scanSchema(spec: ScanSpec): Schema {
  const page: Record<string, Schema> = {
    index: { type: Type.INTEGER, description: 'Số thứ tự ảnh (theo nhãn "Ảnh N" đứng trước ảnh).' },
    found: { type: Type.BOOLEAN, description: 'false = ảnh không phải loại giấy tờ này hoặc không đọc được gì.' },
  };
  if (spec.fields.length) page.fields = { type: Type.OBJECT, properties: properties(spec.fields) };
  if (spec.items.length) page.items = { type: Type.ARRAY, items: { type: Type.OBJECT, properties: properties(spec.items) } };
  page.uncertain = { type: Type.ARRAY, items: { type: Type.STRING }, description: 'Các chỗ đọc không chắc: "f.<key>" hoặc "i.<số dòng từ 0>.<key>".' };
  return {
    type: Type.OBJECT,
    properties: { pages: { type: Type.ARRAY, items: { type: Type.OBJECT, properties: page, required: ['index', 'found', ...(spec.fields.length ? ['fields'] : []), ...(spec.items.length ? ['items'] : []), 'uncertain'] } } },
    required: ['pages'],
  };
}

export const SCAN_INSTRUCTION = `Bạn chép dữ liệu từ ảnh chụp / scan giấy tờ kế toán Việt Nam (bảng kê, phiếu, biên nhận). Phần in sẵn là chữ in, phần điền thường VIẾT TAY.
Mỗi ảnh đứng sau nhãn "Ảnh N" và là một trang riêng. Trả về đúng MỘT phần tử cho MỖI ảnh, index = N. Không trộn dữ liệu giữa các ảnh.

Quy tắc:
1. Chỉ chép những gì THẬT SỰ có trên ảnh. Ô trống thì để null. Không suy đoán, không bịa, không lấy chữ của ảnh khác điền vào.
2. fields: thông tin chung của trang. items: mỗi dòng ĐÃ ĐIỀN trong bảng là một phần tử, theo thứ tự trên xuống. Bỏ dòng để trống, dòng tiêu đề, dòng đánh số cột (1, 2, 3…) và dòng cộng.
3. Một ô viết tay xuống 2 dòng thì nối lại: số căn cước, số điện thoại, mã số nối LIỀN không dấu cách (vd "0010990000" và "12" → "001099000012"); địa chỉ, tên hàng nối bằng dấu cách.
4. Số căn cước, số điện thoại, mã số thuế: chỉ chữ số, giữ số 0 ở đầu. Căn cước công dân có 12 số, điện thoại có 10 số: đếm lại; đếm không đủ thì vẫn chép đúng những số nhìn thấy và ghi vào uncertain, KHÔNG tự thêm bớt.
5. Số tiền, số lượng: trả về số. Người Việt viết dấu chấm hoặc khoảng trắng ngăn hàng nghìn ("11 750 000", "4.700.000" = 4700000). Số lượng / trọng lượng thường là số lẻ, dấu chấm hoặc phẩy là dấu thập phân ("0.4", "0,4 chỉ" = 0.4; "1,27" = 1.27; "3.0" = 3). Đơn vị viết kèm số lượng thì ghi vào ô đơn vị tính nếu có ô đó.
6. Dùng số tiền bằng chữ và phép nhân số lượng × đơn giá để ĐỌC cho đúng nét chữ khó, nhưng không được sửa số đã viết rõ: giấy tờ ghi sai thì chép đúng như giấy.
7. Ngày: dd/mm/yyyy, đủ 2 chữ số. Ghép ngày, tháng viết tay với năm in sẵn.
8. Tên người, địa chỉ viết tay: viết hoa đầu mỗi từ, có dấu tiếng Việt. Tên người bán thường được ký ghi rõ họ tên lại ở cuối trang: so hai chỗ để đọc đúng.
   Địa chỉ trong bảng là của NGƯỜI BÁN, thường khác xã với địa chỉ công ty in sẵn ở đầu trang: đọc đúng nét viết trong ô, không chép theo chữ in sẵn. Tên xã, xóm đọc không rõ thì chép gần đúng nhất và ghi vào uncertain.
9. uncertain: liệt kê MỌI ô viết tay đọc không chắc (nét mờ, chữ số dễ nhầm 1/7, 3/8, 4/9, 0/6, chữ bị đè dấu…). Soát lại lần cuối từng ô viết tay: tên người, địa chỉ, từng chữ số của điện thoại và căn cước — chữ / số nào có thể đọc thành cách khác thì ghi ô đó vào uncertain. Thà ghi thừa còn hơn bỏ sót.`;

export const scanRequest = (spec: ScanSpec, count: number) => {
  const lines = (fields: ScanField[]) => fields.map((field) => `- ${field.key}: ${describe(field)}`).join('\n');
  return [
    spec.title ? `Loại giấy tờ: ${spec.title}.` : '',
    spec.fields.length ? `fields (thông tin chung của trang):\n${lines(spec.fields)}` : '',
    spec.items.length ? `items (mỗi dòng đã điền trong bảng):\n${lines(spec.items)}` : '',
    `Có ${count} ảnh (Ảnh 0 đến Ảnh ${count - 1}). Đọc từng ảnh.`,
  ].filter(Boolean).join('\n\n');
};

const cleanValue = (value: unknown, type: ScanValueType): ScanValue => {
  if (value === null || value === undefined) return null;
  if (type === 'number' || type === 'percent') {
    if (typeof value === 'number') return Number.isFinite(value) ? value : null;
    // AI lỡ trả chữ: giữ nguyên để người dùng xem, không đoán dấu chấm là hàng nghìn hay thập phân.
    return typeof value === 'string' && value.trim() ? value.trim().slice(0, 100) : null;
  }
  const text = (typeof value === 'number' ? String(value) : typeof value === 'string' ? value : '').replace(/\s+/g, ' ').trim().slice(0, 1000);
  return text && !/^(null|n\/a|không có)$/i.test(text) ? text : null;
};

/** Kết quả AI → đúng một phần tử cho mỗi ảnh; ảnh AI bỏ sót thì found = false. */
export function cleanPages(raw: unknown, spec: ScanSpec, count: number): ScanPageResult[] {
  const byIndex = new Map<number, ScanPageResult>();
  const object = (value: unknown) => (value && typeof value === 'object' ? value : {}) as Record<string, unknown>;
  const pick = (source: Record<string, unknown>, fields: ScanField[]) => Object.fromEntries(fields.map((field) => [field.key, cleanValue(source[field.key], field.type)]));
  for (const value of Array.isArray(object(raw).pages) ? (object(raw).pages as unknown[]) : []) {
    const page = object(value);
    const index = Number(page.index);
    if (!Number.isInteger(index) || index < 0 || index >= count || byIndex.has(index)) continue;
    const kept: number[] = [];
    const items = (Array.isArray(page.items) ? page.items : []).slice(0, 500)
      .map((item) => pick(object(item), spec.items))
      .filter((item, position) => { const filled = Object.values(item).some((cell) => cell !== null); if (filled) kept.push(position); return filled; });
    const uncertain = (Array.isArray(page.uncertain) ? page.uncertain : []).map(String).flatMap((path) => {
      const field = /^(?:f|fields)\.(\w+)$/.exec(path);
      if (field) return spec.fields.some((item) => item.key === field[1]) ? [`f.${field[1]}`] : [];
      const cell = /^(?:i|items)[.[](\d+)\]?\.(\w+)$/.exec(path);
      const row = cell ? kept.indexOf(Number(cell[1])) : -1;
      return cell && row >= 0 && spec.items.some((item) => item.key === cell[2]) ? [`i.${row}.${cell[2]}`] : [];
    });
    byIndex.set(index, { index, found: page.found !== false, fields: pick(object(page.fields), spec.fields), items, uncertain: [...new Set(uncertain)] });
  }
  return Array.from({ length: count }, (_, index) => byIndex.get(index) ?? { index, found: false, fields: {}, items: [], uncertain: [] });
}

// ---------- lập mẫu từ phiếu mẫu là ảnh chụp ----------

/** Biểu thức không khớp gì: mẫu lập từ ảnh không đọc được bằng chữ, mọi trang đều do AI nhìn ảnh (khớp SCAN_ONLY ở web). */
export const SCAN_ONLY = '(?!)';

const learnField: Schema = {
  type: Type.OBJECT,
  properties: {
    key: { type: Type.STRING, description: 'Tên ngắn không dấu, vd "tenNguoiBan".' },
    label: { type: Type.STRING, description: 'Nhãn / tiêu đề cột chép đúng như in trên giấy.' },
    type: { type: Type.STRING, enum: TYPES },
  },
  required: ['key', 'label', 'type'],
};
const learnValue: Schema = { type: Type.OBJECT, properties: { key: { type: Type.STRING }, value: { type: Type.STRING } }, required: ['key', 'value'] };

export const LEARN_SCAN_SCHEMA: Schema = {
  type: Type.OBJECT,
  properties: {
    name: { type: Type.STRING, description: 'Tên loại giấy tờ.' },
    fields: { type: Type.ARRAY, items: learnField, description: 'Thông tin chung, mỗi trang một giá trị.' },
    items: { type: Type.ARRAY, items: learnField, description: 'Các cột của bảng (mỗi dòng một giá trị); không có bảng thì để rỗng.' },
    checks: { type: Type.ARRAY, items: { type: Type.OBJECT, properties: { item: { type: Type.STRING }, field: { type: Type.STRING } }, required: ['item', 'field'] }, description: 'Cột tiền nào cộng lại phải bằng thông tin tổng nào.' },
    required: { type: Type.ARRAY, items: { type: Type.STRING }, description: '1–3 key của fields luôn phải có (ngày, số, tổng tiền).' },
    sheets: {
      type: Type.ARRAY,
      items: {
        type: Type.OBJECT,
        properties: {
          name: { type: Type.STRING }, title: { type: Type.STRING }, subtitle: { type: Type.STRING },
          rows: { type: Type.STRING, enum: ['doc', 'item'] },
          columns: {
            type: Type.ARRAY,
            items: { type: Type.OBJECT, properties: { header: { type: Type.STRING }, value: { type: Type.STRING }, width: { type: Type.NUMBER, nullable: true }, numFmt: { type: Type.STRING, nullable: true }, sum: { type: Type.BOOLEAN, nullable: true } }, required: ['header', 'value'] },
          },
        },
        required: ['name', 'title', 'subtitle', 'rows', 'columns'],
      },
    },
    sampleFields: { type: Type.ARRAY, items: learnValue, description: 'Giá trị fields đọc được ở Ảnh 0.' },
    sampleRows: { type: Type.ARRAY, items: { type: Type.OBJECT, properties: { cells: { type: Type.ARRAY, items: learnValue } }, required: ['cells'] }, description: 'Các dòng đã điền trong bảng ở Ảnh 0.' },
  },
  required: ['name', 'fields', 'items', 'checks', 'required', 'sheets', 'sampleFields', 'sampleRows'],
};

export const LEARN_SCAN_INSTRUCTION = `Bạn xem ảnh chụp / scan một giấy tờ kế toán Việt Nam (có thể viết tay) và lập "mẫu đọc": danh sách thông tin cần chép ở mọi giấy tờ CÙNG LOẠI, và bố cục file Excel tổng hợp.

1. fields: thông tin chung của trang (ngày, số phiếu, tên công ty, mã số thuế, tổng tiền…). Bỏ phần ký tên, đóng dấu, câu chữ cố định của mẫu in, dấu của app quét.
2. items: mỗi CỘT của bảng một phần tử, đủ mọi cột, đúng thứ tự trái sang phải, label = tiêu đề cột in trên giấy. Bảng có nhóm cột (vd "Người bán" gồm Tên, Địa chỉ) thì lấy các cột con. Đơn vị tính viết kèm số lượng thì thêm một cột "Đơn vị tính" ngay sau cột số lượng.
3. key: chữ không dấu, bắt đầu bằng chữ cái, không trùng nhau. type: số tiền / số lượng = "number", ngày = "date", phần trăm = "percent", còn lại "text". Số căn cước, điện thoại, mã số thuế, số phiếu, số tài khoản LUÔN là "text".
4. sheets: thường chỉ MỘT sheet dạng bảng tổng hợp, gộp dữ liệu của nhiều giấy tờ. Có bảng thì rows = "item" (mỗi dòng của bảng một dòng Excel), không có bảng thì rows = "doc".
   - Có file Excel mẫu: cột đúng tiêu đề và thứ tự cột của bảng trong Excel mẫu. Excel mẫu trình bày như tờ giấy (có phần đầu trang, chữ ký) thì chỉ lấy các cột của BẢNG trong đó.
   - Không có Excel mẫu: cột ĐẦU TIÊN luôn là ngày của giấy tờ, rồi số giấy tờ (nếu có), rồi đủ mọi cột còn lại của bảng, cuối cùng là cột File. Không thêm cột STT.
   value của cột: "stt" (số thứ tự) · "file" (tên file) · "f.<key>" (thông tin chung) · "i.<key>" (cột của bảng). Không dùng key chưa khai báo.
   numFmt: "@" cho căn cước / điện thoại / mã số, "#,##0" cho tiền. sum = true cho cột thành tiền. title: tên bảng viết hoa. subtitle: chỉ ghép thông tin giống nhau ở mọi tờ (tên công ty, mã số thuế) dạng "{f.<key>}"; KHÔNG đưa ngày, số phiếu, tổng tiền vào đây vì bảng gộp nhiều tờ.
   Cột ngày của bảng thường bỏ trống vì ngày đã ghi ở đầu trang: khi đó dùng "f.<key ngày>" cho cột Excel ấy.
5. sampleFields, sampleRows: đọc luôn giá trị thật ở Ảnh 0, key đúng như đã khai báo. Chỉ chép những gì có trên ảnh, không bịa; ô trống thì bỏ qua. Số viết kiểu Việt ("4.700.000", "0,4"), ngày dd/mm/yyyy, căn cước / điện thoại viết liền đủ số.`;

/** Trả lời của AI → mẫu đọc (chưa làm sạch bằng cleanDocRule) + giá trị đọc thử trên phiếu mẫu. */
export function learnedRule(raw: unknown) {
  const source = (raw && typeof raw === 'object' ? raw : {}) as Record<string, unknown>;
  const list = (value: unknown) => (Array.isArray(value) ? value : []).map((item) => (item && typeof item === 'object' ? item : {}) as Record<string, unknown>);
  const pairs = (value: unknown) => Object.fromEntries(list(value).filter((item) => typeof item.key === 'string' && typeof item.value === 'string').map((item) => [item.key as string, (item.value as string).trim().slice(0, 1000)]));
  const items = list(source.items);
  return {
    rule: {
      kind: 'doc', name: source.name, decimal: ',', ignore: [], skip: [], groupBy: 'folder',
      fields: list(source.fields).map((field) => ({ ...field, regex: SCAN_ONLY })),
      items: items.length ? { regex: SCAN_ONLY, fields: items } : null,
      checks: list(source.checks).map((check) => ({ ...check, tolerance: 1 })),
      required: source.required, sheets: source.sheets,
    },
    sample: { fields: pairs(source.sampleFields), items: list(source.sampleRows).map((row) => pairs(row.cells)).filter((row) => Object.values(row).some(Boolean)).slice(0, 200) },
  };
}
