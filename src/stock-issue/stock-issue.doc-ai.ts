import { Schema, Type } from '@google/genai';
import { SheetMatch, describeColumn, findColumn, formatMatchTable } from './stock-issue.doc-match';

/** AI lập mẫu đọc tổng quát (kind = 'doc') từ chữ của PDF mẫu + nội dung file Excel mẫu. */

const valueType: Schema = { type: Type.STRING, enum: ['text', 'number', 'percent', 'date'], description: 'Kiểu giá trị' };

export const DOC_SCHEMA: Schema = {
  type: Type.OBJECT,
  properties: {
    name: { type: Type.STRING, description: 'Tên loại giấy tờ, vd "Hóa đơn quảng cáo Meta"' },
    decimal: { type: Type.STRING, enum: ['.', ','], description: 'Dấu thập phân của số in trên giấy tờ' },
    ignore: { type: Type.ARRAY, items: { type: Type.STRING } },
    fields: {
      type: Type.ARRAY,
      items: {
        type: Type.OBJECT,
        properties: {
          key: { type: Type.STRING },
          label: { type: Type.STRING },
          regex: { type: Type.STRING },
          type: valueType,
        },
        required: ['key', 'label', 'regex', 'type'],
      },
    },
    items: {
      type: Type.OBJECT,
      nullable: true,
      properties: {
        regex: { type: Type.STRING },
        emit: { type: Type.STRING, nullable: true },
        fields: {
          type: Type.ARRAY,
          items: { type: Type.OBJECT, properties: { key: { type: Type.STRING }, label: { type: Type.STRING }, type: valueType }, required: ['key', 'label', 'type'] },
        },
      },
      required: ['regex', 'fields'],
    },
    skip: {
      type: Type.ARRAY,
      items: { type: Type.OBJECT, properties: { regex: { type: Type.STRING }, reason: { type: Type.STRING } }, required: ['regex', 'reason'] },
    },
    checks: {
      type: Type.ARRAY,
      items: { type: Type.OBJECT, properties: { item: { type: Type.STRING }, field: { type: Type.STRING }, tolerance: { type: Type.NUMBER } }, required: ['item', 'field', 'tolerance'] },
    },
    sheets: {
      type: Type.ARRAY,
      items: {
        type: Type.OBJECT,
        properties: {
          name: { type: Type.STRING },
          title: { type: Type.STRING },
          subtitle: { type: Type.STRING },
          rows: { type: Type.STRING, enum: ['doc', 'item'] },
          columns: {
            type: Type.ARRAY,
            items: {
              type: Type.OBJECT,
              properties: {
                header: { type: Type.STRING },
                value: { type: Type.STRING },
                width: { type: Type.NUMBER, nullable: true },
                numFmt: { type: Type.STRING, nullable: true },
                sum: { type: Type.BOOLEAN, nullable: true },
              },
              required: ['header', 'value'],
            },
          },
        },
        required: ['name', 'title', 'subtitle', 'rows', 'columns'],
      },
    },
    required: { type: Type.ARRAY, items: { type: Type.STRING } },
  },
  required: ['name', 'decimal', 'fields', 'sheets', 'required'],
};


/** Mẫu đúng cho biên lai quảng cáo Meta (rút gọn) — đưa vào lời dặn dưới dạng JSON thật (JSON.stringify nên luôn hợp lệ). */
export const META_EXAMPLE = {
  name: 'Hóa đơn quảng cáo Meta',
  decimal: ',',
  ignore: [],
  fields: [
    { key: 'taiKhoan', label: 'Tài khoản quảng cáo', regex: '^Hóa đơn thuế cho (.+)$', type: 'text' },
    { key: 'idTaiKhoan', label: 'ID tài khoản', regex: '^ID tài khoản: (.+)$', type: 'text' },
    { key: 'soHoaDon', label: 'Số hóa đơn', regex: '^Hóa đơn # (\\S+)', type: 'text' },
    { key: 'ngay', label: 'Ngày lập / thanh toán', regex: '^Ngày lập hóa đơn/thanh toán\\n(.+)$', type: 'date' },
    { key: 'tongPhu', label: 'Tổng phụ', regex: '^Tổng phụ: ([\\d.]+)', type: 'number' },
    { key: 'thueSuat', label: 'Thuế suất', regex: 'Thuế suất: ([\\d.,]+%)', type: 'percent' },
    { key: 'mstDonVi', label: 'MST đơn vị nhận', regex: '^Tax ID: .+\\n(?:.+\\n)*?Tax ID: (.+)$', type: 'text' },
  ],
  items: {
    regex: '^(?:(?<ten>.+)\\nTừ (?<tu>.+?) đến (?<den>.+)\\n[\\d.]+ ₫$|Nhóm quảng cáo (?<nhom>.+?) \\| (?<hienThi>[\\d.]+) (?:Số lần|Lượt) hiển thị \\| (?<chiPhi>[\\d.]+) ₫)',
    emit: 'chiPhi',
    fields: [
      { key: 'ten', label: 'Tên chiến dịch', type: 'text' },
      { key: 'tu', label: 'Từ', type: 'date' },
      { key: 'den', label: 'Đến', type: 'date' },
      { key: 'nhom', label: 'Nhóm quảng cáo', type: 'text' },
      { key: 'hienThi', label: 'Số lần hiển thị', type: 'number' },
      { key: 'chiPhi', label: 'Chi phí', type: 'number' },
    ],
  },
  skip: [{ regex: '^(?:Thanh toán )?[Kk]hông thành công$', reason: 'Giao dịch không thành công' }],
  checks: [{ item: 'chiPhi', field: 'tongPhu', tolerance: 5 }],
  required: ['soHoaDon', 'ngay', 'tongPhu'],
  sheets: [
    {
      name: 'Tong_Hop', title: 'BẢNG TỔNG HỢP', subtitle: 'MST: {f.mstDonVi} | Tài khoản: {f.taiKhoan} (ID: {f.idTaiKhoan})', rows: 'doc',
      columns: [
        { header: 'STT', value: 'stt', width: 7 },
        { header: 'Ngày', value: 'f.ngay', width: 24, numFmt: 'yyyy-mm-dd hh:mm' },
        { header: 'Tổng phụ', value: 'f.tongPhu', width: 22, sum: true },
        { header: 'Thuế suất', value: 'f.thueSuat', width: 16, numFmt: '0%' },
      ],
    },
    {
      name: 'Chi_Tiet', title: 'BẢNG CHI TIẾT', subtitle: '', rows: 'item',
      columns: [
        { header: 'STT', value: 'stt', width: 7 },
        { header: 'Số hóa đơn', value: 'f.soHoaDon', width: 22 },
        { header: 'Tên chiến dịch', value: 'i.ten', width: 35 },
        { header: 'Nhóm quảng cáo', value: 'i.nhom', width: 21 },
        { header: 'Thời gian chạy quảng cáo', value: 'tpl:{i.tu} - {i.den}', width: 33 },
        { header: 'Số lần hiển thị', value: 'i.hienThi', width: 18, sum: true },
        { header: 'Chi phí chưa VAT', value: 'i.chiPhi', width: 25, sum: true },
        { header: 'Thuế VAT 10%', value: '=ROUND(G{row}*0.1,0)', width: 20, sum: true },
        { header: 'Tổng cộng gồm VAT', value: '=G{row}+H{row}', width: 22, sum: true },
      ],
    },
  ],
};

/** JSON nhiều dòng (mỗi khóa cấp 1 một dòng) — vẫn là JSON hợp lệ. */
const exampleJson = (value: Record<string, unknown>) => `{\n${Object.entries(value).map(([key, item]) => `"${key}": ${JSON.stringify(item)}`).join(',\n')}\n}`;

/**
 * Lời dặn AI lập mẫu tổng quát — viết cho model nhỏ (Gemini Flash / Flash-Lite bản miễn phí): câu ngắn, từng bước một việc.
 * Phần khó (cột nào lấy từ dòng nào của PDF) chương trình đã tự làm sẵn trong BẢNG ĐỐI CHIẾU.
 */
export const DOC_INSTRUCTION = `Bạn lập "mẫu đọc" (một khối JSON) cho một loại giấy tờ PDF. Một chương trình (không phải AI) dùng mẫu này để đọc hàng trăm PDF cùng loại và dựng file Excel giống Excel mẫu.

BẠN NHẬN 3 PHẦN:
1. CHỮ CỦA PDF MẪU. Mỗi dòng có số "Dn: " ở đầu (D1, D2…). Số này CHỈ để tra cứu, KHÔNG có trong văn bản chương trình đọc.
   Văn bản thật = các dòng bỏ phần "Dn: ", nối bằng xuống dòng (\\n). Các mẩu chữ cùng một dòng cách nhau " | ".
2. NỘI DUNG EXCEL MẪU (kế toán làm tay từ các PDF đó).
3. BẢNG ĐỐI CHIẾU (nếu có). Chương trình đã tự so từng cột Excel mẫu với chữ PDF: cột loại gì, giá trị ở dòng nào. Bảng là GỢI Ý do máy đoán, thường đúng nhưng CÓ THỂ SAI.
   Dùng bảng để biết nhanh cột lấy ở đâu, rồi TỰ KIỂM với chữ PDF: dòng Dn bảng chỉ phải thật sự chứa giá trị của ô Excel mẫu.
   Hay sai nhất: gộp nhầm dòng Excel của PHIẾU KHÁC (số phiếu / số hóa đơn khác PDF mẫu), coi dòng chữ ký / chân phiếu ("Người lập", "Ký, họ tên") là dòng hàng, số nhỏ (1, 2, 5) hoặc ĐVT trỏ lệch sang dòng bên cạnh. Gặp mâu thuẫn thì làm theo chữ PDF, không theo bảng.
   Lời nhắc ghi "KHÔNG CÓ BẢNG ĐỐI CHIẾU" thì bạn tự so từng cột Excel mẫu với chữ PDF và tự gán nhãn loại cột như danh sách ở Bước 2.

LÀM LẦN LƯỢT TỪNG BƯỚC:
Bước 1 — sheets. Mỗi sheet Excel mẫu một mục, đúng thứ tự, đúng tên.
  title = dòng tiêu đề. subtitle = dòng phụ đề: đoạn lấy từ PDF thay bằng {f.<key>}, còn lại chép nguyên. Không có thì "".
  rows: "doc" = mỗi PDF một dòng Excel; "item" = mỗi dòng lặp (mặt hàng, chiến dịch…) một dòng Excel.
Bước 2 — columns. Mỗi cột Excel mẫu một mục, trái sang phải. header chép nguyên văn, width theo độ rộng cột của Excel mẫu.
  Chọn value theo loại cột (nhãn trong ngoặc vuông của bảng):
  - [SỐ THỨ TỰ] → "stt"
  - [THẤY Ở PDF] + "thông tin giấy tờ" → "f.<key>" (key lập ở Bước 3)
  - [THẤY Ở PDF] + "dòng lặp" → "i.<key>" (key lập ở Bước 4)
  - [GHÉP 2 CHỖ] → "tpl:{i.a} - {i.b}" (hoặc {f.a}); dấu nối chép đúng như bảng ghi
  - [CÔNG THỨC] → chép đúng value bảng ghi, vd "=ROUND(J{row}*0.1,0)"
  - [CHỮ CỐ ĐỊNH] → "text:<chữ>"
  - [KHÔNG THẤY TRONG PDF] hoặc [TRỐNG] → ""
  - [KHÔNG SO ĐƯỢC] (Excel mẫu không có dòng của PDF này) → tự tìm trong chữ PDF theo tiêu đề cột; không chắc thì ""
  Dòng TỔNG CỘNG cộng cột đó thì thêm "sum": true. Chép numFmt của cột (vd "yyyy-mm-dd hh:mm", "0%", "#,##0").
Bước 3 — fields: thông tin xuất hiện MỘT lần trên giấy tờ.
  key = tiếng Anh không dấu (vd soHoaDon), label = tên tiếng Việt.
  regex có ĐÚNG MỘT nhóm bắt ( ). Chương trình lấy lần khớp ĐẦU TIÊN.
  Lấy NHÃN cố định trên dòng chứa giá trị làm mốc:
    dòng "Tổng phụ: 694.124 VND" → "^Tổng phụ: ([\\\\d.]+)"
    nhãn ở dòng trên, giá trị ở dòng dưới ("ID giao dịch" rồi "2528…") → "^ID giao dịch\\\\n(.+)$"
  type: "text" | "number" (tiền, số lượng) | "percent" ("10%") | "date" (ngày, giờ).
Bước 4 — items: chỉ khi có sheet rows "item"; không có thì null.
  MỘT regex, mỗi giá trị của dòng lặp là một nhóm đặt tên (?<key>…). items.fields liệt kê đủ các key đó.
  Dữ liệu cha–con (vd chiến dịch có nhiều nhóm quảng cáo): regex 2 nhánh ^(?:<dòng cha>|<dòng con>), emit = key chỉ có ở dòng con.
Bước 5 — checks: giấy tờ in một tổng tiền và dòng lặp có tiền → {"item":"<key tiền dòng lặp>","field":"<key tổng>","tolerance":5}.
Bước 6 — skip và required. skip: chữ báo file không dùng được (vd "Không thành công", "Đã hủy") → regex + reason. required: key bắt buộc (số hóa đơn, ngày, tổng tiền).
Bước 7 — decimal. Tiền in "694.124" hay "1.762.694" (dấu chấm ngăn nghìn) → ",". Chỉ chọn "." khi số in kiểu "1,200.50".

QUY TẮC REGEX:
- Regex JavaScript, chương trình luôn bật cờ m (^ $ theo từng dòng) và u.
- Trong JSON gấp đôi dấu \\: "\\\\d", "\\\\n", "\\\\|".
- KHÔNG BAO GIỜ đưa số dòng "D14: " vào regex.
- Dấu "." khớp mọi ký tự (kể cả " | ") nhưng không qua dòng mới. Muốn dừng trước mẩu kế tiếp: dùng "([^|]+?) \\\\|" hoặc "(.+?) \\\\| ".
- Viết đủ rộng cho PDF khác cùng loại (số ít / số nhiều, nhiều trang): dùng (?:A|B) cho các cách viết.

CÁC LỖI ĐÃ GẶP (đừng lặp lại):
1. Cột lấy key KHÔNG TỒN TẠI → luôn trống. Vd "i.thoiGian" nhưng items.regex chỉ có (?<tu>…), (?<den>…). Ô gộp 2 giá trị → "tpl:{i.tu} - {i.den}", không bịa key.
2. Quên checks dù có tổng tiền in sẵn (vd "Tổng phụ"). Cần field đọc tổng đó (type number) + checks.
3. decimal sai: "694.124 ₫" là sáu trăm chín mươi tư nghìn → ",".
4. Ngày thiếu giờ: Excel mẫu có "07:23" thì nhóm bắt phải có cả "07:23".
5. subtitle lấy nhầm: {f.key} phải đọc ĐÚNG đoạn của phụ đề (vd MST bên NHẬN, không phải bên phát hành).
6. ID dài toàn chữ số (ID tài khoản, ID giao dịch, MST) để type "text".
7. Thiếu biến thể: "Số lần hiển thị" ↔ "1 Lượt hiển thị"; "Không thành công" phải vào skip.
8. Regex bám giá trị riêng của PDF mẫu (số tiền, tên chiến dịch, "Cửa hàng 1") → PDF khác không khớp. Chỉ bám NHÃN cố định.
9. Giá trị ở dòng dưới nhãn mà quên "\\\\n" (đúng: "Nhãn\\\\n(.+)"); "(.+)" nuốt luôn các mẩu " | " phía sau khi chỉ cần một mẩu.
10. Một nhóm đặt tên xuất hiện 2 lần trong items.regex.
11. Công thức sai chữ cái cột: tính theo VỊ TRÍ trong columns của chính sheet đó (cột 1 = A, cột 10 = J).
12. Chép số dòng "D14: " vào regex → không khớp gì.

VÍ DỤ ĐÚNG (biên lai quảng cáo Meta: dòng cha = chiến dịch, dòng con = nhóm quảng cáo):
\`\`\`json
${exampleJson(META_EXAMPLE)}
\`\`\`

TỰ KIỂM TRƯỚC KHI TRẢ LỜI:
(a) Mỗi cột Excel mẫu có một mục trong columns, đúng thứ tự.
(b) Mọi "f.x", "i.x", {f.x}, {i.x} đều có key; mỗi i.x có nhóm (?<x>…) trong items.regex.
(c) Có checks nếu giấy tờ có tổng tiền. (d) decimal đúng. (e) Ngày có giờ nếu Excel mẫu có giờ. (f) ID dài là "text".
(g) Không regex nào chứa "Dn: ". (h) Chạy nhẩm từng regex trên dòng chứa giá trị: ra đúng giá trị Excel mẫu.`;

/** Trần kích thước lời nhắc: chữ PDF đưa vào tối đa bao nhiêu dòng / ký tự, bảng đối chiếu tối đa bao nhiêu ký tự. */
export const PROMPT_MAX_LINES = 1500;
export const PROMPT_MAX_LINE_CHARS = 50000;
export const PROMPT_MAX_TABLE_CHARS = 25000;

/**
 * Chữ PDF mẫu đánh số dòng D1, D2… (số chỉ để tra cứu, không thuộc văn bản regex chạy).
 * PDF quá dài thì chỉ đưa phần đầu và ghi RÕ đã cắt bao nhiêu dòng (không im lặng).
 */
export function numberedLines(lines: string[]) {
  const shown: string[] = [];
  let size = 0;
  for (const [index, line] of lines.entries()) {
    const text = `D${index + 1}: ${line}`;
    if (shown.length >= PROMPT_MAX_LINES || size + text.length > PROMPT_MAX_LINE_CHARS) break;
    shown.push(text);
    size += text.length + 1;
  }
  const end = shown.length < lines.length
    ? `(ĐÃ CẮT: chữ PDF có ${lines.length} dòng, ở trên chỉ đưa D1–D${shown.length}; còn ${lines.length - shown.length} dòng không hiện. Regex vẫn chạy trên TOÀN BỘ văn bản; bảng đối chiếu dò trên toàn bộ ${lines.length} dòng và chép nguyên chữ của dòng nó trỏ tới.)`
    : '(HẾT CHỮ PDF)';
  return [
    'CHỮ CỦA PDF MẪU — số "Dn: " ở đầu mỗi dòng CHỈ để tra cứu, KHÔNG có trong văn bản chương trình đọc (văn bản thật bắt đầu ngay sau "Dn: "):',
    ...shown,
    end,
  ].join('\n');
}

/** Dữ liệu dựng lời nhắc. excel = null: chưa có Excel mẫu trên web. table = null: không có bảng, lý do ở tableNote. */
export interface DocPromptInput {
  lines: string[];
  excel: string | null;
  table: SheetMatch[] | null;
  tableNote?: string;
}

function tableSection(input: DocPromptInput) {
  if (!input.table) {
    return `KHÔNG CÓ BẢNG ĐỐI CHIẾU: ${input.tableNote || 'chương trình không dựng được bảng'}. Bạn tự so từng cột Excel mẫu với chữ PDF ở trên.`;
  }
  let text = formatMatchTable(input.table);
  if (text.length > PROMPT_MAX_TABLE_CHARS) text = `${text.slice(0, PROMPT_MAX_TABLE_CHARS)}\n(ĐÃ CẮT bảng đối chiếu ở ${PROMPT_MAX_TABLE_CHARS} ký tự — các cột còn lại tự so.)`;
  const usable = input.table.some((sheet) => sheet.columns.length);
  return `BẢNG ĐỐI CHIẾU (GỢI Ý — chương trình tự so Excel mẫu với chữ PDF mẫu, có thể sai, hãy tự kiểm; "D12" = dòng số 12 ở trên):\n${text}${usable ? '' : '\n(Không sheet nào có dòng tiêu đề cột — tự so từng cột Excel mẫu với chữ PDF.)'}`;
}

export interface DocFeedback { rule: unknown; problems: string[] }

/** Lỗi lượt trước + đoạn bảng đối chiếu của đúng cột / thông tin bị sai (giá trị Excel mẫu + dòng PDF chứa nó). */
export function feedbackText(feedback: DocFeedback, table: SheetMatch[] | null) {
  const rule = (feedback.rule && typeof feedback.rule === 'object' ? feedback.rule : {}) as { sheets?: { name?: unknown; columns?: { header?: unknown; value?: unknown }[] }[] };
  const sheets = Array.isArray(rule.sheets) ? rule.sheets : [];
  const shown = new Set<string>();
  const hint = (sheetName: string, header: string) => {
    const found = table ? findColumn(table, sheetName, header) : null;
    const id = `${sheetName}|${header}`;
    if (!found || shown.has(id)) return null;
    shown.add(id);
    return `    → Bảng đối chiếu (sheet "${found.sheet.name}"): ${describeColumn(found.column, found.sheet.rows.length > 1).replace(/^- /, '')}`;
  };
  const out: string[] = [];
  for (const problem of feedback.problems) {
    out.push(`- ${problem}`);
    const column = problem.match(/Sheet "([^"]+)"(?: dòng \d+)?, cột "([^"]+)"/);
    if (column) { const line = hint(column[1], column[2]); if (line) out.push(line); continue; }
    // Lỗi của một field: tìm cột lấy field đó để chỉ dòng PDF chứa giá trị.
    const field = problem.match(/^fields\.([A-Za-z0-9_]+)/);
    if (!field) continue;
    for (const sheet of sheets) {
      for (const item of Array.isArray(sheet.columns) ? sheet.columns : []) {
        const value = typeof item.value === 'string' ? item.value : '';
        if (value === `f.${field[1]}` || value.includes(`{f.${field[1]}}`)) {
          const line = hint(String(sheet.name ?? ''), String(item.header ?? ''));
          if (line) out.push(line);
        }
      }
    }
  }
  return out.join('\n');
}

/**
 * Nội dung gửi AI (phần sau lời dặn): chữ PDF đánh số dòng, Excel mẫu, bảng đối chiếu; lượt sửa thì thêm mẫu lần trước + lỗi
 * (kèm đoạn bảng đối chiếu của cột sai). Dùng chung cho web gọi Gemini và lời nhắc người dùng chép sang Gemini của họ.
 */
export function docPrompt(input: DocPromptInput, feedback?: DocFeedback) {
  const parts = [
    numberedLines(input.lines),
    input.excel !== null
      ? `NỘI DUNG EXCEL MẪU:\n${input.excel}`
      : 'NỘI DUNG EXCEL MẪU: chưa dán ở đây — tôi đính kèm FILE EXCEL MẪU. Hãy mở file, đọc tên sheet, tiêu đề, phụ đề, tiêu đề cột, độ rộng cột, công thức và các dòng ứng với PDF mẫu.',
    tableSection(input),
  ];
  if (feedback) {
    parts.push(`MẪU ĐỌC BẠN LẬP LẦN TRƯỚC:\n${JSON.stringify(feedback.rule)}`);
    parts.push(`CHẠY THỬ TRÊN CHÍNH PDF MẪU CÒN CÁC LỖI SAU. Sửa đúng các chỗ này (dòng "→ Bảng đối chiếu" cho biết giá trị đúng nằm ở dòng PDF nào), giữ nguyên phần đã đúng, trả lại TOÀN BỘ mẫu đọc:\n${feedbackText(feedback, input.table)}`);
  }
  return parts.join('\n\n');
}

/** Lời nhắc đầy đủ cho người dùng chép sang Gemini web (không có responseSchema → dặn thêm cách trả lời). */
export function docChatPrompt(input: DocPromptInput, pdfName = '') {
  const pasted = input.excel !== null
    ? 'Nội dung Excel mẫu và bảng đối chiếu đã được chương trình dán sẵn; nếu tôi có đính kèm file thì chỉ để bạn tham khảo'
    : 'Tôi đính kèm file Excel mẫu (chưa có bảng đối chiếu)';
  return [
    DOC_INSTRUCTION,
    `Dưới đây là dữ liệu của tôi${pdfName ? ` (PDF mẫu "${pdfName}")` : ''}. ${pasted}; regex phải viết theo CHỮ CỦA PDF MẪU dưới đây, không theo cách bạn tự đọc file PDF.`,
    docPrompt(input),
    'CÁCH TRẢ LỜI: chỉ trả về DUY NHẤT một khối JSON hợp lệ, cùng cấu trúc với VÍ DỤ ĐÚNG ở trên (các khóa name, decimal, ignore, fields, items, skip, checks, required, sheets). Không giải thích, không chú thích trong JSON, nhớ gấp đôi dấu \\ trong chuỗi JSON.',
  ].join('\n\n');
}
