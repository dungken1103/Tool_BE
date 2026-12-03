import { BadRequestException, Injectable } from '@nestjs/common';
import { Schema, Type } from '@google/genai';
import ExcelJS from 'exceljs';
import { GeminiService } from '../gemini/gemini.service';

/** Một ảnh giấy tờ đọc được (một mặt của CCCD / căn cước / CMND). Ảnh không được lưu trên máy chủ. */
export interface IdCardSide {
  /** Vị trí ảnh trong lô gửi lên (0, 1, 2…). */
  index: number;
  /** BOTH = một ảnh chụp / ghép cả mặt trước lẫn mặt sau. */
  kind: 'FRONT' | 'BACK' | 'BOTH' | 'OTHER';
  /** Số CCCD / căn cước (12 số) hoặc CMND (9 số), chỉ gồm chữ số. */
  idNumber: string | null;
  fullName: string | null;
  dateOfBirth: string | null;
  address: string | null;
  issueDate: string | null;
  issuer: string | null;
  uncertainFields: string[];
}

export interface LaborRow {
  fullName?: string;
  idNumber?: string;
  address?: string;
  dateOfBirth?: string;
  issuer?: string;
  issueDate?: string;
}

const nullable = (description: string): Schema => ({ type: Type.STRING, nullable: true, description });

const RESPONSE_SCHEMA: Schema = {
  type: Type.OBJECT,
  properties: {
    images: {
      type: Type.ARRAY,
      items: {
        type: Type.OBJECT,
        properties: {
          index: { type: Type.INTEGER, description: 'Số thứ tự ảnh (theo nhãn "Ảnh N" đứng trước ảnh).' },
          kind: { type: Type.STRING, enum: ['FRONT', 'BACK', 'BOTH', 'OTHER'] },
          idNumber: nullable('Số định danh 12 số (CCCD / căn cước) hoặc 9 số (CMND), chỉ chữ số.'),
          fullName: nullable('Họ và tên, viết như in trên thẻ (có dấu).'),
          dateOfBirth: nullable('Ngày sinh dd/mm/yyyy.'),
          address: nullable('Nơi thường trú / nơi cư trú / nơi ĐKHK thường trú.'),
          issueDate: nullable('Ngày cấp dd/mm/yyyy.'),
          issuer: nullable('Nơi cấp: tên cơ quan cấp.'),
          uncertainFields: { type: Type.ARRAY, items: { type: Type.STRING } },
        },
        required: ['index', 'kind', 'uncertainFields'],
      },
    },
  },
  required: ['images'],
};

const SYSTEM_INSTRUCTION = `Bạn đọc ảnh chụp giấy tờ tùy thân Việt Nam: Căn cước công dân (CCCD gắn chip / mã vạch), thẻ Căn cước (mẫu 2024), Chứng minh nhân dân (CMND).
Mỗi ảnh đứng sau nhãn "Ảnh N". Trả về đúng MỘT phần tử cho MỖI ảnh, index = N.

kind: FRONT = chỉ có mặt có ảnh chân dung; BACK = chỉ có mặt sau (vân tay, chip, ngày cấp, dải ký tự máy đọc IDVNM…); BOTH = MỘT ảnh có CẢ mặt trước LẪN mặt sau của cùng một thẻ (chụp / ghép hai mặt chung một ảnh, trên dưới hoặc trái phải) → đọc đủ mọi trường từ cả hai mặt trong ảnh đó; OTHER = không phải giấy tờ tùy thân hoặc không đọc được.

Quy tắc:
1. Chỉ chép những gì THẬT SỰ in trên ảnh đó. Không suy đoán, không bịa. Không thấy thì để null.
2. idNumber: chỉ chữ số. Mặt sau CCCD có dải máy đọc: dòng 1 "IDVNM" + 9 số + 1 số kiểm tra + 12 số định danh → lấy 12 số cuối của phần số đó (vd IDVNM0990000010001099000001 → 001099000001).
3. Ngày: dd/mm/yyyy, đủ 2 chữ số ngày / tháng.
4. fullName: lấy ở mặt trước (có dấu). Mặt sau chỉ có tên không dấu trong dải máy đọc thì để null.
   Đọc từng chữ cái, không bỏ sót chữ: mỗi tiếng phải là một tiếng Việt có thật (vd "TUYẾN", "NGUYỄN", "QUYỀN" — không phải "TUẾN", "NGUỄN"). Chữ mờ không chắc thì ghi fullName vào uncertainFields.
5. address: "Nơi thường trú" (CCCD), "Nơi cư trú" (thẻ Căn cước 2024, in ở mặt sau), "Nơi ĐKHK thường trú" (CMND). Chép nguyên văn, giữ dấu phẩy; nối các dòng bằng ", ". Không lấy "Quê quán".
6. issueDate: "Ngày, tháng, năm" / "Ngày cấp" ở mặt có thông tin cấp. Không nhầm với "Có giá trị đến".
7. issuer: tên cơ quan cấp in trên thẻ, bỏ chức danh và tên người ký:
   - CCCD gắn chip: "CỤC TRƯỞNG CỤC CẢNH SÁT QUẢN LÝ HÀNH CHÍNH VỀ TRẬT TỰ XÃ HỘI" → "Cục Cảnh sát quản lý hành chính về trật tự xã hội".
   - CCCD mã vạch: "CỤC TRƯỞNG CỤC CẢNH SÁT ĐKQL CƯ TRÚ VÀ DLQG VỀ DÂN CƯ" → "Cục Cảnh sát ĐKQL cư trú và DLQG về dân cư".
   - Thẻ Căn cước 2024: "BỘ CÔNG AN" → "Bộ Công an".
   - CMND: "GIÁM ĐỐC CA TỈNH / TP …" hoặc "Công an tỉnh …" → "Công an tỉnh …" / "Công an TP …".
8. Viết hoa chữ cái đầu mỗi từ cho tên và địa chỉ như cách in trên thẻ (thẻ in hoa toàn bộ thì giữ in hoa).
9. uncertainFields: tên các trường (idNumber, fullName, dateOfBirth, address, issueDate, issuer) đọc không chắc vì mờ, lóa, bị che, bị cắt.`;

const str = (value: unknown) => (typeof value === 'string' && value.trim() ? value.trim() : null);
const KINDS = new Set(['FRONT', 'BACK', 'BOTH', 'OTHER']);
const FIELDS = new Set(['idNumber', 'fullName', 'dateOfBirth', 'address', 'issueDate', 'issuer']);

/** "6/5/1980" → "06/05/1980"; giữ nguyên nếu không phải ngày. */
function normalizeDate(value: string | null) {
  const match = value ? /^(\d{1,2})[/.-](\d{1,2})[/.-](\d{4})$/.exec(value) : null;
  return match ? `${match[1].padStart(2, '0')}/${match[2].padStart(2, '0')}/${match[3]}` : value;
}

const COLUMNS: { header: string; key: keyof LaborRow | 'stt' | 'taxCode'; width: number }[] = [
  { header: 'STT', key: 'stt', width: 6 },
  { header: 'HỌ TÊN', key: 'fullName', width: 26 },
  { header: 'CCCD', key: 'idNumber', width: 16 },
  { header: 'ĐỊA CHỈ', key: 'address', width: 48 },
  { header: 'NGÀY SINH', key: 'dateOfBirth', width: 13 },
  { header: 'NƠI CẤP', key: 'issuer', width: 40 },
  { header: 'NGÀY CẤP', key: 'issueDate', width: 13 },
];

@Injectable()
export class LaborService {
  constructor(private readonly gemini: GeminiService) {}

  /** Đọc một lô ảnh (một lần gọi AI). */
  async readImages(files: Express.Multer.File[]): Promise<IdCardSide[]> {
    await this.gemini.assertConfigured();
    const parts = files.flatMap((file, index) => [
      { text: `Ảnh ${index}:` },
      { inlineData: { mimeType: file.mimetype || 'image/jpeg', data: file.buffer.toString('base64') } },
    ]);
    parts.push({ text: `Có ${files.length} ảnh (Ảnh 0 đến Ảnh ${files.length - 1}). Đọc từng ảnh.` });
    const response = await this.gemini.generateJson<{ images?: Record<string, unknown>[] }>(parts, RESPONSE_SCHEMA, SYSTEM_INSTRUCTION);
    const byIndex = new Map<number, IdCardSide>();
    for (const raw of response.images || []) {
      const index = Number(raw.index);
      if (!Number.isInteger(index) || index < 0 || index >= files.length || byIndex.has(index)) continue;
      const digits = (str(raw.idNumber) || '').replace(/\D/g, '');
      byIndex.set(index, {
        index,
        kind: KINDS.has(String(raw.kind)) ? (raw.kind as IdCardSide['kind']) : 'OTHER',
        idNumber: digits.length === 12 || digits.length === 9 ? digits : null,
        fullName: str(raw.fullName),
        dateOfBirth: normalizeDate(str(raw.dateOfBirth)),
        address: str(raw.address),
        issueDate: normalizeDate(str(raw.issueDate)),
        issuer: str(raw.issuer),
        uncertainFields: Array.isArray(raw.uncertainFields) ? raw.uncertainFields.map(String).filter((field) => FIELDS.has(field)) : [],
      });
    }
    // Ảnh AI bỏ sót → vẫn trả một dòng để giao diện báo "không đọc được".
    return files.map((_, index) => byIndex.get(index) || { index, kind: 'OTHER', idNumber: null, fullName: null, dateOfBirth: null, address: null, issueDate: null, issuer: null, uncertainFields: [] });
  }

  /** File "THÔNG TIN NGƯỜI LAO ĐỘNG": STT, HỌ TÊN, CCCD, ĐỊA CHỈ, NGÀY SINH, NƠI CẤP, NGÀY CẤP. */
  /**
   * withTaxCode (tùy chọn trên web): thêm cột MST ngay sau CCCD. Từ 01/07/2025 MST cá nhân là số định danh
   * (Thông tư 86/2024) → MST = số CCCD, chỉ giữ chữ số.
   */
  async exportRows(rows: LaborRow[], withTaxCode = false) {
    if (!Array.isArray(rows) || !rows.length) throw new BadRequestException('Chưa có người lao động nào để xuất.');
    const workbook = new ExcelJS.Workbook();
    const sheet = workbook.addWorksheet('Sheet1');
    const columns = withTaxCode
      ? COLUMNS.flatMap((column) => (column.key === 'idNumber' ? [column, { header: 'MST', key: 'taxCode' as const, width: 16 }] : [column]))
      : COLUMNS;
    sheet.columns = columns.map(({ header, key, width }) => ({ header, key, width }));
    sheet.getRow(1).font = { bold: true };
    sheet.getRow(1).alignment = { horizontal: 'center', vertical: 'middle' };
    rows.forEach((row, index) => {
      const added = sheet.addRow({
        stt: index + 1,
        fullName: row.fullName || '',
        idNumber: row.idNumber || '',
        address: row.address || '',
        dateOfBirth: row.dateOfBirth || '',
        issuer: row.issuer || '',
        issueDate: row.issueDate || '',
        ...(withTaxCode ? { taxCode: (row.idNumber || '').replace(/\D/g, '') } : {}),
      });
      // Số CCCD / MST là chữ (giữ số 0 đầu); ngày để dạng chữ dd/mm/yyyy như mẫu.
      for (const key of ['idNumber', 'dateOfBirth', 'issueDate', ...(withTaxCode ? ['taxCode'] : [])]) added.getCell(key).numFmt = '@';
      added.getCell('address').alignment = { wrapText: true, vertical: 'top' };
      added.getCell('issuer').alignment = { wrapText: true, vertical: 'top' };
    });
    sheet.eachRow((row) => row.eachCell((cell) => {
      cell.border = { top: { style: 'thin' }, left: { style: 'thin' }, bottom: { style: 'thin' }, right: { style: 'thin' } };
    }));
    return Buffer.from(await workbook.xlsx.writeBuffer());
  }
}
