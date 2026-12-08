import ExcelJS from 'exceljs';
import type { ExportFormat } from './voucher-templates';
import { writeWithArialDefault } from './workbook-text';

/** Nhà cung cấp / hàng hóa mới cần khai báo vào phần mềm kế toán trước khi nhập chứng từ mua hàng. */
export interface NewSupplier { code: string; name: string; address?: string; taxCode?: string }
export interface NewItem {
  code: string;
  name: string;
  unit?: string;
  /** "Hàng hóa" hoặc "Dịch vụ". */
  property?: string;
  /** Thuế suất GTGT (%): số, hoặc trống nếu không xác định. */
  vatRate?: number | null;
}

type Cell = string | number | null;
interface Layout { title: string; headers: string[]; headerRow: number; toRow: (item: never) => Cell[] }

const GUIDE = [
  'Hướng dẫn:',
  '- Điền dữ liệu vào các cột tương ứng trên file này',
  '- Các cột có dấu (*) là những cột bắt buộc',
  '- Nếu muốn nhập nhiều thông tin hơn người dùng có thể tải mẫu đầy đủ/hoặc tự thêm cột trên mẫu cơ bản',
  '- Các dòng dữ liệu phía dưới là danh mục mới do công cụ tạo ra (chưa có trong phần mềm)',
];

const SME_SUPPLIER_HEADERS = ['Là tổ chức/cá nhân', 'Là khách hàng', 'Mã nhà cung cấp (*)', 'Tên nhà cung cấp (*)', 'Địa chỉ', 'Mã số thuế', 'Điện thoại', 'Fax', 'Email', 'Website', 'Nhóm KH/NCC', 'Số CMND', 'Ngày cấp', 'Nơi cấp', 'Xưng hô', 'Họ và tên NLH', 'Chức danh', 'Địa chỉ người liên hệ', 'ĐT di động', 'ĐT cơ quan', 'ĐT di động khác', 'Email người liên hệ', 'Số tài khoản', 'Tên ngân hàng', 'Chi nhánh', 'Tỉnh/TP TK ngân hàng'];
const SME_ITEM_HEADERS = ['Mã (*)', 'Tên (*)', 'Tính chất', 'Đơn vị tính chính', 'Tồn tối thiểu', 'Nhóm VTHH', 'Kho ngầm định', 'TK kho', 'TK doanh thu', 'TK chi phí', 'Tỷ lệ CKMH (%)', 'Đơn giá mua gần nhất', 'Đơn giá bán ', 'Thuế suất GTGT', 'Đơn vị tính', 'Đơn giá mua cố định', 'Đơn vị chuyển đổi', 'Tỷ lệ chuyển đổi', 'Toán tử', 'Mã nguyên vật liệu', 'Tên nguyên vật liệu', 'Đơn vị tính NVL', 'Số lượng', 'Đặc tính', 'Theo dõi vật tư hàng hóa theo mã quy cách', 'Mã quy cách', 'Tên quy cách', 'Cho phép trùng'];
/** Nhóm ngành nghề mặc định của AMIS (dòng đầu của sheet "Nhom nganh nghe" trong file mẫu): hoạt động bán buôn, bán lẻ hàng hóa. */
const AMIS_INDUSTRY = '101 - Hoạt động bán buôn, bán lẻ các loại hàng hóa (trừ giá trị hàng hóa đại lý bán đúng giá hưởng hoa hồng);';

const vatText = (rate?: number | null) => (rate === null || rate === undefined ? '' : String(rate));

function supplierLayout(format: ExportFormat): Layout {
  const app = format === 'AMIS' ? 'AMIS ACCOUNTING' : 'ASP KẾ TOÁN';
  if (format === 'SME') {
    return {
      title: '', headerRow: 1, headers: SME_SUPPLIER_HEADERS,
      toRow: ((s: NewSupplier) => ['Tổ chức', null, s.code, s.name, s.address || null, s.taxCode || null, ...Array(SME_SUPPLIER_HEADERS.length - 6).fill(null)]) as Layout['toRow'],
    };
  }
  const asp = format === 'ASP';
  return {
    title: `FILE MẪU DANH SÁCH NHÀ CUNG CẤP ĐỂ NHẬP VÀO PHẦN MỀM ${app}`,
    headerRow: 8,
    headers: ['Mã nhà cung cấp (*)', 'Tên nhà cung cấp (*)', 'Địa chỉ', 'Mã số thuế', asp ? 'Mã nhóm \nnhà cung cấp' : 'Mã nhóm nhà cung cấp', ...(asp ? ['Tài khoản \ncông nợ phải trả'] : [])],
    toRow: ((s: NewSupplier) => [s.code, s.name, s.address || null, s.taxCode || null, null, ...(asp ? ['331'] : [])]) as Layout['toRow'],
  };
}

function itemLayout(format: ExportFormat): Layout {
  const app = format === 'AMIS' ? 'AMIS ACCOUNTING' : 'ASP KẾ TOÁN';
  if (format === 'SME') {
    return {
      title: '', headerRow: 1, headers: SME_ITEM_HEADERS,
      toRow: ((i: NewItem) => [i.code, i.name, i.property || 'Hàng hóa', i.unit || null, ...Array(SME_ITEM_HEADERS.length - 4).fill(null)]) as Layout['toRow'],
    };
  }
  const amis = format === 'AMIS';
  return {
    title: `FILE MẪU DANH SÁCH VẬT TƯ HÀNG HÓA ĐỂ NHẬP VÀO PHẦN MỀM ${app}`,
    headerRow: 8,
    headers: ['Mã (*)', 'Tên (*)', 'Tính chất', 'Đơn vị tính chính', amis ? 'Mã nhóm VTHH' : 'Mã nhóm VTHH', 'Thuế suất GTGT (%)', '% thuế suất KHAC', amis ? 'Đơn giá bán ' : 'Đơn giá bán', ...(amis ? ['Mã nhóm ngành nghề (*)'] : [])],
    toRow: ((i: NewItem) => {
      const service = i.property === 'Dịch vụ';
      return [i.code, i.name, i.property || 'Hàng hóa', i.unit || null, service ? 'DV' : 'HH', vatText(i.vatRate) || null, null, null, ...(amis ? [AMIS_INDUSTRY] : [])];
    }) as Layout['toRow'],
  };
}

async function build(layout: Layout, rows: unknown[], textColumns: number[]) {
  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet('Mẫu cơ bản');
  if (layout.title) {
    sheet.getCell('A1').value = layout.title;
    sheet.getCell('A1').font = { bold: true, size: 13 };
    GUIDE.forEach((line, index) => { sheet.getCell(`A${index + 2}`).value = line; });
  }
  const head = sheet.getRow(layout.headerRow);
  layout.headers.forEach((header, index) => {
    const cell = head.getCell(index + 1);
    cell.value = header;
    cell.font = { bold: true };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFDE047' } };
    cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
    sheet.getColumn(index + 1).width = index < 2 ? 34 : 20;
  });
  rows.forEach((item, rowIndex) => {
    const row = sheet.getRow(layout.headerRow + 1 + rowIndex);
    layout.toRow(item as never).forEach((value, index) => {
      const cell = row.getCell(index + 1);
      cell.value = value;
      if (textColumns.includes(index)) cell.numFmt = '@';
    });
  });
  sheet.views = [{ state: 'frozen', ySplit: layout.headerRow }];
  return writeWithArialDefault(workbook);
}

export const suppliersWorkbook = (format: ExportFormat, suppliers: NewSupplier[]) =>
  build(supplierLayout(format), suppliers, format === 'SME' ? [2, 5] : [0, 3]);

export const itemsWorkbook = (format: ExportFormat, items: NewItem[]) =>
  build(itemLayout(format), items, format === 'SME' ? [0] : [0, 5]);
