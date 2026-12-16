import * as XLSX from 'xlsx';
import ExcelJS from 'exceljs';
import { saveAs } from './download';
import type { ExamSite, Student } from '../types/exam';
import { generateId } from '../db/examDb';
import {
  inferLevelFromClassName,
  parseLevelValue,
  parseSiteValue,
  SITE_MAIN,
  SITE_YEN_SON,
} from './examDefaults';

export type StudentFieldKey =
  | 'stt'
  | 'fullName'
  | 'dob'
  | 'gender'
  | 'className'
  | 'level'
  | 'site'
  | 'school'
  | 'note';

export interface ColumnMapping {
  stt: string;
  fullName: string;
  dob: string;
  gender: string;
  className: string;
  level: string;
  site: string;
  school: string;
  note: string;
}

export interface ParsedSpreadsheet {
  fileName: string;
  headers: string[];
  rows: Record<string, string>[];
  detectedMapping: ColumnMapping;
}

export interface ValidatedPreviewRow {
  rowIndex: number;
  stt: string;
  fullName: string;
  dob: string;
  gender: string;
  className: string;
  level: 'Tiểu học' | 'THCS' | '';
  siteRaw: string;
  site: ExamSite | '';
  school: string;
  note: string;
  issues: string[];
  isDuplicate: boolean;
  isBlankError: boolean;
  isMissingSite: boolean;
  isInvalidSite: boolean;
  isValid: boolean;
  selected: boolean;
}

function normalizeHeader(value: string): string {
  return value
    .toLowerCase()
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/đ/g, 'd')
    .replace(/[^a-z0-9]/g, '');
}

function formatExcelDateValue(raw: unknown): string {
  if (raw === null || raw === undefined) return '';
  if (raw instanceof Date && !Number.isNaN(raw.getTime())) {
    const d = String(raw.getDate()).padStart(2, '0');
    const m = String(raw.getMonth() + 1).padStart(2, '0');
    const y = raw.getFullYear();
    return `${d}/${m}/${y}`;
  }
  return String(raw).trim();
}

export async function parseStudentFile(file: File): Promise<ParsedSpreadsheet> {
  const ext = file.name.split('.').pop()?.toLowerCase() || '';
  let workbook: XLSX.WorkBook;

  if (ext === 'csv') {
    const buffer = await file.arrayBuffer();
    const decoder = new TextDecoder('utf-8');
    const text = decoder.decode(buffer).replace(/^\uFEFF/, '');
    workbook = XLSX.read(text, { type: 'string', raw: true });
  } else {
    const buffer = await file.arrayBuffer();
    workbook = XLSX.read(buffer, { type: 'array', cellDates: true });
  }

  const firstSheetName = workbook.SheetNames[0];
  if (!firstSheetName) {
    throw new Error('Không tìm thấy trang tính nào trong tệp đã tải lên.');
  }

  const worksheet = workbook.Sheets[firstSheetName];
  const matrix = XLSX.utils.sheet_to_json<unknown[]>(worksheet, {
    header: 1,
    defval: '',
    raw: true,
  });

  if (!matrix || matrix.length === 0) {
    throw new Error('Tệp dữ liệu trống.');
  }

  let headerRowIdx = 0;
  for (let i = 0; i < Math.min(matrix.length, 15); i++) {
    const row = matrix[i] || [];
    const nonEmpty = row.filter((c) => String(c ?? '').trim() !== '');
    const joined = normalizeHeader(nonEmpty.join(' '));
    if (
      nonEmpty.length >= 2 &&
      (joined.includes('hovaten') ||
        joined.includes('hoten') ||
        joined.includes('lop') ||
        joined.includes('ngaysinh') ||
        joined.includes('diemthi') ||
        joined.includes('stt'))
    ) {
      headerRowIdx = i;
      break;
    }
  }

  const rawHeaderRow = matrix[headerRowIdx] || [];
  const headers: string[] = rawHeaderRow.map((cell, idx) => {
    const label = String(cell ?? '').trim();
    return label || `Cột ${idx + 1}`;
  });

  const seenHeaderCounts: Record<string, number> = {};
  const uniqueHeaders = headers.map((h) => {
    const count = (seenHeaderCounts[h] || 0) + 1;
    seenHeaderCounts[h] = count;
    return count > 1 ? `${h} (${count})` : h;
  });

  const rows: Record<string, string>[] = [];
  for (let r = headerRowIdx + 1; r < matrix.length; r++) {
    const rawRow = matrix[r] || [];
    const hasAnyValue = rawRow.some((cell) => String(cell ?? '').trim() !== '');
    if (!hasAnyValue) continue;

    const record: Record<string, string> = {};
    uniqueHeaders.forEach((header, idx) => {
      record[header] = formatExcelDateValue(rawRow[idx]);
    });
    rows.push(record);
  }

  const detectedMapping = detectColumnMapping(uniqueHeaders);

  return {
    fileName: file.name,
    headers: uniqueHeaders,
    rows,
    detectedMapping,
  };
}

export function detectColumnMapping(headers: string[]): ColumnMapping {
  const mapping: ColumnMapping = {
    stt: '',
    fullName: '',
    dob: '',
    gender: '',
    className: '',
    level: '',
    site: '',
    school: '',
    note: '',
  };

  for (const h of headers) {
    const norm = normalizeHeader(h);
    if (!mapping.stt && (norm === 'stt' || norm === 'sott' || norm === 'tt')) {
      mapping.stt = h;
    } else if (
      !mapping.fullName &&
      (norm.includes('hovaten') || norm === 'hoten' || norm === 'tenhocsinh' || norm === 'thisinh')
    ) {
      mapping.fullName = h;
    } else if (!mapping.dob && (norm.includes('ngaysinh') || norm === 'namsinh' || norm === 'dob')) {
      mapping.dob = h;
    } else if (!mapping.gender && (norm.includes('gioitinh') || norm === 'phai' || norm === 'namnu')) {
      mapping.gender = h;
    } else if (!mapping.className && (norm === 'lop' || norm.includes('tenlop') || norm === 'lophoc')) {
      mapping.className = h;
    } else if (!mapping.level && (norm.includes('caphoc') || norm === 'cap')) {
      mapping.level = h;
    } else if (
      !mapping.site &&
      (norm.includes('diemthi') || norm.includes('diadiemthi') || norm === 'diadiem' || norm === 'coso')
    ) {
      mapping.site = h;
    } else if (!mapping.school && (norm.includes('truong') || norm.includes('donvi'))) {
      mapping.school = h;
    } else if (!mapping.note && (norm.includes('ghichu') || norm === 'note')) {
      mapping.note = h;
    }
  }

  return mapping;
}

export function buildValidatedPreview(
  rows: Record<string, string>[],
  mapping: ColumnMapping,
  existingStudents: Student[]
): ValidatedPreviewRow[] {
  const normKey = (name: string, dob: string, cls: string) =>
    `${name.replace(/\s+/g, ' ').trim().toLowerCase()}|${dob.replace(/\s+/g, ' ').trim().toLowerCase()}|${cls.replace(/\s+/g, ' ').trim().toLowerCase()}`;

  const existingKeys = new Set(
    existingStudents.map((s) => normKey(s.fullName, s.dob, s.className))
  );
  const seenInFile = new Set<string>();

  return rows.map((row, idx) => {
    const stt = mapping.stt ? (row[mapping.stt] ?? '').trim() : String(idx + 1);
    const fullName = mapping.fullName ? (row[mapping.fullName] ?? '').trim() : '';
    const dob = mapping.dob ? (row[mapping.dob] ?? '').trim() : '';
    const gender = mapping.gender ? (row[mapping.gender] ?? '').trim() : '';
    const className = mapping.className ? (row[mapping.className] ?? '').trim() : '';
    const levelRaw = mapping.level ? (row[mapping.level] ?? '').trim() : '';
    const parsedLevel = parseLevelValue(levelRaw) || inferLevelFromClassName(className);
    const siteRaw = mapping.site ? (row[mapping.site] ?? '').trim() : '';
    const parsedSite = parseSiteValue(siteRaw);
    const school = mapping.school ? (row[mapping.school] ?? '').trim() : '';
    const note = mapping.note ? (row[mapping.note] ?? '').trim() : '';

    const issues: string[] = [];
    let isBlankError = false;
    let isDuplicate = false;
    let isMissingSite = false;
    let isInvalidSite = false;

    if (!fullName) {
      issues.push('Thiếu Họ và tên');
      isBlankError = true;
    }
    if (!className) {
      issues.push('Thiếu Lớp');
    }
    if (!dob) {
      issues.push('Thiếu Ngày sinh');
    }

    if (parsedSite === '') {
      isMissingSite = true;
      issues.push('Chưa phân điểm thi');
    } else if (parsedSite === 'INVALID') {
      isInvalidSite = true;
      issues.push(`Điểm thi không hợp lệ ("${siteRaw}")`);
    }

    if (fullName) {
      const dedupKey = normKey(fullName, dob, className);
      if (existingKeys.has(dedupKey)) {
        issues.push('Trùng với học sinh đã có trong kỳ thi');
        isDuplicate = true;
      } else if (seenInFile.has(dedupKey)) {
        issues.push('Trùng lặp trong tệp tải lên');
        isDuplicate = true;
      } else {
        seenInFile.add(dedupKey);
      }
    }

    // Do NOT silently drop students missing site; allow importing them with warning so user can assign site in app!
    const isValid = !isBlankError && !isDuplicate && !isMissingSite && !isInvalidSite;
    const canImport = !isBlankError && !isDuplicate;

    return {
      rowIndex: idx + 1,
      stt,
      fullName,
      dob,
      gender,
      className,
      level: parsedLevel,
      siteRaw,
      site: parsedSite === 'INVALID' ? '' : parsedSite,
      school,
      note,
      issues,
      isDuplicate,
      isBlankError,
      isMissingSite,
      isInvalidSite,
      isValid,
      selected: canImport,
    };
  });
}

export function previewRowsToStudents(
  previewRows: ValidatedPreviewRow[],
  examId: string,
  startingOrder: number
): Student[] {
  let order = startingOrder;
  return previewRows
    .filter((r) => r.selected && r.fullName.trim() !== '')
    .map((r) => {
      order += 1;
      return {
        id: generateId('stu'),
        examId,
        originalOrder: order,
        fullName: r.fullName,
        dob: r.dob,
        gender: r.gender,
        className: r.className,
        level: r.level,
        site: r.site, // Never auto-assign default site if blank/invalid!
        school: r.school || 'Trường TH&THCS Ba Vì',
        note: r.note,
        sbd: '',
        roomId: '',
        roomName: '',
      };
    });
}

export async function downloadSampleStudentExcel(rowCount = 12): Promise<void> {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('Danh sách học sinh');

  ws.columns = [
    { header: 'STT', key: 'stt', width: 8 },
    { header: 'Họ và tên', key: 'fullName', width: 28 },
    { header: 'Ngày sinh', key: 'dob', width: 15 },
    { header: 'Giới tính', key: 'gender', width: 12 },
    { header: 'Lớp', key: 'className', width: 10 },
    { header: 'Cấp học', key: 'level', width: 15 },
    { header: 'Điểm thi', key: 'site', width: 26 },
  ];

  const headerRow = ws.getRow(1);
  headerRow.font = { name: 'Times New Roman', size: 13, bold: true };
  headerRow.alignment = { vertical: 'middle', horizontal: 'center' };
  headerRow.height = 26;
  headerRow.eachCell((cell) => {
    cell.border = {
      top: { style: 'thin' },
      left: { style: 'thin' },
      bottom: { style: 'thin' },
      right: { style: 'thin' },
    };
    cell.fill = {
      type: 'pattern',
      pattern: 'solid',
      fgColor: { argb: 'FFE2E8F0' },
    };
  });

  const lastNames = ['Nguyễn', 'Trần', 'Lê', 'Phạm', 'Hoàng', 'Huỳnh', 'Phan', 'Vũ', 'Đặng', 'Bùi', 'Đỗ', 'Đinh'];
  const middleMale = ['Văn', 'Minh', 'Quốc', 'Đức', 'Gia', 'Hoàng', 'Tuấn', 'Hữu'];
  const middleFemale = ['Thị', 'Ngọc', 'Phương', 'Thanh', 'Minh', 'Thu', 'Khánh', 'Bảo'];
  const firstMale = ['An', 'Bình', 'Cường', 'Dũng', 'Đạt', 'Hải', 'Huy', 'Khang', 'Khôi', 'Long', 'Nam', 'Phong', 'Quân', 'Sơn', 'Thành', 'Trung', 'Tú', 'Vinh'];
  const firstFemale = ['Anh', 'Chi', 'Dung', 'Hà', 'Hân', 'Hiền', 'Hoa', 'Hương', 'Lan', 'Linh', 'Mai', 'My', 'Nga', 'Ngân', 'Ngọc', 'Nhi', 'Phương', 'Quỳnh', 'Thảo', 'Trang', 'Vy', 'Yến'];

  // Distribute ~2/3 ĐIỂM TRƯỜNG CHÍNH - HỢP NHẤT and ~1/3 PHÂN HIỆU YÊN SƠN (for 120 -> 80 & 40)
  const mainTarget = Math.round((rowCount * 2) / 3);

  for (let i = 1; i <= rowCount; i++) {
    const isFemale = i % 2 === 0;
    const ln = lastNames[(i * 3) % lastNames.length];
    const mn = isFemale
      ? middleFemale[(i * 5) % middleFemale.length]
      : middleMale[(i * 5) % middleMale.length];
    const fn = isFemale
      ? firstFemale[(i * 7) % firstFemale.length]
      : firstMale[(i * 7) % firstMale.length];

    const day = String(((i * 3) % 28) + 1).padStart(2, '0');
    const month = String(((i * 5) % 12) + 1).padStart(2, '0');

    const isSecondary = i <= Math.ceil(rowCount * 0.75);
    const cls = isSecondary ? ['9A', '9B', '8A', '7A', '6A'][i % 5] : ['5A', '4A', '3A'][i % 3];
    const year = isSecondary ? 2012 : 2016;
    const site: ExamSite = i <= mainTarget ? SITE_MAIN : SITE_YEN_SON;

    const row = ws.addRow({
      stt: i,
      fullName: `${ln} ${mn} ${fn}`,
      dob: `${day}/${month}/${year}`,
      gender: isFemale ? 'Nữ' : 'Nam',
      className: cls,
      level: isSecondary ? 'THCS' : 'Tiểu học',
      site,
    });

    row.font = { name: 'Times New Roman', size: 13 };
    row.height = 22;
    row.eachCell((cell, colNumber) => {
      cell.border = {
        top: { style: 'thin' },
        left: { style: 'thin' },
        bottom: { style: 'thin' },
        right: { style: 'thin' },
      };
      cell.alignment = {
        vertical: 'middle',
        horizontal: colNumber === 2 || colNumber === 7 ? 'left' : 'center',
      };
    });
  }

  // Add Excel Data Validation dropdowns for rows 2..500
  const maxValidationRow = Math.max(500, rowCount + 50);
  for (let r = 2; r <= maxValidationRow; r++) {
    ws.getCell(`F${r}`).dataValidation = {
      type: 'list',
      allowBlank: true,
      formulae: ['"Tiểu học,THCS"'],
      showErrorMessage: true,
      errorTitle: 'Cấp học không hợp lệ',
      error: 'Vui lòng chọn Tiểu học hoặc THCS.',
    };
    ws.getCell(`G${r}`).dataValidation = {
      type: 'list',
      allowBlank: false,
      formulae: [`"${SITE_MAIN},${SITE_YEN_SON}"`],
      showErrorMessage: true,
      errorTitle: 'Điểm thi không hợp lệ',
      error: `Vui lòng chọn "${SITE_MAIN}" hoặc "${SITE_YEN_SON}".`,
    };
  }

  // Second sheet: Hướng dẫn nhập liệu
  const guide = wb.addWorksheet('Hướng dẫn nhập liệu');
  guide.columns = [
    { header: 'Cột dữ liệu', width: 20 },
    { header: 'Quy định nhập liệu', width: 70 },
  ];
  const guideRows = [
    ['STT', 'Số thứ tự tăng dần (1, 2, 3...).'],
    ['Họ và tên', 'Nhập đầy đủ họ tên có dấu tiếng Việt (Bắt buộc).'],
    ['Ngày sinh', 'Nhập theo định dạng dd/mm/yyyy (Ví dụ: 15/05/2011).'],
    ['Giới tính', 'Nhập Nam hoặc Nữ.'],
    ['Lớp', 'Nhập tên lớp (Ví dụ: 5A, 6A, 9B).'],
    ['Cấp học', 'Chọn trong danh sách: Tiểu học hoặc THCS.'],
    [
      'Điểm thi',
      `Chọn chính xác một trong hai giá trị: "${SITE_MAIN}" hoặc "${SITE_YEN_SON}". Không để trống để tránh thiếu thí sinh khi chia phòng.`,
    ],
  ];
  guide.getRow(1).font = { name: 'Times New Roman', size: 13, bold: true };
  guideRows.forEach((gr) => {
    const row = guide.addRow(gr);
    row.font = { name: 'Times New Roman', size: 13 };
  });

  const buffer = await wb.xlsx.writeBuffer();
  const blob = new Blob([buffer], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
  saveAs(blob, `Mau_danh_sach_hoc_sinh_BaVi_${rowCount}.xlsx`);
}
