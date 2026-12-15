import {
  AlignmentType,
  BorderStyle,
  convertMillimetersToTwip,
  Document,
  Packer,
  PageOrientation,
  Paragraph,
  Table,
  TableCell,
  TableLayoutType,
  TableRow,
  TextRun,
  VerticalAlign,
  WidthType,
} from 'docx';
import ExcelJS from 'exceljs';
import { saveAs } from './download';
import { jsPDF } from 'jspdf';
import autoTable from 'jspdf-autotable';
import type {
  Exam,
  ExamRoom,
  ExamSite,
  ExportOptions,
  GradingSheet,
  Student,
  SubmissionSheet,
} from '../types/exam';
import { extractBirthYear, formatDateVN, sortStudentsBySbd } from './examAlgorithms';
import { SITE_MAIN } from './examDefaults';

const SCHOOL_HEADER = 'TRƯỜNG TH&THCS BA VÌ';

let cachedFonts: {
  regular: string;
  bold: string;
  italic: string;
  boldItalic: string;
} | null = null;

function arrayBufferToBase64(buffer: ArrayBuffer): string {
  const bytes = new Uint8Array(buffer);
  const chunkSize = 0x8000;
  let binary = '';
  for (let i = 0; i < bytes.length; i += chunkSize) {
    binary += String.fromCharCode(...bytes.subarray(i, i + chunkSize));
  }
  return btoa(binary);
}

async function loadPdfFonts() {
  if (cachedFonts) return cachedFonts;
  const [regBuf, boldBuf, italicBuf, boldItalicBuf] = await Promise.all([
    fetch('/fonts/LiberationSerif-Regular.ttf').then((r) => r.arrayBuffer()),
    fetch('/fonts/LiberationSerif-Bold.ttf').then((r) => r.arrayBuffer()),
    fetch('/fonts/LiberationSerif-Italic.ttf').then((r) => r.arrayBuffer()),
    fetch('/fonts/LiberationSerif-BoldItalic.ttf').then((r) => r.arrayBuffer()),
  ]);
  cachedFonts = {
    regular: arrayBufferToBase64(regBuf),
    bold: arrayBufferToBase64(boldBuf),
    italic: arrayBufferToBase64(italicBuf),
    boldItalic: arrayBufferToBase64(boldItalicBuf),
  };
  return cachedFonts;
}

async function createVietnamesePdf(orientation: 'portrait' | 'landscape'): Promise<jsPDF> {
  const fonts = await loadPdfFonts();
  const doc = new jsPDF({
    orientation,
    unit: 'mm',
    format: 'a4',
  });

  doc.addFileToVFS('LiberationSerif-Regular.ttf', fonts.regular);
  doc.addFont('LiberationSerif-Regular.ttf', 'LiberationSerif', 'normal');

  doc.addFileToVFS('LiberationSerif-Bold.ttf', fonts.bold);
  doc.addFont('LiberationSerif-Bold.ttf', 'LiberationSerif', 'bold');

  doc.addFileToVFS('LiberationSerif-Italic.ttf', fonts.italic);
  doc.addFont('LiberationSerif-Italic.ttf', 'LiberationSerif', 'italic');

  doc.addFileToVFS('LiberationSerif-BoldItalic.ttf', fonts.boldItalic);
  doc.addFont('LiberationSerif-BoldItalic.ttf', 'LiberationSerif', 'bolditalic');

  doc.setFont('LiberationSerif', 'normal');
  return doc;
}

function sanitizeFileName(name: string): string {
  return name
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/đ/g, 'd')
    .replace(/Đ/g, 'D')
    .replace(/[^a-zA-Z0-9_-]+/g, '_')
    .replace(/^_+|_+$/g, '')
    .slice(0, 60);
}

function shortSiteCode(site?: ExamSite | string): string {
  if (!site) return '';
  return site === SITE_MAIN ? 'DC' : 'YS';
}

function sanitizeSheetName(name: string, fallback: string, used: Set<string>): string {
  let clean = name.replace(/[\\/?*[\]:]/g, ' ').trim() || fallback;
  if (clean.length > 27) clean = clean.slice(0, 27);
  let candidate = clean;
  let counter = 2;
  while (used.has(candidate)) {
    const suffix = ` (${counter})`;
    candidate = clean.slice(0, 31 - suffix.length) + suffix;
    counter += 1;
  }
  used.add(candidate);
  return candidate;
}

const THIN_BORDER = {
  style: BorderStyle.SINGLE,
  size: 4,
  color: '000000',
};

const CELL_BORDERS = {
  top: THIN_BORDER,
  bottom: THIN_BORDER,
  left: THIN_BORDER,
  right: THIN_BORDER,
};

const NO_BORDERS = {
  top: { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' },
  bottom: { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' },
  left: { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' },
  right: { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' },
};

function makeRun(
  text: string,
  sizePt: number,
  opts?: { bold?: boolean; italics?: boolean }
): TextRun {
  return new TextRun({
    text,
    font: 'Times New Roman',
    size: sizePt * 2,
    bold: opts?.bold ?? false,
    italics: opts?.italics ?? false,
    color: '000000',
  });
}

function formatClassLabel(students: Student[]): string {
  const classes = Array.from(new Set(students.map((s) => s.className.trim()).filter(Boolean))).sort(
    (a, b) => a.localeCompare(b, 'vi', { numeric: true })
  );
  return classes.join(', ');
}

function formatSchoolLabel(students: Student[]): string {
  const schools = Array.from(new Set(students.map((s) => s.school.trim()).filter(Boolean)));
  return schools.length > 0 ? schools.join(', ') : 'Trường TH&THCS Ba Vì';
}

function makeDocxCell(
  text: string,
  widthDxa: number,
  sizePt: number,
  opts?: {
    bold?: boolean;
    italics?: boolean;
    align?: (typeof AlignmentType)[keyof typeof AlignmentType];
    shading?: string;
    noBorder?: boolean;
    rowSpan?: number;
    columnSpan?: number;
  }
): TableCell {
  return new TableCell({
    width: { size: widthDxa, type: WidthType.DXA },
    verticalAlign: VerticalAlign.CENTER,
    borders: opts?.noBorder ? NO_BORDERS : CELL_BORDERS,
    shading: opts?.shading ? { fill: opts.shading } : undefined,
    rowSpan: opts?.rowSpan,
    columnSpan: opts?.columnSpan,
    margins: {
      top: 70,
      bottom: 70,
      left: 90,
      right: 90,
    },
    children: [
      new Paragraph({
        alignment: opts?.align ?? AlignmentType.LEFT,
        spacing: { before: 0, after: 0, line: 260 },
        children: [makeRun(text, sizePt, { bold: opts?.bold, italics: opts?.italics })],
      }),
    ],
  });
}

function getDocxContentWidthDxa(orientation: 'portrait' | 'landscape'): number {
  const mm = orientation === 'portrait' ? 175 : 264;
  return convertMillimetersToTwip(mm);
}

function buildDocxSectionProperties(orientation: 'portrait' | 'landscape') {
  return {
    page: {
      size: {
        width: convertMillimetersToTwip(210),
        height: convertMillimetersToTwip(297),
        orientation:
          orientation === 'landscape' ? PageOrientation.LANDSCAPE : PageOrientation.PORTRAIT,
      },
      margin: {
        top: convertMillimetersToTwip(18),
        bottom: convertMillimetersToTwip(18),
        left: convertMillimetersToTwip(orientation === 'portrait' ? 20 : 18),
        right: convertMillimetersToTwip(15),
      },
    },
  };
}

function buildSignatureTableDocx(
  columns: { title: string; subtitle?: string; name?: string }[],
  totalWidthDxa: number,
  sizePt: number
): Table {
  const colWidth = Math.floor(totalWidthDxa / columns.length);
  return new Table({
    width: { size: totalWidthDxa, type: WidthType.DXA },
    layout: TableLayoutType.FIXED,
    borders: NO_BORDERS,
    rows: [
      new TableRow({
        cantSplit: true,
        children: columns.map(
          (col) =>
            new TableCell({
              width: { size: colWidth, type: WidthType.DXA },
              borders: NO_BORDERS,
              children: [
                new Paragraph({
                  alignment: AlignmentType.CENTER,
                  spacing: { before: 120, after: 40 },
                  children: [makeRun(col.title, sizePt, { bold: true })],
                }),
                new Paragraph({
                  alignment: AlignmentType.CENTER,
                  spacing: { before: 0, after: 560 },
                  children: [
                    makeRun(col.subtitle ?? '(Ký và ghi rõ họ tên)', sizePt - 1, { italics: true }),
                  ],
                }),
                new Paragraph({
                  alignment: AlignmentType.CENTER,
                  spacing: { before: 0, after: 0 },
                  children: [makeRun(col.name || '', sizePt, { bold: true })],
                }),
              ],
            })
        ),
      }),
    ],
  });
}

// ============================================================================
// 1. DANH SÁCH HỌC SINH DỰ THI (Danh sách dán phòng thi - Theo biểu mẫu chuẩn)
// ============================================================================

export interface AttendanceExportRoomGroup {
  subjectName: string;
  examDate: string;
  session: string;
  siteName: string;
  roomLabel: string;
  proctor1: string;
  proctor2: string;
  students: Student[];
}

export async function exportAttendanceListDocx(
  exam: Exam,
  groups: AttendanceExportRoomGroup[],
  options: ExportOptions
): Promise<void> {
  const sizePt = options.fontSize;
  const contentWidth = getDocxContentWidthDxa(options.orientation);
  // TT | Số báo danh | Họ và tên thí sinh | Ngày tháng năm sinh | Lớp | Ghi chú
  const weights = [0.06, 0.12, 0.30, 0.16, 0.22, 0.14];
  const colWidths = weights.map((w) => Math.floor(contentWidth * w));
  colWidths[2] += contentWidth - colWidths.reduce((a, b) => a + b, 0);

  const leftHeaderW = Math.floor(contentWidth * 0.44);
  const rightHeaderW = contentWidth - leftHeaderW;

  const sections = groups.map((group) => {
    const sorted = sortStudentsBySbd(group.students);
    const headerRow = new TableRow({
      tableHeader: true,
      cantSplit: true,
      children: [
        makeDocxCell('TT', colWidths[0], sizePt, { bold: true, align: AlignmentType.CENTER }),
        makeDocxCell('Số báo danh', colWidths[1], sizePt, { bold: true, align: AlignmentType.CENTER }),
        makeDocxCell('Họ và tên thí sinh', colWidths[2], sizePt, { bold: true, align: AlignmentType.CENTER }),
        makeDocxCell('Ngày tháng năm sinh', colWidths[3], sizePt, { bold: true, align: AlignmentType.CENTER }),
        makeDocxCell('Lớp', colWidths[4], sizePt, { bold: true, align: AlignmentType.CENTER }),
        makeDocxCell('Ghi chú', colWidths[5], sizePt, { bold: true, align: AlignmentType.CENTER }),
      ],
    });

    const dataRows = sorted.map((s, idx) =>
      new TableRow({
        cantSplit: true,
        children: [
          makeDocxCell(String(idx + 1), colWidths[0], sizePt, { align: AlignmentType.CENTER }),
          makeDocxCell(s.sbd || '', colWidths[1], sizePt, { align: AlignmentType.CENTER }),
          makeDocxCell(s.fullName, colWidths[2], sizePt, { align: AlignmentType.LEFT }),
          makeDocxCell(s.dob, colWidths[3], sizePt, { align: AlignmentType.CENTER }),
          makeDocxCell(
            s.className ? `Lớp ${s.className}` : s.school || '',
            colWidths[4],
            sizePt,
            { align: AlignmentType.CENTER }
          ),
          makeDocxCell(s.note || '', colWidths[5], sizePt, { align: AlignmentType.LEFT }),
        ],
      })
    );

    const headerTable = new Table({
      width: { size: contentWidth, type: WidthType.DXA },
      layout: TableLayoutType.FIXED,
      borders: NO_BORDERS,
      rows: [
        new TableRow({
          cantSplit: true,
          children: [
            new TableCell({
              width: { size: leftHeaderW, type: WidthType.DXA },
              borders: NO_BORDERS,
              children: [
                new Paragraph({
                  alignment: AlignmentType.CENTER,
                  spacing: { before: 0, after: 20 },
                  children: [makeRun('ỦY BAN NHÂN XÃ BA VÌ', sizePt, { bold: true })],
                }),
                new Paragraph({
                  alignment: AlignmentType.CENTER,
                  spacing: { before: 0, after: 20 },
                  children: [makeRun('TRƯỜNG TH&THCS BA VÌ', sizePt, { bold: true })],
                }),
                new Paragraph({
                  alignment: AlignmentType.CENTER,
                  spacing: { before: 0, after: 0 },
                  children: [
                    makeRun(
                      `ĐỊA ĐIỂM THI: ${group.siteName || '.........'}`,
                      sizePt,
                      { bold: true }
                    ),
                  ],
                }),
              ],
            }),
            new TableCell({
              width: { size: rightHeaderW, type: WidthType.DXA },
              borders: NO_BORDERS,
              children: [
                new Paragraph({
                  alignment: AlignmentType.CENTER,
                  spacing: { before: 0, after: 20 },
                  children: [makeRun('DANH SÁCH HỌC SINH DỰ THI', sizePt + 1, { bold: true })],
                }),
                new Paragraph({
                  alignment: AlignmentType.CENTER,
                  spacing: { before: 0, after: 140 },
                  children: [makeRun(`KỲ THI ${exam.name}`, sizePt, { bold: true })],
                }),
                new Paragraph({
                  alignment: AlignmentType.CENTER,
                  spacing: { before: 0, after: 0 },
                  children: [
                    makeRun(
                      `Môn thi: ${group.subjectName}          Phòng thi số: ${group.roomLabel}`,
                      sizePt,
                      { bold: true }
                    ),
                  ],
                }),
              ],
            }),
          ],
        }),
      ],
    });

    const footerLeftW = Math.floor(contentWidth * 0.55);
    const footerRightW = contentWidth - footerLeftW;

    const footerTable = new Table({
      width: { size: contentWidth, type: WidthType.DXA },
      layout: TableLayoutType.FIXED,
      borders: NO_BORDERS,
      rows: [
        new TableRow({
          cantSplit: true,
          children: [
            new TableCell({
              width: { size: footerLeftW, type: WidthType.DXA },
              borders: NO_BORDERS,
              children: [
                new Paragraph({
                  alignment: AlignmentType.LEFT,
                  spacing: { before: 140, after: 0 },
                  children: [
                    makeRun(
                      `Bảng này có ${sorted.length} thí sinh đủ ĐK dự thi`,
                      sizePt
                    ),
                  ],
                }),
              ],
            }),
            new TableCell({
              width: { size: footerRightW, type: WidthType.DXA },
              borders: NO_BORDERS,
              children: [
                new Paragraph({
                  alignment: AlignmentType.CENTER,
                  spacing: { before: 140, after: 40 },
                  children: [
                    makeRun(
                      'Ba Vì, ngày ...... tháng ...... năm ......',
                      sizePt,
                      { italics: true }
                    ),
                  ],
                }),
                new Paragraph({
                  alignment: AlignmentType.CENTER,
                  spacing: { before: 0, after: 0 },
                  children: [makeRun('TRƯỞNG BAN COI THI', sizePt, { bold: true })],
                }),
              ],
            }),
          ],
        }),
      ],
    });

    return {
      properties: buildDocxSectionProperties(options.orientation),
      children: [
        headerTable,
        new Paragraph({ spacing: { before: 100, after: 80 }, children: [] }),
        new Table({
          width: { size: contentWidth, type: WidthType.DXA },
          layout: TableLayoutType.FIXED,
          rows: [headerRow, ...dataRows],
        }),
        footerTable,
      ],
    };
  });

  const doc = new Document({ sections });
  const blob = await Packer.toBlob(doc);
  saveAs(blob, `Danh_sach_du_thi_${sanitizeFileName(exam.name)}.docx`);
}

export async function exportAttendanceListExcel(
  exam: Exam,
  groups: AttendanceExportRoomGroup[],
  options: ExportOptions
): Promise<void> {
  const wb = new ExcelJS.Workbook();
  const usedSheetNames = new Set<string>();
  const fontSize = options.fontSize;

  groups.forEach((group, gIdx) => {
    const rawSheetLabel = `${shortSiteCode(group.siteName)}_${group.subjectName.slice(0, 8)}_${group.roomLabel}`;
    const sheetName = sanitizeSheetName(rawSheetLabel, `Phong_${gIdx + 1}`, usedSheetNames);
    const ws = wb.addWorksheet(sheetName, {
      pageSetup: {
        paperSize: 9,
        orientation: options.orientation,
        fitToPage: true,
        fitToWidth: 1,
        fitToHeight: 0,
        margins: { left: 0.45, right: 0.45, top: 0.55, bottom: 0.55, header: 0.25, footer: 0.25 },
      },
    });

    ws.columns = [
      { width: 6 },
      { width: 14 },
      { width: 32 },
      { width: 18 },
      { width: 24 },
      { width: 16 },
    ];

    ws.mergeCells('A1:C1');
    ws.getCell('A1').value = 'ỦY BAN NHÂN XÃ BA VÌ';
    ws.getCell('A1').font = { name: 'Times New Roman', size: fontSize, bold: true };
    ws.getCell('A1').alignment = { horizontal: 'center', vertical: 'middle' };

    ws.mergeCells('D1:F1');
    ws.getCell('D1').value = 'DANH SÁCH HỌC SINH DỰ THI';
    ws.getCell('D1').font = { name: 'Times New Roman', size: fontSize + 1, bold: true };
    ws.getCell('D1').alignment = { horizontal: 'center', vertical: 'middle' };

    ws.mergeCells('A2:C2');
    ws.getCell('A2').value = 'TRƯỜNG TH&THCS BA VÌ';
    ws.getCell('A2').font = { name: 'Times New Roman', size: fontSize, bold: true };
    ws.getCell('A2').alignment = { horizontal: 'center', vertical: 'middle' };

    ws.mergeCells('D2:F2');
    ws.getCell('D2').value = `KỲ THI ${exam.name}`;
    ws.getCell('D2').font = { name: 'Times New Roman', size: fontSize, bold: true };
    ws.getCell('D2').alignment = { horizontal: 'center', vertical: 'middle' };

    ws.mergeCells('A3:C3');
    ws.getCell('A3').value = `ĐỊA ĐIỂM THI: ${group.siteName || '.........'}`;
    ws.getCell('A3').font = { name: 'Times New Roman', size: fontSize, bold: true };
    ws.getCell('A3').alignment = { horizontal: 'center', vertical: 'middle' };

    ws.mergeCells('D4:F4');
    ws.getCell('D4').value = `Môn thi: ${group.subjectName}          Phòng thi số: ${group.roomLabel}`;
    ws.getCell('D4').font = { name: 'Times New Roman', size: fontSize, bold: true };
    ws.getCell('D4').alignment = { horizontal: 'center', vertical: 'middle' };

    const headerRow = ws.getRow(6);
    headerRow.values = [
      'TT',
      'Số báo danh',
      'Họ và tên thí sinh',
      'Ngày tháng năm sinh',
      'Lớp',
      'Ghi chú',
    ];
    headerRow.font = { name: 'Times New Roman', size: fontSize, bold: true };
    headerRow.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
    headerRow.height = 30;
    headerRow.eachCell((cell) => {
      cell.border = {
        top: { style: 'thin' },
        left: { style: 'thin' },
        bottom: { style: 'thin' },
        right: { style: 'thin' },
      };
    });

    const sorted = sortStudentsBySbd(group.students);
    sorted.forEach((s, idx) => {
      const row = ws.addRow([
        idx + 1,
        s.sbd || '',
        s.fullName,
        s.dob,
        s.className ? `Lớp ${s.className}` : s.school || '',
        s.note || '',
      ]);
      row.font = { name: 'Times New Roman', size: fontSize };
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
          horizontal: colNumber === 3 || colNumber === 6 ? 'left' : 'center',
          wrapText: true,
        };
      });
    });

    const footerRow1 = ws.rowCount + 2;
    ws.mergeCells(`A${footerRow1}:C${footerRow1}`);
    ws.getCell(`A${footerRow1}`).value = `Bảng này có ${sorted.length} thí sinh đủ ĐK dự thi`;
    ws.getCell(`A${footerRow1}`).font = { name: 'Times New Roman', size: fontSize };
    ws.getCell(`A${footerRow1}`).alignment = { horizontal: 'left' };

    ws.mergeCells(`D${footerRow1}:F${footerRow1}`);
    ws.getCell(`D${footerRow1}`).value = 'Ba Vì, ngày ...... tháng ...... năm ......';
    ws.getCell(`D${footerRow1}`).font = { name: 'Times New Roman', size: fontSize, italic: true };
    ws.getCell(`D${footerRow1}`).alignment = { horizontal: 'center' };

    const footerRow2 = footerRow1 + 1;
    ws.mergeCells(`D${footerRow2}:F${footerRow2}`);
    ws.getCell(`D${footerRow2}`).value = 'TRƯỞNG BAN COI THI';
    ws.getCell(`D${footerRow2}`).font = { name: 'Times New Roman', size: fontSize, bold: true };
    ws.getCell(`D${footerRow2}`).alignment = { horizontal: 'center' };
  });

  const buffer = await wb.xlsx.writeBuffer();
  saveAs(
    new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }),
    `Danh_sach_du_thi_${sanitizeFileName(exam.name)}.xlsx`
  );
}

export async function exportAttendanceListPdf(
  exam: Exam,
  groups: AttendanceExportRoomGroup[],
  options: ExportOptions
): Promise<void> {
  const doc = await createVietnamesePdf(options.orientation);
  const pageWidth = doc.internal.pageSize.getWidth();
  const marginX = 14;
  const contentW = pageWidth - marginX * 2;
  const fontSize = options.fontSize;

  groups.forEach((group, gIdx) => {
    if (gIdx > 0) doc.addPage();
    const sorted = sortStudentsBySbd(group.students);

    const leftCenterX = marginX + contentW * 0.22;
    const rightCenterX = marginX + contentW * 0.72;

    let y = 16;
    doc.setFont('LiberationSerif', 'bold');
    doc.setFontSize(fontSize - 1);
    doc.text('ỦY BAN NHÂN XÃ BA VÌ', leftCenterX, y, { align: 'center' });
    doc.setFontSize(fontSize);
    doc.text('DANH SÁCH HỌC SINH DỰ THI', rightCenterX, y, { align: 'center' });

    y += 5.5;
    doc.setFontSize(fontSize - 1);
    doc.text('TRƯỜNG TH&THCS BA VÌ', leftCenterX, y, { align: 'center' });
    doc.text(`KỲ THI ${exam.name}`, rightCenterX, y, { align: 'center' });

    y += 5.5;
    doc.text(`ĐỊA ĐIỂM THI: ${group.siteName || '.........'}`, leftCenterX, y, { align: 'center' });

    y += 5;
    doc.text(
      `Môn thi: ${group.subjectName}          Phòng thi số: ${group.roomLabel}`,
      rightCenterX,
      y,
      { align: 'center' }
    );

    y += 6;

    autoTable(doc, {
      startY: y,
      margin: { left: marginX, right: marginX, top: 14, bottom: 16 },
      head: [
        [
          'TT',
          'Số báo danh',
          'Họ và tên thí sinh',
          'Ngày tháng năm sinh',
          'Lớp',
          'Ghi chú',
        ],
      ],
      body: sorted.map((s, idx) => [
        String(idx + 1),
        s.sbd || '',
        s.fullName,
        s.dob,
        s.className ? `Lớp ${s.className}` : s.school || '',
        s.note || '',
      ]),
      theme: 'grid',
      styles: {
        font: 'LiberationSerif',
        fontSize: fontSize - 1,
        textColor: [0, 0, 0],
        lineColor: [0, 0, 0],
        lineWidth: 0.2,
        cellPadding: { top: 2, bottom: 2, left: 1.5, right: 1.5 },
        valign: 'middle',
      },
      headStyles: {
        fillColor: [255, 255, 255],
        textColor: [0, 0, 0],
        fontStyle: 'bold',
        halign: 'center',
      },
      columnStyles: {
        0: { cellWidth: contentW * 0.06, halign: 'center' },
        1: { cellWidth: contentW * 0.12, halign: 'center' },
        2: { cellWidth: contentW * 0.30, halign: 'left' },
        3: { cellWidth: contentW * 0.16, halign: 'center' },
        4: { cellWidth: contentW * 0.22, halign: 'center' },
        5: { cellWidth: contentW * 0.14, halign: 'left' },
      },
      rowPageBreak: 'avoid',
    });

    const finalY = (doc as unknown as { lastAutoTable: { finalY: number } }).lastAutoTable.finalY;
    const pageH = doc.internal.pageSize.getHeight();
    let fy = finalY + 8;
    if (fy + 25 > pageH) {
      doc.addPage();
      fy = 20;
    }

    doc.setFont('LiberationSerif', 'normal');
    doc.setFontSize(fontSize - 1);
    doc.text(`Bảng này có ${sorted.length} thí sinh đủ ĐK dự thi`, marginX + 6, fy);

    const signCenterX = marginX + contentW * 0.78;
    doc.setFont('LiberationSerif', 'italic');
    doc.text('Ba Vì, ngày ...... tháng ...... năm ......', signCenterX, fy, { align: 'center' });

    doc.setFont('LiberationSerif', 'bold');
    doc.text('TRƯỞNG BAN COI THI', signCenterX, fy + 6, { align: 'center' });
  });

  saveAs(doc.output('blob'), `Danh_sach_du_thi_${sanitizeFileName(exam.name)}.pdf`);
}

// ============================================================================
// 2. PHIẾU THU BÀI (Theo biểu mẫu chuẩn - Chỉ điền SBD, Họ tên, Năm sinh)
// ============================================================================

export interface SubmissionExportGroup {
  subjectName: string;
  examDate: string;
  session: string;
  durationMinutes: number;
  siteName: string;
  room: ExamRoom;
  students: Student[];
  sheet: SubmissionSheet;
}

export async function exportSubmissionSheetsDocx(
  exam: Exam,
  groups: SubmissionExportGroup[],
  options: ExportOptions
): Promise<void> {
  const sizePt = options.fontSize;
  const contentWidth = getDocxContentWidthDxa(options.orientation);
  // STT | Số báo danh | Họ và tên học sinh | Năm sinh | Số tờ/ Mã đề | Ký nộp bài | Ghi chú
  const weights = [0.06, 0.12, 0.34, 0.10, 0.11, 0.15, 0.12];
  const colWidths = weights.map((w) => Math.floor(contentWidth * w));
  colWidths[2] += contentWidth - colWidths.reduce((a, b) => a + b, 0);

  const leftHdrW = Math.floor(contentWidth * 0.42);
  const rightHdrW = contentWidth - leftHdrW;

  const metaLeftW = Math.floor(contentWidth * 0.62);
  const metaRightW = contentWidth - metaLeftW;
  const metaClassW = Math.floor(contentWidth * 0.34);
  const metaSchoolW = contentWidth - metaClassW;

  const sections = groups.map((group) => {
    const sorted = sortStudentsBySbd(group.students);
    const classLabel = formatClassLabel(sorted);
    const schoolLabel = formatSchoolLabel(sorted);

    const headerRow = new TableRow({
      tableHeader: true,
      cantSplit: true,
      children: [
        makeDocxCell('STT', colWidths[0], sizePt, { bold: true, align: AlignmentType.CENTER }),
        makeDocxCell('Số báo danh', colWidths[1], sizePt, { bold: true, align: AlignmentType.CENTER }),
        makeDocxCell('Họ và tên học sinh', colWidths[2], sizePt, { bold: true, align: AlignmentType.CENTER }),
        makeDocxCell('Năm sinh', colWidths[3], sizePt, { bold: true, align: AlignmentType.CENTER }),
        makeDocxCell('Số tờ/ Mã đề', colWidths[4], sizePt, { bold: true, align: AlignmentType.CENTER }),
        makeDocxCell('Ký nộp bài', colWidths[5], sizePt, { bold: true, align: AlignmentType.CENTER }),
        makeDocxCell('Ghi chú', colWidths[6], sizePt, { bold: true, align: AlignmentType.CENTER }),
      ],
    });

    const dataRows = sorted.map((s, idx) =>
      new TableRow({
        cantSplit: true,
        children: [
          makeDocxCell(String(idx + 1), colWidths[0], sizePt, { align: AlignmentType.CENTER }),
          makeDocxCell(s.sbd || '', colWidths[1], sizePt, { align: AlignmentType.CENTER }),
          makeDocxCell(s.fullName, colWidths[2], sizePt, { align: AlignmentType.LEFT }),
          makeDocxCell(extractBirthYear(s.dob), colWidths[3], sizePt, { align: AlignmentType.CENTER }),
          makeDocxCell('', colWidths[4], sizePt, { align: AlignmentType.CENTER }),
          makeDocxCell('', colWidths[5], sizePt, { align: AlignmentType.CENTER }),
          makeDocxCell('', colWidths[6], sizePt, { align: AlignmentType.CENTER }),
        ],
      })
    );

    const topHeaderTable = new Table({
      width: { size: contentWidth, type: WidthType.DXA },
      layout: TableLayoutType.FIXED,
      borders: NO_BORDERS,
      rows: [
        new TableRow({
          cantSplit: true,
          children: [
            new TableCell({
              width: { size: leftHdrW, type: WidthType.DXA },
              borders: NO_BORDERS,
              children: [
                new Paragraph({
                  alignment: AlignmentType.CENTER,
                  spacing: { before: 0, after: 20 },
                  children: [makeRun('UBND XÃ BA VÌ', sizePt - 1)],
                }),
                new Paragraph({
                  alignment: AlignmentType.CENTER,
                  spacing: { before: 0, after: 20 },
                  children: [makeRun('TRƯỜNG TH&THCS BA VÌ', sizePt - 1, { bold: true })],
                }),
                new Paragraph({
                  alignment: AlignmentType.CENTER,
                  spacing: { before: 0, after: 0 },
                  children: [makeRun(`KỲ THI: ${exam.name}`, sizePt - 1)],
                }),
              ],
            }),
            new TableCell({
              width: { size: rightHdrW, type: WidthType.DXA },
              borders: NO_BORDERS,
              children: [
                new Paragraph({
                  alignment: AlignmentType.CENTER,
                  spacing: { before: 0, after: 20 },
                  children: [
                    makeRun('CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM', sizePt - 1, { bold: true }),
                  ],
                }),
                new Paragraph({
                  alignment: AlignmentType.CENTER,
                  spacing: { before: 0, after: 0 },
                  children: [makeRun('Độc lập – Tự do – Hạnh Phúc', sizePt - 1, { bold: true })],
                }),
              ],
            }),
          ],
        }),
      ],
    });

    const metaTable = new Table({
      width: { size: contentWidth, type: WidthType.DXA },
      layout: TableLayoutType.FIXED,
      borders: NO_BORDERS,
      rows: [
        new TableRow({
          children: [
            makeDocxCell(`Điểm thi: ${group.siteName}`, metaLeftW, sizePt, { noBorder: true }),
            makeDocxCell(`Phòng thi: ${group.room.name}`, metaRightW, sizePt, { noBorder: true }),
          ],
        }),
        new TableRow({
          children: [
            makeDocxCell(`Lớp: ${classLabel}`, metaClassW, sizePt, { noBorder: true }),
            makeDocxCell(`Trường: ${schoolLabel}`, metaSchoolW, sizePt, { noBorder: true }),
          ],
        }),
        new TableRow({
          children: [
            makeDocxCell(`Môn thi: ${group.subjectName}`, metaLeftW, sizePt, { noBorder: true }),
            makeDocxCell(`Ngày thi: ${formatDateVN(group.examDate)}`, metaRightW, sizePt, {
              noBorder: true,
            }),
          ],
        }),
      ],
    });

    return {
      properties: buildDocxSectionProperties(options.orientation),
      children: [
        topHeaderTable,
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: { before: 160, after: 100 },
          children: [makeRun('PHIẾU THU BÀI', sizePt + 1, { bold: true })],
        }),
        metaTable,
        new Paragraph({ spacing: { before: 60, after: 60 }, children: [] }),
        new Table({
          width: { size: contentWidth, type: WidthType.DXA },
          layout: TableLayoutType.FIXED,
          rows: [headerRow, ...dataRows],
        }),
        new Paragraph({
          spacing: { before: 120, after: 40 },
          children: [
            makeRun(
              'Tổng số học sinh trong danh sách: ..........     Có mặt: ..........     Vắng mặt: ..........',
              sizePt
            ),
          ],
        }),
        new Paragraph({
          spacing: { before: 20, after: 40 },
          children: [
            makeRun(
              'Tổng số bài thu: .......... bài     Tổng số tờ giấy làm bài: .......... tờ',
              sizePt
            ),
          ],
        }),
        new Paragraph({
          spacing: { before: 20, after: 40 },
          children: [
            makeRun(
              'Tình trạng bài thu / các trường hợp đặc biệt: .................................................................................',
              sizePt
            ),
          ],
        }),
        new Paragraph({
          spacing: { before: 0, after: 140 },
          children: [
            makeRun(
              '.........................................................................................................................................................',
              sizePt
            ),
          ],
        }),
        buildSignatureTableDocx(
          [
            { title: 'CÁN BỘ COI THI 1', subtitle: '(Ký, ghi rõ họ tên)', name: '' },
            { title: 'CÁN BỘ COI THI 2', subtitle: '(Ký, ghi rõ họ tên)', name: '' },
          ],
          contentWidth,
          sizePt
        ),
      ],
    };
  });

  const doc = new Document({ sections });
  const blob = await Packer.toBlob(doc);
  saveAs(blob, `Phieu_thu_bai_${sanitizeFileName(exam.name)}.docx`);
}

export async function exportSubmissionSheetsExcel(
  exam: Exam,
  groups: SubmissionExportGroup[],
  options: ExportOptions
): Promise<void> {
  const wb = new ExcelJS.Workbook();
  const usedNames = new Set<string>();
  const fontSize = options.fontSize;

  groups.forEach((group, gIdx) => {
    const rawLabel = `${shortSiteCode(group.siteName)}_${group.subjectName.slice(0, 8)}_${group.room.name}`;
    const sheetName = sanitizeSheetName(rawLabel, `Phong_${gIdx + 1}`, usedNames);
    const ws = wb.addWorksheet(sheetName, {
      pageSetup: {
        paperSize: 9,
        orientation: options.orientation,
        fitToPage: true,
        fitToWidth: 1,
        fitToHeight: 0,
        margins: { left: 0.45, right: 0.45, top: 0.55, bottom: 0.55, header: 0.25, footer: 0.25 },
      },
    });

    ws.columns = [
      { width: 6 },
      { width: 14 },
      { width: 32 },
      { width: 10 },
      { width: 12 },
      { width: 16 },
      { width: 14 },
    ];

    ws.mergeCells('A1:C1');
    ws.getCell('A1').value = 'UBND XÃ BA VÌ';
    ws.getCell('A1').font = { name: 'Times New Roman', size: fontSize - 1 };
    ws.getCell('A1').alignment = { horizontal: 'center', vertical: 'middle' };

    ws.mergeCells('D1:G1');
    ws.getCell('D1').value = 'CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM';
    ws.getCell('D1').font = { name: 'Times New Roman', size: fontSize - 1, bold: true };
    ws.getCell('D1').alignment = { horizontal: 'center', vertical: 'middle' };

    ws.mergeCells('A2:C2');
    ws.getCell('A2').value = 'TRƯỜNG TH&THCS BA VÌ';
    ws.getCell('A2').font = { name: 'Times New Roman', size: fontSize - 1, bold: true };
    ws.getCell('A2').alignment = { horizontal: 'center', vertical: 'middle' };

    ws.mergeCells('D2:G2');
    ws.getCell('D2').value = 'Độc lập – Tự do – Hạnh Phúc';
    ws.getCell('D2').font = { name: 'Times New Roman', size: fontSize - 1, bold: true };
    ws.getCell('D2').alignment = { horizontal: 'center', vertical: 'middle' };

    const sorted = sortStudentsBySbd(group.students);
    const classLabel = formatClassLabel(sorted);
    const schoolLabel = formatSchoolLabel(sorted);

    ws.mergeCells('A3:C3');
    ws.getCell('A3').value = `KỲ THI: ${exam.name}`;
    ws.getCell('A3').font = { name: 'Times New Roman', size: fontSize - 1 };
    ws.getCell('A3').alignment = { horizontal: 'center', vertical: 'middle' };

    ws.mergeCells('A5:G5');
    ws.getCell('A5').value = 'PHIẾU THU BÀI';
    ws.getCell('A5').font = { name: 'Times New Roman', size: fontSize + 1, bold: true };
    ws.getCell('A5').alignment = { horizontal: 'center', vertical: 'middle' };

    ws.mergeCells('A6:E6');
    ws.getCell('A6').value = `Điểm thi: ${group.siteName}`;
    ws.getCell('A6').font = { name: 'Times New Roman', size: fontSize };
    ws.mergeCells('F6:G6');
    ws.getCell('F6').value = `Phòng thi: ${group.room.name}`;
    ws.getCell('F6').font = { name: 'Times New Roman', size: fontSize };

    ws.mergeCells('A7:C7');
    ws.getCell('A7').value = `Lớp: ${classLabel}`;
    ws.getCell('A7').font = { name: 'Times New Roman', size: fontSize };
    ws.mergeCells('D7:G7');
    ws.getCell('D7').value = `Trường: ${schoolLabel}`;
    ws.getCell('D7').font = { name: 'Times New Roman', size: fontSize };

    ws.mergeCells('A8:D8');
    ws.getCell('A8').value = `Môn thi: ${group.subjectName}`;
    ws.getCell('A8').font = { name: 'Times New Roman', size: fontSize };
    ws.mergeCells('E8:G8');
    ws.getCell('E8').value = `Ngày thi: ${formatDateVN(group.examDate)}`;
    ws.getCell('E8').font = { name: 'Times New Roman', size: fontSize };

    const headerRow = ws.getRow(10);
    headerRow.values = [
      'STT',
      'Số báo danh',
      'Họ và tên học sinh',
      'Năm sinh',
      'Số tờ/ Mã đề',
      'Ký nộp bài',
      'Ghi chú',
    ];
    headerRow.font = { name: 'Times New Roman', size: fontSize, bold: true };
    headerRow.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
    headerRow.height = 30;
    headerRow.eachCell((cell) => {
      cell.border = {
        top: { style: 'thin' },
        left: { style: 'thin' },
        bottom: { style: 'thin' },
        right: { style: 'thin' },
      };
    });

    sorted.forEach((s, idx) => {
      const row = ws.addRow([
        idx + 1,
        s.sbd || '',
        s.fullName,
        extractBirthYear(s.dob),
        '',
        '',
        '',
      ]);
      row.font = { name: 'Times New Roman', size: fontSize };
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
          horizontal: colNumber === 3 ? 'left' : 'center',
          wrapText: true,
        };
      });
    });

    let r = ws.rowCount + 2;
    ws.mergeCells(`A${r}:G${r}`);
    ws.getCell(`A${r}`).value =
      'Tổng số học sinh trong danh sách: ..........     Có mặt: ..........     Vắng mặt: ..........';
    ws.getCell(`A${r}`).font = { name: 'Times New Roman', size: fontSize };

    r += 1;
    ws.mergeCells(`A${r}:G${r}`);
    ws.getCell(`A${r}`).value =
      'Tổng số bài thu: .......... bài     Tổng số tờ giấy làm bài: .......... tờ';
    ws.getCell(`A${r}`).font = { name: 'Times New Roman', size: fontSize };

    r += 1;
    ws.mergeCells(`A${r}:G${r}`);
    ws.getCell(`A${r}`).value =
      'Tình trạng bài thu / các trường hợp đặc biệt: .................................................................................';
    ws.getCell(`A${r}`).font = { name: 'Times New Roman', size: fontSize };

    r += 1;
    ws.mergeCells(`A${r}:G${r}`);
    ws.getCell(`A${r}`).value =
      '.........................................................................................................................................................';
    ws.getCell(`A${r}`).font = { name: 'Times New Roman', size: fontSize };

    r += 2;
    ws.mergeCells(`A${r}:C${r}`);
    ws.getCell(`A${r}`).value = 'CÁN BỘ COI THI 1';
    ws.getCell(`A${r}`).font = { name: 'Times New Roman', size: fontSize - 1, bold: true };
    ws.getCell(`A${r}`).alignment = { horizontal: 'center' };

    ws.mergeCells(`D${r}:G${r}`);
    ws.getCell(`D${r}`).value = 'CÁN BỘ COI THI 2';
    ws.getCell(`D${r}`).font = { name: 'Times New Roman', size: fontSize - 1, bold: true };
    ws.getCell(`D${r}`).alignment = { horizontal: 'center' };

    const sigSub = r + 1;
    ws.mergeCells(`A${sigSub}:C${sigSub}`);
    ws.getCell(`A${sigSub}`).value = '(Ký, ghi rõ họ tên)';
    ws.getCell(`A${sigSub}`).font = { name: 'Times New Roman', size: fontSize - 1, italic: true };
    ws.getCell(`A${sigSub}`).alignment = { horizontal: 'center' };

    ws.mergeCells(`D${sigSub}:G${sigSub}`);
    ws.getCell(`D${sigSub}`).value = '(Ký, ghi rõ họ tên)';
    ws.getCell(`D${sigSub}`).font = { name: 'Times New Roman', size: fontSize - 1, italic: true };
    ws.getCell(`D${sigSub}`).alignment = { horizontal: 'center' };
  });

  const buffer = await wb.xlsx.writeBuffer();
  saveAs(
    new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }),
    `Phieu_thu_bai_${sanitizeFileName(exam.name)}.xlsx`
  );
}

export async function exportSubmissionSheetsPdf(
  exam: Exam,
  groups: SubmissionExportGroup[],
  options: ExportOptions
): Promise<void> {
  const doc = await createVietnamesePdf(options.orientation);
  const pageWidth = doc.internal.pageSize.getWidth();
  const marginX = options.orientation === 'portrait' ? 14 : 15;
  const contentW = pageWidth - marginX * 2;
  const fontSize = options.fontSize;

  groups.forEach((group, gIdx) => {
    if (gIdx > 0) doc.addPage();
    const sorted = sortStudentsBySbd(group.students);
    const classLabel = formatClassLabel(sorted);
    const schoolLabel = formatSchoolLabel(sorted);

    const leftCenterX = marginX + contentW * 0.21;
    const rightCenterX = marginX + contentW * 0.72;

    let y = 15;
    doc.setFont('LiberationSerif', 'normal');
    doc.setFontSize(fontSize - 2);
    doc.text('UBND XÃ BA VÌ', leftCenterX, y, { align: 'center' });
    doc.setFont('LiberationSerif', 'bold');
    doc.text('CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM', rightCenterX, y, { align: 'center' });

    y += 5;
    doc.text('TRƯỜNG TH&THCS BA VÌ', leftCenterX, y, { align: 'center' });
    doc.text('Độc lập – Tự do – Hạnh Phúc', rightCenterX, y, { align: 'center' });

    y += 5;
    doc.setFont('LiberationSerif', 'normal');
    doc.text(`KỲ THI: ${exam.name}`, leftCenterX, y, { align: 'center' });

    y += 8;
    doc.setFont('LiberationSerif', 'bold');
    doc.setFontSize(fontSize + 1);
    doc.text('PHIẾU THU BÀI', pageWidth / 2, y, { align: 'center' });

    y += 7;
    doc.setFont('LiberationSerif', 'normal');
    doc.setFontSize(fontSize - 1);
    doc.text(`Điểm thi: ${group.siteName}`, marginX, y);
    doc.text(`Phòng thi: ${group.room.name}`, marginX + contentW * 0.65, y);

    y += 5.5;
    doc.text(`Lớp: ${classLabel}`, marginX, y);
    doc.text(`Trường: ${schoolLabel}`, marginX + contentW * 0.34, y);

    y += 5.5;
    doc.text(`Môn thi: ${group.subjectName}`, marginX, y);
    doc.text(`Ngày thi: ${formatDateVN(group.examDate)}`, marginX + contentW * 0.65, y);

    y += 4;

    autoTable(doc, {
      startY: y,
      margin: { left: marginX, right: marginX, top: 14, bottom: 16 },
      head: [
        [
          'STT',
          'Số báo danh',
          'Họ và tên học sinh',
          'Năm sinh',
          'Số tờ/ Mã đề',
          'Ký nộp bài',
          'Ghi chú',
        ],
      ],
      body: sorted.map((s, idx) => [
        String(idx + 1),
        s.sbd || '',
        s.fullName,
        extractBirthYear(s.dob),
        '',
        '',
        '',
      ]),
      theme: 'grid',
      styles: {
        font: 'LiberationSerif',
        fontSize: fontSize - 2,
        textColor: [0, 0, 0],
        lineColor: [0, 0, 0],
        lineWidth: 0.2,
        cellPadding: { top: 1.6, bottom: 1.6, left: 1.4, right: 1.4 },
        valign: 'middle',
      },
      headStyles: {
        fillColor: [255, 255, 255],
        textColor: [0, 0, 0],
        fontStyle: 'bold',
        halign: 'center',
      },
      columnStyles: {
        0: { cellWidth: contentW * 0.06, halign: 'center' },
        1: { cellWidth: contentW * 0.12, halign: 'center' },
        2: { cellWidth: contentW * 0.34, halign: 'left' },
        3: { cellWidth: contentW * 0.10, halign: 'center' },
        4: { cellWidth: contentW * 0.11, halign: 'center' },
        5: { cellWidth: contentW * 0.15, halign: 'center' },
        6: { cellWidth: contentW * 0.12, halign: 'center' },
      },
      rowPageBreak: 'avoid',
    });

    const finalY = (doc as unknown as { lastAutoTable: { finalY: number } }).lastAutoTable.finalY;
    const pageH = doc.internal.pageSize.getHeight();
    let sy = finalY + 6;
    if (sy + 48 > pageH) {
      doc.addPage();
      sy = 18;
    }

    doc.setFont('LiberationSerif', 'normal');
    doc.setFontSize(fontSize - 1);
    doc.text(
      'Tổng số học sinh trong danh sách: ..........     Có mặt: ..........     Vắng mặt: ..........',
      marginX,
      sy
    );

    sy += 5.5;
    doc.text(
      'Tổng số bài thu: .......... bài     Tổng số tờ giấy làm bài: .......... tờ',
      marginX,
      sy
    );

    sy += 5.5;
    doc.text(
      'Tình trạng bài thu / các trường hợp đặc biệt: ...............................................................................',
      marginX,
      sy
    );

    sy += 5.5;
    doc.text(
      '.....................................................................................................................................................',
      marginX,
      sy
    );

    sy += 9;
    if (sy + 26 > pageH) {
      doc.addPage();
      sy = 18;
    }

    const c1 = marginX + contentW * 0.25;
    const c2 = marginX + contentW * 0.75;

    doc.setFont('LiberationSerif', 'bold');
    doc.setFontSize(fontSize - 1);
    doc.text('CÁN BỘ COI THI 1', c1, sy, { align: 'center' });
    doc.text('CÁN BỘ COI THI 2', c2, sy, { align: 'center' });

    doc.setFont('LiberationSerif', 'italic');
    doc.setFontSize(fontSize - 2);
    doc.text('(Ký, ghi rõ họ tên)', c1, sy + 5, { align: 'center' });
    doc.text('(Ký, ghi rõ họ tên)', c2, sy + 5, { align: 'center' });
  });

  saveAs(doc.output('blob'), `Phieu_thu_bai_${sanitizeFileName(exam.name)}.pdf`);
}

// ============================================================================
// 3. PHIẾU CHẤM BÀI (Đầu mục giống Phiếu thu bài, bảng biểu để trống)
// ============================================================================

export interface GradingExportGroup {
  subjectName: string;
  examDate: string;
  siteName: string;
  scopeLabel: string;
  students: Student[];
  sheet: GradingSheet;
}

export async function exportGradingSheetsDocx(
  exam: Exam,
  groups: GradingExportGroup[],
  options: ExportOptions
): Promise<void> {
  const sizePt = options.fontSize;
  const contentWidth = getDocxContentWidthDxa(options.orientation);
  // STT | Số phách | Điểm bằng số | Điểm bằng chữ | Ghi chú
  const weights = [0.08, 0.18, 0.16, 0.34, 0.24];
  const colWidths = weights.map((w) => Math.floor(contentWidth * w));
  colWidths[3] += contentWidth - colWidths.reduce((a, b) => a + b, 0);

  const leftHdrW = Math.floor(contentWidth * 0.42);
  const rightHdrW = contentWidth - leftHdrW;

  const metaLeftW = Math.floor(contentWidth * 0.62);
  const metaRightW = contentWidth - metaLeftW;
  const metaClassW = Math.floor(contentWidth * 0.34);
  const metaSchoolW = contentWidth - metaClassW;

  const sections = groups.map((group) => {
    const sorted = sortStudentsBySbd(group.students);
    const classLabel = formatClassLabel(sorted);
    const schoolLabel = formatSchoolLabel(sorted);

    const headerRow1 = new TableRow({
      tableHeader: true,
      cantSplit: true,
      children: [
        makeDocxCell('STT', colWidths[0], sizePt, {
          bold: true,
          align: AlignmentType.CENTER,
          rowSpan: 2,
        }),
        makeDocxCell('Số phách', colWidths[1], sizePt, {
          bold: true,
          align: AlignmentType.CENTER,
          rowSpan: 2,
        }),
        makeDocxCell('Điểm chấm', colWidths[2] + colWidths[3], sizePt, {
          bold: true,
          align: AlignmentType.CENTER,
          columnSpan: 2,
        }),
        makeDocxCell('Ghi chú', colWidths[4], sizePt, {
          bold: true,
          align: AlignmentType.CENTER,
          rowSpan: 2,
        }),
      ],
    });

    const headerRow2 = new TableRow({
      tableHeader: true,
      cantSplit: true,
      children: [
        makeDocxCell('Điểm bằng số', colWidths[2], sizePt, {
          bold: true,
          align: AlignmentType.CENTER,
        }),
        makeDocxCell('Điểm bằng chữ', colWidths[3], sizePt, {
          bold: true,
          align: AlignmentType.CENTER,
        }),
      ],
    });

    const dataRows = sorted.map((_, idx) =>
      new TableRow({
        cantSplit: true,
        children: [
          makeDocxCell(String(idx + 1), colWidths[0], sizePt, { align: AlignmentType.CENTER }),
          makeDocxCell('', colWidths[1], sizePt, { align: AlignmentType.CENTER }),
          makeDocxCell('', colWidths[2], sizePt, { align: AlignmentType.CENTER }),
          makeDocxCell('', colWidths[3], sizePt, { align: AlignmentType.LEFT }),
          makeDocxCell('', colWidths[4], sizePt, { align: AlignmentType.LEFT }),
        ],
      })
    );

    const topHeaderTable = new Table({
      width: { size: contentWidth, type: WidthType.DXA },
      layout: TableLayoutType.FIXED,
      borders: NO_BORDERS,
      rows: [
        new TableRow({
          cantSplit: true,
          children: [
            new TableCell({
              width: { size: leftHdrW, type: WidthType.DXA },
              borders: NO_BORDERS,
              children: [
                new Paragraph({
                  alignment: AlignmentType.CENTER,
                  spacing: { before: 0, after: 20 },
                  children: [makeRun('UBND XÃ BA VÌ', sizePt - 1)],
                }),
                new Paragraph({
                  alignment: AlignmentType.CENTER,
                  spacing: { before: 0, after: 20 },
                  children: [makeRun('TRƯỜNG TH&THCS BA VÌ', sizePt - 1, { bold: true })],
                }),
                new Paragraph({
                  alignment: AlignmentType.CENTER,
                  spacing: { before: 0, after: 0 },
                  children: [makeRun(`KỲ THI: ${exam.name}`, sizePt - 1)],
                }),
              ],
            }),
            new TableCell({
              width: { size: rightHdrW, type: WidthType.DXA },
              borders: NO_BORDERS,
              children: [
                new Paragraph({
                  alignment: AlignmentType.CENTER,
                  spacing: { before: 0, after: 20 },
                  children: [
                    makeRun('CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM', sizePt - 1, { bold: true }),
                  ],
                }),
                new Paragraph({
                  alignment: AlignmentType.CENTER,
                  spacing: { before: 0, after: 0 },
                  children: [makeRun('Độc lập – Tự do – Hạnh Phúc', sizePt - 1, { bold: true })],
                }),
              ],
            }),
          ],
        }),
      ],
    });

    const metaTable = new Table({
      width: { size: contentWidth, type: WidthType.DXA },
      layout: TableLayoutType.FIXED,
      borders: NO_BORDERS,
      rows: [
        new TableRow({
          children: [
            makeDocxCell(`Điểm thi: ${group.siteName}`, metaLeftW, sizePt, { noBorder: true }),
            makeDocxCell(`Phòng thi: ${group.scopeLabel}`, metaRightW, sizePt, { noBorder: true }),
          ],
        }),
        new TableRow({
          children: [
            makeDocxCell(`Lớp: ${classLabel}`, metaClassW, sizePt, { noBorder: true }),
            makeDocxCell(`Trường: ${schoolLabel}`, metaSchoolW, sizePt, { noBorder: true }),
          ],
        }),
        new TableRow({
          children: [
            makeDocxCell(`Môn thi: ${group.subjectName}`, metaLeftW, sizePt, { noBorder: true }),
            makeDocxCell(`Ngày thi: ${formatDateVN(group.examDate)}`, metaRightW, sizePt, {
              noBorder: true,
            }),
          ],
        }),
      ],
    });

    return {
      properties: buildDocxSectionProperties(options.orientation),
      children: [
        topHeaderTable,
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: { before: 160, after: 100 },
          children: [makeRun('PHIẾU CHẤM BÀI', sizePt + 1, { bold: true })],
        }),
        metaTable,
        new Paragraph({ spacing: { before: 60, after: 60 }, children: [] }),
        new Table({
          width: { size: contentWidth, type: WidthType.DXA },
          layout: TableLayoutType.FIXED,
          rows: [headerRow1, headerRow2, ...dataRows],
        }),
        new Paragraph({ spacing: { before: 120, after: 40 }, children: [] }),
        buildSignatureTableDocx(
          [
            { title: 'CÁN BỘ CHẤM THI 1', subtitle: '(Ký, ghi rõ họ tên)', name: '' },
            { title: 'CÁN BỘ CHẤM THI 2', subtitle: '(Ký, ghi rõ họ tên)', name: '' },
          ],
          contentWidth,
          sizePt
        ),
      ],
    };
  });

  const doc = new Document({ sections });
  const blob = await Packer.toBlob(doc);
  saveAs(blob, `Phieu_cham_bai_${sanitizeFileName(exam.name)}.docx`);
}

export async function exportGradingSheetsExcel(
  exam: Exam,
  groups: GradingExportGroup[],
  options: ExportOptions
): Promise<void> {
  const wb = new ExcelJS.Workbook();
  const usedNames = new Set<string>();
  const fontSize = options.fontSize;

  groups.forEach((group, gIdx) => {
    const rawLabel = `${shortSiteCode(group.siteName)}_${group.subjectName.slice(0, 8)}_${group.scopeLabel}`;
    const sheetName = sanitizeSheetName(rawLabel, `Cham_${gIdx + 1}`, usedNames);
    const ws = wb.addWorksheet(sheetName, {
      pageSetup: {
        paperSize: 9,
        orientation: options.orientation,
        fitToPage: true,
        fitToWidth: 1,
        fitToHeight: 0,
        margins: { left: 0.45, right: 0.45, top: 0.55, bottom: 0.55, header: 0.25, footer: 0.25 },
      },
    });

    ws.columns = [
      { width: 8 },
      { width: 18 },
      { width: 16 },
      { width: 32 },
      { width: 22 },
    ];

    const sorted = sortStudentsBySbd(group.students);
    const classLabel = formatClassLabel(sorted);
    const schoolLabel = formatSchoolLabel(sorted);

    ws.mergeCells('A1:B1');
    ws.getCell('A1').value = 'UBND XÃ BA VÌ';
    ws.getCell('A1').font = { name: 'Times New Roman', size: fontSize - 1 };
    ws.getCell('A1').alignment = { horizontal: 'center', vertical: 'middle' };

    ws.mergeCells('C1:E1');
    ws.getCell('C1').value = 'CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM';
    ws.getCell('C1').font = { name: 'Times New Roman', size: fontSize - 1, bold: true };
    ws.getCell('C1').alignment = { horizontal: 'center', vertical: 'middle' };

    ws.mergeCells('A2:B2');
    ws.getCell('A2').value = 'TRƯỜNG TH&THCS BA VÌ';
    ws.getCell('A2').font = { name: 'Times New Roman', size: fontSize - 1, bold: true };
    ws.getCell('A2').alignment = { horizontal: 'center', vertical: 'middle' };

    ws.mergeCells('C2:E2');
    ws.getCell('C2').value = 'Độc lập – Tự do – Hạnh Phúc';
    ws.getCell('C2').font = { name: 'Times New Roman', size: fontSize - 1, bold: true };
    ws.getCell('C2').alignment = { horizontal: 'center', vertical: 'middle' };

    ws.mergeCells('A3:B3');
    ws.getCell('A3').value = `KỲ THI: ${exam.name}`;
    ws.getCell('A3').font = { name: 'Times New Roman', size: fontSize - 1 };
    ws.getCell('A3').alignment = { horizontal: 'center', vertical: 'middle' };

    ws.mergeCells('A5:E5');
    ws.getCell('A5').value = 'PHIẾU CHẤM BÀI';
    ws.getCell('A5').font = { name: 'Times New Roman', size: fontSize + 1, bold: true };
    ws.getCell('A5').alignment = { horizontal: 'center', vertical: 'middle' };

    ws.mergeCells('A6:C6');
    ws.getCell('A6').value = `Điểm thi: ${group.siteName}`;
    ws.getCell('A6').font = { name: 'Times New Roman', size: fontSize };
    ws.mergeCells('D6:E6');
    ws.getCell('D6').value = `Phòng thi: ${group.scopeLabel}`;
    ws.getCell('D6').font = { name: 'Times New Roman', size: fontSize };

    ws.mergeCells('A7:B7');
    ws.getCell('A7').value = `Lớp: ${classLabel}`;
    ws.getCell('A7').font = { name: 'Times New Roman', size: fontSize };
    ws.mergeCells('C7:E7');
    ws.getCell('C7').value = `Trường: ${schoolLabel}`;
    ws.getCell('C7').font = { name: 'Times New Roman', size: fontSize };

    ws.mergeCells('A8:C8');
    ws.getCell('A8').value = `Môn thi: ${group.subjectName}`;
    ws.getCell('A8').font = { name: 'Times New Roman', size: fontSize };
    ws.mergeCells('D8:E8');
    ws.getCell('D8').value = `Ngày thi: ${formatDateVN(group.examDate)}`;
    ws.getCell('D8').font = { name: 'Times New Roman', size: fontSize };

    ws.getCell('A10').value = 'STT';
    ws.getCell('B10').value = 'Số phách';
    ws.getCell('C10').value = 'Điểm chấm';
    ws.getCell('E10').value = 'Ghi chú';
    ws.getCell('C11').value = 'Điểm bằng số';
    ws.getCell('D11').value = 'Điểm bằng chữ';

    ws.mergeCells('A10:A11');
    ws.mergeCells('B10:B11');
    ws.mergeCells('C10:D10');
    ws.mergeCells('E10:E11');

    for (const rowNum of [10, 11]) {
      const r = ws.getRow(rowNum);
      r.height = 22;
      for (let col = 1; col <= 5; col += 1) {
        const cell = r.getCell(col);
        cell.font = { name: 'Times New Roman', size: fontSize, bold: true };
        cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
        cell.border = {
          top: { style: 'thin' },
          left: { style: 'thin' },
          bottom: { style: 'thin' },
          right: { style: 'thin' },
        };
      }
    }

    sorted.forEach((_, idx) => {
      const row = ws.addRow([idx + 1, '', '', '', '']);
      row.font = { name: 'Times New Roman', size: fontSize };
      row.height = 22;
      row.eachCell((cell) => {
        cell.border = {
          top: { style: 'thin' },
          left: { style: 'thin' },
          bottom: { style: 'thin' },
          right: { style: 'thin' },
        };
        cell.alignment = {
          vertical: 'middle',
          horizontal: 'center',
          wrapText: true,
        };
      });
    });

    const sigRow = ws.rowCount + 2;
    ws.mergeCells(`A${sigRow}:B${sigRow}`);
    ws.getCell(`A${sigRow}`).value = 'CÁN BỘ CHẤM THI 1';
    ws.getCell(`A${sigRow}`).font = { name: 'Times New Roman', size: fontSize - 1, bold: true };
    ws.getCell(`A${sigRow}`).alignment = { horizontal: 'center' };

    ws.mergeCells(`C${sigRow}:E${sigRow}`);
    ws.getCell(`C${sigRow}`).value = 'CÁN BỘ CHẤM THI 2';
    ws.getCell(`C${sigRow}`).font = { name: 'Times New Roman', size: fontSize - 1, bold: true };
    ws.getCell(`C${sigRow}`).alignment = { horizontal: 'center' };

    const sigSub = sigRow + 1;
    ws.mergeCells(`A${sigSub}:B${sigSub}`);
    ws.getCell(`A${sigSub}`).value = '(Ký, ghi rõ họ tên)';
    ws.getCell(`A${sigSub}`).font = { name: 'Times New Roman', size: fontSize - 1, italic: true };
    ws.getCell(`A${sigSub}`).alignment = { horizontal: 'center' };

    ws.mergeCells(`C${sigSub}:E${sigSub}`);
    ws.getCell(`C${sigSub}`).value = '(Ký, ghi rõ họ tên)';
    ws.getCell(`C${sigSub}`).font = { name: 'Times New Roman', size: fontSize - 1, italic: true };
    ws.getCell(`C${sigSub}`).alignment = { horizontal: 'center' };
  });

  const buffer = await wb.xlsx.writeBuffer();
  saveAs(
    new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }),
    `Phieu_cham_bai_${sanitizeFileName(exam.name)}.xlsx`
  );
}

export async function exportGradingSheetsPdf(
  exam: Exam,
  groups: GradingExportGroup[],
  options: ExportOptions
): Promise<void> {
  const doc = await createVietnamesePdf(options.orientation);
  const pageWidth = doc.internal.pageSize.getWidth();
  const marginX = options.orientation === 'portrait' ? 14 : 15;
  const contentW = pageWidth - marginX * 2;
  const fontSize = options.fontSize;

  groups.forEach((group, gIdx) => {
    if (gIdx > 0) doc.addPage();
    const sorted = sortStudentsBySbd(group.students);
    const classLabel = formatClassLabel(sorted);
    const schoolLabel = formatSchoolLabel(sorted);

    const leftCenterX = marginX + contentW * 0.21;
    const rightCenterX = marginX + contentW * 0.72;

    let y = 15;
    doc.setFont('LiberationSerif', 'normal');
    doc.setFontSize(fontSize - 2);
    doc.text('UBND XÃ BA VÌ', leftCenterX, y, { align: 'center' });
    doc.setFont('LiberationSerif', 'bold');
    doc.text('CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM', rightCenterX, y, { align: 'center' });

    y += 5;
    doc.text('TRƯỜNG TH&THCS BA VÌ', leftCenterX, y, { align: 'center' });
    doc.text('Độc lập – Tự do – Hạnh Phúc', rightCenterX, y, { align: 'center' });

    y += 5;
    doc.setFont('LiberationSerif', 'normal');
    doc.text(`KỲ THI: ${exam.name}`, leftCenterX, y, { align: 'center' });

    y += 8;
    doc.setFont('LiberationSerif', 'bold');
    doc.setFontSize(fontSize + 1);
    doc.text('PHIẾU CHẤM BÀI', pageWidth / 2, y, { align: 'center' });

    y += 7;
    doc.setFont('LiberationSerif', 'normal');
    doc.setFontSize(fontSize - 1);
    doc.text(`Điểm thi: ${group.siteName}`, marginX, y);
    doc.text(`Phòng thi: ${group.scopeLabel}`, marginX + contentW * 0.65, y);

    y += 5.5;
    doc.text(`Lớp: ${classLabel}`, marginX, y);
    doc.text(`Trường: ${schoolLabel}`, marginX + contentW * 0.34, y);

    y += 5.5;
    doc.text(`Môn thi: ${group.subjectName}`, marginX, y);
    doc.text(`Ngày thi: ${formatDateVN(group.examDate)}`, marginX + contentW * 0.65, y);

    y += 4;

    autoTable(doc, {
      startY: y,
      margin: { left: marginX, right: marginX, top: 14, bottom: 16 },
      head: [
        [
          { content: 'STT', rowSpan: 2 },
          { content: 'Số phách', rowSpan: 2 },
          { content: 'Điểm chấm', colSpan: 2 },
          { content: 'Ghi chú', rowSpan: 2 },
        ],
        [{ content: 'Điểm bằng số' }, { content: 'Điểm bằng chữ' }],
      ],
      body: sorted.map((_, idx) => [String(idx + 1), '', '', '', '']),
      theme: 'grid',
      styles: {
        font: 'LiberationSerif',
        fontSize: fontSize - 2,
        textColor: [0, 0, 0],
        lineColor: [0, 0, 0],
        lineWidth: 0.2,
        cellPadding: { top: 2, bottom: 2, left: 1.5, right: 1.5 },
        valign: 'middle',
      },
      headStyles: {
        fillColor: [255, 255, 255],
        textColor: [0, 0, 0],
        fontStyle: 'bold',
        halign: 'center',
      },
      columnStyles: {
        0: { cellWidth: contentW * 0.08, halign: 'center' },
        1: { cellWidth: contentW * 0.18, halign: 'center' },
        2: { cellWidth: contentW * 0.16, halign: 'center' },
        3: { cellWidth: contentW * 0.34, halign: 'left' },
        4: { cellWidth: contentW * 0.24, halign: 'left' },
      },
      rowPageBreak: 'avoid',
    });

    const finalY = (doc as unknown as { lastAutoTable: { finalY: number } }).lastAutoTable.finalY;
    const pageH = doc.internal.pageSize.getHeight();
    let sy = finalY + 9;
    if (sy + 26 > pageH) {
      doc.addPage();
      sy = 18;
    }

    const c1 = marginX + contentW * 0.25;
    const c2 = marginX + contentW * 0.75;

    doc.setFont('LiberationSerif', 'bold');
    doc.setFontSize(fontSize - 1);
    doc.text('CÁN BỘ CHẤM THI 1', c1, sy, { align: 'center' });
    doc.text('CÁN BỘ CHẤM THI 2', c2, sy, { align: 'center' });

    doc.setFont('LiberationSerif', 'italic');
    doc.setFontSize(fontSize - 2);
    doc.text('(Ký, ghi rõ họ tên)', c1, sy + 5, { align: 'center' });
    doc.text('(Ký, ghi rõ họ tên)', c2, sy + 5, { align: 'center' });
  });

  saveAs(doc.output('blob'), `Phieu_cham_bai_${sanitizeFileName(exam.name)}.pdf`);
}
