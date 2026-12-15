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
  VerticalAlign,
  WidthType,
} from 'docx';
import ExcelJS from 'exceljs';
import { jsPDF } from 'jspdf';
import autoTable from 'jspdf-autotable';
import { saveAs } from './download';
import type { Exam, ExamSite, ExportFontSize } from '../types/exam';
import { formatDateVN } from './examAlgorithms';
import { ALL_SITES, normalizeExam } from './examDefaults';
import {
  CELL_BORDERS,
  makeDocxCell,
  makeRun,
  NO_BORDERS,
  PDF_FONT_FAMILY,
  registerVietnameseFonts,
  sanitizeFileName,
  sanitizeSheetName,
  shortSiteCode,
} from './exportPrimitives';

export type ExamMinutesTemplateId =
  | 'M1'
  | 'M2'
  | 'M3'
  | 'M4'
  | 'M5'
  | 'M6_M7'
  | 'M8'
  | 'M9'
  | 'M10'
  | 'M11'
  | 'M12'
  | 'M13';

export interface ExamMinutesTemplateMeta {
  id: ExamMinutesTemplateId;
  code: string;
  title: string;
  orientation: 'portrait' | 'landscape';
  hasSubject: boolean;
}

export const EXAM_MINUTES_TEMPLATES: ExamMinutesTemplateMeta[] = [
  {
    id: 'M1',
    code: 'Mẫu M1',
    title: 'Danh sách CB coi thi vắng mặt & được bổ sung',
    orientation: 'portrait',
    hasSubject: false,
  },
  {
    id: 'M2',
    code: 'Mẫu M2',
    title: 'Biên bản phân công coi thi, giám sát & cách đánh SBD',
    orientation: 'portrait',
    hasSubject: false,
  },
  {
    id: 'M3',
    code: 'Mẫu M3',
    title: 'Biên bản xác nhận niêm phong bộ đề thi (Điểm thi)',
    orientation: 'portrait',
    hasSubject: false,
  },
  {
    id: 'M4',
    code: 'Mẫu M4',
    title: 'Biên bản giao đề thi cho Cán bộ coi thi',
    orientation: 'portrait',
    hasSubject: false,
  },
  {
    id: 'M5',
    code: 'Mẫu M5',
    title: 'Biên bản thu bài thi',
    orientation: 'portrait',
    hasSubject: true,
  },
  {
    id: 'M6_M7',
    code: 'Mẫu M6 & M7',
    title: 'Biên bản vi phạm của học sinh (M6) & cán bộ làm thi (M7)',
    orientation: 'portrait',
    hasSubject: true,
  },
  {
    id: 'M8',
    code: 'Mẫu M8',
    title: 'Biên bản về sự việc bất thường xảy ra trong Phòng thi',
    orientation: 'portrait',
    hasSubject: true,
  },
  {
    id: 'M9',
    code: 'Mẫu M9',
    title: 'Biên bản xác nhận niêm phong túi đề thi (tại Phòng thi)',
    orientation: 'portrait',
    hasSubject: true,
  },
  {
    id: 'M10',
    code: 'Mẫu M10',
    title: 'Biên bản niêm phong, mở niêm phong tủ đựng đề thi, bài thi',
    orientation: 'landscape',
    hasSubject: false,
  },
  {
    id: 'M11',
    code: 'Mẫu M11',
    title: 'Biên bản trực bảo mật đề thi, bài thi',
    orientation: 'landscape',
    hasSubject: false,
  },
  {
    id: 'M12',
    code: 'Mẫu M12',
    title: 'Danh sách học sinh vi phạm bị hủy kết quả bài thi',
    orientation: 'portrait',
    hasSubject: false,
  },
  {
    id: 'M13',
    code: 'Mẫu M13',
    title: 'Danh sách học sinh vắng thi',
    orientation: 'portrait',
    hasSubject: false,
  },
];

export interface MinutesExportContext {
  examName: string;
  siteName: ExamSite | string;
  examDate: string; // YYYY-MM-DD or ''
  subjectName: string;
}

export function extractDatePartsVN(isoDate: string): {
  full: string;
  day: string;
  month: string;
  year: string;
} {
  const formatted = formatDateVN(isoDate);
  const parts = formatted.split('/');
  if (parts.length === 3) {
    return {
      full: formatted,
      day: parts[0],
      month: parts[1],
      year: parts[2],
    };
  }
  return {
    full: '............',
    day: '......',
    month: '......',
    year: '......',
  };
}

export function collectDefaultMinutesContexts(exam: Exam): MinutesExportContext[] {
  const normalized = normalizeExam(exam);
  const subjects = normalized.subjects ?? [];
  const contexts: MinutesExportContext[] = [];

  for (const sched of subjects) {
    const sites = ALL_SITES.filter((st) => sched.sites.includes(st));
    for (const site of sites) {
      contexts.push({
        examName: normalized.name,
        siteName: site,
        examDate: sched.examDate,
        subjectName: sched.subjectName,
      });
    }
  }

  if (contexts.length === 0) {
    contexts.push({
      examName: normalized.name,
      siteName: ALL_SITES[0],
      examDate: normalized.examDate,
      subjectName: normalized.subject || 'Toán',
    });
  }

  return contexts;
}

// ============================================================================
// PDF HELPERS & RENDERING (Auto-fit 1 page A4 per template, Portrait / Landscape)
// ============================================================================

function drawMinutesPdfHeader(
  doc: jsPDF,
  codeLabel: string,
  examName: string,
  siteName: string,
  startY: number,
  marginX: number,
  fontPt: number
): number {
  const pageW = doc.internal.pageSize.getWidth();
  const contentW = pageW - marginX * 2;
  const lineH = Math.max(3.8, fontPt * 0.42);

  // Top-right template code
  doc.setFont(PDF_FONT_FAMILY, 'bold');
  doc.setFontSize(fontPt);
  doc.text(codeLabel, pageW - marginX, startY, { align: 'right' });

  const y0 = startY + lineH;
  const leftMaxW = contentW * 0.42;
  const rightMaxW = contentW * 0.56;
  const leftCenterX = marginX + leftMaxW / 2;
  const rightCenterX = marginX + contentW - rightMaxW / 2;

  doc.setFont(PDF_FONT_FAMILY, 'bold');
  doc.setFontSize(fontPt);
  doc.text('UBND XÃ BA VÌ', leftCenterX, y0, { align: 'center' });

  const kyThiLines = doc.splitTextToSize(`KỲ THI: ${examName}`, leftMaxW) as string[];
  let ly = y0 + lineH;
  for (const seg of kyThiLines) {
    doc.text(seg, leftCenterX, ly, { align: 'center' });
    ly += lineH;
  }

  const diemThiLines = doc.splitTextToSize(`ĐIỂM THI: ${siteName}`, leftMaxW + 8) as string[];
  for (const seg of diemThiLines) {
    doc.text(seg, leftCenterX, ly, { align: 'center' });
    ly += lineH;
  }

  doc.setFont(PDF_FONT_FAMILY, 'bold');
  doc.text('CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM', rightCenterX, y0, { align: 'center' });
  const motto = 'Độc lập – Tự do – Hạnh phúc';
  const mottoY = y0 + lineH;
  doc.text(motto, rightCenterX, mottoY, { align: 'center' });
  const mottoW = doc.getTextWidth(motto);
  doc.setLineWidth(0.25);
  doc.line(rightCenterX - mottoW / 2, mottoY + 0.9, rightCenterX + mottoW / 2, mottoY + 0.9);

  return Math.max(ly, mottoY + lineH) + 2.5;
}

function drawFourSignaturesPdf(
  doc: jsPDF,
  cols: { title: string; subtitle: string }[],
  y: number,
  marginX: number,
  fontPt: number
): void {
  const pageW = doc.internal.pageSize.getWidth();
  const contentW = pageW - marginX * 2;
  const colW = contentW / cols.length;
  const lineH = Math.max(3.8, fontPt * 0.4);

  cols.forEach((col, i) => {
    const cx = marginX + colW * i + colW / 2;
    doc.setFont(PDF_FONT_FAMILY, 'bold');
    doc.setFontSize(fontPt);
    const titleLines = doc.splitTextToSize(col.title, colW - 2) as string[];
    let ty = y;
    for (const seg of titleLines) {
      doc.text(seg, cx, ty, { align: 'center' });
      ty += lineH;
    }
    doc.setFont(PDF_FONT_FAMILY, 'italic');
    doc.setFontSize(Math.max(8, fontPt - 0.5));
    const subLines = doc.splitTextToSize(col.subtitle, colW - 2) as string[];
    for (const seg of subLines) {
      doc.text(seg, cx, ty, { align: 'center' });
      ty += lineH;
    }
  });
}

function renderSingleMinutePdf(
  doc: jsPDF,
  tplId: ExamMinutesTemplateId,
  ctx: MinutesExportContext,
  fontSize: ExportFontSize
): void {
  const pageW = doc.internal.pageSize.getWidth();
  const pageH = doc.internal.pageSize.getHeight();
  const dp = extractDatePartsVN(ctx.examDate);
  const subjectText = ctx.subjectName || '........................';
  const basePt = fontSize === 14 ? 11.5 : 10.8;

  if (tplId === 'M1') {
    const marginX = 14;
    const contentW = pageW - marginX * 2;
    let y = drawMinutesPdfHeader(doc, 'Mẫu M1', ctx.examName, ctx.siteName, 11, marginX, basePt);

    doc.setFont(PDF_FONT_FAMILY, 'bold');
    doc.setFontSize(basePt);
    doc.text(`Buổi thi thứ: ............. ngày thi: ${dp.full}`, pageW / 2, y, { align: 'center' });
    y += 6.5;

    doc.text('DANH SÁCH CÁN BỘ COI THI VẮNG MẶT', pageW / 2, y, { align: 'center' });
    y += 2.5;

    autoTable(doc, {
      startY: y,
      margin: { left: marginX, right: marginX, bottom: 8 },
      head: [['TT', 'Họ và tên', 'Đơn vị công tác', 'Lý do vắng']],
      body: Array.from({ length: 10 }, (_, i) => [`${i + 1}.`, '', '', '']),
      theme: 'grid',
      styles: {
        font: PDF_FONT_FAMILY,
        fontSize: 9.5,
        textColor: [0, 0, 0],
        lineColor: [0, 0, 0],
        lineWidth: 0.2,
        cellPadding: { top: 1.6, bottom: 1.6, left: 2, right: 2 },
        valign: 'middle',
      },
      headStyles: { fillColor: [255, 255, 255], textColor: [0, 0, 0], fontStyle: 'bold', halign: 'center' },
      columnStyles: {
        0: { cellWidth: contentW * 0.08, halign: 'center' },
        1: { cellWidth: contentW * 0.3, halign: 'left' },
        2: { cellWidth: contentW * 0.31, halign: 'left' },
        3: { cellWidth: contentW * 0.31, halign: 'left' },
      },
    });

    y = (doc as unknown as { lastAutoTable: { finalY: number } }).lastAutoTable.finalY + 7;
    doc.setFont(PDF_FONT_FAMILY, 'bold');
    doc.setFontSize(basePt);
    doc.text('DANH SÁCH CÁN BỘ COI THI ĐƯỢC BỔ SUNG', pageW / 2, y, { align: 'center' });
    y += 2.5;

    autoTable(doc, {
      startY: y,
      margin: { left: marginX, right: marginX, bottom: 12 },
      head: [['TT', 'Họ và tên', 'Đơn vị công tác', 'Ghi chú']],
      body: Array.from({ length: 10 }, (_, i) => [`${i + 1}.`, '', '', '']),
      theme: 'grid',
      styles: {
        font: PDF_FONT_FAMILY,
        fontSize: 9.5,
        textColor: [0, 0, 0],
        lineColor: [0, 0, 0],
        lineWidth: 0.2,
        cellPadding: { top: 1.6, bottom: 1.6, left: 2, right: 2 },
        valign: 'middle',
      },
      headStyles: { fillColor: [255, 255, 255], textColor: [0, 0, 0], fontStyle: 'bold', halign: 'center' },
      columnStyles: {
        0: { cellWidth: contentW * 0.08, halign: 'center' },
        1: { cellWidth: contentW * 0.3, halign: 'left' },
        2: { cellWidth: contentW * 0.31, halign: 'left' },
        3: { cellWidth: contentW * 0.31, halign: 'left' },
      },
    });

    y = (doc as unknown as { lastAutoTable: { finalY: number } }).lastAutoTable.finalY + 5;
    doc.setFont(PDF_FONT_FAMILY, 'bold');
    doc.setFontSize(9.5);
    const labelPrefix = 'Ghi chú: ';
    doc.text(labelPrefix, marginX, y);
    const wPrefix = doc.getTextWidth(labelPrefix);
    doc.setFont(PDF_FONT_FAMILY, 'italic');
    doc.text('chỉ ghi những biến động về Cán bộ Coi thi so với buổi thi trước', marginX + wPrefix, y);
    return;
  }

  if (tplId === 'M2') {
    const marginX = 14;
    const contentW = pageW - marginX * 2;
    let y = drawMinutesPdfHeader(doc, 'Mẫu M2', ctx.examName, ctx.siteName, 11, marginX, basePt);

    doc.setFont(PDF_FONT_FAMILY, 'bold');
    doc.setFontSize(basePt + 0.5);
    doc.text('BIÊN BẢN PHÂN CÔNG COI THI, GIÁM SÁT', pageW / 2, y + 1, { align: 'center' });
    doc.text('VÀ CÁCH ĐÁNH SỐ BÁO DANH TRONG PHÒNG THI', pageW / 2, y + 6, { align: 'center' });
    y += 12;

    doc.setFontSize(basePt);
    doc.text(`Buổi thi thứ: ............. ngày thi: ${dp.full}`, pageW / 2, y, { align: 'center' });
    y += 6;

    doc.setFont(PDF_FONT_FAMILY, 'normal');
    doc.text('1. Cách đánh số báo danh: Cách ......', marginX + 2, y);
    y += 5.5;
    doc.text('2. Coi thi, Giám sát:', marginX + 2, y);
    y += 3;

    autoTable(doc, {
      startY: y,
      margin: { left: marginX, right: marginX, bottom: 22 },
      head: [['TT', 'Phòng thi số', 'Họ tên Cán bộ Coi thi 1', 'Họ tên Cán bộ Coi thi 2', 'Họ tên Giám sát']],
      body: Array.from({ length: 20 }, (_, i) => [String(i + 1), '', '', '', '']),
      theme: 'grid',
      styles: {
        font: PDF_FONT_FAMILY,
        fontSize: 9.2,
        textColor: [0, 0, 0],
        lineColor: [0, 0, 0],
        lineWidth: 0.2,
        cellPadding: { top: 1.2, bottom: 1.2, left: 1.5, right: 1.5 },
        valign: 'middle',
      },
      headStyles: { fillColor: [255, 255, 255], textColor: [0, 0, 0], fontStyle: 'bold', halign: 'center' },
      columnStyles: {
        0: { cellWidth: contentW * 0.07, halign: 'center' },
        1: { cellWidth: contentW * 0.12, halign: 'center' },
        2: { cellWidth: contentW * 0.28, halign: 'left' },
        3: { cellWidth: contentW * 0.28, halign: 'left' },
        4: { cellWidth: contentW * 0.25, halign: 'left' },
      },
    });

    y = (doc as unknown as { lastAutoTable: { finalY: number } }).lastAutoTable.finalY + 6;
    const signX = pageW - marginX - 35;
    doc.setFont(PDF_FONT_FAMILY, 'bold');
    doc.setFontSize(basePt);
    doc.text('TRƯỞNG ĐIỂM THI', signX, y, { align: 'center' });
    doc.setFont(PDF_FONT_FAMILY, 'italic');
    doc.text('(Họ tên và chữ ký)', signX, y + 4.5, { align: 'center' });
    return;
  }

  if (tplId === 'M3') {
    const marginX = 16;
    const contentW = pageW - marginX * 2;
    let y = drawMinutesPdfHeader(doc, 'Mẫu M3', ctx.examName, ctx.siteName, 12, marginX, basePt);

    doc.setFont(PDF_FONT_FAMILY, 'bold');
    doc.setFontSize(basePt + 0.5);
    doc.text('BIÊN BẢN XÁC NHẬN NIÊM PHONG BỘ ĐỀ THI', pageW / 2, y + 3, { align: 'center' });
    y += 9;

    doc.setFontSize(basePt);
    doc.text(`Buổi thi thứ: ............. ngày thi: ${dp.full}`, pageW / 2, y, { align: 'center' });
    y += 8;

    doc.setFont(PDF_FONT_FAMILY, 'normal');
    const dots = '................................................................................................';
    const lines = [
      `Hồi: ...... giờ ...... ngày ${dp.day} tháng ${dp.month} năm ${dp.year}; tại phòng làm việc chung của Điểm thi.`,
      `1. Họ và tên Cán bộ Coi thi: ....................................................................................`,
      `    Đơn vị công tác: ${dots}`,
      `2. Họ và tên Cán bộ Coi thi: ....................................................................................`,
      `    Đơn vị công tác: ${dots}`,
      `3. Họ và tên giám sát THI: ......................................................................................`,
      `    Đơn vị công tác: ${dots}`,
    ];
    for (const line of lines) {
      const wrapped = doc.splitTextToSize(line, contentW) as string[];
      for (const seg of wrapped) {
        doc.text(seg, marginX, y);
        y += 7;
      }
    }

    doc.setFont(PDF_FONT_FAMILY, 'bold');
    doc.text('Xác nhận tình trạng niêm phong Gói đựng đề thi:', marginX, y);
    y += 7;
    doc.setFont(PDF_FONT_FAMILY, 'normal');
    for (let i = 0; i < 3; i += 1) {
      doc.text('.......................................................................................................................................', marginX, y);
      y += 7;
    }

    y += 2;
    doc.text('Họ tên, chữ ký của các thành viên chứng kiến:', marginX, y);
    y += 7;
    for (let i = 0; i < 3; i += 1) {
      doc.text('.......................................................................................................................................', marginX, y);
      y += 7;
    }

    y += 4;
    const signX = pageW - marginX - 36;
    doc.setFont(PDF_FONT_FAMILY, 'italic');
    doc.text(`Hà Nội, ngày ${dp.day} tháng ${dp.month} năm ${dp.year}`, signX, y, { align: 'center' });
    doc.setFont(PDF_FONT_FAMILY, 'bold');
    doc.text('TRƯỞNG ĐIỂM THI', signX, y + 5, { align: 'center' });
    doc.setFont(PDF_FONT_FAMILY, 'italic');
    doc.text('(Họ tên và chữ ký)', signX, y + 10, { align: 'center' });
    return;
  }

  if (tplId === 'M4') {
    const marginX = 14;
    const contentW = pageW - marginX * 2;
    let y = drawMinutesPdfHeader(doc, 'Mẫu M4', ctx.examName, ctx.siteName, 11, marginX, basePt);

    doc.setFont(PDF_FONT_FAMILY, 'bold');
    doc.setFontSize(basePt + 0.5);
    doc.text('BIÊN BẢN', pageW / 2, y + 1, { align: 'center' });
    doc.text('GIAO ĐỀ THI CHO CÁN BỘ COI THI', pageW / 2, y + 6, { align: 'center' });
    y += 11.5;

    doc.setFontSize(basePt);
    doc.text(`Buổi thi thứ: ............. ngày thi: ${dp.full}`, pageW / 2, y, { align: 'center' });
    y += 6.5;

    doc.setFont(PDF_FONT_FAMILY, 'normal');
    doc.setFontSize(9.8);
    doc.text(
      'Họ tên người giao: ......................................... Chức vụ: ...................... Chữ ký: ................',
      marginX,
      y
    );
    y += 5.5;
    doc.text('Đã tiến hành giao đề thi cho các Cán bộ Coi thi ', marginX, y);
    const wIntro = doc.getTextWidth('Đã tiến hành giao đề thi cho các Cán bộ Coi thi ');
    doc.setFont(PDF_FONT_FAMILY, 'italic');
    doc.text('(Cán bộ Coi thi ghi tình trạng niêm phong túi đề thi)', marginX + wIntro, y);
    y += 4;

    autoTable(doc, {
      startY: y,
      margin: { left: marginX, right: marginX, bottom: 14 },
      head: [['TT', 'Phòng THI số', 'Họ tên người nhận', 'Số túi đề', 'Tình trạng niêm phong', 'Ký nhận']],
      body: Array.from({ length: 20 }, (_, i) => [String(i + 1), '', '', '', '', '']),
      theme: 'grid',
      styles: {
        font: PDF_FONT_FAMILY,
        fontSize: 9.2,
        textColor: [0, 0, 0],
        lineColor: [0, 0, 0],
        lineWidth: 0.2,
        cellPadding: { top: 1.25, bottom: 1.25, left: 1.5, right: 1.5 },
        valign: 'middle',
      },
      headStyles: { fillColor: [255, 255, 255], textColor: [0, 0, 0], fontStyle: 'bold', halign: 'center' },
      columnStyles: {
        0: { cellWidth: contentW * 0.06, halign: 'center' },
        1: { cellWidth: contentW * 0.11, halign: 'center' },
        2: { cellWidth: contentW * 0.31, halign: 'left' },
        3: { cellWidth: contentW * 0.11, halign: 'center' },
        4: { cellWidth: contentW * 0.24, halign: 'left' },
        5: { cellWidth: contentW * 0.17, halign: 'center' },
      },
    });

    y = (doc as unknown as { lastAutoTable: { finalY: number } }).lastAutoTable.finalY + 6;
    doc.setFont(PDF_FONT_FAMILY, 'normal');
    doc.setFontSize(9.8);
    doc.text(
      'Các hiện tượng đặc biệt (nếu có): ...............................................................................................',
      marginX,
      y
    );
    return;
  }

  if (tplId === 'M5') {
    const marginX = 14;
    const contentW = pageW - marginX * 2;
    let y = drawMinutesPdfHeader(doc, 'Mẫu M5', ctx.examName, ctx.siteName, 11, marginX, basePt);

    doc.setFont(PDF_FONT_FAMILY, 'bold');
    doc.setFontSize(basePt + 0.5);
    doc.text('BIÊN BẢN THU BÀI THI', pageW / 2, y + 1, { align: 'center' });
    y += 6.5;

    doc.setFontSize(basePt);
    doc.text(`Buổi thi thứ: ............. ngày thi: ${dp.full}     Môn thi: ${subjectText}`, pageW / 2, y, {
      align: 'center',
    });
    y += 6.5;

    doc.setFont(PDF_FONT_FAMILY, 'normal');
    doc.setFontSize(9.8);
    doc.text(
      'Họ và tên người nhận bài thi: ................................................................................................',
      marginX,
      y
    );
    y += 5.5;
    doc.text(
      'Chức vụ Điểm thi: .......................................... Chữ ký: ..................................................',
      marginX,
      y
    );
    y += 4;

    const bodyRows: ({ content: string; rowSpan?: number } | string)[][] = [];
    for (let i = 0; i < 11; i += 1) {
      bodyRows.push([
        { content: '', rowSpan: 2 },
        { content: '', rowSpan: 2 },
        { content: '', rowSpan: 2 },
        { content: '', rowSpan: 2 },
        'Cán bộ Coi thi 1:',
        '',
      ]);
      bodyRows.push(['Cán bộ Coi thi 2:', '']);
    }

    autoTable(doc, {
      startY: y,
      margin: { left: marginX, right: marginX, bottom: 10 },
      head: [['Phòng thi', 'Số đề thi thừa', 'Số bài THI', 'Số tờ giấy THI', 'Họ tên người nộp bài', 'Ký nộp']],
      body: bodyRows,
      theme: 'grid',
      styles: {
        font: PDF_FONT_FAMILY,
        fontSize: 9.2,
        textColor: [0, 0, 0],
        lineColor: [0, 0, 0],
        lineWidth: 0.2,
        cellPadding: { top: 1.25, bottom: 1.25, left: 1.5, right: 1.5 },
        valign: 'middle',
      },
      headStyles: { fillColor: [255, 255, 255], textColor: [0, 0, 0], fontStyle: 'bold', halign: 'center' },
      columnStyles: {
        0: { cellWidth: contentW * 0.1, halign: 'center' },
        1: { cellWidth: contentW * 0.1, halign: 'center' },
        2: { cellWidth: contentW * 0.1, halign: 'center' },
        3: { cellWidth: contentW * 0.1, halign: 'center' },
        4: { cellWidth: contentW * 0.42, halign: 'left' },
        5: { cellWidth: contentW * 0.18, halign: 'center' },
      },
    });
    return;
  }

  if (tplId === 'M6_M7') {
    const marginX = 14;
    // Top half: Mẫu M6
    let y = drawMinutesPdfHeader(doc, 'Mẫu M6', ctx.examName, ctx.siteName, 10, marginX, 9.8);
    doc.setFont(PDF_FONT_FAMILY, 'bold');
    doc.setFontSize(10.5);
    doc.text('BIÊN BẢN', pageW / 2, y, { align: 'center' });
    doc.text('Vi phạm của học sinh', pageW / 2, y + 4.5, { align: 'center' });
    y += 10;

    doc.setFont(PDF_FONT_FAMILY, 'normal');
    doc.setFontSize(9.8);
    const m6Lines = [
      `Hồi ...... giờ ...... ngày ${dp.full}, trong giờ thi môn: ${subjectText}`,
      'Họ và tên học sinh vi phạm: ..........................................................................................................',
      'Số báo danh: ......................................................., tại Phòng thi số: ...........................................',
      'Hiện tượng: ....................................................................................................................................',
      '.......................................................................................................................................................',
      'Tài liệu thu được: .........................................................................................................................',
      'Biện pháp đã giải quyết: ................................................................................................................',
      'Đề nghị hình thức kỷ luật: ...........................................................................................................',
    ];
    for (const line of m6Lines) {
      doc.text(line, marginX, y);
      y += 5.4;
    }

    y += 1.5;
    drawFourSignaturesPdf(
      doc,
      [
        { title: 'Học sinh vi phạm', subtitle: '(họ tên, chữ ký)' },
        { title: 'Cán bộ Coi thi 1', subtitle: '(họ tên, chữ ký)' },
        { title: 'Cán bộ Coi thi 2', subtitle: '(họ tên, chữ ký)' },
        { title: 'Giám sát Coi thi', subtitle: '(họ tên, chữ ký)' },
      ],
      y,
      marginX,
      9.4
    );

    // Middle divider
    const divY = Math.max(y + 20, pageH * 0.5);
    doc.setLineWidth(0.35);
    doc.line(marginX, divY, pageW - marginX, divY);

    // Bottom half: Mẫu M7
    let y2 = drawMinutesPdfHeader(doc, 'Mẫu M7', ctx.examName, ctx.siteName, divY + 5, marginX, 9.8);
    doc.setFont(PDF_FONT_FAMILY, 'bold');
    doc.setFontSize(10.5);
    doc.text('BIÊN BẢN', pageW / 2, y2, { align: 'center' });
    doc.text('Vi phạm của cán bộ làm thi', pageW / 2, y2 + 4.5, { align: 'center' });
    y2 += 10;

    doc.setFont(PDF_FONT_FAMILY, 'normal');
    doc.setFontSize(9.8);
    const m7Lines = [
      `Hồi ...... giờ ...... ngày ${dp.full}, trong giờ thi môn: ${subjectText}`,
      'Họ và tên người vi phạm quy chế thi: ..........................................................................................',
      'Chức vụ, nơi công tác: ...................................................., Chức vụ trong Điểm thi: ......................',
      'Hiện tượng vi phạm: .....................................................................................................................',
      'Biện pháp đã giải quyết: ................................................................................................................',
      'Đề nghị hình thức kỷ luật: ...........................................................................................................',
    ];
    for (const line of m7Lines) {
      doc.text(line, marginX, y2);
      y2 += 5.8;
    }

    y2 += 2;
    drawFourSignaturesPdf(
      doc,
      [
        { title: 'Người vi phạm', subtitle: '(họ tên, chữ ký)' },
        { title: 'Người chứng kiến', subtitle: '(họ tên, chữ ký)' },
        { title: 'Giám sát thi', subtitle: '(họ tên, chữ ký)' },
        { title: 'Trưởng điểm thi', subtitle: '(họ tên, ký và đóng dấu)' },
      ],
      y2,
      marginX,
      9.4
    );
    return;
  }

  if (tplId === 'M8') {
    const marginX = 16;
    let y = drawMinutesPdfHeader(doc, 'Mẫu M8', ctx.examName, ctx.siteName, 12, marginX, basePt);

    doc.setFont(PDF_FONT_FAMILY, 'bold');
    doc.setFontSize(basePt + 0.5);
    doc.text('BIÊN BẢN', pageW / 2, y + 2, { align: 'center' });
    doc.text('Về sự việc bất thường xảy ra trong Phòng thi', pageW / 2, y + 7.5, { align: 'center' });
    y += 15;

    doc.setFont(PDF_FONT_FAMILY, 'normal');
    doc.setFontSize(basePt);
    doc.text(`Hồi ............ giờ ........... phút ngày ${dp.day} tháng ${dp.month} năm ${dp.year}.`, marginX, y);
    y += 7;
    doc.text(`Trong giờ THI môn: ${subjectText}          Phòng thi số: ..................`, marginX, y);
    y += 7;
    doc.text('đã xảy ra sự việc như sau: ......................................................................................................', marginX, y);
    y += 6.8;
    const dotFull = '.......................................................................................................................................';
    for (let i = 0; i < 7; i += 1) {
      doc.text(dotFull, marginX, y);
      y += 6.8;
    }

    y += 1;
    doc.text('Biện pháp đã giải quyết: ..........................................................................................................', marginX, y);
    y += 6.8;
    for (let i = 0; i < 10; i += 1) {
      doc.text(dotFull, marginX, y);
      y += 6.8;
    }

    y += 4;
    drawFourSignaturesPdf(
      doc,
      [
        { title: 'Cán bộ Coi thi số 1', subtitle: '(họ tên, chữ ký)' },
        { title: 'Cán bộ Coi thi số 2', subtitle: '(họ tên, chữ ký)' },
        { title: 'Giám sát Phòng thi', subtitle: '(họ tên, chữ ký)' },
        { title: 'Trưởng Điểm thi', subtitle: '(họ tên, chữ ký)' },
      ],
      y,
      marginX,
      10
    );
    return;
  }

  if (tplId === 'M9') {
    const marginX = 16;
    let y = drawMinutesPdfHeader(doc, 'Mẫu M9', ctx.examName, ctx.siteName, 12, marginX, basePt);

    doc.setFont(PDF_FONT_FAMILY, 'bold');
    doc.setFontSize(basePt + 0.5);
    doc.text('BIÊN BẢN XÁC NHẬN', pageW / 2, y + 3, { align: 'center' });
    doc.text('NIÊM PHONG TÚI ĐỀ THI', pageW / 2, y + 8.5, { align: 'center' });
    doc.setFont(PDF_FONT_FAMILY, 'italic');
    doc.setFontSize(basePt);
    doc.text('(dùng tại Phòng thi)', pageW / 2, y + 13.5, { align: 'center' });
    y += 20;

    doc.setFont(PDF_FONT_FAMILY, 'bold');
    doc.text(`Buổi thi thứ: ............. ngày thi: ${dp.full}`, pageW / 2, y, { align: 'center' });
    y += 8;

    const metaX = marginX + 26;
    doc.text(`Môn thi: ${subjectText}`, metaX, y);
    y += 7;
    doc.text('Phòng thi số: .....................................................', metaX, y);
    y += 8;

    doc.setFont(PDF_FONT_FAMILY, 'normal');
    doc.text(`Hồi: ......... giờ ...... ngày ${dp.day} tháng ${dp.month} năm ${dp.year};`, marginX, y);
    y += 7.5;

    doc.setFont(PDF_FONT_FAMILY, 'bold');
    doc.text('Xác nhận tình trạng niêm phong túi đề thi:', marginX, y);
    y += 7;
    doc.setFont(PDF_FONT_FAMILY, 'normal');
    const dotFull = '.......................................................................................................................................';
    for (let i = 0; i < 3; i += 1) {
      doc.text(dotFull, marginX, y);
      y += 7;
    }

    y += 2;
    doc.setFont(PDF_FONT_FAMILY, 'bold');
    doc.text('Họ tên, chữ ký của các học sinh chứng kiến:', marginX, y);
    y += 7.5;
    doc.setFont(PDF_FONT_FAMILY, 'normal');
    doc.text('1. Họ và tên học sinh thứ nhất: ..........................................................................................', marginX, y);
    y += 7.5;
    doc.text('Số báo danh: ..................................... chữ ký: ....................................................................', marginX, y);
    y += 8;
    doc.text('2. Họ và tên học sinh thứ hai: ............................................................................................', marginX, y);
    y += 7.5;
    doc.text('Số báo danh: ..................................... chữ ký: ....................................................................', marginX, y);
    y += 12;

    drawFourSignaturesPdf(
      doc,
      [
        { title: 'CÁN BỘ COI THI SỐ 1', subtitle: '(Họ tên và chữ ký)' },
        { title: 'CÁN BỘ COI THI SỐ 2', subtitle: '(Họ tên và chữ ký)' },
      ],
      y,
      marginX,
      basePt
    );
    return;
  }

  if (tplId === 'M10') {
    const marginX = 14;
    const contentW = pageW - marginX * 2;
    let y = drawMinutesPdfHeader(doc, 'Mẫu M10', ctx.examName, ctx.siteName, 10, marginX, basePt);

    const rightCenterX = marginX + contentW * 0.72;
    doc.setFont(PDF_FONT_FAMILY, 'normal');
    doc.setFontSize(basePt);
    doc.text('BIÊN BẢN NIÊM PHONG, MỞ NIÊM PHONG', rightCenterX, y - 1, { align: 'center' });
    doc.text('TỦ ĐỰNG ĐỀ THI, BÀI THI', rightCenterX, y + 4, { align: 'center' });
    y += 8;

    const noteText =
      'Sau khi mở niêm phong tủ đã tiến hành niêm phong lại vào hồi ............... cùng ngày.';

    autoTable(doc, {
      startY: y,
      margin: { left: marginX, right: marginX, bottom: 18 },
      head: [
        [
          'Ngày tháng',
          'Giờ',
          'Hiện trạng trước khi mở niêm phong',
          'Lý do mở niêm phong',
          'Họ tên, chữ ký người chứng kiến',
          'Ghi chú',
        ],
      ],
      body: Array.from({ length: 6 }, () => ['', '', '', '', '', noteText]),
      theme: 'grid',
      styles: {
        font: PDF_FONT_FAMILY,
        fontSize: 9.2,
        textColor: [0, 0, 0],
        lineColor: [0, 0, 0],
        lineWidth: 0.2,
        cellPadding: { top: 2.2, bottom: 2.2, left: 2, right: 2 },
        valign: 'middle',
      },
      headStyles: { fillColor: [255, 255, 255], textColor: [0, 0, 0], fontStyle: 'bold', halign: 'center' },
      columnStyles: {
        0: { cellWidth: contentW * 0.08, halign: 'center' },
        1: { cellWidth: contentW * 0.07, halign: 'center' },
        2: { cellWidth: contentW * 0.16, halign: 'left' },
        3: { cellWidth: contentW * 0.24, halign: 'left' },
        4: { cellWidth: contentW * 0.21, halign: 'left' },
        5: { cellWidth: contentW * 0.24, halign: 'left' },
      },
      rowPageBreak: 'avoid',
    });

    y = (doc as unknown as { lastAutoTable: { finalY: number } }).lastAutoTable.finalY + 6;
    const signX = pageW - marginX - 42;
    doc.setFont(PDF_FONT_FAMILY, 'bold');
    doc.setFontSize(basePt);
    doc.text('TRƯỞNG ĐIỂM THI', signX, y, { align: 'center' });
    doc.setFont(PDF_FONT_FAMILY, 'italic');
    doc.text('(Ký và ghi rõ họ tên)', signX, y + 4.5, { align: 'center' });
    return;
  }

  if (tplId === 'M11') {
    const marginX = 14;
    const contentW = pageW - marginX * 2;
    let y = drawMinutesPdfHeader(doc, 'Mẫu M11', ctx.examName, ctx.siteName, 10, marginX, basePt);

    const rightCenterX = marginX + contentW * 0.72;
    doc.setFont(PDF_FONT_FAMILY, 'normal');
    doc.setFontSize(basePt);
    doc.text('BIÊN BẢN TRỰC', rightCenterX, y - 1, { align: 'center' });
    doc.text('BẢO MẬT ĐỀ THI, BÀI THI', rightCenterX, y + 4, { align: 'center' });
    y += 8;

    autoTable(doc, {
      startY: y,
      margin: { left: marginX, right: marginX, bottom: 20 },
      head: [
        [
          'Ngày',
          'Từ (h) - đến (h)',
          'Họ tên người trực',
          'Tình hình trong thời gian trực',
          'Ký bàn giao',
          'Họ tên, chữ ký người nhận ca trực',
        ],
      ],
      body: Array.from({ length: 12 }, () => ['', '......h.... - ......h....', '', '', '', '']),
      theme: 'grid',
      styles: {
        font: PDF_FONT_FAMILY,
        fontSize: 9.2,
        textColor: [0, 0, 0],
        lineColor: [0, 0, 0],
        lineWidth: 0.2,
        cellPadding: { top: 1.6, bottom: 1.6, left: 2, right: 2 },
        valign: 'middle',
      },
      headStyles: { fillColor: [255, 255, 255], textColor: [0, 0, 0], fontStyle: 'bold', halign: 'center' },
      columnStyles: {
        0: { cellWidth: contentW * 0.08, halign: 'center' },
        1: { cellWidth: contentW * 0.14, halign: 'center' },
        2: { cellWidth: contentW * 0.18, halign: 'left' },
        3: { cellWidth: contentW * 0.3, halign: 'left' },
        4: { cellWidth: contentW * 0.11, halign: 'center' },
        5: { cellWidth: contentW * 0.19, halign: 'left' },
      },
      rowPageBreak: 'avoid',
    });

    y = (doc as unknown as { lastAutoTable: { finalY: number } }).lastAutoTable.finalY + 7;
    const signX = pageW - marginX - 42;
    doc.setFont(PDF_FONT_FAMILY, 'bold');
    doc.setFontSize(basePt);
    doc.text('TRƯỞNG ĐIỂM THI', signX, y, { align: 'center' });
    doc.setFont(PDF_FONT_FAMILY, 'italic');
    doc.text('(ký và ghi rõ họ tên)', signX, y + 4.5, { align: 'center' });
    return;
  }

  if (tplId === 'M12') {
    const marginX = 16;
    const contentW = pageW - marginX * 2;
    let y = drawMinutesPdfHeader(doc, 'Mẫu M12', ctx.examName, ctx.siteName, 12, marginX, basePt);

    doc.setFont(PDF_FONT_FAMILY, 'bold');
    doc.setFontSize(basePt + 0.5);
    doc.text('DANH SÁCH HỌC SINH VI PHẠM', pageW / 2, y + 4, { align: 'center' });
    doc.text('BỊ HUỶ KẾT QUẢ BÀI THI', pageW / 2, y + 9.5, { align: 'center' });
    y += 16;

    doc.setFontSize(basePt);
    doc.text(`Buổi thi thứ: ............. ngày thi: ${dp.full}`, pageW / 2, y, { align: 'center' });
    y += 6;

    autoTable(doc, {
      startY: y,
      margin: { left: marginX, right: marginX, bottom: 25 },
      head: [['TT', 'Phòng thi', 'SBD', 'Họ và tên', 'Ngày sinh', 'Ghi chú']],
      body: Array.from({ length: 5 }, (_, i) => [String(i + 1), '', '', '', '', '']),
      theme: 'grid',
      styles: {
        font: PDF_FONT_FAMILY,
        fontSize: 10,
        textColor: [0, 0, 0],
        lineColor: [0, 0, 0],
        lineWidth: 0.2,
        cellPadding: { top: 2.3, bottom: 2.3, left: 2, right: 2 },
        valign: 'middle',
      },
      headStyles: { fillColor: [255, 255, 255], textColor: [0, 0, 0], fontStyle: 'bold', halign: 'center' },
      columnStyles: {
        0: { cellWidth: contentW * 0.07, halign: 'center' },
        1: { cellWidth: contentW * 0.12, halign: 'center' },
        2: { cellWidth: contentW * 0.13, halign: 'center' },
        3: { cellWidth: contentW * 0.3, halign: 'left' },
        4: { cellWidth: contentW * 0.16, halign: 'center' },
        5: { cellWidth: contentW * 0.22, halign: 'left' },
      },
    });

    y = (doc as unknown as { lastAutoTable: { finalY: number } }).lastAutoTable.finalY + 7;
    doc.setFont(PDF_FONT_FAMILY, 'normal');
    doc.setFontSize(basePt);
    doc.text('Danh sách này có .............. học sinh.', marginX + 10, y);

    y += 10;
    drawFourSignaturesPdf(
      doc,
      [
        { title: 'THƯ KÝ ĐIỂM THI', subtitle: '(Ký và ghi rõ họ tên)' },
        { title: 'TRƯỞNG ĐIỂM THI', subtitle: '(Ký và ghi rõ họ tên)' },
      ],
      y,
      marginX,
      basePt
    );
    return;
  }

  // M13
  const marginX = 16;
  const contentW = pageW - marginX * 2;
  let y = drawMinutesPdfHeader(doc, 'Mẫu M13', ctx.examName, ctx.siteName, 12, marginX, basePt);

  doc.setFont(PDF_FONT_FAMILY, 'bold');
  doc.setFontSize(basePt + 0.5);
  doc.text('DANH SÁCH HỌC SINH VẮNG THI', pageW / 2, y + 4, { align: 'center' });
  y += 10.5;

  doc.setFontSize(basePt);
  doc.text(`Buổi thi thứ: ............. ngày thi: ${dp.full}`, pageW / 2, y, { align: 'center' });
  y += 6;

  autoTable(doc, {
    startY: y,
    margin: { left: marginX, right: marginX, bottom: 25 },
    head: [['TT', 'Môn', 'Phòng thi', 'SBD', 'Họ và tên', 'Ngày sinh', 'Lý do vắng thi']],
    body: Array.from({ length: 10 }, (_, i) => [String(i + 1), '', '', '', '', '', '']),
    theme: 'grid',
    styles: {
      font: PDF_FONT_FAMILY,
      fontSize: 9.8,
      textColor: [0, 0, 0],
      lineColor: [0, 0, 0],
      lineWidth: 0.2,
      cellPadding: { top: 2.1, bottom: 2.1, left: 1.8, right: 1.8 },
      valign: 'middle',
    },
    headStyles: { fillColor: [255, 255, 255], textColor: [0, 0, 0], fontStyle: 'bold', halign: 'center' },
    columnStyles: {
      0: { cellWidth: contentW * 0.06, halign: 'center' },
      1: { cellWidth: contentW * 0.1, halign: 'center' },
      2: { cellWidth: contentW * 0.11, halign: 'center' },
      3: { cellWidth: contentW * 0.11, halign: 'center' },
      4: { cellWidth: contentW * 0.27, halign: 'left' },
      5: { cellWidth: contentW * 0.14, halign: 'center' },
      6: { cellWidth: contentW * 0.21, halign: 'left' },
    },
  });

  y = (doc as unknown as { lastAutoTable: { finalY: number } }).lastAutoTable.finalY + 7;
  doc.setFont(PDF_FONT_FAMILY, 'normal');
  doc.setFontSize(basePt);
  doc.text('Danh sách này có .............. học sinh.', marginX + 10, y);

  y += 10;
  drawFourSignaturesPdf(
    doc,
    [
      { title: 'THƯ KÝ ĐIỂM THI', subtitle: '(Ký và ghi rõ họ tên)' },
      { title: 'TRƯỞNG ĐIỂM THI', subtitle: '(Ký và ghi rõ họ tên)' },
    ],
    y,
    marginX,
    basePt
  );
}

export async function buildExamMinutesPdfBlob(
  contexts: MinutesExportContext[],
  templateIds: ExamMinutesTemplateId[] = EXAM_MINUTES_TEMPLATES.map((t) => t.id),
  fontSize: ExportFontSize = 13
): Promise<Blob> {
  if (contexts.length === 0 || templateIds.length === 0) {
    throw new Error('Vui lòng chọn ít nhất một mẫu biên bản và thông tin kỳ thi để xuất PDF.');
  }

  const firstMeta =
    EXAM_MINUTES_TEMPLATES.find((t) => t.id === templateIds[0]) ?? EXAM_MINUTES_TEMPLATES[0];
  const doc = new jsPDF({
    orientation: firstMeta.orientation,
    unit: 'mm',
    format: 'a4',
  });
  await registerVietnameseFonts(doc);

  let isFirstPage = true;
  for (const ctx of contexts) {
    for (const tplId of templateIds) {
      const meta = EXAM_MINUTES_TEMPLATES.find((t) => t.id === tplId)!;
      if (!isFirstPage) {
        doc.addPage('a4', meta.orientation);
      }
      isFirstPage = false;
      renderSingleMinutePdf(doc, tplId, ctx, fontSize);
    }
  }

  return doc.output('blob');
}

export async function exportExamMinutesPdf(
  examName: string,
  contexts: MinutesExportContext[],
  templateIds: ExamMinutesTemplateId[],
  fontSize: ExportFontSize = 13
): Promise<void> {
  const blob = await buildExamMinutesPdfBlob(contexts, templateIds, fontSize);
  saveAs(blob, `Bo_bien_ban_thi_${sanitizeFileName(examName)}.pdf`);
}

// ============================================================================
// WORD (.DOCX) GENERATION FOR M1 - M13
// ============================================================================

function buildMinutesDocxHeader(
  codeLabel: string,
  examName: string,
  siteName: string,
  totalWidthDxa: number,
  fontPt: number
): (Paragraph | Table)[] {
  const leftW = Math.floor(totalWidthDxa * 0.42);
  const rightW = totalWidthDxa - leftW;

  return [
    new Paragraph({
      alignment: AlignmentType.RIGHT,
      spacing: { before: 0, after: 40 },
      children: [makeRun(codeLabel, fontPt, { bold: true })],
    }),
    new Table({
      width: { size: totalWidthDxa, type: WidthType.DXA },
      layout: TableLayoutType.FIXED,
      borders: NO_BORDERS,
      rows: [
        new TableRow({
          cantSplit: true,
          children: [
            new TableCell({
              width: { size: leftW, type: WidthType.DXA },
              borders: NO_BORDERS,
              children: [
                new Paragraph({
                  alignment: AlignmentType.CENTER,
                  spacing: { before: 0, after: 20 },
                  children: [makeRun('UBND XÃ BA VÌ', fontPt, { bold: true })],
                }),
                new Paragraph({
                  alignment: AlignmentType.CENTER,
                  spacing: { before: 0, after: 20 },
                  children: [makeRun(`KỲ THI: ${examName}`, fontPt, { bold: true })],
                }),
                new Paragraph({
                  alignment: AlignmentType.CENTER,
                  spacing: { before: 0, after: 0 },
                  children: [makeRun(`ĐIỂM THI: ${siteName}`, fontPt, { bold: true })],
                }),
              ],
            }),
            new TableCell({
              width: { size: rightW, type: WidthType.DXA },
              borders: NO_BORDERS,
              children: [
                new Paragraph({
                  alignment: AlignmentType.CENTER,
                  spacing: { before: 0, after: 20 },
                  children: [makeRun('CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM', fontPt, { bold: true })],
                }),
                new Paragraph({
                  alignment: AlignmentType.CENTER,
                  spacing: { before: 0, after: 0 },
                  children: [makeRun('Độc lập – Tự do – Hạnh phúc', fontPt, { bold: true, underline: true })],
                }),
              ],
            }),
          ],
        }),
      ],
    }),
  ];
}

function buildDocxSignaturesRow(
  cols: { title: string; subtitle: string; titleItalics?: boolean; extraLine?: string }[],
  totalWidthDxa: number,
  fontPt: number,
  beforeDxa = 140
): Table {
  const colW = Math.floor(totalWidthDxa / cols.length);
  return new Table({
    width: { size: totalWidthDxa, type: WidthType.DXA },
    layout: TableLayoutType.FIXED,
    borders: NO_BORDERS,
    rows: [
      new TableRow({
        cantSplit: true,
        children: cols.map((col) => {
          const children: Paragraph[] = [
            new Paragraph({
              alignment: AlignmentType.CENTER,
              spacing: { before: beforeDxa, after: 20 },
              children: [
                makeRun(col.title, fontPt, {
                  bold: !col.titleItalics,
                  italics: Boolean(col.titleItalics),
                }),
              ],
            }),
          ];
          if (col.extraLine) {
            children.push(
              new Paragraph({
                alignment: AlignmentType.CENTER,
                spacing: { before: 0, after: 20 },
                children: [makeRun(col.extraLine, fontPt, { bold: true })],
              })
            );
          }
          children.push(
            new Paragraph({
              alignment: AlignmentType.CENTER,
              spacing: { before: 0, after: 0 },
              children: [makeRun(col.subtitle, Math.max(8, fontPt - 0.5), { italics: true })],
            })
          );
          return new TableCell({
            width: { size: colW, type: WidthType.DXA },
            borders: NO_BORDERS,
            children,
          });
        }),
      }),
    ],
  });
}

function buildDocxTableGrid(
  headers: string[],
  rows: string[][],
  weights: number[],
  totalWidthDxa: number,
  fontPt: number,
  padV = 42,
  centerCols: number[] = [0]
): Table {
  const colWidths = weights.map((w) => Math.floor(totalWidthDxa * w));
  colWidths[colWidths.length - 1] += totalWidthDxa - colWidths.reduce((a, b) => a + b, 0);

  return new Table({
    width: { size: totalWidthDxa, type: WidthType.DXA },
    layout: TableLayoutType.FIXED,
    rows: [
      new TableRow({
        tableHeader: true,
        cantSplit: true,
        children: headers.map((h, i) =>
          makeDocxCell(h, colWidths[i], fontPt, {
            bold: true,
            align: AlignmentType.CENTER,
            padV,
            padH: 60,
          })
        ),
      }),
      ...rows.map(
        (row) =>
          new TableRow({
            cantSplit: true,
            children: row.map((cellText, i) =>
              makeDocxCell(cellText, colWidths[i], fontPt, {
                align: centerCols.includes(i) ? AlignmentType.CENTER : AlignmentType.LEFT,
                padV,
                padH: 60,
              })
            ),
          })
      ),
    ],
  });
}

function buildMinuteSectionDocx(
  tplId: ExamMinutesTemplateId,
  ctx: MinutesExportContext,
  fontSize: ExportFontSize
) {
  const meta = EXAM_MINUTES_TEMPLATES.find((t) => t.id === tplId)!;
  const isLandscape = meta.orientation === 'landscape';
  const marginXMm = isLandscape ? 12 : 14;
  const marginYMm = isLandscape ? 9 : 10;
  const pageWidthMm = isLandscape ? 297 : 210;
  const contentWidthDxa = convertMillimetersToTwip(pageWidthMm - marginXMm * 2);

  const dp = extractDatePartsVN(ctx.examDate);
  const subjectText = ctx.subjectName || '........................';
  const basePt = fontSize === 14 ? 11.5 : 11;

  const sectionProps = {
    page: {
      size: {
        width: convertMillimetersToTwip(210),
        height: convertMillimetersToTwip(297),
        orientation: isLandscape ? PageOrientation.LANDSCAPE : PageOrientation.PORTRAIT,
      },
      margin: {
        top: convertMillimetersToTwip(marginYMm),
        bottom: convertMillimetersToTwip(marginYMm),
        left: convertMillimetersToTwip(marginXMm),
        right: convertMillimetersToTwip(marginXMm),
      },
    },
  };

  let children: (Paragraph | Table)[] = [];

  if (tplId === 'M1') {
    children = [
      ...buildMinutesDocxHeader('Mẫu M1', ctx.examName, ctx.siteName, contentWidthDxa, basePt),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 120, after: 100 },
        children: [makeRun(`Buổi thi thứ: ............. ngày thi: ${dp.full}`, basePt, { bold: true })],
      }),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 40, after: 80 },
        children: [makeRun('DANH SÁCH CÁN BỘ COI THI VẮNG MẶT', basePt, { bold: true })],
      }),
      buildDocxTableGrid(
        ['TT', 'Họ và tên', 'Đơn vị công tác', 'Lý do vắng'],
        Array.from({ length: 10 }, (_, i) => [`${i + 1}.`, '', '', '']),
        [0.08, 0.3, 0.31, 0.31],
        contentWidthDxa,
        9.5,
        36,
        [0]
      ),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 140, after: 80 },
        children: [makeRun('DANH SÁCH CÁN BỘ COI THI ĐƯỢC BỔ SUNG', basePt, { bold: true })],
      }),
      buildDocxTableGrid(
        ['TT', 'Họ và tên', 'Đơn vị công tác', 'Ghi chú'],
        Array.from({ length: 10 }, (_, i) => [`${i + 1}.`, '', '', '']),
        [0.08, 0.3, 0.31, 0.31],
        contentWidthDxa,
        9.5,
        36,
        [0]
      ),
      new Paragraph({
        spacing: { before: 90, after: 0 },
        children: [
          makeRun('Ghi chú: ', 9.5, { bold: true }),
          makeRun('chỉ ghi những biến động về Cán bộ Coi thi so với buổi thi trước', 9.5, { italics: true }),
        ],
      }),
    ];
  } else if (tplId === 'M2') {
    children = [
      ...buildMinutesDocxHeader('Mẫu M2', ctx.examName, ctx.siteName, contentWidthDxa, basePt),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 120, after: 20 },
        children: [makeRun('BIÊN BẢN PHÂN CÔNG COI THI, GIÁM SÁT', basePt + 0.5, { bold: true })],
      }),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 0, after: 90 },
        children: [makeRun('VÀ CÁCH ĐÁNH SỐ BÁO DANH TRONG PHÒNG THI', basePt + 0.5, { bold: true })],
      }),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 0, after: 90 },
        children: [makeRun(`Buổi thi thứ: ............. ngày thi: ${dp.full}`, basePt, { bold: true })],
      }),
      new Paragraph({
        spacing: { before: 0, after: 50 },
        children: [makeRun('1. Cách đánh số báo danh: Cách ......', basePt)],
      }),
      new Paragraph({
        spacing: { before: 0, after: 70 },
        children: [makeRun('2. Coi thi, Giám sát:', basePt)],
      }),
      buildDocxTableGrid(
        ['TT', 'Phòng thi số', 'Họ tên Cán bộ Coi thi 1', 'Họ tên Cán bộ Coi thi 2', 'Họ tên Giám sát'],
        Array.from({ length: 20 }, (_, i) => [String(i + 1), '', '', '', '']),
        [0.07, 0.12, 0.28, 0.28, 0.25],
        contentWidthDxa,
        9.5,
        24,
        [0, 1]
      ),
      buildDocxSignaturesRow(
        [
          { title: '', subtitle: '' },
          { title: 'TRƯỞNG ĐIỂM THI', subtitle: '(Họ tên và chữ ký)' },
        ],
        contentWidthDxa,
        basePt,
        120
      ),
    ];
  } else if (tplId === 'M3') {
    const dots = '...................................................................................................................';
    children = [
      ...buildMinutesDocxHeader('Mẫu M3', ctx.examName, ctx.siteName, contentWidthDxa, basePt),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 160, after: 80 },
        children: [makeRun('BIÊN BẢN XÁC NHẬN NIÊM PHONG BỘ ĐỀ THI', basePt + 0.5, { bold: true })],
      }),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 0, after: 140 },
        children: [makeRun(`Buổi thi thứ: ............. ngày thi: ${dp.full}`, basePt, { bold: true })],
      }),
      new Paragraph({
        spacing: { before: 0, after: 110 },
        children: [
          makeRun(
            `Hồi: ...... giờ ...... ngày ${dp.day} tháng ${dp.month} năm ${dp.year}; tại phòng làm việc chung của Điểm thi.`,
            basePt
          ),
        ],
      }),
      ...[
        '1. Họ và tên Cán bộ Coi thi: ....................................................................................',
        `   Đơn vị công tác: ${dots}`,
        '2. Họ và tên Cán bộ Coi thi: ....................................................................................',
        `   Đơn vị công tác: ${dots}`,
        '3. Họ và tên giám sát THI: ......................................................................................',
        `   Đơn vị công tác: ${dots}`,
      ].map(
        (line) =>
          new Paragraph({
            spacing: { before: 0, after: 100 },
            children: [makeRun(line, basePt)],
          })
      ),
      new Paragraph({
        spacing: { before: 60, after: 90 },
        children: [makeRun('Xác nhận tình trạng niêm phong Gói đựng đề thi:', basePt, { bold: true })],
      }),
      ...[0, 1, 2].map(
        () =>
          new Paragraph({
            spacing: { before: 0, after: 100 },
            children: [makeRun(dots, basePt)],
          })
      ),
      new Paragraph({
        spacing: { before: 60, after: 90 },
        children: [makeRun('Họ tên, chữ ký của các thành viên chứng kiến:', basePt)],
      }),
      ...[0, 1, 2].map(
        () =>
          new Paragraph({
            spacing: { before: 0, after: 100 },
            children: [makeRun(dots, basePt)],
          })
      ),
      buildDocxSignaturesRow(
        [
          { title: '', subtitle: '' },
          {
            title: `Hà Nội, ngày ${dp.day} tháng ${dp.month} năm ${dp.year}`,
            titleItalics: true,
            extraLine: 'TRƯỞNG ĐIỂM THI',
            subtitle: '(Họ tên và chữ ký)',
          },
        ],
        contentWidthDxa,
        basePt,
        140
      ),
    ];
  } else if (tplId === 'M4') {
    children = [
      ...buildMinutesDocxHeader('Mẫu M4', ctx.examName, ctx.siteName, contentWidthDxa, basePt),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 120, after: 20 },
        children: [makeRun('BIÊN BẢN', basePt + 0.5, { bold: true })],
      }),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 0, after: 80 },
        children: [makeRun('GIAO ĐỀ THI CHO CÁN BỘ COI THI', basePt + 0.5, { bold: true })],
      }),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 0, after: 90 },
        children: [makeRun(`Buổi thi thứ: ............. ngày thi: ${dp.full}`, basePt, { bold: true })],
      }),
      new Paragraph({
        spacing: { before: 0, after: 60 },
        children: [
          makeRun(
            'Họ tên người giao: ......................................... Chức vụ: ...................... Chữ ký: ................',
            9.8
          ),
        ],
      }),
      new Paragraph({
        spacing: { before: 0, after: 70 },
        children: [
          makeRun('Đã tiến hành giao đề thi cho các Cán bộ Coi thi ', 9.8),
          makeRun('(Cán bộ Coi thi ghi tình trạng niêm phong túi đề thi)', 9.8, { italics: true }),
        ],
      }),
      buildDocxTableGrid(
        ['TT', 'Phòng THI số', 'Họ tên người nhận', 'Số túi đề', 'Tình trạng niêm phong', 'Ký nhận'],
        Array.from({ length: 20 }, (_, i) => [String(i + 1), '', '', '', '', '']),
        [0.06, 0.11, 0.31, 0.11, 0.24, 0.17],
        contentWidthDxa,
        9.2,
        24,
        [0, 1, 3]
      ),
      new Paragraph({
        spacing: { before: 100, after: 0 },
        children: [
          makeRun(
            'Các hiện tượng đặc biệt (nếu có): ...............................................................................................',
            9.8
          ),
        ],
      }),
    ];
  } else if (tplId === 'M5') {
    const weights = [0.1, 0.1, 0.1, 0.1, 0.42, 0.18];
    const colWidths = weights.map((w) => Math.floor(contentWidthDxa * w));
    colWidths[4] += contentWidthDxa - colWidths.reduce((a, b) => a + b, 0);

    const rows: TableRow[] = [
      new TableRow({
        tableHeader: true,
        cantSplit: true,
        children: [
          'Phòng thi',
          'Số đề thi thừa',
          'Số bài THI',
          'Số tờ giấy THI',
          'Họ tên người nộp bài',
          'Ký nộp',
        ].map((h, i) =>
          makeDocxCell(h, colWidths[i], 9.2, {
            bold: true,
            align: AlignmentType.CENTER,
            padV: 35,
            padH: 50,
          })
        ),
      }),
    ];
    for (let i = 0; i < 11; i += 1) {
      rows.push(
        new TableRow({
          cantSplit: true,
          children: [
            makeDocxCell('', colWidths[0], 9.2, { rowSpan: 2, padV: 24, align: AlignmentType.CENTER }),
            makeDocxCell('', colWidths[1], 9.2, { rowSpan: 2, padV: 24, align: AlignmentType.CENTER }),
            makeDocxCell('', colWidths[2], 9.2, { rowSpan: 2, padV: 24, align: AlignmentType.CENTER }),
            makeDocxCell('', colWidths[3], 9.2, { rowSpan: 2, padV: 24, align: AlignmentType.CENTER }),
            makeDocxCell('Cán bộ Coi thi 1:', colWidths[4], 9.2, { padV: 24, align: AlignmentType.LEFT }),
            makeDocxCell('', colWidths[5], 9.2, { padV: 24, align: AlignmentType.CENTER }),
          ],
        }),
        new TableRow({
          cantSplit: true,
          children: [
            makeDocxCell('Cán bộ Coi thi 2:', colWidths[4], 9.2, { padV: 24, align: AlignmentType.LEFT }),
            makeDocxCell('', colWidths[5], 9.2, { padV: 24, align: AlignmentType.CENTER }),
          ],
        })
      );
    }

    children = [
      ...buildMinutesDocxHeader('Mẫu M5', ctx.examName, ctx.siteName, contentWidthDxa, basePt),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 120, after: 70 },
        children: [makeRun('BIÊN BẢN THU BÀI THI', basePt + 0.5, { bold: true })],
      }),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 0, after: 80 },
        children: [
          makeRun(
            `Buổi thi thứ: ............. ngày thi: ${dp.full}     Môn thi: ${subjectText}`,
            basePt,
            { bold: true }
          ),
        ],
      }),
      new Paragraph({
        spacing: { before: 0, after: 55 },
        children: [
          makeRun(
            'Họ và tên người nhận bài thi: ................................................................................................',
            9.8
          ),
        ],
      }),
      new Paragraph({
        spacing: { before: 0, after: 75 },
        children: [
          makeRun(
            'Chức vụ Điểm thi: .......................................... Chữ ký: ..................................................',
            9.8
          ),
        ],
      }),
      new Table({
        width: { size: contentWidthDxa, type: WidthType.DXA },
        layout: TableLayoutType.FIXED,
        rows,
      }),
    ];
  } else if (tplId === 'M6_M7') {
    const pt67 = 9.5;
    children = [
      ...buildMinutesDocxHeader('Mẫu M6', ctx.examName, ctx.siteName, contentWidthDxa, pt67),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 70, after: 15 },
        children: [makeRun('BIÊN BẢN', pt67 + 0.5, { bold: true })],
      }),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 0, after: 70 },
        children: [makeRun('Vi phạm của học sinh', pt67 + 0.5, { bold: true })],
      }),
      ...[
        `Hồi ...... giờ ...... ngày ${dp.full}, trong giờ thi môn: ${subjectText}`,
        'Họ và tên học sinh vi phạm: ...................................................................................................',
        'Số báo danh: ..................................................., tại Phòng thi số: ....................................',
        'Hiện tượng: .............................................................................................................................',
        '................................................................................................................................................',
        'Tài liệu thu được: ..................................................................................................................',
        'Biện pháp đã giải quyết: .........................................................................................................',
        'Đề nghị hình thức kỷ luật: ....................................................................................................',
      ].map(
        (l) =>
          new Paragraph({
            spacing: { before: 0, after: 45 },
            children: [makeRun(l, pt67)],
          })
      ),
      buildDocxSignaturesRow(
        [
          { title: 'Học sinh vi phạm', subtitle: '(họ tên, chữ ký)' },
          { title: 'Cán bộ Coi thi 1', subtitle: '(họ tên, chữ ký)' },
          { title: 'Cán bộ Coi thi 2', subtitle: '(họ tên, chữ ký)' },
          { title: 'Giám sát Coi thi', subtitle: '(họ tên, chữ ký)' },
        ],
        contentWidthDxa,
        pt67,
        60
      ),
      new Paragraph({
        spacing: { before: 320, after: 140 },
        border: {
          bottom: { style: BorderStyle.SINGLE, size: 8, color: '000000' },
        },
        children: [],
      }),
      ...buildMinutesDocxHeader('Mẫu M7', ctx.examName, ctx.siteName, contentWidthDxa, pt67),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 70, after: 15 },
        children: [makeRun('BIÊN BẢN', pt67 + 0.5, { bold: true })],
      }),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 0, after: 70 },
        children: [makeRun('Vi phạm của cán bộ làm thi', pt67 + 0.5, { bold: true })],
      }),
      ...[
        `Hồi ...... giờ ...... ngày ${dp.full}, trong giờ thi môn: ${subjectText}`,
        'Họ và tên người vi phạm quy chế thi: ...................................................................................',
        'Chức vụ, nơi công tác: ............................................., Chức vụ trong Điểm thi: ...............',
        'Hiện tượng vi phạm: ..............................................................................................................',
        'Biện pháp đã giải quyết: .........................................................................................................',
        'Đề nghị hình thức kỷ luật: ....................................................................................................',
      ].map(
        (l) =>
          new Paragraph({
            spacing: { before: 0, after: 55 },
            children: [makeRun(l, pt67)],
          })
      ),
      buildDocxSignaturesRow(
        [
          { title: 'Người vi phạm', subtitle: '(họ tên, chữ ký)' },
          { title: 'Người chứng kiến', subtitle: '(họ tên, chữ ký)' },
          { title: 'Giám sát thi', subtitle: '(họ tên, chữ ký)' },
          { title: 'Trưởng điểm thi', subtitle: '(họ tên, ký và đóng dấu)' },
        ],
        contentWidthDxa,
        pt67,
        70
      ),
    ];
  } else if (tplId === 'M8') {
    const dotLine = '.......................................................................................................................................';
    children = [
      ...buildMinutesDocxHeader('Mẫu M8', ctx.examName, ctx.siteName, contentWidthDxa, basePt),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 120, after: 20 },
        children: [makeRun('BIÊN BẢN', basePt + 0.5, { bold: true })],
      }),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 0, after: 120 },
        children: [makeRun('Về sự việc bất thường xảy ra trong Phòng thi', basePt + 0.5, { bold: true })],
      }),
      new Paragraph({
        spacing: { before: 0, after: 90 },
        children: [
          makeRun(
            `Hồi ............ giờ ........... phút ngày ${dp.day} tháng ${dp.month} năm ${dp.year}.`,
            basePt
          ),
        ],
      }),
      new Paragraph({
        spacing: { before: 0, after: 90 },
        children: [makeRun(`Trong giờ THI môn: ${subjectText}          Phòng thi số: ..................`, basePt)],
      }),
      new Paragraph({
        spacing: { before: 0, after: 80 },
        children: [
          makeRun(
            'đã xảy ra sự việc như sau: ...................................................................................................',
            basePt
          ),
        ],
      }),
      ...Array.from({ length: 7 }, () =>
        new Paragraph({ spacing: { before: 0, after: 80 }, children: [makeRun(dotLine, basePt)] })
      ),
      new Paragraph({
        spacing: { before: 50, after: 80 },
        children: [
          makeRun(
            'Biện pháp đã giải quyết: .......................................................................................................',
            basePt
          ),
        ],
      }),
      ...Array.from({ length: 10 }, () =>
        new Paragraph({ spacing: { before: 0, after: 80 }, children: [makeRun(dotLine, basePt)] })
      ),
      buildDocxSignaturesRow(
        [
          { title: 'Cán bộ Coi thi số 1', subtitle: '(họ tên, chữ ký)' },
          { title: 'Cán bộ Coi thi số 2', subtitle: '(họ tên, chữ ký)' },
          { title: 'Giám sát Phòng thi', subtitle: '(họ tên, chữ ký)' },
          { title: 'Trưởng Điểm thi', subtitle: '(họ tên, chữ ký)' },
        ],
        contentWidthDxa,
        10,
        120
      ),
    ];
  } else if (tplId === 'M9') {
    const dotLine = '.......................................................................................................................................';
    children = [
      ...buildMinutesDocxHeader('Mẫu M9', ctx.examName, ctx.siteName, contentWidthDxa, basePt),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 140, after: 20 },
        children: [makeRun('BIÊN BẢN XÁC NHẬN', basePt + 0.5, { bold: true })],
      }),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 0, after: 20 },
        children: [makeRun('NIÊM PHONG TÚI ĐỀ THI', basePt + 0.5, { bold: true })],
      }),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 0, after: 100 },
        children: [makeRun('(dùng tại Phòng thi)', basePt, { italics: true })],
      }),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 0, after: 100 },
        children: [makeRun(`Buổi thi thứ: ............. ngày thi: ${dp.full}`, basePt, { bold: true })],
      }),
      new Paragraph({
        indent: { left: 1400 },
        spacing: { before: 0, after: 80 },
        children: [makeRun(`Môn thi: ${subjectText}`, basePt, { bold: true })],
      }),
      new Paragraph({
        indent: { left: 1400 },
        spacing: { before: 0, after: 110 },
        children: [makeRun('Phòng thi số: .....................................................', basePt, { bold: true })],
      }),
      new Paragraph({
        spacing: { before: 0, after: 100 },
        children: [makeRun(`Hồi: ......... giờ ...... ngày ${dp.day} tháng ${dp.month} năm ${dp.year};`, basePt)],
      }),
      new Paragraph({
        spacing: { before: 0, after: 90 },
        children: [makeRun('Xác nhận tình trạng niêm phong túi đề thi:', basePt, { bold: true })],
      }),
      ...[0, 1, 2].map(
        () => new Paragraph({ spacing: { before: 0, after: 95 }, children: [makeRun(dotLine, basePt)] })
      ),
      new Paragraph({
        spacing: { before: 60, after: 95 },
        children: [makeRun('Họ tên, chữ ký của các học sinh chứng kiến:', basePt, { bold: true })],
      }),
      new Paragraph({
        spacing: { before: 0, after: 95 },
        children: [makeRun('1. Họ và tên học sinh thứ nhất: ......................................................................................', basePt)],
      }),
      new Paragraph({
        spacing: { before: 0, after: 110 },
        children: [makeRun('Số báo danh: ..................................... chữ ký: ................................................................', basePt)],
      }),
      new Paragraph({
        spacing: { before: 0, after: 95 },
        children: [makeRun('2. Họ và tên học sinh thứ hai: ........................................................................................', basePt)],
      }),
      new Paragraph({
        spacing: { before: 0, after: 160 },
        children: [makeRun('Số báo danh: ..................................... chữ ký: ................................................................', basePt)],
      }),
      buildDocxSignaturesRow(
        [
          { title: 'CÁN BỘ COI THI SỐ 1', subtitle: '(Họ tên và chữ ký)' },
          { title: 'CÁN BỘ COI THI SỐ 2', subtitle: '(Họ tên và chữ ký)' },
        ],
        contentWidthDxa,
        basePt,
        120
      ),
    ];
  } else if (tplId === 'M10') {
    const noteText =
      'Sau khi mở niêm phong tủ đã tiến hành niêm phong lại vào hồi ............... cùng ngày.';
    children = [
      ...buildMinutesDocxHeader('Mẫu M10', ctx.examName, ctx.siteName, contentWidthDxa, basePt),
      new Paragraph({
        alignment: AlignmentType.RIGHT,
        spacing: { before: 40, after: 20 },
        children: [makeRun('BIÊN BẢN NIÊM PHONG, MỞ NIÊM PHONG', basePt, { bold: true })],
      }),
      new Paragraph({
        alignment: AlignmentType.RIGHT,
        spacing: { before: 0, after: 90 },
        children: [makeRun('TỦ ĐỰNG ĐỀ THI, BÀI THI', basePt, { bold: true })],
      }),
      buildDocxTableGrid(
        [
          'Ngày tháng',
          'Giờ',
          'Hiện trạng trước khi mở niêm phong',
          'Lý do mở niêm phong',
          'Họ tên, chữ ký người chứng kiến',
          'Ghi chú',
        ],
        Array.from({ length: 6 }, () => ['', '', '', '', '', noteText]),
        [0.08, 0.07, 0.16, 0.24, 0.21, 0.24],
        contentWidthDxa,
        9.2,
        42,
        [0, 1]
      ),
      buildDocxSignaturesRow(
        [
          { title: '', subtitle: '' },
          { title: 'TRƯỞNG ĐIỂM THI', subtitle: '(Ký và ghi rõ họ tên)' },
        ],
        contentWidthDxa,
        basePt,
        110
      ),
    ];
  } else if (tplId === 'M11') {
    children = [
      ...buildMinutesDocxHeader('Mẫu M11', ctx.examName, ctx.siteName, contentWidthDxa, basePt),
      new Paragraph({
        alignment: AlignmentType.RIGHT,
        spacing: { before: 40, after: 20 },
        children: [makeRun('BIÊN BẢN TRỰC', basePt, { bold: true })],
      }),
      new Paragraph({
        alignment: AlignmentType.RIGHT,
        spacing: { before: 0, after: 80 },
        children: [makeRun('BẢO MẬT ĐỀ THI, BÀI THI', basePt, { bold: true })],
      }),
      buildDocxTableGrid(
        [
          'Ngày',
          'Từ (h) - đến (h)',
          'Họ tên người trực',
          'Tình hình trong thời gian trực',
          'Ký bàn giao',
          'Họ tên, chữ ký người nhận ca trực',
        ],
        Array.from({ length: 12 }, () => ['', '......h.... - ......h....', '', '', '', '']),
        [0.08, 0.14, 0.18, 0.3, 0.11, 0.19],
        contentWidthDxa,
        9.2,
        36,
        [0, 1]
      ),
      buildDocxSignaturesRow(
        [
          { title: '', subtitle: '' },
          { title: 'TRƯỞNG ĐIỂM THI', subtitle: '(ký và ghi rõ họ tên)' },
        ],
        contentWidthDxa,
        basePt,
        120
      ),
    ];
  } else if (tplId === 'M12') {
    children = [
      ...buildMinutesDocxHeader('Mẫu M12', ctx.examName, ctx.siteName, contentWidthDxa, basePt),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 160, after: 20 },
        children: [makeRun('DANH SÁCH HỌC SINH VI PHẠM', basePt + 0.5, { bold: true })],
      }),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 0, after: 100 },
        children: [makeRun('BỊ HUỶ KẾT QUẢ BÀI THI', basePt + 0.5, { bold: true })],
      }),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 0, after: 100 },
        children: [makeRun(`Buổi thi thứ: ............. ngày thi: ${dp.full}`, basePt, { bold: true })],
      }),
      buildDocxTableGrid(
        ['TT', 'Phòng thi', 'SBD', 'Họ và tên', 'Ngày sinh', 'Ghi chú'],
        Array.from({ length: 5 }, (_, i) => [String(i + 1), '', '', '', '', '']),
        [0.07, 0.12, 0.13, 0.3, 0.16, 0.22],
        contentWidthDxa,
        10,
        55,
        [0, 1, 2, 4]
      ),
      new Paragraph({
        indent: { left: 400 },
        spacing: { before: 140, after: 140 },
        children: [makeRun('Danh sách này có .............. học sinh.', basePt)],
      }),
      buildDocxSignaturesRow(
        [
          { title: 'THƯ KÝ ĐIỂM THI', subtitle: '(Ký và ghi rõ họ tên)' },
          { title: 'TRƯỞNG ĐIỂM THI', subtitle: '(Ký và ghi rõ họ tên)' },
        ],
        contentWidthDxa,
        basePt,
        120
      ),
    ];
  } else {
    // M13
    children = [
      ...buildMinutesDocxHeader('Mẫu M13', ctx.examName, ctx.siteName, contentWidthDxa, basePt),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 160, after: 90 },
        children: [makeRun('DANH SÁCH HỌC SINH VẮNG THI', basePt + 0.5, { bold: true })],
      }),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 0, after: 100 },
        children: [makeRun(`Buổi thi thứ: ............. ngày thi: ${dp.full}`, basePt, { bold: true })],
      }),
      buildDocxTableGrid(
        ['TT', 'Môn', 'Phòng thi', 'SBD', 'Họ và tên', 'Ngày sinh', 'Lý do vắng thi'],
        Array.from({ length: 10 }, (_, i) => [String(i + 1), '', '', '', '', '', '']),
        [0.06, 0.1, 0.11, 0.11, 0.27, 0.14, 0.21],
        contentWidthDxa,
        9.8,
        45,
        [0, 1, 2, 3, 5]
      ),
      new Paragraph({
        indent: { left: 400 },
        spacing: { before: 140, after: 140 },
        children: [makeRun('Danh sách này có .............. học sinh.', basePt)],
      }),
      buildDocxSignaturesRow(
        [
          { title: 'THƯ KÝ ĐIỂM THI', subtitle: '(Ký và ghi rõ họ tên)' },
          { title: 'TRƯỞNG ĐIỂM THI', subtitle: '(Ký và ghi rõ họ tên)' },
        ],
        contentWidthDxa,
        basePt,
        120
      ),
    ];
  }

  return {
    properties: sectionProps,
    children,
  };
}

export async function buildExamMinutesDocxBlob(
  contexts: MinutesExportContext[],
  templateIds: ExamMinutesTemplateId[] = EXAM_MINUTES_TEMPLATES.map((t) => t.id),
  fontSize: ExportFontSize = 13
): Promise<Blob> {
  if (contexts.length === 0 || templateIds.length === 0) {
    throw new Error('Vui lòng chọn ít nhất một mẫu biên bản và thông tin kỳ thi để xuất Word.');
  }
  const sections = [];
  for (const ctx of contexts) {
    for (const tplId of templateIds) {
      sections.push(buildMinuteSectionDocx(tplId, ctx, fontSize));
    }
  }
  const doc = new Document({ sections });
  return Packer.toBlob(doc);
}

export async function exportExamMinutesDocx(
  examName: string,
  contexts: MinutesExportContext[],
  templateIds: ExamMinutesTemplateId[],
  fontSize: ExportFontSize = 13
): Promise<void> {
  const blob = await buildExamMinutesDocxBlob(contexts, templateIds, fontSize);
  saveAs(blob, `Bo_bien_ban_thi_${sanitizeFileName(examName)}.docx`);
}

// ============================================================================
// EXCEL (.XLSX) GENERATION FOR M1 - M13 (1 worksheet per template, fit 1 A4 page)
// ============================================================================

function addExcelHeaderBlock(
  ws: ExcelJS.Worksheet,
  codeLabel: string,
  examName: string,
  siteName: string,
  maxColLetter: string,
  leftEndCol: string,
  rightStartCol: string,
  fontPt: number
) {
  ws.getCell(`${maxColLetter}1`).value = codeLabel;
  ws.getCell(`${maxColLetter}1`).font = { name: 'Times New Roman', size: fontPt, bold: true };
  ws.getCell(`${maxColLetter}1`).alignment = { horizontal: 'right', vertical: 'middle' };

  ws.mergeCells(`A2:${leftEndCol}2`);
  ws.getCell('A2').value = 'UBND XÃ BA VÌ';
  ws.getCell('A2').font = { name: 'Times New Roman', size: fontPt, bold: true };
  ws.getCell('A2').alignment = { horizontal: 'center', vertical: 'middle' };

  ws.mergeCells(`${rightStartCol}2:${maxColLetter}2`);
  ws.getCell(`${rightStartCol}2`).value = 'CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM';
  ws.getCell(`${rightStartCol}2`).font = { name: 'Times New Roman', size: fontPt, bold: true };
  ws.getCell(`${rightStartCol}2`).alignment = { horizontal: 'center', vertical: 'middle' };

  ws.mergeCells(`A3:${leftEndCol}3`);
  ws.getCell('A3').value = `KỲ THI: ${examName}`;
  ws.getCell('A3').font = { name: 'Times New Roman', size: fontPt, bold: true };
  ws.getCell('A3').alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };

  ws.mergeCells(`${rightStartCol}3:${maxColLetter}3`);
  ws.getCell(`${rightStartCol}3`).value = 'Độc lập – Tự do – Hạnh phúc';
  ws.getCell(`${rightStartCol}3`).font = {
    name: 'Times New Roman',
    size: fontPt,
    bold: true,
    underline: true,
  };
  ws.getCell(`${rightStartCol}3`).alignment = { horizontal: 'center', vertical: 'middle' };

  ws.mergeCells(`A4:${leftEndCol}4`);
  ws.getCell('A4').value = `ĐIỂM THI: ${siteName}`;
  ws.getCell('A4').font = { name: 'Times New Roman', size: fontPt, bold: true };
  ws.getCell('A4').alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
}

function applyThinBorderRow(row: ExcelJS.Row, colCount: number, fontPt: number, bold = false, centerCols: number[] = []) {
  row.font = { name: 'Times New Roman', size: fontPt, bold };
  for (let c = 1; c <= colCount; c += 1) {
    const cell = row.getCell(c);
    cell.border = {
      top: { style: 'thin' },
      left: { style: 'thin' },
      bottom: { style: 'thin' },
      right: { style: 'thin' },
    };
    cell.alignment = {
      vertical: 'middle',
      horizontal: bold || centerCols.includes(c) ? 'center' : 'left',
      wrapText: true,
    };
  }
}

export async function buildExamMinutesExcelBlob(
  contexts: MinutesExportContext[],
  templateIds: ExamMinutesTemplateId[] = EXAM_MINUTES_TEMPLATES.map((t) => t.id),
  fontSize: ExportFontSize = 13
): Promise<Blob> {
  if (contexts.length === 0 || templateIds.length === 0) {
    throw new Error('Vui lòng chọn ít nhất một mẫu biên bản và thông tin kỳ thi để xuất Excel.');
  }

  const wb = new ExcelJS.Workbook();
  const usedSheetNames = new Set<string>();
  const fontPt = fontSize === 14 ? 12 : 11;

  for (const ctx of contexts) {
    const dp = extractDatePartsVN(ctx.examDate);
    const subjectText = ctx.subjectName || '........................';
    const prefixCode = `${shortSiteCode(ctx.siteName)}_${ctx.subjectName ? ctx.subjectName.slice(0, 6) + '_' : ''}`;

    for (const tplId of templateIds) {
      const meta = EXAM_MINUTES_TEMPLATES.find((t) => t.id === tplId)!;
      const sheetName = sanitizeSheetName(
        `${tplId}_${prefixCode}`,
        tplId,
        usedSheetNames
      );
      const ws = wb.addWorksheet(sheetName, {
        pageSetup: {
          paperSize: 9,
          orientation: meta.orientation,
          fitToPage: true,
          fitToWidth: 1,
          fitToHeight: 1,
          horizontalCentered: true,
          margins: { left: 0.35, right: 0.35, top: 0.4, bottom: 0.4, header: 0.2, footer: 0.2 },
        },
      });

      if (tplId === 'M1') {
        ws.columns = [{ width: 8 }, { width: 28 }, { width: 28 }, { width: 28 }];
        addExcelHeaderBlock(ws, 'Mẫu M1', ctx.examName, ctx.siteName, 'D', 'B', 'C', fontPt);
        ws.mergeCells('A6:D6');
        ws.getCell('A6').value = `Buổi thi thứ: ............. ngày thi: ${dp.full}`;
        ws.getCell('A6').font = { name: 'Times New Roman', size: fontPt, bold: true };
        ws.getCell('A6').alignment = { horizontal: 'center' };

        ws.mergeCells('A8:D8');
        ws.getCell('A8').value = 'DANH SÁCH CÁN BỘ COI THI VẮNG MẶT';
        ws.getCell('A8').font = { name: 'Times New Roman', size: fontPt, bold: true };
        ws.getCell('A8').alignment = { horizontal: 'center' };

        const h1 = ws.addRow(['TT', 'Họ và tên', 'Đơn vị công tác', 'Lý do vắng']);
        h1.height = 24;
        applyThinBorderRow(h1, 4, fontPt, true);
        for (let i = 1; i <= 10; i += 1) {
          const r = ws.addRow([`${i}.`, '', '', '']);
          r.height = 20;
          applyThinBorderRow(r, 4, fontPt, false, [1]);
        }

        const t2Row = ws.rowCount + 2;
        ws.mergeCells(`A${t2Row}:D${t2Row}`);
        ws.getCell(`A${t2Row}`).value = 'DANH SÁCH CÁN BỘ COI THI ĐƯỢC BỔ SUNG';
        ws.getCell(`A${t2Row}`).font = { name: 'Times New Roman', size: fontPt, bold: true };
        ws.getCell(`A${t2Row}`).alignment = { horizontal: 'center' };

        const h2 = ws.addRow(['TT', 'Họ và tên', 'Đơn vị công tác', 'Ghi chú']);
        h2.height = 24;
        applyThinBorderRow(h2, 4, fontPt, true);
        for (let i = 1; i <= 10; i += 1) {
          const r = ws.addRow([`${i}.`, '', '', '']);
          r.height = 20;
          applyThinBorderRow(r, 4, fontPt, false, [1]);
        }
        const fRow = ws.rowCount + 1;
        ws.mergeCells(`A${fRow}:D${fRow}`);
        ws.getCell(`A${fRow}`).value =
          'Ghi chú: chỉ ghi những biến động về Cán bộ Coi thi so với buổi thi trước';
        ws.getCell(`A${fRow}`).font = { name: 'Times New Roman', size: fontPt - 1, italic: true };
      } else if (tplId === 'M2') {
        ws.columns = [{ width: 7 }, { width: 13 }, { width: 26 }, { width: 26 }, { width: 24 }];
        addExcelHeaderBlock(ws, 'Mẫu M2', ctx.examName, ctx.siteName, 'E', 'B', 'C', fontPt);
        ws.mergeCells('A6:E6');
        ws.getCell('A6').value = 'BIÊN BẢN PHÂN CÔNG COI THI, GIÁM SÁT';
        ws.getCell('A6').font = { name: 'Times New Roman', size: fontPt + 1, bold: true };
        ws.getCell('A6').alignment = { horizontal: 'center' };
        ws.mergeCells('A7:E7');
        ws.getCell('A7').value = 'VÀ CÁCH ĐÁNH SỐ BÁO DANH TRONG PHÒNG THI';
        ws.getCell('A7').font = { name: 'Times New Roman', size: fontPt + 1, bold: true };
        ws.getCell('A7').alignment = { horizontal: 'center' };
        ws.mergeCells('A8:E8');
        ws.getCell('A8').value = `Buổi thi thứ: ............. ngày thi: ${dp.full}`;
        ws.getCell('A8').font = { name: 'Times New Roman', size: fontPt, bold: true };
        ws.getCell('A8').alignment = { horizontal: 'center' };
        ws.mergeCells('A9:E9');
        ws.getCell('A9').value = '1. Cách đánh số báo danh: Cách ......';
        ws.getCell('A9').font = { name: 'Times New Roman', size: fontPt };
        ws.mergeCells('A10:E10');
        ws.getCell('A10').value = '2. Coi thi, Giám sát:';
        ws.getCell('A10').font = { name: 'Times New Roman', size: fontPt };

        const h = ws.addRow(['TT', 'Phòng thi số', 'Họ tên Cán bộ Coi thi 1', 'Họ tên Cán bộ Coi thi 2', 'Họ tên Giám sát']);
        h.height = 26;
        applyThinBorderRow(h, 5, fontPt, true);
        for (let i = 1; i <= 20; i += 1) {
          const r = ws.addRow([i, '', '', '', '']);
          r.height = 19;
          applyThinBorderRow(r, 5, fontPt, false, [1, 2]);
        }
        const sRow = ws.rowCount + 2;
        ws.mergeCells(`D${sRow}:E${sRow}`);
        ws.getCell(`D${sRow}`).value = 'TRƯỞNG ĐIỂM THI';
        ws.getCell(`D${sRow}`).font = { name: 'Times New Roman', size: fontPt, bold: true };
        ws.getCell(`D${sRow}`).alignment = { horizontal: 'center' };
        ws.mergeCells(`D${sRow + 1}:E${sRow + 1}`);
        ws.getCell(`D${sRow + 1}`).value = '(Họ tên và chữ ký)';
        ws.getCell(`D${sRow + 1}`).font = { name: 'Times New Roman', size: fontPt - 1, italic: true };
        ws.getCell(`D${sRow + 1}`).alignment = { horizontal: 'center' };
      } else if (tplId === 'M3') {
        ws.columns = [{ width: 42 }, { width: 46 }];
        addExcelHeaderBlock(ws, 'Mẫu M3', ctx.examName, ctx.siteName, 'B', 'A', 'B', fontPt);
        const lines = [
          { r: 6, v: 'BIÊN BẢN XÁC NHẬN NIÊM PHONG BỘ ĐỀ THI', bold: true, center: true },
          { r: 7, v: `Buổi thi thứ: ............. ngày thi: ${dp.full}`, bold: true, center: true },
          { r: 9, v: `Hồi: ...... giờ ...... ngày ${dp.day} tháng ${dp.month} năm ${dp.year}; tại phòng làm việc chung của Điểm thi.` },
          { r: 10, v: '1. Họ và tên Cán bộ Coi thi: ....................................................................................' },
          { r: 11, v: '    Đơn vị công tác: ....................................................................................................' },
          { r: 12, v: '2. Họ và tên Cán bộ Coi thi: ....................................................................................' },
          { r: 13, v: '    Đơn vị công tác: ....................................................................................................' },
          { r: 14, v: '3. Họ và tên giám sát THI: ......................................................................................' },
          { r: 15, v: '    Đơn vị công tác: ....................................................................................................' },
          { r: 16, v: 'Xác nhận tình trạng niêm phong Gói đựng đề thi:', bold: true },
          { r: 17, v: '.......................................................................................................................................' },
          { r: 18, v: '.......................................................................................................................................' },
          { r: 19, v: '.......................................................................................................................................' },
          { r: 20, v: 'Họ tên, chữ ký của các thành viên chứng kiến:' },
          { r: 21, v: '.......................................................................................................................................' },
          { r: 22, v: '.......................................................................................................................................' },
          { r: 23, v: '.......................................................................................................................................' },
        ];
        for (const item of lines) {
          ws.mergeCells(`A${item.r}:B${item.r}`);
          ws.getCell(`A${item.r}`).value = item.v;
          ws.getCell(`A${item.r}`).font = { name: 'Times New Roman', size: fontPt, bold: item.bold };
          ws.getCell(`A${item.r}`).alignment = { horizontal: item.center ? 'center' : 'left' };
          ws.getRow(item.r).height = 22;
        }
        ws.getCell('B25').value = `Hà Nội, ngày ${dp.day} tháng ${dp.month} năm ${dp.year}`;
        ws.getCell('B25').font = { name: 'Times New Roman', size: fontPt, italic: true };
        ws.getCell('B25').alignment = { horizontal: 'center' };
        ws.getCell('B26').value = 'TRƯỞNG ĐIỂM THI';
        ws.getCell('B26').font = { name: 'Times New Roman', size: fontPt, bold: true };
        ws.getCell('B26').alignment = { horizontal: 'center' };
        ws.getCell('B27').value = '(Họ tên và chữ ký)';
        ws.getCell('B27').font = { name: 'Times New Roman', size: fontPt - 1, italic: true };
        ws.getCell('B27').alignment = { horizontal: 'center' };
      } else if (tplId === 'M4') {
        ws.columns = [
          { width: 6 },
          { width: 12 },
          { width: 28 },
          { width: 11 },
          { width: 24 },
          { width: 16 },
        ];
        addExcelHeaderBlock(ws, 'Mẫu M4', ctx.examName, ctx.siteName, 'F', 'C', 'D', fontPt);
        ws.mergeCells('A6:F6');
        ws.getCell('A6').value = 'BIÊN BẢN GIAO ĐỀ THI CHO CÁN BỘ COI THI';
        ws.getCell('A6').font = { name: 'Times New Roman', size: fontPt + 1, bold: true };
        ws.getCell('A6').alignment = { horizontal: 'center' };
        ws.mergeCells('A7:F7');
        ws.getCell('A7').value = `Buổi thi thứ: ............. ngày thi: ${dp.full}`;
        ws.getCell('A7').font = { name: 'Times New Roman', size: fontPt, bold: true };
        ws.getCell('A7').alignment = { horizontal: 'center' };
        ws.mergeCells('A9:F9');
        ws.getCell('A9').value =
          'Họ tên người giao: ......................................... Chức vụ: ...................... Chữ ký: ................';
        ws.getCell('A9').font = { name: 'Times New Roman', size: fontPt };
        ws.mergeCells('A10:F10');
        ws.getCell('A10').value =
          'Đã tiến hành giao đề thi cho các Cán bộ Coi thi (Cán bộ Coi thi ghi tình trạng niêm phong túi đề thi)';
        ws.getCell('A10').font = { name: 'Times New Roman', size: fontPt };

        const h = ws.addRow(['TT', 'Phòng THI số', 'Họ tên người nhận', 'Số túi đề', 'Tình trạng niêm phong', 'Ký nhận']);
        h.height = 28;
        applyThinBorderRow(h, 6, fontPt, true);
        for (let i = 1; i <= 20; i += 1) {
          const r = ws.addRow([i, '', '', '', '', '']);
          r.height = 19;
          applyThinBorderRow(r, 6, fontPt, false, [1, 2, 4]);
        }
        const fRow = ws.rowCount + 2;
        ws.mergeCells(`A${fRow}:F${fRow}`);
        ws.getCell(`A${fRow}`).value =
          'Các hiện tượng đặc biệt (nếu có): ...............................................................................................';
        ws.getCell(`A${fRow}`).font = { name: 'Times New Roman', size: fontPt };
      } else if (tplId === 'M5') {
        ws.columns = [
          { width: 10 },
          { width: 11 },
          { width: 10 },
          { width: 11 },
          { width: 34 },
          { width: 16 },
        ];
        addExcelHeaderBlock(ws, 'Mẫu M5', ctx.examName, ctx.siteName, 'F', 'C', 'D', fontPt);
        ws.mergeCells('A6:F6');
        ws.getCell('A6').value = 'BIÊN BẢN THU BÀI THI';
        ws.getCell('A6').font = { name: 'Times New Roman', size: fontPt + 1, bold: true };
        ws.getCell('A6').alignment = { horizontal: 'center' };
        ws.mergeCells('A7:F7');
        ws.getCell('A7').value = `Buổi thi thứ: ............. ngày thi: ${dp.full}     Môn thi: ${subjectText}`;
        ws.getCell('A7').font = { name: 'Times New Roman', size: fontPt, bold: true };
        ws.getCell('A7').alignment = { horizontal: 'center' };
        ws.mergeCells('A9:F9');
        ws.getCell('A9').value =
          'Họ và tên người nhận bài thi: ................................................................................................';
        ws.getCell('A9').font = { name: 'Times New Roman', size: fontPt };
        ws.mergeCells('A10:F10');
        ws.getCell('A10').value =
          'Chức vụ Điểm thi: .......................................... Chữ ký: ..................................................';
        ws.getCell('A10').font = { name: 'Times New Roman', size: fontPt };

        const h = ws.addRow(['Phòng thi', 'Số đề thi thừa', 'Số bài THI', 'Số tờ giấy THI', 'Họ tên người nộp bài', 'Ký nộp']);
        h.height = 30;
        applyThinBorderRow(h, 6, fontPt, true);

        for (let i = 0; i < 11; i += 1) {
          const r1 = ws.addRow(['', '', '', '', 'Cán bộ Coi thi 1:', '']);
          const r2 = ws.addRow(['', '', '', '', 'Cán bộ Coi thi 2:', '']);
          r1.height = 18;
          r2.height = 18;
          applyThinBorderRow(r1, 6, fontPt - 0.5, false, [1, 2, 3, 4]);
          applyThinBorderRow(r2, 6, fontPt - 0.5, false, [1, 2, 3, 4]);
          const n1 = r1.number;
          const n2 = r2.number;
          ws.mergeCells(`A${n1}:A${n2}`);
          ws.mergeCells(`B${n1}:B${n2}`);
          ws.mergeCells(`C${n1}:C${n2}`);
          ws.mergeCells(`D${n1}:D${n2}`);
        }
      } else if (tplId === 'M6_M7') {
        ws.columns = [{ width: 22 }, { width: 22 }, { width: 22 }, { width: 24 }];
        addExcelHeaderBlock(ws, 'Mẫu M6', ctx.examName, ctx.siteName, 'D', 'B', 'C', fontPt - 1);
        const topLines = [
          { r: 6, v: 'BIÊN BẢN VI PHẠM CỦA HỌC SINH', bold: true, center: true },
          { r: 7, v: `Hồi ...... giờ ...... ngày ${dp.full}, trong giờ thi môn: ${subjectText}` },
          { r: 8, v: 'Họ và tên học sinh vi phạm: ..........................................................................................................' },
          { r: 9, v: 'Số báo danh: ..................................................., tại Phòng thi số: ....................................' },
          { r: 10, v: 'Hiện tượng: ....................................................................................................................................' },
          { r: 11, v: 'Tài liệu thu được: .........................................................................................................................' },
          { r: 12, v: 'Biện pháp đã giải quyết: ................................................................................................................' },
          { r: 13, v: 'Đề nghị hình thức kỷ luật: ...........................................................................................................' },
        ];
        for (const l of topLines) {
          ws.mergeCells(`A${l.r}:D${l.r}`);
          ws.getCell(`A${l.r}`).value = l.v;
          ws.getCell(`A${l.r}`).font = { name: 'Times New Roman', size: fontPt - 1, bold: l.bold };
          ws.getCell(`A${l.r}`).alignment = { horizontal: l.center ? 'center' : 'left' };
        }
        ['Học sinh vi phạm', 'Cán bộ Coi thi 1', 'Cán bộ Coi thi 2', 'Giám sát Coi thi'].forEach((t, i) => {
          const col = String.fromCharCode(65 + i);
          ws.getCell(`${col}15`).value = t;
          ws.getCell(`${col}15`).font = { name: 'Times New Roman', size: fontPt - 1, bold: true };
          ws.getCell(`${col}15`).alignment = { horizontal: 'center' };
          ws.getCell(`${col}16`).value = '(họ tên, chữ ký)';
          ws.getCell(`${col}16`).font = { name: 'Times New Roman', size: fontPt - 1.5, italic: true };
          ws.getCell(`${col}16`).alignment = { horizontal: 'center' };
        });

        ws.getCell('D18').value = 'Mẫu M7';
        ws.getCell('D18').font = { name: 'Times New Roman', size: fontPt - 1, bold: true };
        ws.getCell('D18').alignment = { horizontal: 'right' };
        ws.mergeCells('A19:B19');
        ws.getCell('A19').value = `UBND XÃ BA VÌ — KỲ THI: ${ctx.examName} — ĐIỂM THI: ${ctx.siteName}`;
        ws.getCell('A19').font = { name: 'Times New Roman', size: fontPt - 1, bold: true };
        ws.mergeCells('C19:D19');
        ws.getCell('C19').value = 'CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM - Độc lập – Tự do – Hạnh phúc';
        ws.getCell('C19').font = { name: 'Times New Roman', size: fontPt - 1, bold: true };
        ws.getCell('C19').alignment = { horizontal: 'center' };

        const botLines = [
          { r: 21, v: 'BIÊN BẢN VI PHẠM CỦA CÁN BỘ LÀM THI', bold: true, center: true },
          { r: 22, v: `Hồi ...... giờ ...... ngày ${dp.full}, trong giờ thi môn: ${subjectText}` },
          { r: 23, v: 'Họ và tên người vi phạm quy chế thi: ..........................................................................................' },
          { r: 24, v: 'Chức vụ, nơi công tác: ...................................................., Chức vụ trong Điểm thi: ......................' },
          { r: 25, v: 'Hiện tượng vi phạm: .....................................................................................................................' },
          { r: 26, v: 'Biện pháp đã giải quyết: ................................................................................................................' },
          { r: 27, v: 'Đề nghị hình thức kỷ luật: ...........................................................................................................' },
        ];
        for (const l of botLines) {
          ws.mergeCells(`A${l.r}:D${l.r}`);
          ws.getCell(`A${l.r}`).value = l.v;
          ws.getCell(`A${l.r}`).font = { name: 'Times New Roman', size: fontPt - 1, bold: l.bold };
          ws.getCell(`A${l.r}`).alignment = { horizontal: l.center ? 'center' : 'left' };
        }
        [
          ['Người vi phạm', '(họ tên, chữ ký)'],
          ['Người chứng kiến', '(họ tên, chữ ký)'],
          ['Giám sát thi', '(họ tên, chữ ký)'],
          ['Trưởng điểm thi', '(họ tên, ký và đóng dấu)'],
        ].forEach(([t, sub], i) => {
          const col = String.fromCharCode(65 + i);
          ws.getCell(`${col}29`).value = t;
          ws.getCell(`${col}29`).font = { name: 'Times New Roman', size: fontPt - 1, bold: true };
          ws.getCell(`${col}29`).alignment = { horizontal: 'center' };
          ws.getCell(`${col}30`).value = sub;
          ws.getCell(`${col}30`).font = { name: 'Times New Roman', size: fontPt - 1.5, italic: true };
          ws.getCell(`${col}30`).alignment = { horizontal: 'center' };
        });
      } else if (tplId === 'M8') {
        ws.columns = [{ width: 22 }, { width: 22 }, { width: 22 }, { width: 22 }];
        addExcelHeaderBlock(ws, 'Mẫu M8', ctx.examName, ctx.siteName, 'D', 'B', 'C', fontPt);
        ws.mergeCells('A6:D6');
        ws.getCell('A6').value = 'BIÊN BẢN VỀ SỰ VIỆC BẤT THƯỜNG XẢY RA TRONG PHÒNG THI';
        ws.getCell('A6').font = { name: 'Times New Roman', size: fontPt + 0.5, bold: true };
        ws.getCell('A6').alignment = { horizontal: 'center' };

        ws.mergeCells('A8:D8');
        ws.getCell('A8').value = `Hồi ............ giờ ........... phút ngày ${dp.day} tháng ${dp.month} năm ${dp.year}.`;
        ws.getCell('A8').font = { name: 'Times New Roman', size: fontPt };

        ws.mergeCells('A9:D9');
        ws.getCell('A9').value = `Trong giờ THI môn: ${subjectText}          Phòng thi số: ..................`;
        ws.getCell('A9').font = { name: 'Times New Roman', size: fontPt };

        ws.mergeCells('A10:D10');
        ws.getCell('A10').value =
          'đã xảy ra sự việc như sau: ...................................................................................................';
        ws.getCell('A10').font = { name: 'Times New Roman', size: fontPt };

        const dot = '.......................................................................................................................................';
        for (let r = 11; r <= 17; r += 1) {
          ws.mergeCells(`A${r}:D${r}`);
          ws.getCell(`A${r}`).value = dot;
          ws.getCell(`A${r}`).font = { name: 'Times New Roman', size: fontPt };
        }
        ws.mergeCells('A18:D18');
        ws.getCell('A18').value =
          'Biện pháp đã giải quyết: .......................................................................................................';
        ws.getCell('A18').font = { name: 'Times New Roman', size: fontPt };
        for (let r = 19; r <= 27; r += 1) {
          ws.mergeCells(`A${r}:D${r}`);
          ws.getCell(`A${r}`).value = dot;
          ws.getCell(`A${r}`).font = { name: 'Times New Roman', size: fontPt };
        }

        ['Cán bộ Coi thi số 1', 'Cán bộ Coi thi số 2', 'Giám sát Phòng thi', 'Trưởng Điểm thi'].forEach(
          (t, i) => {
            const col = String.fromCharCode(65 + i);
            ws.getCell(`${col}29`).value = t;
            ws.getCell(`${col}29`).font = { name: 'Times New Roman', size: fontPt - 0.5, bold: true };
            ws.getCell(`${col}29`).alignment = { horizontal: 'center' };
            ws.getCell(`${col}30`).value = '(họ tên, chữ ký)';
            ws.getCell(`${col}30`).font = { name: 'Times New Roman', size: fontPt - 1, italic: true };
            ws.getCell(`${col}30`).alignment = { horizontal: 'center' };
          }
        );
      } else if (tplId === 'M9') {
        ws.columns = [{ width: 44 }, { width: 44 }];
        addExcelHeaderBlock(ws, 'Mẫu M9', ctx.examName, ctx.siteName, 'B', 'A', 'B', fontPt);
        const rowsSpec = [
          { r: 6, v: 'BIÊN BẢN XÁC NHẬN NIÊM PHONG TÚI ĐỀ THI', bold: true, center: true },
          { r: 7, v: '(dùng tại Phòng thi)', italic: true, center: true },
          { r: 8, v: `Buổi thi thứ: ............. ngày thi: ${dp.full}`, bold: true, center: true },
          { r: 10, v: `Môn thi: ${subjectText}`, bold: true },
          { r: 11, v: 'Phòng thi số: .....................................................', bold: true },
          { r: 13, v: `Hồi: ......... giờ ...... ngày ${dp.day} tháng ${dp.month} năm ${dp.year};` },
          { r: 14, v: 'Xác nhận tình trạng niêm phong túi đề thi:', bold: true },
          { r: 15, v: '.......................................................................................................................................' },
          { r: 16, v: '.......................................................................................................................................' },
          { r: 17, v: '.......................................................................................................................................' },
          { r: 19, v: 'Họ tên, chữ ký của các học sinh chứng kiến:', bold: true },
          { r: 20, v: '1. Họ và tên học sinh thứ nhất: ......................................................................................' },
          { r: 21, v: 'Số báo danh: ..................................... chữ ký: ................................................................' },
          { r: 22, v: '2. Họ và tên học sinh thứ hai: ........................................................................................' },
          { r: 23, v: 'Số báo danh: ..................................... chữ ký: ................................................................' },
        ];
        for (const item of rowsSpec) {
          ws.mergeCells(`A${item.r}:B${item.r}`);
          ws.getCell(`A${item.r}`).value = item.v;
          ws.getCell(`A${item.r}`).font = {
            name: 'Times New Roman',
            size: fontPt,
            bold: item.bold,
            italic: item.italic,
          };
          ws.getCell(`A${item.r}`).alignment = { horizontal: item.center ? 'center' : 'left' };
          ws.getRow(item.r).height = 22;
        }
        ws.getCell('A25').value = 'CÁN BỘ COI THI SỐ 1';
        ws.getCell('A25').font = { name: 'Times New Roman', size: fontPt, bold: true };
        ws.getCell('A25').alignment = { horizontal: 'center' };
        ws.getCell('B25').value = 'CÁN BỘ COI THI SỐ 2';
        ws.getCell('B25').font = { name: 'Times New Roman', size: fontPt, bold: true };
        ws.getCell('B25').alignment = { horizontal: 'center' };
        ws.getCell('A26').value = '(Họ tên và chữ ký)';
        ws.getCell('A26').font = { name: 'Times New Roman', size: fontPt - 1, italic: true };
        ws.getCell('A26').alignment = { horizontal: 'center' };
        ws.getCell('B26').value = '(Họ tên và chữ ký)';
        ws.getCell('B26').font = { name: 'Times New Roman', size: fontPt - 1, italic: true };
        ws.getCell('B26').alignment = { horizontal: 'center' };
      } else if (tplId === 'M10') {
        ws.columns = [
          { width: 11 },
          { width: 9 },
          { width: 22 },
          { width: 32 },
          { width: 28 },
          { width: 32 },
        ];
        addExcelHeaderBlock(ws, 'Mẫu M10', ctx.examName, ctx.siteName, 'F', 'C', 'D', fontPt);
        ws.mergeCells('D5:F5');
        ws.getCell('D5').value = 'BIÊN BẢN NIÊM PHONG, MỞ NIÊM PHONG';
        ws.getCell('D5').font = { name: 'Times New Roman', size: fontPt, bold: true };
        ws.getCell('D5').alignment = { horizontal: 'center' };
        ws.mergeCells('D6:F6');
        ws.getCell('D6').value = 'TỦ ĐỰNG ĐỀ THI, BÀI THI';
        ws.getCell('D6').font = { name: 'Times New Roman', size: fontPt, bold: true };
        ws.getCell('D6').alignment = { horizontal: 'center' };

        const h = ws.addRow([
          'Ngày tháng',
          'Giờ',
          'Hiện trạng trước khi mở niêm phong',
          'Lý do mở niêm phong',
          'Họ tên, chữ ký người chứng kiến',
          'Ghi chú',
        ]);
        h.height = 34;
        applyThinBorderRow(h, 6, fontPt - 0.5, true);
        const noteText =
          'Sau khi mở niêm phong tủ đã tiến hành niêm phong lại vào hồi ............... cùng ngày.';
        for (let i = 0; i < 6; i += 1) {
          const r = ws.addRow(['', '', '', '', '', noteText]);
          r.height = 42;
          applyThinBorderRow(r, 6, fontPt - 1, false, [1, 2]);
        }
        const sRow = ws.rowCount + 2;
        ws.mergeCells(`E${sRow}:F${sRow}`);
        ws.getCell(`E${sRow}`).value = 'TRƯỞNG ĐIỂM THI';
        ws.getCell(`E${sRow}`).font = { name: 'Times New Roman', size: fontPt, bold: true };
        ws.getCell(`E${sRow}`).alignment = { horizontal: 'center' };
        ws.mergeCells(`E${sRow + 1}:F${sRow + 1}`);
        ws.getCell(`E${sRow + 1}`).value = '(Ký và ghi rõ họ tên)';
        ws.getCell(`E${sRow + 1}`).font = { name: 'Times New Roman', size: fontPt - 1, italic: true };
        ws.getCell(`E${sRow + 1}`).alignment = { horizontal: 'center' };
      } else if (tplId === 'M11') {
        ws.columns = [
          { width: 11 },
          { width: 18 },
          { width: 22 },
          { width: 36 },
          { width: 14 },
          { width: 24 },
        ];
        addExcelHeaderBlock(ws, 'Mẫu M11', ctx.examName, ctx.siteName, 'F', 'C', 'D', fontPt);
        ws.mergeCells('D5:F5');
        ws.getCell('D5').value = 'BIÊN BẢN TRỰC';
        ws.getCell('D5').font = { name: 'Times New Roman', size: fontPt, bold: true };
        ws.getCell('D5').alignment = { horizontal: 'center' };
        ws.mergeCells('D6:F6');
        ws.getCell('D6').value = 'BẢO MẬT ĐỀ THI, BÀI THI';
        ws.getCell('D6').font = { name: 'Times New Roman', size: fontPt, bold: true };
        ws.getCell('D6').alignment = { horizontal: 'center' };

        const h = ws.addRow([
          'Ngày',
          'Từ (h) - đến (h)',
          'Họ tên người trực',
          'Tình hình trong thời gian trực',
          'Ký bàn giao',
          'Họ tên, chữ ký người nhận ca trực',
        ]);
        h.height = 30;
        applyThinBorderRow(h, 6, fontPt - 0.5, true);
        for (let i = 0; i < 12; i += 1) {
          const r = ws.addRow(['', '......h.... - ......h....', '', '', '', '']);
          r.height = 20;
          applyThinBorderRow(r, 6, fontPt - 1, false, [1, 2]);
        }
        const sRow = ws.rowCount + 2;
        ws.mergeCells(`E${sRow}:F${sRow}`);
        ws.getCell(`E${sRow}`).value = 'TRƯỞNG ĐIỂM THI';
        ws.getCell(`E${sRow}`).font = { name: 'Times New Roman', size: fontPt, bold: true };
        ws.getCell(`E${sRow}`).alignment = { horizontal: 'center' };
        ws.mergeCells(`E${sRow + 1}:F${sRow + 1}`);
        ws.getCell(`E${sRow + 1}`).value = '(ký và ghi rõ họ tên)';
        ws.getCell(`E${sRow + 1}`).font = { name: 'Times New Roman', size: fontPt - 1, italic: true };
        ws.getCell(`E${sRow + 1}`).alignment = { horizontal: 'center' };
      } else if (tplId === 'M12') {
        ws.columns = [
          { width: 7 },
          { width: 12 },
          { width: 13 },
          { width: 28 },
          { width: 15 },
          { width: 22 },
        ];
        addExcelHeaderBlock(ws, 'Mẫu M12', ctx.examName, ctx.siteName, 'F', 'C', 'D', fontPt);
        ws.mergeCells('A6:F6');
        ws.getCell('A6').value = 'DANH SÁCH HỌC SINH VI PHẠM BỊ HUỶ KẾT QUẢ BÀI THI';
        ws.getCell('A6').font = { name: 'Times New Roman', size: fontPt + 0.5, bold: true };
        ws.getCell('A6').alignment = { horizontal: 'center' };
        ws.mergeCells('A7:F7');
        ws.getCell('A7').value = `Buổi thi thứ: ............. ngày thi: ${dp.full}`;
        ws.getCell('A7').font = { name: 'Times New Roman', size: fontPt, bold: true };
        ws.getCell('A7').alignment = { horizontal: 'center' };

        const h = ws.addRow(['TT', 'Phòng thi', 'SBD', 'Họ và tên', 'Ngày sinh', 'Ghi chú']);
        h.height = 28;
        applyThinBorderRow(h, 6, fontPt, true);
        for (let i = 1; i <= 5; i += 1) {
          const r = ws.addRow([i, '', '', '', '', '']);
          r.height = 24;
          applyThinBorderRow(r, 6, fontPt, false, [1, 2, 3, 5]);
        }
        const sumRow = ws.rowCount + 2;
        ws.mergeCells(`A${sumRow}:F${sumRow}`);
        ws.getCell(`A${sumRow}`).value = 'Danh sách này có .............. học sinh.';
        ws.getCell(`A${sumRow}`).font = { name: 'Times New Roman', size: fontPt };

        const sRow = sumRow + 2;
        ws.mergeCells(`A${sRow}:C${sRow}`);
        ws.getCell(`A${sRow}`).value = 'THƯ KÝ ĐIỂM THI';
        ws.getCell(`A${sRow}`).font = { name: 'Times New Roman', size: fontPt, bold: true };
        ws.getCell(`A${sRow}`).alignment = { horizontal: 'center' };
        ws.mergeCells(`D${sRow}:F${sRow}`);
        ws.getCell(`D${sRow}`).value = 'TRƯỞNG ĐIỂM THI';
        ws.getCell(`D${sRow}`).font = { name: 'Times New Roman', size: fontPt, bold: true };
        ws.getCell(`D${sRow}`).alignment = { horizontal: 'center' };

        ws.mergeCells(`A${sRow + 1}:C${sRow + 1}`);
        ws.getCell(`A${sRow + 1}`).value = '(Ký và ghi rõ họ tên)';
        ws.getCell(`A${sRow + 1}`).font = { name: 'Times New Roman', size: fontPt - 1, italic: true };
        ws.getCell(`A${sRow + 1}`).alignment = { horizontal: 'center' };
        ws.mergeCells(`D${sRow + 1}:F${sRow + 1}`);
        ws.getCell(`D${sRow + 1}`).value = '(Ký và ghi rõ họ tên)';
        ws.getCell(`D${sRow + 1}`).font = { name: 'Times New Roman', size: fontPt - 1, italic: true };
        ws.getCell(`D${sRow + 1}`).alignment = { horizontal: 'center' };
      } else {
        // M13
        ws.columns = [
          { width: 6 },
          { width: 10 },
          { width: 11 },
          { width: 12 },
          { width: 26 },
          { width: 14 },
          { width: 22 },
        ];
        addExcelHeaderBlock(ws, 'Mẫu M13', ctx.examName, ctx.siteName, 'G', 'C', 'D', fontPt);
        ws.mergeCells('A6:G6');
        ws.getCell('A6').value = 'DANH SÁCH HỌC SINH VẮNG THI';
        ws.getCell('A6').font = { name: 'Times New Roman', size: fontPt + 0.5, bold: true };
        ws.getCell('A6').alignment = { horizontal: 'center' };
        ws.mergeCells('A7:G7');
        ws.getCell('A7').value = `Buổi thi thứ: ............. ngày thi: ${dp.full}`;
        ws.getCell('A7').font = { name: 'Times New Roman', size: fontPt, bold: true };
        ws.getCell('A7').alignment = { horizontal: 'center' };

        const h = ws.addRow(['TT', 'Môn', 'Phòng thi', 'SBD', 'Họ và tên', 'Ngày sinh', 'Lý do vắng thi']);
        h.height = 28;
        applyThinBorderRow(h, 7, fontPt, true);
        for (let i = 1; i <= 10; i += 1) {
          const r = ws.addRow([i, '', '', '', '', '', '']);
          r.height = 22;
          applyThinBorderRow(r, 7, fontPt, false, [1, 2, 3, 4, 6]);
        }
        const sumRow = ws.rowCount + 2;
        ws.mergeCells(`A${sumRow}:G${sumRow}`);
        ws.getCell(`A${sumRow}`).value = 'Danh sách này có .............. học sinh.';
        ws.getCell(`A${sumRow}`).font = { name: 'Times New Roman', size: fontPt };

        const sRow = sumRow + 2;
        ws.mergeCells(`A${sRow}:C${sRow}`);
        ws.getCell(`A${sRow}`).value = 'THƯ KÝ ĐIỂM THI';
        ws.getCell(`A${sRow}`).font = { name: 'Times New Roman', size: fontPt, bold: true };
        ws.getCell(`A${sRow}`).alignment = { horizontal: 'center' };
        ws.mergeCells(`D${sRow}:G${sRow}`);
        ws.getCell(`D${sRow}`).value = 'TRƯỞNG ĐIỂM THI';
        ws.getCell(`D${sRow}`).font = { name: 'Times New Roman', size: fontPt, bold: true };
        ws.getCell(`D${sRow}`).alignment = { horizontal: 'center' };

        ws.mergeCells(`A${sRow + 1}:C${sRow + 1}`);
        ws.getCell(`A${sRow + 1}`).value = '(Ký và ghi rõ họ tên)';
        ws.getCell(`A${sRow + 1}`).font = { name: 'Times New Roman', size: fontPt - 1, italic: true };
        ws.getCell(`A${sRow + 1}`).alignment = { horizontal: 'center' };
        ws.mergeCells(`D${sRow + 1}:G${sRow + 1}`);
        ws.getCell(`D${sRow + 1}`).value = '(Ký và ghi rõ họ tên)';
        ws.getCell(`D${sRow + 1}`).font = { name: 'Times New Roman', size: fontPt - 1, italic: true };
        ws.getCell(`D${sRow + 1}`).alignment = { horizontal: 'center' };
      }
    }
  }

  const buffer = await wb.xlsx.writeBuffer();
  return new Blob([buffer], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
}

export async function exportExamMinutesExcel(
  examName: string,
  contexts: MinutesExportContext[],
  templateIds: ExamMinutesTemplateId[],
  fontSize: ExportFontSize = 13
): Promise<void> {
  const blob = await buildExamMinutesExcelBlob(contexts, templateIds, fontSize);
  saveAs(blob, `Bo_bien_ban_thi_${sanitizeFileName(examName)}.xlsx`);
}
