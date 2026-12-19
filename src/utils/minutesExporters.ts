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
import type { Exam, ExamScheduleItem, ExamSite, ExportFontSize } from '../types/exam';
import { formatDateVN } from './examAlgorithms';
import {
  ALL_SITES,
  formatScheduleSubjectLabel,
  normalizeExam,
  normalizeSessionLabel,
} from './examDefaults';
import {
  A4_STD_MARGINS_MM,
  CELL_BORDERS,
  drawPdfDottedLine,
  EXCEL_A4_STD_MARGINS,
  makeDocxCell,
  makeDocxDottedParagraph,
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
  | 'M13'
  | 'M14';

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
    title: 'Biên bản về sự việc bất thường xảy ra trong phòng thi',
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
  {
    id: 'M14',
    code: 'Mẫu M14',
    title: 'Lịch trống của điểm thi (Hiệu lệnh trống)',
    orientation: 'portrait',
    hasSubject: false,
  },
];

export interface AttachedMinutesDocument {
  id: string;
  title: string;
  subtitle: string;
  url: string;
  downloadFileName: string;
}

export const ATTACHED_MINUTES_DOCUMENTS: AttachedMinutesDocument[] = [
  {
    id: 'reg_proctor',
    title: 'Quy định đối với cán bộ coi thi',
    subtitle: 'Bản gốc PDF (Thông tư 17/2023/TT-BGDĐT) · Giữ nguyên nội dung',
    url: '/assets/aistudio/Quy___nh_V_i_c_n_b__coi_thi_404b147c.pdf',
    downloadFileName: 'Quy_dinh_doi_voi_can_bo_coi_thi.pdf',
  },
  {
    id: 'reg_candidate',
    title: 'Quy định đối với thí sinh dự thi',
    subtitle: 'Bản gốc PDF (Vận dụng Thông tư 17/2023/TT-BGDĐT) · Giữ nguyên nội dung',
    url: '/assets/aistudio/Quy___nh_V_i_th__sinh_d__thi_87cf7857.pdf',
    downloadFileName: 'Quy_dinh_doi_voi_thi_sinh_du_thi.pdf',
  },
];

export async function fetchAttachedMinutesBlob(doc: AttachedMinutesDocument): Promise<Blob> {
  const res = await fetch(doc.url);
  if (!res.ok) {
    throw new Error(`Không thể tải tệp gốc "${doc.title}" (HTTP ${res.status}).`);
  }
  return res.blob();
}

export async function downloadAttachedMinutesDoc(doc: AttachedMinutesDocument): Promise<void> {
  const blob = await fetchAttachedMinutesBlob(doc);
  saveAs(blob, doc.downloadFileName);
}

export interface MinutesExportContext {
  examName: string;
  siteName: ExamSite | string;
  examDate: string; // YYYY-MM-DD or ''
  subjectName: string;
  schedules?: ExamScheduleItem[];
}

export interface DrumCommandRow {
  time: string;
  content: string;
  signal: string;
}

function parseTimeToMinutes(hhmm: string): number {
  const match = (hhmm || '07:30').trim().match(/^(\d{1,2}):(\d{2})$/);
  if (!match) return 7 * 60 + 30;
  const h = Number(match[1]);
  const m = Number(match[2]);
  if (Number.isNaN(h) || Number.isNaN(m)) return 7 * 60 + 30;
  return h * 60 + m;
}

function formatTimeFromMinutes(totalMinutes: number): string {
  const wrapped = ((totalMinutes % 1440) + 1440) % 1440;
  const h = Math.floor(wrapped / 60);
  const m = wrapped % 60;
  return `${String(h).padStart(2, '0')}:${String(m).padStart(2, '0')}`;
}

export function buildDrumCommandRows(
  startTime: string,
  durationMinutes: number
): DrumCommandRow[] {
  const distributeMin = parseTimeToMinutes(startTime);
  const duration = Math.max(0, Number(durationMinutes) || 0);
  const beginWorkMin = distributeMin + 5;
  const warnFiveMin = beginWorkMin + Math.max(0, duration - 5);
  const endWorkMin = beginWorkMin + duration;

  return [
    {
      time: formatTimeFromMinutes(distributeMin - 45),
      content: 'Trống báo',
      signal: '01 hồi trống',
    },
    {
      time: formatTimeFromMinutes(distributeMin - 30),
      content: 'Gọi thí sinh vào phòng thi',
      signal: '05 tiếng',
    },
    {
      time: formatTimeFromMinutes(distributeMin),
      content: 'Giám thị phát đề cho thí sinh',
      signal: '03 tiếng',
    },
    {
      time: formatTimeFromMinutes(beginWorkMin),
      content: 'Bắt đầu tính giờ làm bài',
      signal: '01 tiếng',
    },
    {
      time: formatTimeFromMinutes(warnFiveMin),
      content: 'Báo còn 05 phút làm bài',
      signal: '01 tiếng',
    },
    {
      time: formatTimeFromMinutes(endWorkMin),
      content: 'Hết giờ làm bài, giám thị thu bài',
      signal: '01 hồi trống',
    },
  ];
}

export function sortSchedulesForDrum(schedules: ExamScheduleItem[]): ExamScheduleItem[] {
  return [...schedules].sort((a, b) => {
    const cmpDate = (a.examDate || '').localeCompare(b.examDate || '');
    if (cmpDate !== 0) return cmpDate;
    const cmpTime = parseTimeToMinutes(a.startTime) - parseTimeToMinutes(b.startTime);
    if (cmpTime !== 0) return cmpTime;
    const cmpLevel = (a.level || '').localeCompare(b.level || '', 'vi');
    if (cmpLevel !== 0) return cmpLevel;
    return (a.subjectName || '').localeCompare(b.subjectName || '', 'vi');
  });
}

function getDrumSchedulesForContext(ctx: MinutesExportContext): ExamScheduleItem[] {
  if (ctx.schedules && ctx.schedules.length > 0) {
    return sortSchedulesForDrum(ctx.schedules);
  }
  return [
    {
      id: 'fallback_drum',
      subjectName: ctx.subjectName || 'Toán',
      level: 'Cả hai',
      grade: 'Tất cả',
      examDate: ctx.examDate,
      session: 'Buổi sáng',
      startTime: '07:30',
      durationMinutes: 90,
      sites: [],
    },
  ];
}

function formatDrumScheduleSubtitle(sched: ExamScheduleItem): string {
  const name = formatScheduleSubjectLabel(sched);
  const dateStr = sched.examDate ? formatDateVN(sched.examDate) : '............';
  const sessionStr = normalizeSessionLabel(sched.session);
  const gradePart = sched.grade ? ` – Khối: ${sched.grade}` : '';
  return `Môn: ${name}${gradePart} | Ngày ${dateStr} (${sessionStr}) – Làm bài: ${sched.durationMinutes} phút`;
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
      const siteSchedules = sortSchedulesForDrum(
        subjects.filter((s) => s.sites.includes(site))
      );
      contexts.push({
        examName: normalized.name,
        siteName: site,
        examDate: sched.examDate,
        subjectName: sched.subjectName,
        schedules: siteSchedules,
      });
    }
  }

  if (contexts.length === 0) {
    contexts.push({
      examName: normalized.name,
      siteName: ALL_SITES[0],
      examDate: normalized.examDate,
      subjectName: normalized.subject || 'Toán',
      schedules: sortSchedulesForDrum(subjects),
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
  marginLeft: number,
  marginRight: number,
  fontPt: number
): number {
  const pageW = doc.internal.pageSize.getWidth();
  const contentW = pageW - marginLeft - marginRight;
  const lineH = Math.max(3.8, fontPt * 0.4);

  // Top-right template code
  doc.setFont(PDF_FONT_FAMILY, 'bold');
  doc.setFontSize(fontPt);
  doc.text(codeLabel, pageW - marginRight, startY, { align: 'right' });

  const y0 = startY + lineH;
  const leftMaxW = contentW * 0.42;
  const rightMaxW = contentW * 0.56;
  const leftCenterX = marginLeft + leftMaxW / 2;
  const rightCenterX = marginLeft + contentW - rightMaxW / 2;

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

  return Math.max(ly, mottoY + lineH) + 2;
}

function drawFourSignaturesPdf(
  doc: jsPDF,
  cols: { title: string; subtitle: string }[],
  y: number,
  marginLeft: number,
  marginRight: number,
  fontPt: number
): void {
  const pageW = doc.internal.pageSize.getWidth();
  const contentW = pageW - marginLeft - marginRight;
  const colW = contentW / cols.length;
  const lineH = Math.max(3.8, fontPt * 0.4);

  cols.forEach((col, i) => {
    const cx = marginLeft + colW * i + colW / 2;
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
  const marginLeft = A4_STD_MARGINS_MM.left;
  const marginRight = A4_STD_MARGINS_MM.right;
  const topY = A4_STD_MARGINS_MM.top;
  const bottomY = A4_STD_MARGINS_MM.bottom;
  const xEnd = pageW - marginRight;
  const contentW = pageW - marginLeft - marginRight;
  const contentCenterX = marginLeft + contentW / 2;

  const dp = extractDatePartsVN(ctx.examDate);
  const subjectText = ctx.subjectName || '........................';

  // Standard 13/14pt for spacious prose forms; lightly compacted on 20-row/dual forms to fit 1 A4 page strictly
  const fullPt = fontSize === 14 ? 13.5 : 12.8;
  const densePt = fontSize === 14 ? 11.5 : 10.8;
  const tablePt = fontSize === 14 ? 9.6 : 9.1;

  if (tplId === 'M1') {
    let y = drawMinutesPdfHeader(doc, 'Mẫu M1', ctx.examName, ctx.siteName, topY, marginLeft, marginRight, densePt);

    doc.setFont(PDF_FONT_FAMILY, 'bold');
    doc.setFontSize(densePt);
    doc.text(`Buổi thi thứ: ............. ngày thi: ${dp.full}`, contentCenterX, y, { align: 'center' });
    y += 6;

    doc.text('DANH SÁCH CÁN BỘ COI THI VẮNG MẶT', contentCenterX, y, { align: 'center' });
    y += 2.2;

    autoTable(doc, {
      startY: y,
      margin: { left: marginLeft, right: marginRight, bottom: bottomY },
      head: [['TT', 'Họ và tên', 'Đơn vị công tác', 'Lý do vắng']],
      body: Array.from({ length: 10 }, (_, i) => [`${i + 1}.`, '', '', '']),
      theme: 'grid',
      styles: {
        font: PDF_FONT_FAMILY,
        fontSize: tablePt,
        textColor: [0, 0, 0],
        lineColor: [0, 0, 0],
        lineWidth: 0.2,
        cellPadding: { top: 1.4, bottom: 1.4, left: 2, right: 2 },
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

    y = (doc as unknown as { lastAutoTable: { finalY: number } }).lastAutoTable.finalY + 6;
    doc.setFont(PDF_FONT_FAMILY, 'bold');
    doc.setFontSize(densePt);
    doc.text('DANH SÁCH CÁN BỘ COI THI ĐƯỢC BỔ SUNG', contentCenterX, y, { align: 'center' });
    y += 2.2;

    autoTable(doc, {
      startY: y,
      margin: { left: marginLeft, right: marginRight, bottom: bottomY },
      head: [['TT', 'Họ và tên', 'Đơn vị công tác', 'Ghi chú']],
      body: Array.from({ length: 10 }, (_, i) => [`${i + 1}.`, '', '', '']),
      theme: 'grid',
      styles: {
        font: PDF_FONT_FAMILY,
        fontSize: tablePt,
        textColor: [0, 0, 0],
        lineColor: [0, 0, 0],
        lineWidth: 0.2,
        cellPadding: { top: 1.4, bottom: 1.4, left: 2, right: 2 },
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
    doc.setFontSize(tablePt);
    const labelPrefix = 'Ghi chú: ';
    doc.text(labelPrefix, marginLeft, y);
    const wPrefix = doc.getTextWidth(labelPrefix);
    doc.setFont(PDF_FONT_FAMILY, 'italic');
    doc.text('chỉ ghi những biến động về Cán bộ Coi thi so với buổi thi trước', marginLeft + wPrefix, y);
    return;
  }

  if (tplId === 'M2') {
    let y = drawMinutesPdfHeader(doc, 'Mẫu M2', ctx.examName, ctx.siteName, topY, marginLeft, marginRight, densePt);

    doc.setFont(PDF_FONT_FAMILY, 'bold');
    doc.setFontSize(densePt + 0.5);
    doc.text('BIÊN BẢN PHÂN CÔNG COI THI, GIÁM SÁT', contentCenterX, y + 0.5, { align: 'center' });
    doc.text('VÀ CÁCH ĐÁNH SỐ BÁO DANH TRONG PHÒNG THI', contentCenterX, y + 5, { align: 'center' });
    y += 10.5;

    doc.setFontSize(densePt);
    doc.text(`Buổi thi thứ: ............. ngày thi: ${dp.full}`, contentCenterX, y, { align: 'center' });
    y += 5.5;

    drawPdfDottedLine(doc, marginLeft + 2, xEnd, y, densePt - 0.5, [
      { label: '1. Cách đánh số báo danh: Cách ' },
    ]);
    y += 5;
    doc.setFont(PDF_FONT_FAMILY, 'normal');
    doc.setFontSize(densePt - 0.5);
    doc.text('2. Coi thi, Giám sát:', marginLeft + 2, y);
    y += 2.5;

    autoTable(doc, {
      startY: y,
      margin: { left: marginLeft, right: marginRight, bottom: bottomY + 12 },
      head: [['TT', 'Phòng thi số', 'Họ tên Cán bộ Coi thi 1', 'Họ tên Cán bộ Coi thi 2', 'Họ tên Giám sát']],
      body: Array.from({ length: 20 }, (_, i) => [String(i + 1), '', '', '', '']),
      theme: 'grid',
      styles: {
        font: PDF_FONT_FAMILY,
        fontSize: tablePt,
        textColor: [0, 0, 0],
        lineColor: [0, 0, 0],
        lineWidth: 0.2,
        cellPadding: { top: 1.05, bottom: 1.05, left: 1.5, right: 1.5 },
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

    y = (doc as unknown as { lastAutoTable: { finalY: number } }).lastAutoTable.finalY + 5;
    const signX = xEnd - 35;
    doc.setFont(PDF_FONT_FAMILY, 'bold');
    doc.setFontSize(densePt);
    doc.text('TRƯỞNG ĐIỂM THI', signX, y, { align: 'center' });
    doc.setFont(PDF_FONT_FAMILY, 'italic');
    doc.text('(Họ tên và chữ ký)', signX, y + 4.2, { align: 'center' });
    return;
  }

  if (tplId === 'M3') {
    let y = drawMinutesPdfHeader(doc, 'Mẫu M3', ctx.examName, ctx.siteName, topY, marginLeft, marginRight, fullPt);

    doc.setFont(PDF_FONT_FAMILY, 'bold');
    doc.setFontSize(fullPt + 0.5);
    doc.text('BIÊN BẢN XÁC NHẬN NIÊM PHONG BỘ ĐỀ THI', contentCenterX, y + 2.5, { align: 'center' });
    y += 8.5;

    doc.setFontSize(fullPt);
    doc.text(`Buổi thi thứ: ............. ngày thi: ${dp.full}`, contentCenterX, y, { align: 'center' });
    y += 8;

    doc.setFont(PDF_FONT_FAMILY, 'normal');
    doc.setFontSize(fullPt);
    const intro = `Hồi: ...... giờ ...... ngày ${dp.day} tháng ${dp.month} năm ${dp.year}; tại phòng làm việc chung của Điểm thi.`;
    const wrappedIntro = doc.splitTextToSize(intro, contentW) as string[];
    for (const seg of wrappedIntro) {
      doc.text(seg, marginLeft, y);
      y += 6.6;
    }

    drawPdfDottedLine(doc, marginLeft, xEnd, y, fullPt, [{ label: '1. Họ và tên Cán bộ Coi thi: ' }]);
    y += 6.8;
    drawPdfDottedLine(doc, marginLeft + 5, xEnd, y, fullPt, [{ label: 'Đơn vị công tác: ' }]);
    y += 6.8;
    drawPdfDottedLine(doc, marginLeft, xEnd, y, fullPt, [{ label: '2. Họ và tên Cán bộ Coi thi: ' }]);
    y += 6.8;
    drawPdfDottedLine(doc, marginLeft + 5, xEnd, y, fullPt, [{ label: 'Đơn vị công tác: ' }]);
    y += 6.8;
    drawPdfDottedLine(doc, marginLeft, xEnd, y, fullPt, [{ label: '3. Họ và tên giám sát thi: ' }]);
    y += 6.8;
    drawPdfDottedLine(doc, marginLeft + 5, xEnd, y, fullPt, [{ label: 'Đơn vị công tác: ' }]);
    y += 7.5;

    doc.setFont(PDF_FONT_FAMILY, 'bold');
    doc.setFontSize(fullPt);
    doc.text('Xác nhận tình trạng niêm phong Gói đựng đề thi:', marginLeft, y);
    y += 6.8;
    for (let i = 0; i < 3; i += 1) {
      drawPdfDottedLine(doc, marginLeft, xEnd, y, fullPt, [{ label: '' }]);
      y += 6.8;
    }

    y += 1.5;
    doc.setFont(PDF_FONT_FAMILY, 'normal');
    doc.setFontSize(fullPt);
    doc.text('Họ tên, chữ ký của các thành viên chứng kiến:', marginLeft, y);
    y += 6.8;
    for (let i = 0; i < 3; i += 1) {
      drawPdfDottedLine(doc, marginLeft, xEnd, y, fullPt, [{ label: '' }]);
      y += 6.8;
    }

    y += 4;
    const signX = xEnd - 36;
    doc.setFont(PDF_FONT_FAMILY, 'italic');
    doc.setFontSize(fullPt);
    doc.text(`Ba Vì, ngày ${dp.day} tháng ${dp.month} năm ${dp.year}`, signX, y, { align: 'center' });
    doc.setFont(PDF_FONT_FAMILY, 'bold');
    doc.text('TRƯỞNG ĐIỂM THI', signX, y + 5, { align: 'center' });
    doc.setFont(PDF_FONT_FAMILY, 'italic');
    doc.text('(Họ tên và chữ ký)', signX, y + 10, { align: 'center' });
    return;
  }

  if (tplId === 'M4') {
    let y = drawMinutesPdfHeader(doc, 'Mẫu M4', ctx.examName, ctx.siteName, topY, marginLeft, marginRight, densePt);

    doc.setFont(PDF_FONT_FAMILY, 'bold');
    doc.setFontSize(densePt + 0.5);
    doc.text('BIÊN BẢN', contentCenterX, y + 0.5, { align: 'center' });
    doc.text('GIAO ĐỀ THI CHO CÁN BỘ COI THI', contentCenterX, y + 5, { align: 'center' });
    y += 10;

    doc.setFontSize(densePt);
    doc.text(`Buổi thi thứ: ............. ngày thi: ${dp.full}`, contentCenterX, y, { align: 'center' });
    y += 6;

    const linePt = Math.min(densePt - 0.5, 10.2);
    drawPdfDottedLine(doc, marginLeft, xEnd, y, linePt, [
      { label: 'Họ tên người giao: ', stopFraction: 0.46 },
      { label: 'Chức vụ: ', stopFraction: 0.76 },
      { label: 'Chữ ký: ', stopFraction: 1.0 },
    ]);
    y += 5.2;
    doc.setFont(PDF_FONT_FAMILY, 'normal');
    doc.setFontSize(linePt);
    doc.text('Đã tiến hành giao đề thi cho các Cán bộ Coi thi ', marginLeft, y);
    const wIntro = doc.getTextWidth('Đã tiến hành giao đề thi cho các Cán bộ Coi thi ');
    doc.setFont(PDF_FONT_FAMILY, 'italic');
    doc.text('(Cán bộ Coi thi ghi tình trạng niêm phong túi đề thi)', marginLeft + wIntro, y);
    y += 3.5;

    autoTable(doc, {
      startY: y,
      margin: { left: marginLeft, right: marginRight, bottom: bottomY + 6 },
      head: [['TT', 'Phòng thi số', 'Họ tên người nhận', 'Số túi đề', 'Tình trạng niêm phong', 'Ký nhận']],
      body: Array.from({ length: 20 }, (_, i) => [String(i + 1), '', '', '', '', '']),
      theme: 'grid',
      styles: {
        font: PDF_FONT_FAMILY,
        fontSize: tablePt,
        textColor: [0, 0, 0],
        lineColor: [0, 0, 0],
        lineWidth: 0.2,
        cellPadding: { top: 1.05, bottom: 1.05, left: 1.5, right: 1.5 },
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

    y = (doc as unknown as { lastAutoTable: { finalY: number } }).lastAutoTable.finalY + 5.5;
    drawPdfDottedLine(doc, marginLeft, xEnd, y, linePt, [
      { label: 'Các hiện tượng đặc biệt (nếu có): ' },
    ]);
    return;
  }

  if (tplId === 'M5') {
    let y = drawMinutesPdfHeader(doc, 'Mẫu M5', ctx.examName, ctx.siteName, topY, marginLeft, marginRight, densePt);

    doc.setFont(PDF_FONT_FAMILY, 'bold');
    doc.setFontSize(densePt + 0.5);
    doc.text('BIÊN BẢN THU BÀI THI', contentCenterX, y + 0.5, { align: 'center' });
    y += 5.5;

    doc.setFontSize(densePt);
    doc.text(`Buổi thi thứ: ............. ngày thi: ${dp.full}     Môn thi: ${subjectText}`, contentCenterX, y, {
      align: 'center',
    });
    y += 6;

    const linePt = Math.min(densePt - 0.5, 10.2);
    drawPdfDottedLine(doc, marginLeft, xEnd, y, linePt, [
      { label: 'Họ và tên người nhận bài thi: ' },
    ]);
    y += 5.2;
    drawPdfDottedLine(doc, marginLeft, xEnd, y, linePt, [
      { label: 'Chức vụ Điểm thi: ', stopFraction: 0.54 },
      { label: 'Chữ ký: ', stopFraction: 1.0 },
    ]);
    y += 3.5;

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
      margin: { left: marginLeft, right: marginRight, bottom: bottomY },
      head: [['Phòng thi', 'Số đề thi thừa', 'Số bài thi', 'Số tờ giấy thi', 'Họ tên người nộp bài', 'Ký nộp']],
      body: bodyRows,
      theme: 'grid',
      styles: {
        font: PDF_FONT_FAMILY,
        fontSize: tablePt,
        textColor: [0, 0, 0],
        lineColor: [0, 0, 0],
        lineWidth: 0.2,
        cellPadding: { top: 1.05, bottom: 1.05, left: 1.5, right: 1.5 },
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
    const pt67 = fontSize === 14 ? 10.2 : 9.6;
    const step67 = fontSize === 14 ? 5.1 : 4.9;
    // Top half: Mẫu M6
    let y = drawMinutesPdfHeader(doc, 'Mẫu M6', ctx.examName, ctx.siteName, topY, marginLeft, marginRight, pt67);
    doc.setFont(PDF_FONT_FAMILY, 'bold');
    doc.setFontSize(pt67 + 0.5);
    doc.text('BIÊN BẢN', contentCenterX, y - 0.5, { align: 'center' });
    doc.text('Vi phạm của học sinh', contentCenterX, y + 3.8, { align: 'center' });
    y += 8.8;

    drawPdfDottedLine(doc, marginLeft, xEnd, y, pt67, [
      { label: `Hồi ...... giờ ...... ngày ${dp.full}, trong giờ thi môn: `, value: ctx.subjectName },
    ]);
    y += step67;
    drawPdfDottedLine(doc, marginLeft, xEnd, y, pt67, [{ label: 'Họ và tên học sinh vi phạm: ' }]);
    y += step67;
    drawPdfDottedLine(doc, marginLeft, xEnd, y, pt67, [
      { label: 'Số báo danh: ', stopFraction: 0.55 },
      { label: ', tại Phòng thi số: ', stopFraction: 1.0 },
    ]);
    y += step67;
    drawPdfDottedLine(doc, marginLeft, xEnd, y, pt67, [{ label: 'Hiện tượng: ' }]);
    y += step67;
    drawPdfDottedLine(doc, marginLeft, xEnd, y, pt67, [{ label: '' }]);
    y += step67;
    drawPdfDottedLine(doc, marginLeft, xEnd, y, pt67, [{ label: 'Tài liệu thu được: ' }]);
    y += step67;
    drawPdfDottedLine(doc, marginLeft, xEnd, y, pt67, [{ label: 'Biện pháp đã giải quyết: ' }]);
    y += step67;
    drawPdfDottedLine(doc, marginLeft, xEnd, y, pt67, [{ label: 'Đề nghị hình thức kỷ luật: ' }]);
    y += step67 + 1;

    drawFourSignaturesPdf(
      doc,
      [
        { title: 'Học sinh vi phạm', subtitle: '(họ tên, chữ ký)' },
        { title: 'Cán bộ Coi thi 1', subtitle: '(họ tên, chữ ký)' },
        { title: 'Cán bộ Coi thi 2', subtitle: '(họ tên, chữ ký)' },
        { title: 'Giám sát Coi thi', subtitle: '(họ tên, chữ ký)' },
      ],
      y,
      marginLeft,
      marginRight,
      pt67 - 0.3
    );

    // Middle divider
    const divY = Math.max(y + 13, 146);
    doc.setLineWidth(0.35);
    doc.line(marginLeft, divY, xEnd, divY);

    // Bottom half: Mẫu M7
    let y2 = drawMinutesPdfHeader(doc, 'Mẫu M7', ctx.examName, ctx.siteName, divY + 4.5, marginLeft, marginRight, pt67);
    doc.setFont(PDF_FONT_FAMILY, 'bold');
    doc.setFontSize(pt67 + 0.5);
    doc.text('BIÊN BẢN', contentCenterX, y2 - 0.5, { align: 'center' });
    doc.text('Vi phạm của cán bộ làm thi', contentCenterX, y2 + 3.8, { align: 'center' });
    y2 += 9;

    drawPdfDottedLine(doc, marginLeft, xEnd, y2, pt67, [
      { label: `Hồi ...... giờ ...... ngày ${dp.full}, trong giờ thi môn: `, value: ctx.subjectName },
    ]);
    y2 += step67 + 0.4;
    drawPdfDottedLine(doc, marginLeft, xEnd, y2, pt67, [{ label: 'Họ và tên người vi phạm quy chế thi: ' }]);
    y2 += step67 + 0.4;
    drawPdfDottedLine(doc, marginLeft, xEnd, y2, pt67, [
      { label: 'Chức vụ, nơi công tác: ', stopFraction: 0.56 },
      { label: ', Chức vụ trong Điểm thi: ', stopFraction: 1.0 },
    ]);
    y2 += step67 + 0.4;
    drawPdfDottedLine(doc, marginLeft, xEnd, y2, pt67, [{ label: 'Hiện tượng vi phạm: ' }]);
    y2 += step67 + 0.4;
    drawPdfDottedLine(doc, marginLeft, xEnd, y2, pt67, [{ label: 'Biện pháp đã giải quyết: ' }]);
    y2 += step67 + 0.4;
    drawPdfDottedLine(doc, marginLeft, xEnd, y2, pt67, [{ label: 'Đề nghị hình thức kỷ luật: ' }]);
    y2 += step67 + 1.5;

    drawFourSignaturesPdf(
      doc,
      [
        { title: 'Người vi phạm', subtitle: '(họ tên, chữ ký)' },
        { title: 'Người chứng kiến', subtitle: '(họ tên, chữ ký)' },
        { title: 'Giám sát thi', subtitle: '(họ tên, chữ ký)' },
        { title: 'Trưởng điểm thi', subtitle: '(họ tên, ký và đóng dấu)' },
      ],
      y2,
      marginLeft,
      marginRight,
      pt67 - 0.3
    );
    return;
  }

  if (tplId === 'M8') {
    let y = drawMinutesPdfHeader(doc, 'Mẫu M8', ctx.examName, ctx.siteName, topY, marginLeft, marginRight, fullPt);

    doc.setFont(PDF_FONT_FAMILY, 'bold');
    doc.setFontSize(fullPt + 0.5);
    doc.text('BIÊN BẢN', contentCenterX, y + 1.5, { align: 'center' });
    doc.text('Về sự việc bất thường xảy ra trong phòng thi', contentCenterX, y + 7, { align: 'center' });
    y += 14;

    doc.setFont(PDF_FONT_FAMILY, 'normal');
    doc.setFontSize(fullPt);
    doc.text(`Hồi ............ giờ ........... phút ngày ${dp.day} tháng ${dp.month} năm ${dp.year}.`, marginLeft, y);
    y += 6.6;
    drawPdfDottedLine(doc, marginLeft, xEnd, y, fullPt, [
      { label: 'Trong giờ thi môn: ', value: ctx.subjectName, stopFraction: 0.58 },
      { label: 'Phòng thi số: ', stopFraction: 1.0 },
    ]);
    y += 6.6;
    drawPdfDottedLine(doc, marginLeft, xEnd, y, fullPt, [{ label: 'đã xảy ra sự việc như sau: ' }]);
    y += 6.3;
    for (let i = 0; i < 7; i += 1) {
      drawPdfDottedLine(doc, marginLeft, xEnd, y, fullPt, [{ label: '' }]);
      y += 6.3;
    }

    y += 1;
    drawPdfDottedLine(doc, marginLeft, xEnd, y, fullPt, [{ label: 'Biện pháp đã giải quyết: ' }]);
    y += 6.3;
    for (let i = 0; i < 10; i += 1) {
      drawPdfDottedLine(doc, marginLeft, xEnd, y, fullPt, [{ label: '' }]);
      y += 6.3;
    }

    y += 3.5;
    drawFourSignaturesPdf(
      doc,
      [
        { title: 'Cán bộ Coi thi số 1', subtitle: '(họ tên, chữ ký)' },
        { title: 'Cán bộ Coi thi số 2', subtitle: '(họ tên, chữ ký)' },
        { title: 'Giám sát Phòng thi', subtitle: '(họ tên, chữ ký)' },
        { title: 'Trưởng Điểm thi', subtitle: '(họ tên, chữ ký)' },
      ],
      y,
      marginLeft,
      marginRight,
      Math.min(fullPt, 11.5)
    );
    return;
  }

  if (tplId === 'M9') {
    let y = drawMinutesPdfHeader(doc, 'Mẫu M9', ctx.examName, ctx.siteName, topY, marginLeft, marginRight, fullPt);

    doc.setFont(PDF_FONT_FAMILY, 'bold');
    doc.setFontSize(fullPt + 0.5);
    doc.text('BIÊN BẢN XÁC NHẬN', contentCenterX, y + 2, { align: 'center' });
    doc.text('NIÊM PHONG TÚI ĐỀ THI', contentCenterX, y + 7.5, { align: 'center' });
    doc.setFont(PDF_FONT_FAMILY, 'italic');
    doc.setFontSize(fullPt);
    doc.text('(dùng tại Phòng thi)', contentCenterX, y + 12.5, { align: 'center' });
    y += 18.5;

    doc.setFont(PDF_FONT_FAMILY, 'bold');
    doc.text(`Buổi thi thứ: ............. ngày thi: ${dp.full}`, contentCenterX, y, { align: 'center' });
    y += 7.5;

    const metaX = marginLeft + 24;
    drawPdfDottedLine(doc, metaX, xEnd, y, fullPt, [
      { label: 'Môn thi: ', value: ctx.subjectName, bold: true },
    ]);
    y += 7;
    drawPdfDottedLine(doc, metaX, xEnd, y, fullPt, [{ label: 'Phòng thi số: ', bold: true }]);
    y += 7.5;

    doc.setFont(PDF_FONT_FAMILY, 'normal');
    doc.setFontSize(fullPt);
    doc.text(`Hồi: ......... giờ ...... ngày ${dp.day} tháng ${dp.month} năm ${dp.year};`, marginLeft, y);
    y += 7;

    doc.setFont(PDF_FONT_FAMILY, 'bold');
    doc.text('Xác nhận tình trạng niêm phong túi đề thi:', marginLeft, y);
    y += 6.8;
    for (let i = 0; i < 3; i += 1) {
      drawPdfDottedLine(doc, marginLeft, xEnd, y, fullPt, [{ label: '' }]);
      y += 6.8;
    }

    y += 1.5;
    doc.setFont(PDF_FONT_FAMILY, 'bold');
    doc.setFontSize(fullPt);
    doc.text('Họ tên, chữ ký của các học sinh chứng kiến:', marginLeft, y);
    y += 7;
    drawPdfDottedLine(doc, marginLeft, xEnd, y, fullPt, [{ label: '1. Họ và tên học sinh thứ nhất: ' }]);
    y += 7;
    drawPdfDottedLine(doc, marginLeft, xEnd, y, fullPt, [
      { label: 'Số báo danh: ', stopFraction: 0.46 },
      { label: 'chữ ký: ', stopFraction: 1.0 },
    ]);
    y += 7.5;
    drawPdfDottedLine(doc, marginLeft, xEnd, y, fullPt, [{ label: '2. Họ và tên học sinh thứ hai: ' }]);
    y += 7;
    drawPdfDottedLine(doc, marginLeft, xEnd, y, fullPt, [
      { label: 'Số báo danh: ', stopFraction: 0.46 },
      { label: 'chữ ký: ', stopFraction: 1.0 },
    ]);
    y += 10.5;

    drawFourSignaturesPdf(
      doc,
      [
        { title: 'CÁN BỘ COI THI SỐ 1', subtitle: '(Họ tên và chữ ký)' },
        { title: 'CÁN BỘ COI THI SỐ 2', subtitle: '(Họ tên và chữ ký)' },
      ],
      y,
      marginLeft,
      marginRight,
      fullPt
    );
    return;
  }

  if (tplId === 'M10') {
    let y = drawMinutesPdfHeader(doc, 'Mẫu M10', ctx.examName, ctx.siteName, topY, marginLeft, marginRight, densePt);

    const rightCenterX = marginLeft + contentW * 0.72;
    doc.setFont(PDF_FONT_FAMILY, 'bold');
    doc.setFontSize(densePt);
    doc.text('BIÊN BẢN NIÊM PHONG, MỞ NIÊM PHONG', rightCenterX, y - 1, { align: 'center' });
    doc.text('TỦ ĐỰNG ĐỀ THI, BÀI THI', rightCenterX, y + 3.8, { align: 'center' });
    y += 7;

    const noteText =
      'Sau khi mở niêm phong tủ đã tiến hành niêm phong lại vào hồi ............... cùng ngày.';

    autoTable(doc, {
      startY: y,
      margin: { left: marginLeft, right: marginRight, bottom: bottomY + 10 },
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
        fontSize: tablePt,
        textColor: [0, 0, 0],
        lineColor: [0, 0, 0],
        lineWidth: 0.2,
        cellPadding: { top: 1.6, bottom: 1.6, left: 1.8, right: 1.8 },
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

    y = (doc as unknown as { lastAutoTable: { finalY: number } }).lastAutoTable.finalY + 5;
    const signX = xEnd - 42;
    doc.setFont(PDF_FONT_FAMILY, 'bold');
    doc.setFontSize(densePt);
    doc.text('TRƯỞNG ĐIỂM THI', signX, y, { align: 'center' });
    doc.setFont(PDF_FONT_FAMILY, 'italic');
    doc.text('(Ký và ghi rõ họ tên)', signX, y + 4.2, { align: 'center' });
    return;
  }

  if (tplId === 'M11') {
    let y = drawMinutesPdfHeader(doc, 'Mẫu M11', ctx.examName, ctx.siteName, topY, marginLeft, marginRight, densePt);

    const rightCenterX = marginLeft + contentW * 0.72;
    doc.setFont(PDF_FONT_FAMILY, 'bold');
    doc.setFontSize(densePt);
    doc.text('BIÊN BẢN TRỰC', rightCenterX, y - 1, { align: 'center' });
    doc.text('BẢO MẬT ĐỀ THI, BÀI THI', rightCenterX, y + 3.8, { align: 'center' });
    y += 7;

    autoTable(doc, {
      startY: y,
      margin: { left: marginLeft, right: marginRight, bottom: bottomY + 10 },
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
        fontSize: tablePt,
        textColor: [0, 0, 0],
        lineColor: [0, 0, 0],
        lineWidth: 0.2,
        cellPadding: { top: 1.25, bottom: 1.25, left: 1.8, right: 1.8 },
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

    y = (doc as unknown as { lastAutoTable: { finalY: number } }).lastAutoTable.finalY + 5.5;
    const signX = xEnd - 42;
    doc.setFont(PDF_FONT_FAMILY, 'bold');
    doc.setFontSize(densePt);
    doc.text('TRƯỞNG ĐIỂM THI', signX, y, { align: 'center' });
    doc.setFont(PDF_FONT_FAMILY, 'italic');
    doc.text('(ký và ghi rõ họ tên)', signX, y + 4.2, { align: 'center' });
    return;
  }

  if (tplId === 'M12') {
    let y = drawMinutesPdfHeader(doc, 'Mẫu M12', ctx.examName, ctx.siteName, topY, marginLeft, marginRight, fullPt);

    doc.setFont(PDF_FONT_FAMILY, 'bold');
    doc.setFontSize(fullPt + 0.5);
    doc.text('DANH SÁCH HỌC SINH VI PHẠM', contentCenterX, y + 3.5, { align: 'center' });
    doc.text('BỊ HUỶ KẾT QUẢ BÀI THI', contentCenterX, y + 9, { align: 'center' });
    y += 15;

    doc.setFontSize(fullPt);
    doc.text(`Buổi thi thứ: ............. ngày thi: ${dp.full}`, contentCenterX, y, { align: 'center' });
    y += 6;

    autoTable(doc, {
      startY: y,
      margin: { left: marginLeft, right: marginRight, bottom: bottomY + 15 },
      head: [['TT', 'Phòng thi', 'SBD', 'Họ và tên', 'Ngày sinh', 'Ghi chú']],
      body: Array.from({ length: 5 }, (_, i) => [String(i + 1), '', '', '', '', '']),
      theme: 'grid',
      styles: {
        font: PDF_FONT_FAMILY,
        fontSize: Math.min(fullPt - 1.5, 11.5),
        textColor: [0, 0, 0],
        lineColor: [0, 0, 0],
        lineWidth: 0.2,
        cellPadding: { top: 2.2, bottom: 2.2, left: 2, right: 2 },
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
    doc.setFontSize(fullPt);
    doc.text('Danh sách này có .............. học sinh.', marginLeft + 8, y);

    y += 10;
    drawFourSignaturesPdf(
      doc,
      [
        { title: 'THƯ KÝ ĐIỂM THI', subtitle: '(Ký và ghi rõ họ tên)' },
        { title: 'TRƯỞNG ĐIỂM THI', subtitle: '(Ký và ghi rõ họ tên)' },
      ],
      y,
      marginLeft,
      marginRight,
      fullPt
    );
    return;
  }

  if (tplId === 'M14') {
    const pageH = doc.internal.pageSize.getHeight();
    const drumSchedules = getDrumSchedulesForContext(ctx);
    const headerPt = Math.min(fullPt, 12.5);
    const lineH = Math.max(4.5, headerPt * 0.43);

    // Top-right code label
    doc.setFont(PDF_FONT_FAMILY, 'bold');
    doc.setFontSize(headerPt);
    doc.text('Mẫu M14', xEnd, topY, { align: 'right' });

    // Centered bold header block
    let y = topY + 2;
    doc.setFont(PDF_FONT_FAMILY, 'bold');
    doc.setFontSize(headerPt);
    doc.text('ỦY BAN NHÂN DÂN XÃ BA VÌ', contentCenterX, y, { align: 'center' });
    y += lineH;
    const kyThiLines = doc.splitTextToSize(`KỲ THI: ${ctx.examName}`, contentW) as string[];
    for (const seg of kyThiLines) {
      doc.text(seg, contentCenterX, y, { align: 'center' });
      y += lineH;
    }
    doc.setFontSize(Math.max(10, headerPt - 1));
    const diemLines = doc.splitTextToSize(`ĐIỂM THI: ${ctx.siteName}`, contentW) as string[];
    for (const seg of diemLines) {
      doc.text(seg, contentCenterX, y, { align: 'center' });
      y += lineH * 0.9;
    }

    // Centered Title
    y += 5;
    doc.setFont(PDF_FONT_FAMILY, 'bold');
    doc.setFontSize(headerPt + 3);
    doc.text('HIỆU LỆNH TRỐNG', contentCenterX, y, { align: 'center' });
    y += 8;

    const tblFontPt = drumSchedules.length <= 2 ? Math.min(fullPt, 12.5) : Math.min(fullPt - 1, 11.2);
    const padV = drumSchedules.length <= 2 ? 3.2 : 2.1;

    drumSchedules.forEach((sched, sIdx) => {
      const approxBlockH = 8 + 7 * (padV * 2 + tblFontPt * 0.38 + 1.2);
      if (sIdx > 0 && y + approxBlockH > pageH - bottomY) {
        doc.addPage('a4', 'portrait');
        y = topY;
      }

      doc.setFont(PDF_FONT_FAMILY, 'bold');
      doc.setFontSize(Math.max(9.5, tblFontPt - 0.5));
      const subLines = doc.splitTextToSize(formatDrumScheduleSubtitle(sched), contentW) as string[];
      for (const seg of subLines) {
        doc.text(seg, marginLeft, y);
        y += Math.max(4, tblFontPt * 0.42);
      }
      y += 1.5;

      const drumRows = buildDrumCommandRows(sched.startTime, sched.durationMinutes);
      autoTable(doc, {
        startY: y,
        margin: { left: marginLeft, right: marginRight, top: topY, bottom: bottomY },
        head: [['Thời gian', 'Nội dung hiệu lệnh', 'Hiệu lệnh\ntrống']],
        body: drumRows.map((r) => [r.time, r.content, r.signal]),
        theme: 'grid',
        styles: {
          font: PDF_FONT_FAMILY,
          fontSize: tblFontPt,
          textColor: [0, 0, 0],
          lineColor: [0, 0, 0],
          lineWidth: 0.25,
          cellPadding: { top: padV, bottom: padV, left: 3, right: 3 },
          valign: 'middle',
        },
        headStyles: {
          fillColor: [255, 255, 255],
          textColor: [0, 0, 0],
          fontStyle: 'bold',
          halign: 'center',
        },
        columnStyles: {
          0: { cellWidth: contentW * 0.17, halign: 'center', fontStyle: 'bold' },
          1: { cellWidth: contentW * 0.62, halign: 'left' },
          2: { cellWidth: contentW * 0.21, halign: 'center' },
        },
        rowPageBreak: 'avoid',
      });

      y = (doc as unknown as { lastAutoTable: { finalY: number } }).lastAutoTable.finalY + 7;
    });
    return;
  }

  // M13
  let y = drawMinutesPdfHeader(doc, 'Mẫu M13', ctx.examName, ctx.siteName, topY, marginLeft, marginRight, fullPt);

  doc.setFont(PDF_FONT_FAMILY, 'bold');
  doc.setFontSize(fullPt + 0.5);
  doc.text('DANH SÁCH HỌC SINH VẮNG THI', contentCenterX, y + 3.5, { align: 'center' });
  y += 9.5;

  doc.setFontSize(fullPt);
  doc.text(`Buổi thi thứ: ............. ngày thi: ${dp.full}`, contentCenterX, y, { align: 'center' });
  y += 6;

  autoTable(doc, {
    startY: y,
    margin: { left: marginLeft, right: marginRight, bottom: bottomY + 15 },
    head: [['TT', 'Môn', 'Phòng thi', 'SBD', 'Họ và tên', 'Ngày sinh', 'Lý do vắng thi']],
    body: Array.from({ length: 10 }, (_, i) => [String(i + 1), '', '', '', '', '', '']),
    theme: 'grid',
    styles: {
      font: PDF_FONT_FAMILY,
      fontSize: Math.min(fullPt - 2, 11),
      textColor: [0, 0, 0],
      lineColor: [0, 0, 0],
      lineWidth: 0.2,
      cellPadding: { top: 2.0, bottom: 2.0, left: 1.8, right: 1.8 },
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
  doc.setFontSize(fullPt);
  doc.text('Danh sách này có .............. học sinh.', marginLeft + 8, y);

  y += 10;
  drawFourSignaturesPdf(
    doc,
    [
      { title: 'THƯ KÝ ĐIỂM THI', subtitle: '(Ký và ghi rõ họ tên)' },
      { title: 'TRƯỞNG ĐIỂM THI', subtitle: '(Ký và ghi rõ họ tên)' },
    ],
    y,
    marginLeft,
    marginRight,
    fullPt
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
  const seenM14Sites = new Set<string>();
  for (const ctx of contexts) {
    for (const tplId of templateIds) {
      if (tplId === 'M14') {
        const siteKey = String(ctx.siteName || '');
        if (seenM14Sites.has(siteKey)) continue;
        seenM14Sites.add(siteKey);
      }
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
  const pageWidthMm = isLandscape ? 297 : 210;
  const contentWidthDxa = convertMillimetersToTwip(
    pageWidthMm - A4_STD_MARGINS_MM.left - A4_STD_MARGINS_MM.right
  );

  const dp = extractDatePartsVN(ctx.examDate);
  const subjectText = ctx.subjectName || '........................';
  const fullPt = fontSize === 14 ? 14 : 13;
  const densePt = fontSize === 14 ? 12 : 11;
  const tablePt = fontSize === 14 ? 9.6 : 9.2;

  const sectionProps = {
    page: {
      size: {
        width: convertMillimetersToTwip(210),
        height: convertMillimetersToTwip(297),
        orientation: isLandscape ? PageOrientation.LANDSCAPE : PageOrientation.PORTRAIT,
      },
      margin: {
        top: convertMillimetersToTwip(A4_STD_MARGINS_MM.top),
        bottom: convertMillimetersToTwip(A4_STD_MARGINS_MM.bottom),
        left: convertMillimetersToTwip(A4_STD_MARGINS_MM.left),
        right: convertMillimetersToTwip(A4_STD_MARGINS_MM.right),
      },
    },
  };

  let children: (Paragraph | Table)[] = [];

  if (tplId === 'M1') {
    children = [
      ...buildMinutesDocxHeader('Mẫu M1', ctx.examName, ctx.siteName, contentWidthDxa, densePt),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 90, after: 80 },
        children: [makeRun(`Buổi thi thứ: ............. ngày thi: ${dp.full}`, densePt, { bold: true })],
      }),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 30, after: 65 },
        children: [makeRun('DANH SÁCH CÁN BỘ COI THI VẮNG MẶT', densePt, { bold: true })],
      }),
      buildDocxTableGrid(
        ['TT', 'Họ và tên', 'Đơn vị công tác', 'Lý do vắng'],
        Array.from({ length: 10 }, (_, i) => [`${i + 1}.`, '', '', '']),
        [0.08, 0.3, 0.31, 0.31],
        contentWidthDxa,
        tablePt,
        28,
        [0]
      ),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 110, after: 65 },
        children: [makeRun('DANH SÁCH CÁN BỘ COI THI ĐƯỢC BỔ SUNG', densePt, { bold: true })],
      }),
      buildDocxTableGrid(
        ['TT', 'Họ và tên', 'Đơn vị công tác', 'Ghi chú'],
        Array.from({ length: 10 }, (_, i) => [`${i + 1}.`, '', '', '']),
        [0.08, 0.3, 0.31, 0.31],
        contentWidthDxa,
        tablePt,
        28,
        [0]
      ),
      new Paragraph({
        spacing: { before: 80, after: 0 },
        children: [
          makeRun('Ghi chú: ', tablePt, { bold: true }),
          makeRun('chỉ ghi những biến động về Cán bộ Coi thi so với buổi thi trước', tablePt, { italics: true }),
        ],
      }),
    ];
  } else if (tplId === 'M2') {
    children = [
      ...buildMinutesDocxHeader('Mẫu M2', ctx.examName, ctx.siteName, contentWidthDxa, densePt),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 90, after: 15 },
        children: [makeRun('BIÊN BẢN PHÂN CÔNG COI THI, GIÁM SÁT', densePt + 0.5, { bold: true })],
      }),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 0, after: 70 },
        children: [makeRun('VÀ CÁCH ĐÁNH SỐ BÁO DANH TRONG PHÒNG THI', densePt + 0.5, { bold: true })],
      }),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 0, after: 70 },
        children: [makeRun(`Buổi thi thứ: ............. ngày thi: ${dp.full}`, densePt, { bold: true })],
      }),
      makeDocxDottedParagraph(
        contentWidthDxa,
        densePt - 0.5,
        [{ label: '1. Cách đánh số báo danh: Cách ' }],
        { afterDxa: 40 }
      ),
      new Paragraph({
        spacing: { before: 0, after: 55 },
        children: [makeRun('2. Coi thi, Giám sát:', densePt - 0.5)],
      }),
      buildDocxTableGrid(
        ['TT', 'Phòng thi số', 'Họ tên Cán bộ Coi thi 1', 'Họ tên Cán bộ Coi thi 2', 'Họ tên Giám sát'],
        Array.from({ length: 20 }, (_, i) => [String(i + 1), '', '', '', '']),
        [0.07, 0.12, 0.28, 0.28, 0.25],
        contentWidthDxa,
        tablePt,
        19,
        [0, 1]
      ),
      buildDocxSignaturesRow(
        [
          { title: '', subtitle: '' },
          { title: 'TRƯỞNG ĐIỂM THI', subtitle: '(Họ tên và chữ ký)' },
        ],
        contentWidthDxa,
        densePt,
        90
      ),
    ];
  } else if (tplId === 'M3') {
    children = [
      ...buildMinutesDocxHeader('Mẫu M3', ctx.examName, ctx.siteName, contentWidthDxa, fullPt),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 120, after: 60 },
        children: [makeRun('BIÊN BẢN XÁC NHẬN NIÊM PHONG BỘ ĐỀ THI', fullPt + 0.5, { bold: true })],
      }),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 0, after: 110 },
        children: [makeRun(`Buổi thi thứ: ............. ngày thi: ${dp.full}`, fullPt, { bold: true })],
      }),
      new Paragraph({
        spacing: { before: 0, after: 85 },
        children: [
          makeRun(
            `Hồi: ...... giờ ...... ngày ${dp.day} tháng ${dp.month} năm ${dp.year}; tại phòng làm việc chung của Điểm thi.`,
            fullPt
          ),
        ],
      }),
      makeDocxDottedParagraph(contentWidthDxa, fullPt, [{ label: '1. Họ và tên Cán bộ Coi thi: ' }], { afterDxa: 80 }),
      makeDocxDottedParagraph(contentWidthDxa, fullPt, [{ label: 'Đơn vị công tác: ' }], {
        indentLeftDxa: 280,
        afterDxa: 80,
      }),
      makeDocxDottedParagraph(contentWidthDxa, fullPt, [{ label: '2. Họ và tên Cán bộ Coi thi: ' }], { afterDxa: 80 }),
      makeDocxDottedParagraph(contentWidthDxa, fullPt, [{ label: 'Đơn vị công tác: ' }], {
        indentLeftDxa: 280,
        afterDxa: 80,
      }),
      makeDocxDottedParagraph(contentWidthDxa, fullPt, [{ label: '3. Họ và tên giám sát thi: ' }], { afterDxa: 80 }),
      makeDocxDottedParagraph(contentWidthDxa, fullPt, [{ label: 'Đơn vị công tác: ' }], {
        indentLeftDxa: 280,
        afterDxa: 80,
      }),
      new Paragraph({
        spacing: { before: 40, after: 75 },
        children: [makeRun('Xác nhận tình trạng niêm phong Gói đựng đề thi:', fullPt, { bold: true })],
      }),
      ...[0, 1, 2].map(() =>
        makeDocxDottedParagraph(contentWidthDxa, fullPt, [{ label: '' }], { afterDxa: 80 })
      ),
      new Paragraph({
        spacing: { before: 40, after: 75 },
        children: [makeRun('Họ tên, chữ ký của các thành viên chứng kiến:', fullPt)],
      }),
      ...[0, 1, 2].map(() =>
        makeDocxDottedParagraph(contentWidthDxa, fullPt, [{ label: '' }], { afterDxa: 80 })
      ),
      buildDocxSignaturesRow(
        [
          { title: '', subtitle: '' },
          {
            title: `Ba Vì, ngày ${dp.day} tháng ${dp.month} năm ${dp.year}`,
            titleItalics: true,
            extraLine: 'TRƯỞNG ĐIỂM THI',
            subtitle: '(Họ tên và chữ ký)',
          },
        ],
        contentWidthDxa,
        fullPt,
        100
      ),
    ];
  } else if (tplId === 'M4') {
    const linePt = Math.min(densePt - 0.5, 10.5);
    children = [
      ...buildMinutesDocxHeader('Mẫu M4', ctx.examName, ctx.siteName, contentWidthDxa, densePt),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 90, after: 15 },
        children: [makeRun('BIÊN BẢN', densePt + 0.5, { bold: true })],
      }),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 0, after: 65 },
        children: [makeRun('GIAO ĐỀ THI CHO CÁN BỘ COI THI', densePt + 0.5, { bold: true })],
      }),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 0, after: 70 },
        children: [makeRun(`Buổi thi thứ: ............. ngày thi: ${dp.full}`, densePt, { bold: true })],
      }),
      makeDocxDottedParagraph(
        contentWidthDxa,
        linePt,
        [
          { label: 'Họ tên người giao: ', stopFraction: 0.46 },
          { label: 'Chức vụ: ', stopFraction: 0.76 },
          { label: 'Chữ ký: ', stopFraction: 1.0 },
        ],
        { afterDxa: 45 }
      ),
      new Paragraph({
        spacing: { before: 0, after: 55 },
        children: [
          makeRun('Đã tiến hành giao đề thi cho các Cán bộ Coi thi ', linePt),
          makeRun('(Cán bộ Coi thi ghi tình trạng niêm phong túi đề thi)', linePt, { italics: true }),
        ],
      }),
      buildDocxTableGrid(
        ['TT', 'Phòng thi số', 'Họ tên người nhận', 'Số túi đề', 'Tình trạng niêm phong', 'Ký nhận'],
        Array.from({ length: 20 }, (_, i) => [String(i + 1), '', '', '', '', '']),
        [0.06, 0.11, 0.31, 0.11, 0.24, 0.17],
        contentWidthDxa,
        tablePt,
        19,
        [0, 1, 3]
      ),
      makeDocxDottedParagraph(
        contentWidthDxa,
        linePt,
        [{ label: 'Các hiện tượng đặc biệt (nếu có): ' }],
        { beforeDxa: 80, afterDxa: 0 }
      ),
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
          'Số bài thi',
          'Số tờ giấy thi',
          'Họ tên người nộp bài',
          'Ký nộp',
        ].map((h, i) =>
          makeDocxCell(h, colWidths[i], tablePt, {
            bold: true,
            align: AlignmentType.CENTER,
            padV: 28,
            padH: 45,
          })
        ),
      }),
    ];
    for (let i = 0; i < 11; i += 1) {
      rows.push(
        new TableRow({
          cantSplit: true,
          children: [
            makeDocxCell('', colWidths[0], tablePt, { rowSpan: 2, padV: 19, align: AlignmentType.CENTER }),
            makeDocxCell('', colWidths[1], tablePt, { rowSpan: 2, padV: 19, align: AlignmentType.CENTER }),
            makeDocxCell('', colWidths[2], tablePt, { rowSpan: 2, padV: 19, align: AlignmentType.CENTER }),
            makeDocxCell('', colWidths[3], tablePt, { rowSpan: 2, padV: 19, align: AlignmentType.CENTER }),
            makeDocxCell('Cán bộ Coi thi 1:', colWidths[4], tablePt, { padV: 19, align: AlignmentType.LEFT }),
            makeDocxCell('', colWidths[5], tablePt, { padV: 19, align: AlignmentType.CENTER }),
          ],
        }),
        new TableRow({
          cantSplit: true,
          children: [
            makeDocxCell('Cán bộ Coi thi 2:', colWidths[4], tablePt, { padV: 19, align: AlignmentType.LEFT }),
            makeDocxCell('', colWidths[5], tablePt, { padV: 19, align: AlignmentType.CENTER }),
          ],
        })
      );
    }

    const linePt = Math.min(densePt - 0.5, 10.5);
    children = [
      ...buildMinutesDocxHeader('Mẫu M5', ctx.examName, ctx.siteName, contentWidthDxa, densePt),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 90, after: 55 },
        children: [makeRun('BIÊN BẢN THU BÀI THI', densePt + 0.5, { bold: true })],
      }),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 0, after: 65 },
        children: [
          makeRun(
            `Buổi thi thứ: ............. ngày thi: ${dp.full}     Môn thi: ${subjectText}`,
            densePt,
            { bold: true }
          ),
        ],
      }),
      makeDocxDottedParagraph(contentWidthDxa, linePt, [{ label: 'Họ và tên người nhận bài thi: ' }], {
        afterDxa: 45,
      }),
      makeDocxDottedParagraph(
        contentWidthDxa,
        linePt,
        [
          { label: 'Chức vụ Điểm thi: ', stopFraction: 0.54 },
          { label: 'Chữ ký: ', stopFraction: 1.0 },
        ],
        { afterDxa: 65 }
      ),
      new Table({
        width: { size: contentWidthDxa, type: WidthType.DXA },
        layout: TableLayoutType.FIXED,
        rows,
      }),
    ];
  } else if (tplId === 'M6_M7') {
    const pt67 = fontSize === 14 ? 10 : 9.5;
    children = [
      ...buildMinutesDocxHeader('Mẫu M6', ctx.examName, ctx.siteName, contentWidthDxa, pt67),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 50, after: 10 },
        children: [makeRun('BIÊN BẢN', pt67 + 0.5, { bold: true })],
      }),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 0, after: 50 },
        children: [makeRun('Vi phạm của học sinh', pt67 + 0.5, { bold: true })],
      }),
      makeDocxDottedParagraph(
        contentWidthDxa,
        pt67,
        [{ label: `Hồi ...... giờ ...... ngày ${dp.full}, trong giờ thi môn: `, value: ctx.subjectName }],
        { afterDxa: 35 }
      ),
      makeDocxDottedParagraph(contentWidthDxa, pt67, [{ label: 'Họ và tên học sinh vi phạm: ' }], {
        afterDxa: 35,
      }),
      makeDocxDottedParagraph(
        contentWidthDxa,
        pt67,
        [
          { label: 'Số báo danh: ', stopFraction: 0.55 },
          { label: ', tại Phòng thi số: ', stopFraction: 1.0 },
        ],
        { afterDxa: 35 }
      ),
      makeDocxDottedParagraph(contentWidthDxa, pt67, [{ label: 'Hiện tượng: ' }], { afterDxa: 35 }),
      makeDocxDottedParagraph(contentWidthDxa, pt67, [{ label: '' }], { afterDxa: 35 }),
      makeDocxDottedParagraph(contentWidthDxa, pt67, [{ label: 'Tài liệu thu được: ' }], { afterDxa: 35 }),
      makeDocxDottedParagraph(contentWidthDxa, pt67, [{ label: 'Biện pháp đã giải quyết: ' }], {
        afterDxa: 35,
      }),
      makeDocxDottedParagraph(contentWidthDxa, pt67, [{ label: 'Đề nghị hình thức kỷ luật: ' }], {
        afterDxa: 35,
      }),
      buildDocxSignaturesRow(
        [
          { title: 'Học sinh vi phạm', subtitle: '(họ tên, chữ ký)' },
          { title: 'Cán bộ Coi thi 1', subtitle: '(họ tên, chữ ký)' },
          { title: 'Cán bộ Coi thi 2', subtitle: '(họ tên, chữ ký)' },
          { title: 'Giám sát Coi thi', subtitle: '(họ tên, chữ ký)' },
        ],
        contentWidthDxa,
        pt67,
        40
      ),
      new Paragraph({
        spacing: { before: 220, after: 100 },
        border: {
          bottom: { style: BorderStyle.SINGLE, size: 8, color: '000000' },
        },
        children: [],
      }),
      ...buildMinutesDocxHeader('Mẫu M7', ctx.examName, ctx.siteName, contentWidthDxa, pt67),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 50, after: 10 },
        children: [makeRun('BIÊN BẢN', pt67 + 0.5, { bold: true })],
      }),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 0, after: 50 },
        children: [makeRun('Vi phạm của cán bộ làm thi', pt67 + 0.5, { bold: true })],
      }),
      makeDocxDottedParagraph(
        contentWidthDxa,
        pt67,
        [{ label: `Hồi ...... giờ ...... ngày ${dp.full}, trong giờ thi môn: `, value: ctx.subjectName }],
        { afterDxa: 40 }
      ),
      makeDocxDottedParagraph(contentWidthDxa, pt67, [{ label: 'Họ và tên người vi phạm quy chế thi: ' }], {
        afterDxa: 40,
      }),
      makeDocxDottedParagraph(
        contentWidthDxa,
        pt67,
        [
          { label: 'Chức vụ, nơi công tác: ', stopFraction: 0.56 },
          { label: ', Chức vụ trong Điểm thi: ', stopFraction: 1.0 },
        ],
        { afterDxa: 40 }
      ),
      makeDocxDottedParagraph(contentWidthDxa, pt67, [{ label: 'Hiện tượng vi phạm: ' }], { afterDxa: 40 }),
      makeDocxDottedParagraph(contentWidthDxa, pt67, [{ label: 'Biện pháp đã giải quyết: ' }], {
        afterDxa: 40,
      }),
      makeDocxDottedParagraph(contentWidthDxa, pt67, [{ label: 'Đề nghị hình thức kỷ luật: ' }], {
        afterDxa: 40,
      }),
      buildDocxSignaturesRow(
        [
          { title: 'Người vi phạm', subtitle: '(họ tên, chữ ký)' },
          { title: 'Người chứng kiến', subtitle: '(họ tên, chữ ký)' },
          { title: 'Giám sát thi', subtitle: '(họ tên, chữ ký)' },
          { title: 'Trưởng điểm thi', subtitle: '(họ tên, ký và đóng dấu)' },
        ],
        contentWidthDxa,
        pt67,
        50
      ),
    ];
  } else if (tplId === 'M8') {
    children = [
      ...buildMinutesDocxHeader('Mẫu M8', ctx.examName, ctx.siteName, contentWidthDxa, fullPt),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 100, after: 15 },
        children: [makeRun('BIÊN BẢN', fullPt + 0.5, { bold: true })],
      }),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 0, after: 90 },
        children: [makeRun('Về sự việc bất thường xảy ra trong phòng thi', fullPt + 0.5, { bold: true })],
      }),
      new Paragraph({
        spacing: { before: 0, after: 70 },
        children: [
          makeRun(
            `Hồi ............ giờ ........... phút ngày ${dp.day} tháng ${dp.month} năm ${dp.year}.`,
            fullPt
          ),
        ],
      }),
      makeDocxDottedParagraph(
        contentWidthDxa,
        fullPt,
        [
          { label: 'Trong giờ thi môn: ', value: ctx.subjectName, stopFraction: 0.58 },
          { label: 'Phòng thi số: ', stopFraction: 1.0 },
        ],
        { afterDxa: 70 }
      ),
      makeDocxDottedParagraph(contentWidthDxa, fullPt, [{ label: 'đã xảy ra sự việc như sau: ' }], {
        afterDxa: 65,
      }),
      ...Array.from({ length: 7 }, () =>
        makeDocxDottedParagraph(contentWidthDxa, fullPt, [{ label: '' }], { afterDxa: 65 })
      ),
      makeDocxDottedParagraph(contentWidthDxa, fullPt, [{ label: 'Biện pháp đã giải quyết: ' }], {
        beforeDxa: 40,
        afterDxa: 65,
      }),
      ...Array.from({ length: 10 }, () =>
        makeDocxDottedParagraph(contentWidthDxa, fullPt, [{ label: '' }], { afterDxa: 65 })
      ),
      buildDocxSignaturesRow(
        [
          { title: 'Cán bộ Coi thi số 1', subtitle: '(họ tên, chữ ký)' },
          { title: 'Cán bộ Coi thi số 2', subtitle: '(họ tên, chữ ký)' },
          { title: 'Giám sát Phòng thi', subtitle: '(họ tên, chữ ký)' },
          { title: 'Trưởng Điểm thi', subtitle: '(họ tên, chữ ký)' },
        ],
        contentWidthDxa,
        Math.min(fullPt, 11.5),
        90
      ),
    ];
  } else if (tplId === 'M9') {
    children = [
      ...buildMinutesDocxHeader('Mẫu M9', ctx.examName, ctx.siteName, contentWidthDxa, fullPt),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 110, after: 15 },
        children: [makeRun('BIÊN BẢN XÁC NHẬN', fullPt + 0.5, { bold: true })],
      }),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 0, after: 15 },
        children: [makeRun('NIÊM PHONG TÚI ĐỀ THI', fullPt + 0.5, { bold: true })],
      }),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 0, after: 80 },
        children: [makeRun('(dùng tại Phòng thi)', fullPt, { italics: true })],
      }),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 0, after: 85 },
        children: [makeRun(`Buổi thi thứ: ............. ngày thi: ${dp.full}`, fullPt, { bold: true })],
      }),
      makeDocxDottedParagraph(
        contentWidthDxa,
        fullPt,
        [{ label: 'Môn thi: ', value: ctx.subjectName, bold: true }],
        { indentLeftDxa: 1300, afterDxa: 65 }
      ),
      makeDocxDottedParagraph(
        contentWidthDxa,
        fullPt,
        [{ label: 'Phòng thi số: ', bold: true }],
        { indentLeftDxa: 1300, afterDxa: 90 }
      ),
      new Paragraph({
        spacing: { before: 0, after: 85 },
        children: [makeRun(`Hồi: ......... giờ ...... ngày ${dp.day} tháng ${dp.month} năm ${dp.year};`, fullPt)],
      }),
      new Paragraph({
        spacing: { before: 0, after: 75 },
        children: [makeRun('Xác nhận tình trạng niêm phong túi đề thi:', fullPt, { bold: true })],
      }),
      ...[0, 1, 2].map(() =>
        makeDocxDottedParagraph(contentWidthDxa, fullPt, [{ label: '' }], { afterDxa: 75 })
      ),
      new Paragraph({
        spacing: { before: 40, after: 75 },
        children: [makeRun('Họ tên, chữ ký của các học sinh chứng kiến:', fullPt, { bold: true })],
      }),
      makeDocxDottedParagraph(contentWidthDxa, fullPt, [{ label: '1. Họ và tên học sinh thứ nhất: ' }], {
        afterDxa: 75,
      }),
      makeDocxDottedParagraph(
        contentWidthDxa,
        fullPt,
        [
          { label: 'Số báo danh: ', stopFraction: 0.46 },
          { label: 'chữ ký: ', stopFraction: 1.0 },
        ],
        { afterDxa: 90 }
      ),
      makeDocxDottedParagraph(contentWidthDxa, fullPt, [{ label: '2. Họ và tên học sinh thứ hai: ' }], {
        afterDxa: 75,
      }),
      makeDocxDottedParagraph(
        contentWidthDxa,
        fullPt,
        [
          { label: 'Số báo danh: ', stopFraction: 0.46 },
          { label: 'chữ ký: ', stopFraction: 1.0 },
        ],
        { afterDxa: 110 }
      ),
      buildDocxSignaturesRow(
        [
          { title: 'CÁN BỘ COI THI SỐ 1', subtitle: '(Họ tên và chữ ký)' },
          { title: 'CÁN BỘ COI THI SỐ 2', subtitle: '(Họ tên và chữ ký)' },
        ],
        contentWidthDxa,
        fullPt,
        90
      ),
    ];
  } else if (tplId === 'M10') {
    const noteText =
      'Sau khi mở niêm phong tủ đã tiến hành niêm phong lại vào hồi ............... cùng ngày.';
    children = [
      ...buildMinutesDocxHeader('Mẫu M10', ctx.examName, ctx.siteName, contentWidthDxa, densePt),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        indent: { left: Math.floor(contentWidthDxa * 0.42) },
        spacing: { before: 30, after: 15 },
        children: [makeRun('BIÊN BẢN NIÊM PHONG, MỞ NIÊM PHONG', densePt, { bold: true })],
      }),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        indent: { left: Math.floor(contentWidthDxa * 0.42) },
        spacing: { before: 0, after: 70 },
        children: [makeRun('TỦ ĐỰNG ĐỀ THI, BÀI THI', densePt, { bold: true })],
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
        tablePt,
        30,
        [0, 1]
      ),
      buildDocxSignaturesRow(
        [
          { title: '', subtitle: '' },
          { title: 'TRƯỞNG ĐIỂM THI', subtitle: '(Ký và ghi rõ họ tên)' },
        ],
        contentWidthDxa,
        densePt,
        80
      ),
    ];
  } else if (tplId === 'M11') {
    children = [
      ...buildMinutesDocxHeader('Mẫu M11', ctx.examName, ctx.siteName, contentWidthDxa, densePt),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        indent: { left: Math.floor(contentWidthDxa * 0.42) },
        spacing: { before: 30, after: 15 },
        children: [makeRun('BIÊN BẢN TRỰC', densePt, { bold: true })],
      }),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        indent: { left: Math.floor(contentWidthDxa * 0.42) },
        spacing: { before: 0, after: 65 },
        children: [makeRun('BẢO MẬT ĐỀ THI, BÀI THI', densePt, { bold: true })],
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
        tablePt,
        24,
        [0, 1]
      ),
      buildDocxSignaturesRow(
        [
          { title: '', subtitle: '' },
          { title: 'TRƯỞNG ĐIỂM THI', subtitle: '(ký và ghi rõ họ tên)' },
        ],
        contentWidthDxa,
        densePt,
        85
      ),
    ];
  } else if (tplId === 'M12') {
    children = [
      ...buildMinutesDocxHeader('Mẫu M12', ctx.examName, ctx.siteName, contentWidthDxa, fullPt),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 140, after: 20 },
        children: [makeRun('DANH SÁCH HỌC SINH VI PHẠM', fullPt + 0.5, { bold: true })],
      }),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 0, after: 90 },
        children: [makeRun('BỊ HUỶ KẾT QUẢ BÀI THI', fullPt + 0.5, { bold: true })],
      }),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 0, after: 90 },
        children: [makeRun(`Buổi thi thứ: ............. ngày thi: ${dp.full}`, fullPt, { bold: true })],
      }),
      buildDocxTableGrid(
        ['TT', 'Phòng thi', 'SBD', 'Họ và tên', 'Ngày sinh', 'Ghi chú'],
        Array.from({ length: 5 }, (_, i) => [String(i + 1), '', '', '', '', '']),
        [0.07, 0.12, 0.13, 0.3, 0.16, 0.22],
        contentWidthDxa,
        Math.min(fullPt - 1.5, 11.5),
        50,
        [0, 1, 2, 4]
      ),
      new Paragraph({
        indent: { left: 400 },
        spacing: { before: 120, after: 120 },
        children: [makeRun('Danh sách này có .............. học sinh.', fullPt)],
      }),
      buildDocxSignaturesRow(
        [
          { title: 'THƯ KÝ ĐIỂM THI', subtitle: '(Ký và ghi rõ họ tên)' },
          { title: 'TRƯỞNG ĐIỂM THI', subtitle: '(Ký và ghi rõ họ tên)' },
        ],
        contentWidthDxa,
        fullPt,
        100
      ),
    ];
  } else if (tplId === 'M14') {
    const drumSchedules = getDrumSchedulesForContext(ctx);
    const tblPt = drumSchedules.length <= 2 ? fullPt : Math.min(fullPt - 1, 11.5);
    const padV = drumSchedules.length <= 2 ? 95 : 65;

    const drumElements: (Paragraph | Table)[] = [
      new Paragraph({
        alignment: AlignmentType.RIGHT,
        spacing: { before: 0, after: 40 },
        children: [makeRun('Mẫu M14', fullPt, { bold: true })],
      }),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 0, after: 30 },
        children: [makeRun('ỦY BAN NHÂN DÂN XÃ BA VÌ', fullPt, { bold: true })],
      }),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 0, after: 20 },
        children: [makeRun(`KỲ THI: ${ctx.examName}`, fullPt, { bold: true })],
      }),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 0, after: 140 },
        children: [makeRun(`ĐIỂM THI: ${ctx.siteName}`, Math.max(10, fullPt - 1), { bold: true })],
      }),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 120, after: 180 },
        children: [makeRun('HIỆU LỆNH TRỐNG', fullPt + 3, { bold: true })],
      }),
    ];

    drumSchedules.forEach((sched) => {
      const drumRows = buildDrumCommandRows(sched.startTime, sched.durationMinutes);
      drumElements.push(
        new Paragraph({
          alignment: AlignmentType.LEFT,
          keepNext: true,
          spacing: { before: 160, after: 60 },
          children: [makeRun(formatDrumScheduleSubtitle(sched), tblPt, { bold: true })],
        })
      );
      drumElements.push(
        buildDocxTableGrid(
          ['Thời gian', 'Nội dung hiệu lệnh', 'Hiệu lệnh trống'],
          drumRows.map((r) => [r.time, r.content, r.signal]),
          [0.17, 0.62, 0.21],
          contentWidthDxa,
          tblPt,
          padV,
          [0, 2]
        )
      );
    });

    children = drumElements;
  } else {
    // M13
    children = [
      ...buildMinutesDocxHeader('Mẫu M13', ctx.examName, ctx.siteName, contentWidthDxa, fullPt),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 130, after: 80 },
        children: [makeRun('DANH SÁCH HỌC SINH VẮNG THI', fullPt + 0.5, { bold: true })],
      }),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 0, after: 90 },
        children: [makeRun(`Buổi thi thứ: ............. ngày thi: ${dp.full}`, fullPt, { bold: true })],
      }),
      buildDocxTableGrid(
        ['TT', 'Môn', 'Phòng thi', 'SBD', 'Họ và tên', 'Ngày sinh', 'Lý do vắng thi'],
        Array.from({ length: 10 }, (_, i) => [String(i + 1), '', '', '', '', '', '']),
        [0.06, 0.1, 0.11, 0.11, 0.27, 0.14, 0.21],
        contentWidthDxa,
        Math.min(fullPt - 2, 11),
        40,
        [0, 1, 2, 3, 5]
      ),
      new Paragraph({
        indent: { left: 400 },
        spacing: { before: 120, after: 120 },
        children: [makeRun('Danh sách này có .............. học sinh.', fullPt)],
      }),
      buildDocxSignaturesRow(
        [
          { title: 'THƯ KÝ ĐIỂM THI', subtitle: '(Ký và ghi rõ họ tên)' },
          { title: 'TRƯỞNG ĐIỂM THI', subtitle: '(Ký và ghi rõ họ tên)' },
        ],
        contentWidthDxa,
        fullPt,
        100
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
  const seenM14Sites = new Set<string>();
  for (const ctx of contexts) {
    for (const tplId of templateIds) {
      if (tplId === 'M14') {
        const siteKey = String(ctx.siteName || '');
        if (seenM14Sites.has(siteKey)) continue;
        seenM14Sites.add(siteKey);
      }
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

  const seenM14Sites = new Set<string>();
  for (const ctx of contexts) {
    const dp = extractDatePartsVN(ctx.examDate);
    const subjectText = ctx.subjectName || '........................';
    const prefixCode = `${shortSiteCode(ctx.siteName)}_${ctx.subjectName ? ctx.subjectName.slice(0, 6) + '_' : ''}`;

    for (const tplId of templateIds) {
      if (tplId === 'M14') {
        const siteKey = String(ctx.siteName || '');
        if (seenM14Sites.has(siteKey)) continue;
        seenM14Sites.add(siteKey);
      }
      const meta = EXAM_MINUTES_TEMPLATES.find((t) => t.id === tplId)!;
      const drumCount = tplId === 'M14' ? getDrumSchedulesForContext(ctx).length : 1;
      const sheetName = sanitizeSheetName(
        tplId === 'M14' ? `M14_${shortSiteCode(ctx.siteName)}_LichTrong` : `${tplId}_${prefixCode}`,
        tplId,
        usedSheetNames
      );
      const ws = wb.addWorksheet(sheetName, {
        pageSetup: {
          paperSize: 9,
          orientation: meta.orientation,
          fitToPage: true,
          fitToWidth: 1,
          fitToHeight: tplId === 'M14' && drumCount > 3 ? 0 : 1,
          horizontalCentered: true,
          margins: EXCEL_A4_STD_MARGINS,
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
        ws.getCell('A9').value =
          '1. Cách đánh số báo danh: Cách ..........................................................................................................';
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
          { r: 14, v: '3. Họ và tên giám sát thi: ......................................................................................' },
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
        ws.getCell('B25').value = `Ba Vì, ngày ${dp.day} tháng ${dp.month} năm ${dp.year}`;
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

        const h = ws.addRow(['TT', 'Phòng thi số', 'Họ tên người nhận', 'Số túi đề', 'Tình trạng niêm phong', 'Ký nhận']);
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
          'Các hiện tượng đặc biệt (nếu có): ...........................................................................................................';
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

        const h = ws.addRow(['Phòng thi', 'Số đề thi thừa', 'Số bài thi', 'Số tờ giấy thi', 'Họ tên người nộp bài', 'Ký nộp']);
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
        ws.getCell('A9').value = `Trong giờ thi môn: ${subjectText}                    Phòng thi số: ...............................................`;
        ws.getCell('A9').font = { name: 'Times New Roman', size: fontPt };

        ws.mergeCells('A10:D10');
        ws.getCell('A10').value =
          'đã xảy ra sự việc như sau: ............................................................................................................';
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
          { r: 11, v: 'Phòng thi số: .........................................................................................................................', bold: true },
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
      } else if (tplId === 'M14') {
        const drumSchedules = getDrumSchedulesForContext(ctx);
        ws.columns = [{ width: 16 }, { width: 52 }, { width: 20 }];

        ws.getCell('C1').value = 'Mẫu M14';
        ws.getCell('C1').font = { name: 'Times New Roman', size: fontPt, bold: true };
        ws.getCell('C1').alignment = { horizontal: 'right', vertical: 'middle' };

        ws.mergeCells('A2:C2');
        ws.getCell('A2').value = 'ỦY BAN NHÂN DÂN XÃ BA VÌ';
        ws.getCell('A2').font = { name: 'Times New Roman', size: fontPt + 1, bold: true };
        ws.getCell('A2').alignment = { horizontal: 'center', vertical: 'middle' };

        ws.mergeCells('A3:C3');
        ws.getCell('A3').value = `KỲ THI: ${ctx.examName}`;
        ws.getCell('A3').font = { name: 'Times New Roman', size: fontPt + 1, bold: true };
        ws.getCell('A3').alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };

        ws.mergeCells('A4:C4');
        ws.getCell('A4').value = `ĐIỂM THI: ${ctx.siteName}`;
        ws.getCell('A4').font = { name: 'Times New Roman', size: fontPt, bold: true };
        ws.getCell('A4').alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };

        ws.mergeCells('A6:C6');
        ws.getCell('A6').value = 'HIỆU LỆNH TRỐNG';
        ws.getCell('A6').font = { name: 'Times New Roman', size: fontPt + 4, bold: true };
        ws.getCell('A6').alignment = { horizontal: 'center', vertical: 'middle' };
        ws.getRow(6).height = 28;

        let nextRow = 8;
        drumSchedules.forEach((sched) => {
          ws.mergeCells(`A${nextRow}:C${nextRow}`);
          const titleCell = ws.getCell(`A${nextRow}`);
          titleCell.value = formatDrumScheduleSubtitle(sched);
          titleCell.font = { name: 'Times New Roman', size: fontPt + 0.5, bold: true };
          titleCell.alignment = { horizontal: 'left', vertical: 'middle', wrapText: true };
          ws.getRow(nextRow).height = 22;
          nextRow += 1;

          const h = ws.getRow(nextRow);
          h.values = ['Thời gian', 'Nội dung hiệu lệnh', 'Hiệu lệnh\ntrống'];
          h.height = 34;
          applyThinBorderRow(h, 3, fontPt + 1, true, [1, 2, 3]);
          nextRow += 1;

          const drumRows = buildDrumCommandRows(sched.startTime, sched.durationMinutes);
          drumRows.forEach((dr) => {
            const r = ws.getRow(nextRow);
            r.values = [dr.time, dr.content, dr.signal];
            r.height = 26;
            applyThinBorderRow(r, 3, fontPt + 1, false, [1, 3]);
            r.getCell(1).font = { name: 'Times New Roman', size: fontPt + 1, bold: true };
            nextRow += 1;
          });

          nextRow += 1;
        });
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
