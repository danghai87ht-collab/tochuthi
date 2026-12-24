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
import JSZip from 'jszip';
import { saveAs } from './download';
import { jsPDF } from 'jspdf';
import autoTable from 'jspdf-autotable';
import type {
  Exam,
  ExamRoom,
  ExamSite,
  ExportFontSize,
  ExportOptions,
  GradingEntry,
  GradingSheet,
  PaperOrientation,
  PhachSheet,
  Student,
  SubmissionSheet,
  SubmissionSheetEntry,
} from '../types/exam';
import {
  buildPhachSheetsDocxBlob,
  buildPhachSheetsExcelBlob,
  buildPhachSheetsPdfBlob,
  collectAllPhachGroupsForExam,
  normalizePhachConfig,
} from './phachExporters';
import {
  buildMergePhachDocxBlob,
  buildMergePhachExcelBlob,
  buildMergePhachPdfBlob,
} from './mergePhachExporters';
import { formatDateVN, sortStudentsBySbd } from './examAlgorithms';
import {
  ALL_SITES,
  formatExamSubjectsList,
  getPlanKey,
  getStudentsForScheduleAndSite,
  normalizeExam,
  normalizeSessionLabel,
  SITE_MAIN,
  SITE_YEN_SON,
} from './examDefaults';
import {
  ATTACHED_MINUTES_DOCUMENTS,
  buildExamMinutesDocxBlob,
  buildExamMinutesExcelBlob,
  buildExamMinutesPdfBlob,
  collectDefaultMinutesContexts,
  EXAM_MINUTES_TEMPLATES,
  fetchAttachedMinutesBlob,
} from './minutesExporters';
import {
  A4_STD_MARGINS_MM,
  drawPdfDottedLine,
  EXCEL_A4_STD_MARGINS,
  makeDocxDottedParagraph,
} from './exportPrimitives';

const PDF_FONT_FAMILY = 'NotoSerif';
const SCALE_STEPS = [1.0, 0.92, 0.85, 0.78, 0.72, 0.66, 0.6, 0.54, 0.48, 0.42, 0.36, 0.31];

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

async function fetchFontBuffer(url: string): Promise<ArrayBuffer> {
  const res = await fetch(url);
  if (!res.ok) {
    throw new Error(`Không thể tải phông chữ PDF (${url}): HTTP ${res.status}`);
  }
  return res.arrayBuffer();
}

async function loadPdfFonts() {
  if (cachedFonts) return cachedFonts;
  const [regBuf, boldBuf, italicBuf, boldItalicBuf] = await Promise.all([
    fetchFontBuffer('/fonts/NotoSerif-Regular.ttf'),
    fetchFontBuffer('/fonts/NotoSerif-Bold.ttf'),
    fetchFontBuffer('/fonts/NotoSerif-Italic.ttf'),
    fetchFontBuffer('/fonts/NotoSerif-BoldItalic.ttf'),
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

  doc.addFileToVFS('NotoSerif-Regular.ttf', fonts.regular);
  doc.addFont('NotoSerif-Regular.ttf', PDF_FONT_FAMILY, 'normal');

  doc.addFileToVFS('NotoSerif-Bold.ttf', fonts.bold);
  doc.addFont('NotoSerif-Bold.ttf', PDF_FONT_FAMILY, 'bold');

  doc.addFileToVFS('NotoSerif-Italic.ttf', fonts.italic);
  doc.addFont('NotoSerif-Italic.ttf', PDF_FONT_FAMILY, 'italic');

  doc.addFileToVFS('NotoSerif-BoldItalic.ttf', fonts.boldItalic);
  doc.addFont('NotoSerif-BoldItalic.ttf', PDF_FONT_FAMILY, 'bolditalic');

  doc.setFont(PDF_FONT_FAMILY, 'normal');
  return doc;
}

function drawWrappedCenterLines(
  doc: jsPDF,
  lines: string[],
  centerX: number,
  startY: number,
  maxWidth: number,
  lineHeightMm: number
): number {
  let y = startY;
  for (const raw of lines) {
    const wrapped = doc.splitTextToSize(raw, maxWidth) as string[];
    for (const seg of wrapped) {
      doc.text(seg, centerX, y, { align: 'center' });
      y += lineHeightMm;
    }
  }
  return y;
}

function drawTwoColMetaRow(
  doc: jsPDF,
  leftLabel: string,
  leftVal: string,
  rightLabel: string,
  rightVal: string,
  leftX: number,
  leftMaxW: number,
  rightX: number,
  rightMaxW: number,
  startY: number,
  lineHeightMm: number,
  fontPt: number
): number {
  const hasLeft = Boolean(leftVal && leftVal.trim());
  const hasRight = Boolean(rightVal && rightVal.trim());
  const leftLines = hasLeft
    ? (doc.splitTextToSize(`${leftLabel}${leftVal}`, leftMaxW) as string[])
    : [];
  const rightLines = hasRight
    ? (doc.splitTextToSize(`${rightLabel}${rightVal}`, rightMaxW) as string[])
    : [];
  const maxLines = Math.max(leftLines.length, rightLines.length, 1);

  if (!hasLeft) {
    drawPdfDottedLine(doc, leftX, leftX + leftMaxW, startY, fontPt, [{ label: leftLabel }]);
  }
  if (!hasRight) {
    drawPdfDottedLine(doc, rightX, rightX + rightMaxW, startY, fontPt, [{ label: rightLabel }]);
  }

  for (let i = 0; i < maxLines; i += 1) {
    const y = startY + i * lineHeightMm;
    if (hasLeft && leftLines[i]) doc.text(leftLines[i], leftX, y);
    if (hasRight && rightLines[i]) doc.text(rightLines[i], rightX, y);
  }
  return startY + maxLines * lineHeightMm;
}

function getPdfMarginsMm(scale: number) {
  if (scale >= 0.9) {
    return {
      left: A4_STD_MARGINS_MM.left,
      right: A4_STD_MARGINS_MM.right,
      top: A4_STD_MARGINS_MM.top,
      bottom: A4_STD_MARGINS_MM.bottom,
    };
  }
  if (scale >= 0.78) {
    return { left: 14, right: 12, top: 13, bottom: 12 };
  }
  if (scale >= 0.68) {
    return { left: 11, right: 10, top: 10, bottom: 9 };
  }
  if (scale >= 0.5) {
    return { left: 9, right: 9, top: 8, bottom: 7 };
  }
  return { left: 8, right: 8, top: 5.5, bottom: 5 };
}

/**
 * Picks the largest scale in SCALE_STEPS so that renderGroup(scratch, scale)
 * fits entirely inside 1 single A4 page (table + header + footer/signatures).
 */
function findBestSinglePagePdfScale(
  scratch: jsPDF,
  renderAtScale: (doc: jsPDF, scale: number) => number
): number {
  const pageH = scratch.internal.pageSize.getHeight();
  for (const scale of SCALE_STEPS) {
    const { bottom: marginBottom } = getPdfMarginsMm(scale);
    const beforePages = scratch.getNumberOfPages();
    scratch.addPage();
    const bottomY = renderAtScale(scratch, scale);
    const afterPages = scratch.getNumberOfPages();
    if (afterPages - beforePages === 1 && bottomY <= pageH - marginBottom) {
      return scale;
    }
  }
  return SCALE_STEPS[SCALE_STEPS.length - 1];
}

export function getPrintFitStyles(
  rowCount: number,
  orientation: PaperOrientation,
  baseFontSize: number,
  kind: 'attendance' | 'submission' | 'grading'
): Record<string, string> {
  // Available print height (mm) inside @page margin: 20mm top + 20mm bottom
  const pageH =
    (orientation === 'landscape' ? 210 : 297) -
    (A4_STD_MARGINS_MM.top + A4_STD_MARGINS_MM.bottom);
  const fixedReserve = kind === 'attendance' ? 44 : kind === 'submission' ? 84 : 58;
  const availTableH = Math.max(60, pageH - fixedReserve);
  const effectiveRows = rowCount + (kind === 'grading' ? 2.4 : 1.4);

  // Ideal height per row at 1.0 scale ≈ 7.2mm (or 8.2mm at 14pt)
  const idealRowH = baseFontSize >= 14 ? 8.2 : 7.4;
  const neededH = effectiveRows * idealRowH;
  const ratio = neededH > availTableH ? Math.max(0.36, availTableH / neededH) : 1;

  const printFontPt = Math.max(5.5, Number((baseFontSize * Math.min(1, ratio * 1.04)).toFixed(1)));
  const cellPyPx = Math.max(1, Math.round(5 * Math.pow(ratio, 1.35)));

  return {
    '--print-font-size': `${printFontPt}pt`,
    '--print-cell-py': `${cellPyPx}px`,
    '--print-sheet-pad': '0mm',
  };
}

export function sanitizeFileName(name: string): string {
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
    size: Math.round(sizePt * 2),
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
    padV?: number;
    padH?: number;
    lineSpacingDxa?: number;
    keepNext?: boolean;
  }
): TableCell {
  const padV = opts?.padV ?? 55;
  const padH = opts?.padH ?? 80;
  const lineDxa = opts?.lineSpacingDxa ?? Math.max(190, Math.round(sizePt * 20 * 1.15));
  return new TableCell({
    width: { size: widthDxa, type: WidthType.DXA },
    verticalAlign: VerticalAlign.CENTER,
    borders: opts?.noBorder ? NO_BORDERS : CELL_BORDERS,
    shading: opts?.shading ? { fill: opts.shading } : undefined,
    rowSpan: opts?.rowSpan,
    columnSpan: opts?.columnSpan,
    margins: {
      top: padV,
      bottom: padV,
      left: padH,
      right: padH,
    },
    children: [
      new Paragraph({
        alignment: opts?.align ?? AlignmentType.LEFT,
        keepNext: opts?.keepNext,
        spacing: { before: 0, after: 0, line: lineDxa },
        children: [makeRun(text, sizePt, { bold: opts?.bold, italics: opts?.italics })],
      }),
    ],
  });
}

interface DocxFitLayout {
  scale: number;
  bodyPt: number;
  hdrPt: number;
  cellPadV: number;
  cellPadH: number;
  lineSpacingDxa: number;
  marginTopMm: number;
  marginBottomMm: number;
  marginLeftMm: number;
  marginRightMm: number;
  contentWidthDxa: number;
  sigGapDxa: number;
}

function estimateRowLines(
  cells: string[],
  colWidthsDxa: number[],
  fontPt: number,
  padH: number
): number {
  let maxLines = 1;
  for (let i = 0; i < cells.length; i += 1) {
    const text = cells[i] || '';
    if (!text) continue;
    const innerW = Math.max(200, (colWidthsDxa[i] || 800) - padH * 2);
    const charsPerLine = Math.max(4, Math.floor(innerW / (fontPt * 10.6)));
    const lines = Math.max(1, Math.ceil(text.length / charsPerLine));
    if (lines > maxLines) maxLines = lines;
  }
  return maxLines;
}

function makeMetaDocxCell(
  label: string,
  value: string,
  widthDxa: number,
  sizePt: number,
  padV: number,
  lineSpacingDxa: number
): TableCell {
  if (value && value.trim()) {
    return makeDocxCell(`${label}${value}`, widthDxa, sizePt, {
      noBorder: true,
      padV,
      lineSpacingDxa,
    });
  }
  const padH = 80;
  return new TableCell({
    width: { size: widthDxa, type: WidthType.DXA },
    verticalAlign: VerticalAlign.CENTER,
    borders: NO_BORDERS,
    margins: { top: padV, bottom: padV, left: padH, right: padH },
    children: [
      makeDocxDottedParagraph(Math.max(400, widthDxa - padH * 2), sizePt, [{ label }], {
        beforeDxa: 0,
        afterDxa: 0,
      }),
    ],
  });
}

function computeDocxFitLayout(params: {
  orientation: PaperOrientation;
  baseFontPt: number;
  colWeights: number[];
  headerRowTexts: string[][];
  dataRowTexts: string[][];
  extraFixedBlocksAtScale1Dxa: number;
  sigGapAtScale1Dxa: number;
}): DocxFitLayout {
  const pageWidthMm = params.orientation === 'portrait' ? 210 : 297;
  const pageHeightMm = params.orientation === 'portrait' ? 297 : 210;

  for (const scale of SCALE_STEPS) {
    const marginTopMm =
      scale >= 0.9 ? A4_STD_MARGINS_MM.top : scale >= 0.78 ? 13 : scale >= 0.6 ? 9 : 5;
    const marginBottomMm =
      scale >= 0.9 ? A4_STD_MARGINS_MM.bottom : scale >= 0.78 ? 13 : scale >= 0.6 ? 9 : 5;
    const marginLeftMm =
      scale >= 0.9 ? A4_STD_MARGINS_MM.left : scale >= 0.72 ? 14 : 9;
    const marginRightMm =
      scale >= 0.9 ? A4_STD_MARGINS_MM.right : scale >= 0.72 ? 11 : 9;

    const contentWidthDxa = convertMillimetersToTwip(pageWidthMm - marginLeftMm - marginRightMm);
    const printableHeightDxa = convertMillimetersToTwip(pageHeightMm - marginTopMm - marginBottomMm);

    const bodyPt = Math.max(5, Math.round(params.baseFontPt * scale * 2) / 2);
    const hdrPt = Math.max(
      6.5,
      Math.round(params.baseFontPt * Math.min(1, 0.28 + 0.72 * scale) * 2) / 2
    );
    const cellPadV = Math.max(5, Math.round(62 * scale));
    const cellPadH = Math.max(35, Math.round(85 * scale));
    const lineSpacingDxa = Math.max(120, Math.round(bodyPt * 20 * 1.12));
    const sigGapDxa = Math.max(160, Math.round(params.sigGapAtScale1Dxa * scale));

    const colWidths = params.colWeights.map((w) => Math.floor(contentWidthDxa * w));

    let tableHeightDxa = 0;
    for (const hRow of params.headerRowTexts) {
      const lines = estimateRowLines(hRow, colWidths, bodyPt, cellPadH);
      tableHeightDxa += lines * lineSpacingDxa + cellPadV * 2 + 24;
    }
    for (const dRow of params.dataRowTexts) {
      const lines = estimateRowLines(dRow, colWidths, bodyPt, cellPadH);
      tableHeightDxa += lines * lineSpacingDxa + cellPadV * 2 + 20;
    }

    const fixedHeightDxa =
      Math.round(params.extraFixedBlocksAtScale1Dxa * Math.min(1, 0.25 + 0.75 * scale)) +
      sigGapDxa;

    // Keep 9% safety buffer so Word/LibreOffice never spill footer or signature to page 2
    if (tableHeightDxa + fixedHeightDxa <= printableHeightDxa * 0.91) {
      return {
        scale,
        bodyPt,
        hdrPt,
        cellPadV,
        cellPadH,
        lineSpacingDxa,
        marginTopMm,
        marginBottomMm,
        marginLeftMm,
        marginRightMm,
        contentWidthDxa,
        sigGapDxa,
      };
    }
  }

  // Tightest fallback
  const minScale = SCALE_STEPS[SCALE_STEPS.length - 1];
  const marginTopMm = 5;
  const marginLeftMm = 9;
  const marginRightMm = 9;
  const contentWidthDxa = convertMillimetersToTwip(pageWidthMm - marginLeftMm - marginRightMm);
  const bodyPt = Math.max(5, Math.round(params.baseFontPt * minScale * 2) / 2);
  return {
    scale: minScale,
    bodyPt,
    hdrPt: Math.max(6.5, Math.round(params.baseFontPt * (0.28 + 0.72 * minScale) * 2) / 2),
    cellPadV: 5,
    cellPadH: 35,
    lineSpacingDxa: Math.max(120, Math.round(bodyPt * 20 * 1.12)),
    marginTopMm,
    marginBottomMm: marginTopMm,
    marginLeftMm,
    marginRightMm,
    contentWidthDxa,
    sigGapDxa: 160,
  };
}

function buildDocxSectionProperties(fit: DocxFitLayout, orientation: PaperOrientation) {
  return {
    page: {
      size: {
        width: convertMillimetersToTwip(210),
        height: convertMillimetersToTwip(297),
        orientation:
          orientation === 'landscape' ? PageOrientation.LANDSCAPE : PageOrientation.PORTRAIT,
      },
      margin: {
        top: convertMillimetersToTwip(fit.marginTopMm),
        bottom: convertMillimetersToTwip(fit.marginBottomMm),
        left: convertMillimetersToTwip(fit.marginLeftMm),
        right: convertMillimetersToTwip(fit.marginRightMm),
      },
    },
  };
}

function buildSignatureTableDocx(
  columns: { title: string; subtitle?: string; name?: string }[],
  totalWidthDxa: number,
  sizePt: number,
  sigGapDxa = 480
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
                  keepNext: true,
                  spacing: { before: Math.round(sigGapDxa * 0.2), after: 30 },
                  children: [makeRun(col.title, sizePt, { bold: true })],
                }),
                new Paragraph({
                  alignment: AlignmentType.CENTER,
                  keepNext: true,
                  spacing: { before: 0, after: sigGapDxa },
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
// 1. DANH SÁCH HỌC SINH DỰ THI (Danh sách dán phòng thi - Tự căn 1 trang A4)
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

export async function buildAttendanceListDocxBlob(
  exam: Exam,
  groups: AttendanceExportRoomGroup[],
  options: ExportOptions
): Promise<Blob> {
  if (groups.length === 0) {
    throw new Error('Không có danh sách thí sinh dự thi để xuất tệp Word.');
  }
  const basePt = options.fontSize;
  const allSubjectsText = formatExamSubjectsList(exam);
  const weights = [0.05, 0.11, 0.24, 0.13, 0.12, 0.23, 0.12];

  const sections = groups.map((group) => {
    const sorted = sortStudentsBySbd(group.students);
    const dataRowTexts = sorted.map((s, idx) => [
      String(idx + 1),
      s.sbd || '',
      s.fullName,
      s.dob,
      s.className ? `Lớp ${s.className}` : s.school || '',
      allSubjectsText,
      s.note || '',
    ]);

    const fit = computeDocxFitLayout({
      orientation: options.orientation,
      baseFontPt: basePt,
      colWeights: weights,
      headerRowTexts: [
        ['TT', 'Số báo danh', 'Họ và tên thí sinh', 'Ngày tháng năm sinh', 'Lớp', 'Môn thi', 'Ghi chú'],
      ],
      dataRowTexts,
      extraFixedBlocksAtScale1Dxa: 2300,
      sigGapAtScale1Dxa: 360,
    });

    const colWidths = weights.map((w) => Math.floor(fit.contentWidthDxa * w));
    colWidths[2] += fit.contentWidthDxa - colWidths.reduce((a, b) => a + b, 0);

    const leftHeaderW = Math.floor(fit.contentWidthDxa * 0.44);
    const rightHeaderW = fit.contentWidthDxa - leftHeaderW;

    const headerRow = new TableRow({
      tableHeader: true,
      cantSplit: true,
      children: [
        makeDocxCell('TT', colWidths[0], fit.bodyPt, {
          bold: true,
          align: AlignmentType.CENTER,
          padV: fit.cellPadV,
          padH: fit.cellPadH,
          lineSpacingDxa: fit.lineSpacingDxa,
        }),
        makeDocxCell('Số báo danh', colWidths[1], fit.bodyPt, {
          bold: true,
          align: AlignmentType.CENTER,
          padV: fit.cellPadV,
          padH: fit.cellPadH,
          lineSpacingDxa: fit.lineSpacingDxa,
        }),
        makeDocxCell('Họ và tên thí sinh', colWidths[2], fit.bodyPt, {
          bold: true,
          align: AlignmentType.CENTER,
          padV: fit.cellPadV,
          padH: fit.cellPadH,
          lineSpacingDxa: fit.lineSpacingDxa,
        }),
        makeDocxCell('Ngày tháng năm sinh', colWidths[3], fit.bodyPt, {
          bold: true,
          align: AlignmentType.CENTER,
          padV: fit.cellPadV,
          padH: fit.cellPadH,
          lineSpacingDxa: fit.lineSpacingDxa,
        }),
        makeDocxCell('Lớp', colWidths[4], fit.bodyPt, {
          bold: true,
          align: AlignmentType.CENTER,
          padV: fit.cellPadV,
          padH: fit.cellPadH,
          lineSpacingDxa: fit.lineSpacingDxa,
        }),
        makeDocxCell('Môn thi', colWidths[5], fit.bodyPt, {
          bold: true,
          align: AlignmentType.CENTER,
          padV: fit.cellPadV,
          padH: fit.cellPadH,
          lineSpacingDxa: fit.lineSpacingDxa,
        }),
        makeDocxCell('Ghi chú', colWidths[6], fit.bodyPt, {
          bold: true,
          align: AlignmentType.CENTER,
          padV: fit.cellPadV,
          padH: fit.cellPadH,
          lineSpacingDxa: fit.lineSpacingDxa,
        }),
      ],
    });

    const dataRows = sorted.map((s, idx) =>
      new TableRow({
        cantSplit: true,
        children: [
          makeDocxCell(String(idx + 1), colWidths[0], fit.bodyPt, {
            align: AlignmentType.CENTER,
            padV: fit.cellPadV,
            padH: fit.cellPadH,
            lineSpacingDxa: fit.lineSpacingDxa,
          }),
          makeDocxCell(s.sbd || '', colWidths[1], fit.bodyPt, {
            align: AlignmentType.CENTER,
            padV: fit.cellPadV,
            padH: fit.cellPadH,
            lineSpacingDxa: fit.lineSpacingDxa,
          }),
          makeDocxCell(s.fullName, colWidths[2], fit.bodyPt, {
            align: AlignmentType.LEFT,
            padV: fit.cellPadV,
            padH: fit.cellPadH,
            lineSpacingDxa: fit.lineSpacingDxa,
          }),
          makeDocxCell(s.dob, colWidths[3], fit.bodyPt, {
            align: AlignmentType.CENTER,
            padV: fit.cellPadV,
            padH: fit.cellPadH,
            lineSpacingDxa: fit.lineSpacingDxa,
          }),
          makeDocxCell(s.className ? `Lớp ${s.className}` : s.school || '', colWidths[4], fit.bodyPt, {
            align: AlignmentType.CENTER,
            padV: fit.cellPadV,
            padH: fit.cellPadH,
            lineSpacingDxa: fit.lineSpacingDxa,
          }),
          makeDocxCell(allSubjectsText, colWidths[5], fit.bodyPt, {
            align: AlignmentType.LEFT,
            padV: fit.cellPadV,
            padH: fit.cellPadH,
            lineSpacingDxa: fit.lineSpacingDxa,
          }),
          makeDocxCell(s.note || '', colWidths[6], fit.bodyPt, {
            align: AlignmentType.LEFT,
            padV: fit.cellPadV,
            padH: fit.cellPadH,
            lineSpacingDxa: fit.lineSpacingDxa,
          }),
        ],
      })
    );

    const headerTable = new Table({
      width: { size: fit.contentWidthDxa, type: WidthType.DXA },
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
                  children: [makeRun('ỦY BAN NHÂN XÃ BA VÌ', fit.hdrPt, { bold: true })],
                }),
                new Paragraph({
                  alignment: AlignmentType.CENTER,
                  spacing: { before: 0, after: 20 },
                  children: [makeRun('TRƯỜNG TH&THCS BA VÌ', fit.hdrPt, { bold: true })],
                }),
                group.siteName
                  ? new Paragraph({
                      alignment: AlignmentType.CENTER,
                      spacing: { before: 0, after: 0 },
                      children: [
                        makeRun(`ĐỊA ĐIỂM THI: ${group.siteName}`, fit.hdrPt, { bold: true }),
                      ],
                    })
                  : makeDocxDottedParagraph(
                      Math.max(400, leftHeaderW - 80),
                      fit.hdrPt,
                      [{ label: 'ĐỊA ĐIỂM THI: ', bold: true }],
                      { beforeDxa: 0, afterDxa: 0 }
                    ),
              ],
            }),
            new TableCell({
              width: { size: rightHeaderW, type: WidthType.DXA },
              borders: NO_BORDERS,
              children: [
                new Paragraph({
                  alignment: AlignmentType.CENTER,
                  spacing: { before: 0, after: 20 },
                  children: [makeRun('DANH SÁCH HỌC SINH DỰ THI', fit.hdrPt + 1, { bold: true })],
                }),
                new Paragraph({
                  alignment: AlignmentType.CENTER,
                  spacing: { before: 0, after: Math.round(110 * fit.scale) },
                  children: [makeRun(`KỲ THI ${exam.name}`, fit.hdrPt, { bold: true })],
                }),
                new Paragraph({
                  alignment: AlignmentType.CENTER,
                  spacing: { before: 0, after: 0 },
                  children: [
                    makeRun(`Phòng thi số: ${group.roomLabel}`, fit.hdrPt, { bold: true }),
                  ],
                }),
              ],
            }),
          ],
        }),
      ],
    });

    const footerLeftW = Math.floor(fit.contentWidthDxa * 0.55);
    const footerRightW = fit.contentWidthDxa - footerLeftW;
    const footerBefore = Math.max(40, Math.round(120 * fit.scale));

    const footerTable = new Table({
      width: { size: fit.contentWidthDxa, type: WidthType.DXA },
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
                  spacing: { before: footerBefore, after: 0 },
                  children: [
                    makeRun(`Bảng này có ${sorted.length} thí sinh đủ ĐK dự thi`, fit.hdrPt),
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
                  keepNext: true,
                  spacing: { before: footerBefore, after: 30 },
                  children: [
                    makeRun('Ba Vì, ngày ...... tháng ...... năm ......', fit.hdrPt, {
                      italics: true,
                    }),
                  ],
                }),
                new Paragraph({
                  alignment: AlignmentType.CENTER,
                  spacing: { before: 0, after: 0 },
                  children: [makeRun('TRƯỞNG BAN COI THI', fit.hdrPt, { bold: true })],
                }),
              ],
            }),
          ],
        }),
      ],
    });

    return {
      properties: buildDocxSectionProperties(fit, options.orientation),
      children: [
        headerTable,
        new Paragraph({
          spacing: {
            before: Math.max(30, Math.round(80 * fit.scale)),
            after: Math.max(30, Math.round(60 * fit.scale)),
          },
          children: [],
        }),
        new Table({
          width: { size: fit.contentWidthDxa, type: WidthType.DXA },
          layout: TableLayoutType.FIXED,
          rows: [headerRow, ...dataRows],
        }),
        footerTable,
      ],
    };
  });

  const doc = new Document({ sections });
  return Packer.toBlob(doc);
}

export async function exportAttendanceListDocx(
  exam: Exam,
  groups: AttendanceExportRoomGroup[],
  options: ExportOptions,
  fileSuffix = ''
): Promise<void> {
  const blob = await buildAttendanceListDocxBlob(exam, groups, options);
  saveAs(blob, `Danh_sach_du_thi_${sanitizeFileName(exam.name)}${fileSuffix}.docx`);
}

export async function buildAttendanceListExcelBlob(
  exam: Exam,
  groups: AttendanceExportRoomGroup[],
  options: ExportOptions
): Promise<Blob> {
  if (groups.length === 0) {
    throw new Error('Không có danh sách thí sinh dự thi để xuất tệp Excel.');
  }
  const wb = new ExcelJS.Workbook();
  const usedSheetNames = new Set<string>();
  const fontSize = options.fontSize;
  const allSubjectsText = formatExamSubjectsList(exam);

  groups.forEach((group, gIdx) => {
    const rawSheetLabel = `${shortSiteCode(group.siteName)}_${group.subjectName.slice(0, 8)}_${group.roomLabel}`;
    const sheetName = sanitizeSheetName(rawSheetLabel, `Phong_${gIdx + 1}`, usedSheetNames);
    const ws = wb.addWorksheet(sheetName, {
      pageSetup: {
        paperSize: 9,
        orientation: options.orientation,
        fitToPage: true,
        fitToWidth: 1,
        fitToHeight: 1,
        horizontalCentered: true,
        margins: EXCEL_A4_STD_MARGINS,
      },
    });

    ws.columns = [
      { width: 6 },
      { width: 14 },
      { width: 28 },
      { width: 16 },
      { width: 16 },
      { width: 28 },
      { width: 16 },
    ];

    ws.mergeCells('A1:C1');
    ws.getCell('A1').value = 'ỦY BAN NHÂN XÃ BA VÌ';
    ws.getCell('A1').font = { name: 'Times New Roman', size: fontSize, bold: true };
    ws.getCell('A1').alignment = { horizontal: 'center', vertical: 'middle' };

    ws.mergeCells('D1:G1');
    ws.getCell('D1').value = 'DANH SÁCH HỌC SINH DỰ THI';
    ws.getCell('D1').font = { name: 'Times New Roman', size: fontSize + 1, bold: true };
    ws.getCell('D1').alignment = { horizontal: 'center', vertical: 'middle' };

    ws.mergeCells('A2:C2');
    ws.getCell('A2').value = 'TRƯỜNG TH&THCS BA VÌ';
    ws.getCell('A2').font = { name: 'Times New Roman', size: fontSize, bold: true };
    ws.getCell('A2').alignment = { horizontal: 'center', vertical: 'middle' };

    ws.mergeCells('D2:G2');
    ws.getCell('D2').value = `KỲ THI ${exam.name}`;
    ws.getCell('D2').font = { name: 'Times New Roman', size: fontSize, bold: true };
    ws.getCell('D2').alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };

    ws.mergeCells('A3:C3');
    ws.getCell('A3').value = `ĐỊA ĐIỂM THI: ${group.siteName || '.........'}`;
    ws.getCell('A3').font = { name: 'Times New Roman', size: fontSize, bold: true };
    ws.getCell('A3').alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };

    ws.mergeCells('D4:G4');
    ws.getCell('D4').value = `Phòng thi số: ${group.roomLabel}`;
    ws.getCell('D4').font = { name: 'Times New Roman', size: fontSize, bold: true };
    ws.getCell('D4').alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };

    const headerRow = ws.getRow(6);
    headerRow.values = [
      'TT',
      'Số báo danh',
      'Họ và tên thí sinh',
      'Ngày tháng năm sinh',
      'Lớp',
      'Môn thi',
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
        allSubjectsText,
        s.note || '',
      ]);
      row.font = { name: 'Times New Roman', size: fontSize };
      row.height = 24;
      row.eachCell((cell, colNumber) => {
        cell.border = {
          top: { style: 'thin' },
          left: { style: 'thin' },
          bottom: { style: 'thin' },
          right: { style: 'thin' },
        };
        cell.alignment = {
          vertical: 'middle',
          horizontal: colNumber === 3 || colNumber === 6 || colNumber === 7 ? 'left' : 'center',
          wrapText: true,
        };
      });
    });

    const footerRow1 = ws.rowCount + 2;
    ws.mergeCells(`A${footerRow1}:C${footerRow1}`);
    ws.getCell(`A${footerRow1}`).value = `Bảng này có ${sorted.length} thí sinh đủ ĐK dự thi`;
    ws.getCell(`A${footerRow1}`).font = { name: 'Times New Roman', size: fontSize };
    ws.getCell(`A${footerRow1}`).alignment = { horizontal: 'left' };

    ws.mergeCells(`D${footerRow1}:G${footerRow1}`);
    ws.getCell(`D${footerRow1}`).value = 'Ba Vì, ngày ...... tháng ...... năm ......';
    ws.getCell(`D${footerRow1}`).font = { name: 'Times New Roman', size: fontSize, italic: true };
    ws.getCell(`D${footerRow1}`).alignment = { horizontal: 'center' };

    const footerRow2 = footerRow1 + 1;
    ws.mergeCells(`D${footerRow2}:G${footerRow2}`);
    ws.getCell(`D${footerRow2}`).value = 'TRƯỞNG BAN COI THI';
    ws.getCell(`D${footerRow2}`).font = { name: 'Times New Roman', size: fontSize, bold: true };
    ws.getCell(`D${footerRow2}`).alignment = { horizontal: 'center' };
  });

  const buffer = await wb.xlsx.writeBuffer();
  return new Blob([buffer], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
}

export async function exportAttendanceListExcel(
  exam: Exam,
  groups: AttendanceExportRoomGroup[],
  options: ExportOptions,
  fileSuffix = ''
): Promise<void> {
  const blob = await buildAttendanceListExcelBlob(exam, groups, options);
  saveAs(blob, `Danh_sach_du_thi_${sanitizeFileName(exam.name)}${fileSuffix}.xlsx`);
}

export async function buildAttendanceListPdfBlob(
  exam: Exam,
  groups: AttendanceExportRoomGroup[],
  options: ExportOptions
): Promise<Blob> {
  if (groups.length === 0) {
    throw new Error('Không có danh sách thí sinh dự thi để xuất tệp PDF.');
  }
  const [doc, scratch] = await Promise.all([
    createVietnamesePdf(options.orientation),
    createVietnamesePdf(options.orientation),
  ]);
  const fontSize = options.fontSize;
  const allSubjectsText = formatExamSubjectsList(exam);

  groups.forEach((group, gIdx) => {
    const sorted = sortStudentsBySbd(group.students);

    const renderGroup = (targetDoc: jsPDF, scale: number): number => {
      const pageW = targetDoc.internal.pageSize.getWidth();
      const { left: marginLeft, right: marginRight, top: topY, bottom: marginBottom } =
        getPdfMarginsMm(scale);
      const contentW = pageW - marginLeft - marginRight;

      const hdrFactor = Math.min(1, 0.28 + 0.72 * scale);
      const hdrFontPt = Math.max(6.5, (fontSize - 1) * hdrFactor);
      const titleFontPt = Math.max(7, fontSize * hdrFactor);
      const hdrLineH = Math.max(2.9, 5.4 * hdrFactor);

      const tableFontPt = Math.max(4.4, (fontSize - 1) * scale);
      const padV = Math.max(0.22, 1.9 * scale);
      const padH = Math.max(0.6, 1.5 * scale);

      const leftMaxW = contentW * 0.42;
      const rightMaxW = contentW * 0.54;
      const leftCenterX = marginLeft + leftMaxW / 2;
      const rightCenterX = marginLeft + contentW - rightMaxW / 2;

      targetDoc.setFont(PDF_FONT_FAMILY, 'bold');
      targetDoc.setFontSize(hdrFontPt);
      let leftEndY = drawWrappedCenterLines(
        targetDoc,
        ['ỦY BAN NHÂN XÃ BA VÌ', 'TRƯỜNG TH&THCS BA VÌ'],
        leftCenterX,
        topY,
        leftMaxW,
        hdrLineH
      );
      if (group.siteName && group.siteName.trim()) {
        leftEndY = drawWrappedCenterLines(
          targetDoc,
          [`ĐỊA ĐIỂM THI: ${group.siteName}`],
          leftCenterX,
          leftEndY,
          leftMaxW,
          hdrLineH
        );
      } else {
        drawPdfDottedLine(
          targetDoc,
          marginLeft,
          marginLeft + leftMaxW,
          leftEndY,
          hdrFontPt,
          [{ label: 'ĐỊA ĐIỂM THI: ', bold: true }]
        );
        leftEndY += hdrLineH;
      }

      targetDoc.setFontSize(titleFontPt);
      let rightY = drawWrappedCenterLines(
        targetDoc,
        ['DANH SÁCH HỌC SINH DỰ THI'],
        rightCenterX,
        topY,
        rightMaxW,
        hdrLineH
      );
      targetDoc.setFontSize(hdrFontPt);
      rightY = drawWrappedCenterLines(
        targetDoc,
        [`KỲ THI ${exam.name}`],
        rightCenterX,
        rightY,
        rightMaxW,
        hdrLineH * 0.95
      );
      rightY += Math.max(1, 2.2 * scale);
      rightY = drawWrappedCenterLines(
        targetDoc,
        [`Phòng thi số: ${group.roomLabel}`],
        rightCenterX,
        rightY,
        rightMaxW,
        hdrLineH * 0.95
      );

      const startTableY = Math.max(leftEndY, rightY) + Math.max(1.5, 2.8 * scale);

      autoTable(targetDoc, {
        startY: startTableY,
        margin: { left: marginLeft, right: marginRight, top: topY, bottom: marginBottom },
        head: [
          [
            'TT',
            'Số báo danh',
            'Họ và tên thí sinh',
            'Ngày tháng năm sinh',
            'Lớp',
            'Môn thi',
            'Ghi chú',
          ],
        ],
        body: sorted.map((s, idx) => [
          String(idx + 1),
          s.sbd || '',
          s.fullName,
          s.dob,
          s.className ? `Lớp ${s.className}` : s.school || '',
          allSubjectsText,
          s.note || '',
        ]),
        theme: 'grid',
        styles: {
          font: PDF_FONT_FAMILY,
          fontSize: tableFontPt,
          textColor: [0, 0, 0],
          lineColor: [0, 0, 0],
          lineWidth: 0.2,
          cellPadding: { top: padV, bottom: padV, left: padH, right: padH },
          valign: 'middle',
        },
        headStyles: {
          fillColor: [255, 255, 255],
          textColor: [0, 0, 0],
          fontStyle: 'bold',
          halign: 'center',
        },
        columnStyles: {
          0: { cellWidth: contentW * 0.05, halign: 'center' },
          1: { cellWidth: contentW * 0.11, halign: 'center' },
          2: { cellWidth: contentW * 0.24, halign: 'left' },
          3: { cellWidth: contentW * 0.13, halign: 'center' },
          4: { cellWidth: contentW * 0.12, halign: 'center' },
          5: { cellWidth: contentW * 0.23, halign: 'left' },
          6: { cellWidth: contentW * 0.12, halign: 'left' },
        },
        rowPageBreak: 'avoid',
      });

      const finalY = (targetDoc as unknown as { lastAutoTable: { finalY: number } }).lastAutoTable
        .finalY;
      const fy = finalY + Math.max(3.5, 7 * scale);

      targetDoc.setFont(PDF_FONT_FAMILY, 'normal');
      targetDoc.setFontSize(hdrFontPt);
      targetDoc.text(`Bảng này có ${sorted.length} thí sinh đủ ĐK dự thi`, marginLeft + 4, fy);

      const signCenterX = marginLeft + contentW * 0.78;
      targetDoc.setFont(PDF_FONT_FAMILY, 'italic');
      targetDoc.text('Ba Vì, ngày ...... tháng ...... năm ......', signCenterX, fy, {
        align: 'center',
      });

      const signTitleY = fy + Math.max(4, 5.5 * hdrFactor);
      targetDoc.setFont(PDF_FONT_FAMILY, 'bold');
      targetDoc.text('TRƯỞNG BAN COI THI', signCenterX, signTitleY, { align: 'center' });

      return signTitleY + 2;
    };

    const bestScale = findBestSinglePagePdfScale(scratch, renderGroup);
    if (gIdx > 0) doc.addPage();
    renderGroup(doc, bestScale);
  });

  return doc.output('blob');
}

export async function exportAttendanceListPdf(
  exam: Exam,
  groups: AttendanceExportRoomGroup[],
  options: ExportOptions,
  fileSuffix = ''
): Promise<void> {
  const blob = await buildAttendanceListPdfBlob(exam, groups, options);
  saveAs(blob, `Danh_sach_du_thi_${sanitizeFileName(exam.name)}${fileSuffix}.pdf`);
}

// ============================================================================
// 2. PHIẾU THU BÀI (Tự căn 1 trang A4 - Chỉ điền SBD, Họ tên, Ngày, tháng, năm sinh)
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

export async function buildSubmissionSheetsDocxBlob(
  exam: Exam,
  groups: SubmissionExportGroup[],
  options: ExportOptions
): Promise<Blob> {
  if (groups.length === 0) {
    throw new Error('Không có phiếu thu bài để xuất tệp Word.');
  }
  const basePt = options.fontSize;
  const weights = [0.06, 0.12, 0.29, 0.15, 0.11, 0.15, 0.12];

  const sections = groups.map((group) => {
    const sorted = sortStudentsBySbd(group.students);
    const classLabel = formatClassLabel(sorted);
    const schoolLabel = formatSchoolLabel(sorted);

    const dataRowTexts = sorted.map((s, idx) => [
      String(idx + 1),
      s.sbd || '',
      s.fullName,
      formatDateVN(s.dob),
      '',
      '',
      '',
    ]);

    const fit = computeDocxFitLayout({
      orientation: options.orientation,
      baseFontPt: basePt,
      colWeights: weights,
      headerRowTexts: [
        [
          'STT',
          'Số báo danh',
          'Họ và tên học sinh',
          'Ngày, tháng, năm sinh',
          'Số tờ/ Mã đề',
          'Ký nộp bài',
          'Ghi chú',
        ],
      ],
      dataRowTexts,
      extraFixedBlocksAtScale1Dxa: 4550,
      sigGapAtScale1Dxa: 420,
    });

    const colWidths = weights.map((w) => Math.floor(fit.contentWidthDxa * w));
    colWidths[2] += fit.contentWidthDxa - colWidths.reduce((a, b) => a + b, 0);

    const leftHdrW = Math.floor(fit.contentWidthDxa * 0.42);
    const rightHdrW = fit.contentWidthDxa - leftHdrW;

    const metaLeftW = Math.floor(fit.contentWidthDxa * 0.62);
    const metaRightW = fit.contentWidthDxa - metaLeftW;
    const metaClassW = Math.floor(fit.contentWidthDxa * 0.34);
    const metaSchoolW = fit.contentWidthDxa - metaClassW;

    const headerRow = new TableRow({
      tableHeader: true,
      cantSplit: true,
      children: [
        makeDocxCell('STT', colWidths[0], fit.bodyPt, {
          bold: true,
          align: AlignmentType.CENTER,
          padV: fit.cellPadV,
          padH: fit.cellPadH,
          lineSpacingDxa: fit.lineSpacingDxa,
        }),
        makeDocxCell('Số báo danh', colWidths[1], fit.bodyPt, {
          bold: true,
          align: AlignmentType.CENTER,
          padV: fit.cellPadV,
          padH: fit.cellPadH,
          lineSpacingDxa: fit.lineSpacingDxa,
        }),
        makeDocxCell('Họ và tên học sinh', colWidths[2], fit.bodyPt, {
          bold: true,
          align: AlignmentType.CENTER,
          padV: fit.cellPadV,
          padH: fit.cellPadH,
          lineSpacingDxa: fit.lineSpacingDxa,
        }),
        makeDocxCell('Ngày, tháng, năm sinh', colWidths[3], fit.bodyPt, {
          bold: true,
          align: AlignmentType.CENTER,
          padV: fit.cellPadV,
          padH: fit.cellPadH,
          lineSpacingDxa: fit.lineSpacingDxa,
        }),
        makeDocxCell('Số tờ/ Mã đề', colWidths[4], fit.bodyPt, {
          bold: true,
          align: AlignmentType.CENTER,
          padV: fit.cellPadV,
          padH: fit.cellPadH,
          lineSpacingDxa: fit.lineSpacingDxa,
        }),
        makeDocxCell('Ký nộp bài', colWidths[5], fit.bodyPt, {
          bold: true,
          align: AlignmentType.CENTER,
          padV: fit.cellPadV,
          padH: fit.cellPadH,
          lineSpacingDxa: fit.lineSpacingDxa,
        }),
        makeDocxCell('Ghi chú', colWidths[6], fit.bodyPt, {
          bold: true,
          align: AlignmentType.CENTER,
          padV: fit.cellPadV,
          padH: fit.cellPadH,
          lineSpacingDxa: fit.lineSpacingDxa,
        }),
      ],
    });

    const dataRows = sorted.map((s, idx) =>
      new TableRow({
        cantSplit: true,
        children: [
          makeDocxCell(String(idx + 1), colWidths[0], fit.bodyPt, {
            align: AlignmentType.CENTER,
            padV: fit.cellPadV,
            padH: fit.cellPadH,
            lineSpacingDxa: fit.lineSpacingDxa,
          }),
          makeDocxCell(s.sbd || '', colWidths[1], fit.bodyPt, {
            align: AlignmentType.CENTER,
            padV: fit.cellPadV,
            padH: fit.cellPadH,
            lineSpacingDxa: fit.lineSpacingDxa,
          }),
          makeDocxCell(s.fullName, colWidths[2], fit.bodyPt, {
            align: AlignmentType.LEFT,
            padV: fit.cellPadV,
            padH: fit.cellPadH,
            lineSpacingDxa: fit.lineSpacingDxa,
          }),
          makeDocxCell(formatDateVN(s.dob), colWidths[3], fit.bodyPt, {
            align: AlignmentType.CENTER,
            padV: fit.cellPadV,
            padH: fit.cellPadH,
            lineSpacingDxa: fit.lineSpacingDxa,
          }),
          makeDocxCell('', colWidths[4], fit.bodyPt, {
            align: AlignmentType.CENTER,
            padV: fit.cellPadV,
            padH: fit.cellPadH,
            lineSpacingDxa: fit.lineSpacingDxa,
          }),
          makeDocxCell('', colWidths[5], fit.bodyPt, {
            align: AlignmentType.CENTER,
            padV: fit.cellPadV,
            padH: fit.cellPadH,
            lineSpacingDxa: fit.lineSpacingDxa,
          }),
          makeDocxCell('', colWidths[6], fit.bodyPt, {
            align: AlignmentType.CENTER,
            padV: fit.cellPadV,
            padH: fit.cellPadH,
            lineSpacingDxa: fit.lineSpacingDxa,
          }),
        ],
      })
    );

    const topHdrPt = Math.max(7.5, fit.hdrPt - 1);
    const metaPadV = Math.max(15, Math.round(40 * fit.scale));

    const topHeaderTable = new Table({
      width: { size: fit.contentWidthDxa, type: WidthType.DXA },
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
                  spacing: { before: 0, after: 15 },
                  children: [makeRun('UBND XÃ BA VÌ', topHdrPt)],
                }),
                new Paragraph({
                  alignment: AlignmentType.CENTER,
                  spacing: { before: 0, after: 15 },
                  children: [makeRun('TRƯỜNG TH&THCS BA VÌ', topHdrPt, { bold: true })],
                }),
                new Paragraph({
                  alignment: AlignmentType.CENTER,
                  spacing: { before: 0, after: 0 },
                  children: [makeRun(`KỲ THI: ${exam.name}`, topHdrPt)],
                }),
              ],
            }),
            new TableCell({
              width: { size: rightHdrW, type: WidthType.DXA },
              borders: NO_BORDERS,
              children: [
                new Paragraph({
                  alignment: AlignmentType.CENTER,
                  spacing: { before: 0, after: 15 },
                  children: [
                    makeRun('CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM', topHdrPt, { bold: true }),
                  ],
                }),
                new Paragraph({
                  alignment: AlignmentType.CENTER,
                  spacing: { before: 0, after: 0 },
                  children: [makeRun('Độc lập – Tự do – Hạnh Phúc', topHdrPt, { bold: true })],
                }),
              ],
            }),
          ],
        }),
      ],
    });

    const metaLineSpacing = Math.max(185, Math.round(fit.hdrPt * 22));
    const metaTable = new Table({
      width: { size: fit.contentWidthDxa, type: WidthType.DXA },
      layout: TableLayoutType.FIXED,
      borders: NO_BORDERS,
      rows: [
        new TableRow({
          children: [
            makeMetaDocxCell(
              'Điểm thi: ',
              group.siteName,
              metaLeftW,
              fit.hdrPt,
              metaPadV,
              metaLineSpacing
            ),
            makeMetaDocxCell(
              'Phòng thi: ',
              group.room.name,
              metaRightW,
              fit.hdrPt,
              metaPadV,
              metaLineSpacing
            ),
          ],
        }),
        new TableRow({
          children: [
            makeMetaDocxCell(
              'Lớp: ',
              classLabel,
              metaClassW,
              fit.hdrPt,
              metaPadV,
              metaLineSpacing
            ),
            makeMetaDocxCell(
              'Trường: ',
              schoolLabel,
              metaSchoolW,
              fit.hdrPt,
              metaPadV,
              metaLineSpacing
            ),
          ],
        }),
        new TableRow({
          children: [
            makeMetaDocxCell(
              'Môn thi: ',
              group.subjectName,
              metaLeftW,
              fit.hdrPt,
              metaPadV,
              metaLineSpacing
            ),
            makeMetaDocxCell(
              'Ngày thi: ',
              group.examDate ? formatDateVN(group.examDate) : '',
              metaRightW,
              fit.hdrPt,
              metaPadV,
              metaLineSpacing
            ),
          ],
        }),
      ],
    });

    const summaryBefore = Math.max(40, Math.round(100 * fit.scale));
    const summaryAfter = Math.max(15, Math.round(35 * fit.scale));

    return {
      properties: buildDocxSectionProperties(fit, options.orientation),
      children: [
        topHeaderTable,
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: {
            before: Math.max(50, Math.round(130 * fit.scale)),
            after: Math.max(30, Math.round(80 * fit.scale)),
          },
          children: [makeRun('PHIẾU THU BÀI', fit.hdrPt + 1, { bold: true })],
        }),
        metaTable,
        new Paragraph({
          spacing: {
            before: Math.max(20, Math.round(45 * fit.scale)),
            after: Math.max(20, Math.round(45 * fit.scale)),
          },
          children: [],
        }),
        new Table({
          width: { size: fit.contentWidthDxa, type: WidthType.DXA },
          layout: TableLayoutType.FIXED,
          rows: [headerRow, ...dataRows],
        }),
        makeDocxDottedParagraph(
          fit.contentWidthDxa,
          fit.hdrPt,
          [
            { label: 'Tổng số học sinh trong danh sách: ', stopFraction: 0.48 },
            { label: 'Có mặt: ', stopFraction: 0.74 },
            { label: 'Vắng mặt: ' },
          ],
          { beforeDxa: summaryBefore, afterDxa: summaryAfter, keepNext: true }
        ),
        makeDocxDottedParagraph(
          fit.contentWidthDxa,
          fit.hdrPt,
          [
            { label: 'Tổng số bài thu: ', suffix: ' bài', stopFraction: 0.46 },
            { label: 'Tổng số tờ giấy làm bài: ', suffix: ' tờ' },
          ],
          { beforeDxa: 15, afterDxa: summaryAfter, keepNext: true }
        ),
        makeDocxDottedParagraph(
          fit.contentWidthDxa,
          fit.hdrPt,
          [{ label: 'Tình trạng bài thu / các trường hợp đặc biệt: ' }],
          { beforeDxa: 15, afterDxa: summaryAfter, keepNext: true }
        ),
        makeDocxDottedParagraph(
          fit.contentWidthDxa,
          fit.hdrPt,
          [{ label: '' }],
          { beforeDxa: 0, afterDxa: Math.max(30, Math.round(90 * fit.scale)), keepNext: true }
        ),
        buildSignatureTableDocx(
          [
            { title: 'CÁN BỘ COI THI 1', subtitle: '(Ký, ghi rõ họ tên)', name: '' },
            { title: 'CÁN BỘ COI THI 2', subtitle: '(Ký, ghi rõ họ tên)', name: '' },
          ],
          fit.contentWidthDxa,
          fit.hdrPt,
          fit.sigGapDxa
        ),
      ],
    };
  });

  const doc = new Document({ sections });
  return Packer.toBlob(doc);
}

export async function exportSubmissionSheetsDocx(
  exam: Exam,
  groups: SubmissionExportGroup[],
  options: ExportOptions,
  fileSuffix = ''
): Promise<void> {
  const blob = await buildSubmissionSheetsDocxBlob(exam, groups, options);
  saveAs(blob, `Phieu_thu_bai_${sanitizeFileName(exam.name)}${fileSuffix}.docx`);
}

export async function buildSubmissionSheetsExcelBlob(
  exam: Exam,
  groups: SubmissionExportGroup[],
  options: ExportOptions
): Promise<Blob> {
  if (groups.length === 0) {
    throw new Error('Không có phiếu thu bài để xuất tệp Excel.');
  }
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
        fitToHeight: 1,
        horizontalCentered: true,
        margins: EXCEL_A4_STD_MARGINS,
      },
    });

    ws.columns = [
      { width: 6 },
      { width: 14 },
      { width: 30 },
      { width: 18 },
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
    ws.getCell('A3').alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };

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
      'Ngày, tháng, năm sinh',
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
        formatDateVN(s.dob),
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
      'Tổng số học sinh trong danh sách: ........................   Có mặt: ....................   Vắng mặt: ....................';
    ws.getCell(`A${r}`).font = { name: 'Times New Roman', size: fontSize };

    r += 1;
    ws.mergeCells(`A${r}:G${r}`);
    ws.getCell(`A${r}`).value =
      'Tổng số bài thu: ......................... bài      Tổng số tờ giấy làm bài: ......................... tờ';
    ws.getCell(`A${r}`).font = { name: 'Times New Roman', size: fontSize };

    r += 1;
    ws.mergeCells(`A${r}:G${r}`);
    ws.getCell(`A${r}`).value =
      'Tình trạng bài thu / các trường hợp đặc biệt: .....................................................................................';
    ws.getCell(`A${r}`).font = { name: 'Times New Roman', size: fontSize };

    r += 1;
    ws.mergeCells(`A${r}:G${r}`);
    ws.getCell(`A${r}`).value = '.'.repeat(138);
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
  return new Blob([buffer], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
}

export async function exportSubmissionSheetsExcel(
  exam: Exam,
  groups: SubmissionExportGroup[],
  options: ExportOptions,
  fileSuffix = ''
): Promise<void> {
  const blob = await buildSubmissionSheetsExcelBlob(exam, groups, options);
  saveAs(blob, `Phieu_thu_bai_${sanitizeFileName(exam.name)}${fileSuffix}.xlsx`);
}

export async function buildSubmissionSheetsPdfBlob(
  exam: Exam,
  groups: SubmissionExportGroup[],
  options: ExportOptions
): Promise<Blob> {
  if (groups.length === 0) {
    throw new Error('Không có phiếu thu bài để xuất tệp PDF.');
  }
  const [doc, scratch] = await Promise.all([
    createVietnamesePdf(options.orientation),
    createVietnamesePdf(options.orientation),
  ]);
  const fontSize = options.fontSize;

  groups.forEach((group, gIdx) => {
    const sorted = sortStudentsBySbd(group.students);
    const classLabel = formatClassLabel(sorted);
    const schoolLabel = formatSchoolLabel(sorted);

    const renderGroup = (targetDoc: jsPDF, scale: number): number => {
      const pageW = targetDoc.internal.pageSize.getWidth();
      const { left: marginLeft, right: marginRight, top: topY, bottom: marginBottom } =
        getPdfMarginsMm(scale);
      const contentW = pageW - marginLeft - marginRight;
      const xEnd = pageW - marginRight;

      const hdrFactor = Math.min(1, 0.28 + 0.72 * scale);
      const topHdrPt = Math.max(6.2, (fontSize - 2) * hdrFactor);
      const titlePt = Math.max(7.2, (fontSize + 1) * hdrFactor);
      const metaPt = Math.max(6.2, (fontSize - 1) * hdrFactor);
      const hdrLineH = Math.max(2.9, 4.8 * hdrFactor);

      const tableFontPt = Math.max(4.4, (fontSize - 2) * scale);
      const padV = Math.max(0.22, 1.6 * scale);
      const padH = Math.max(0.6, 1.3 * scale);

      const leftMaxW = contentW * 0.42;
      const rightMaxW = contentW * 0.54;
      const leftCenterX = marginLeft + leftMaxW / 2;
      const rightCenterX = marginLeft + contentW - rightMaxW / 2;

      targetDoc.setFontSize(topHdrPt);
      targetDoc.setFont(PDF_FONT_FAMILY, 'normal');
      targetDoc.text('UBND XÃ BA VÌ', leftCenterX, topY, { align: 'center' });
      targetDoc.setFont(PDF_FONT_FAMILY, 'bold');
      targetDoc.text('TRƯỜNG TH&THCS BA VÌ', leftCenterX, topY + hdrLineH, { align: 'center' });
      targetDoc.setFont(PDF_FONT_FAMILY, 'normal');
      const leftEndY = drawWrappedCenterLines(
        targetDoc,
        [`KỲ THI: ${exam.name}`],
        leftCenterX,
        topY + hdrLineH * 2,
        leftMaxW,
        hdrLineH * 0.95
      );

      targetDoc.setFont(PDF_FONT_FAMILY, 'bold');
      const rightEndY = drawWrappedCenterLines(
        targetDoc,
        ['CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM', 'Độc lập – Tự do – Hạnh Phúc'],
        rightCenterX,
        topY,
        rightMaxW,
        hdrLineH
      );

      let y = Math.max(leftEndY, rightEndY) + Math.max(1.5, 2.8 * hdrFactor);
      targetDoc.setFont(PDF_FONT_FAMILY, 'bold');
      targetDoc.setFontSize(titlePt);
      targetDoc.text('PHIẾU THU BÀI', pageW / 2, y, { align: 'center' });

      y += Math.max(4, 6 * hdrFactor);
      targetDoc.setFont(PDF_FONT_FAMILY, 'normal');
      targetDoc.setFontSize(metaPt);
      y = drawTwoColMetaRow(
        targetDoc,
        'Điểm thi: ',
        group.siteName,
        'Phòng thi: ',
        group.room.name,
        marginLeft,
        contentW * 0.62,
        marginLeft + contentW * 0.65,
        contentW * 0.35,
        y,
        hdrLineH,
        metaPt
      );
      y = drawTwoColMetaRow(
        targetDoc,
        'Lớp: ',
        classLabel,
        'Trường: ',
        schoolLabel,
        marginLeft,
        contentW * 0.32,
        marginLeft + contentW * 0.34,
        contentW * 0.66,
        y,
        hdrLineH,
        metaPt
      );
      y = drawTwoColMetaRow(
        targetDoc,
        'Môn thi: ',
        group.subjectName,
        'Ngày thi: ',
        group.examDate ? formatDateVN(group.examDate) : '',
        marginLeft,
        contentW * 0.62,
        marginLeft + contentW * 0.65,
        contentW * 0.35,
        y,
        hdrLineH,
        metaPt
      );

      y += Math.max(0.8, 1.5 * scale);

      autoTable(targetDoc, {
        startY: y,
        margin: { left: marginLeft, right: marginRight, top: topY, bottom: marginBottom },
        head: [
          [
            'STT',
            'Số báo danh',
            'Họ và tên học sinh',
            'Ngày, tháng, năm sinh',
            'Số tờ/ Mã đề',
            'Ký nộp bài',
            'Ghi chú',
          ],
        ],
        body: sorted.map((s, idx) => [
          String(idx + 1),
          s.sbd || '',
          s.fullName,
          formatDateVN(s.dob),
          '',
          '',
          '',
        ]),
        theme: 'grid',
        styles: {
          font: PDF_FONT_FAMILY,
          fontSize: tableFontPt,
          textColor: [0, 0, 0],
          lineColor: [0, 0, 0],
          lineWidth: 0.2,
          cellPadding: { top: padV, bottom: padV, left: padH, right: padH },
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
          2: { cellWidth: contentW * 0.29, halign: 'left' },
          3: { cellWidth: contentW * 0.15, halign: 'center' },
          4: { cellWidth: contentW * 0.11, halign: 'center' },
          5: { cellWidth: contentW * 0.15, halign: 'center' },
          6: { cellWidth: contentW * 0.12, halign: 'center' },
        },
        rowPageBreak: 'avoid',
      });

      const finalY = (targetDoc as unknown as { lastAutoTable: { finalY: number } }).lastAutoTable
        .finalY;
      let sy = finalY + Math.max(3, 5.5 * hdrFactor);

      targetDoc.setFont(PDF_FONT_FAMILY, 'normal');
      drawPdfDottedLine(targetDoc, marginLeft, xEnd, sy, metaPt, [
        { label: 'Tổng số học sinh trong danh sách: ', stopFraction: 0.48 },
        { label: 'Có mặt: ', stopFraction: 0.74 },
        { label: 'Vắng mặt: ' },
      ]);

      sy += hdrLineH;
      drawPdfDottedLine(targetDoc, marginLeft, xEnd, sy, metaPt, [
        { label: 'Tổng số bài thu: ', suffix: ' bài', stopFraction: 0.46 },
        { label: 'Tổng số tờ giấy làm bài: ', suffix: ' tờ' },
      ]);

      sy += hdrLineH;
      drawPdfDottedLine(targetDoc, marginLeft, xEnd, sy, metaPt, [
        { label: 'Tình trạng bài thu / các trường hợp đặc biệt: ' },
      ]);

      sy += hdrLineH;
      drawPdfDottedLine(targetDoc, marginLeft, xEnd, sy, metaPt, [{ label: '' }]);

      sy += Math.max(4, 7.5 * hdrFactor);

      const c1 = marginLeft + contentW * 0.25;
      const c2 = marginLeft + contentW * 0.75;

      targetDoc.setFont(PDF_FONT_FAMILY, 'bold');
      targetDoc.setFontSize(metaPt);
      targetDoc.text('CÁN BỘ COI THI 1', c1, sy, { align: 'center' });
      targetDoc.text('CÁN BỘ COI THI 2', c2, sy, { align: 'center' });

      const sigSubY = sy + Math.max(3.5, 4.8 * hdrFactor);
      targetDoc.setFont(PDF_FONT_FAMILY, 'italic');
      targetDoc.setFontSize(topHdrPt);
      targetDoc.text('(Ký, ghi rõ họ tên)', c1, sigSubY, { align: 'center' });
      targetDoc.text('(Ký, ghi rõ họ tên)', c2, sigSubY, { align: 'center' });

      return sigSubY + 2;
    };

    const bestScale = findBestSinglePagePdfScale(scratch, renderGroup);
    if (gIdx > 0) doc.addPage();
    renderGroup(doc, bestScale);
  });

  return doc.output('blob');
}

export async function exportSubmissionSheetsPdf(
  exam: Exam,
  groups: SubmissionExportGroup[],
  options: ExportOptions,
  fileSuffix = ''
): Promise<void> {
  const blob = await buildSubmissionSheetsPdfBlob(exam, groups, options);
  saveAs(blob, `Phieu_thu_bai_${sanitizeFileName(exam.name)}${fileSuffix}.pdf`);
}

// ============================================================================
// 3. PHIẾU CHẤM BÀI (Tự căn 1 trang A4 - Đầu mục giống Phiếu thu bài, bảng để trống)
// ============================================================================

export interface GradingExportGroup {
  subjectName: string;
  examDate: string;
  siteName: string;
  scopeLabel: string;
  students: Student[];
  sheet: GradingSheet;
}

export async function buildGradingSheetsDocxBlob(
  exam: Exam,
  groups: GradingExportGroup[],
  options: ExportOptions
): Promise<Blob> {
  if (groups.length === 0) {
    throw new Error('Không có phiếu chấm bài để xuất tệp Word.');
  }
  const basePt = options.fontSize;
  const weights = [0.08, 0.18, 0.16, 0.34, 0.24];

  const sections = groups.map((group) => {
    const sorted = sortStudentsBySbd(group.students);
    const classLabel = formatClassLabel(sorted);
    const schoolLabel = formatSchoolLabel(sorted);

    const dataRowTexts = sorted.map((_, idx) => [String(idx + 1), '', '', '', '']);

    const fit = computeDocxFitLayout({
      orientation: options.orientation,
      baseFontPt: basePt,
      colWeights: weights,
      headerRowTexts: [
        ['STT', 'Số phách', 'Điểm chấm', 'Ghi chú'],
        ['', '', 'Điểm bằng số', 'Điểm bằng chữ', ''],
      ],
      dataRowTexts,
      extraFixedBlocksAtScale1Dxa: 3200,
      sigGapAtScale1Dxa: 420,
    });

    const colWidths = weights.map((w) => Math.floor(fit.contentWidthDxa * w));
    colWidths[3] += fit.contentWidthDxa - colWidths.reduce((a, b) => a + b, 0);

    const leftHdrW = Math.floor(fit.contentWidthDxa * 0.42);
    const rightHdrW = fit.contentWidthDxa - leftHdrW;

    const metaLeftW = Math.floor(fit.contentWidthDxa * 0.62);
    const metaRightW = fit.contentWidthDxa - metaLeftW;
    const metaClassW = Math.floor(fit.contentWidthDxa * 0.34);
    const metaSchoolW = fit.contentWidthDxa - metaClassW;

    const headerRow1 = new TableRow({
      tableHeader: true,
      cantSplit: true,
      children: [
        makeDocxCell('STT', colWidths[0], fit.bodyPt, {
          bold: true,
          align: AlignmentType.CENTER,
          rowSpan: 2,
          padV: fit.cellPadV,
          padH: fit.cellPadH,
          lineSpacingDxa: fit.lineSpacingDxa,
        }),
        makeDocxCell('Số phách', colWidths[1], fit.bodyPt, {
          bold: true,
          align: AlignmentType.CENTER,
          rowSpan: 2,
          padV: fit.cellPadV,
          padH: fit.cellPadH,
          lineSpacingDxa: fit.lineSpacingDxa,
        }),
        makeDocxCell('Điểm chấm', colWidths[2] + colWidths[3], fit.bodyPt, {
          bold: true,
          align: AlignmentType.CENTER,
          columnSpan: 2,
          padV: fit.cellPadV,
          padH: fit.cellPadH,
          lineSpacingDxa: fit.lineSpacingDxa,
        }),
        makeDocxCell('Ghi chú', colWidths[4], fit.bodyPt, {
          bold: true,
          align: AlignmentType.CENTER,
          rowSpan: 2,
          padV: fit.cellPadV,
          padH: fit.cellPadH,
          lineSpacingDxa: fit.lineSpacingDxa,
        }),
      ],
    });

    const headerRow2 = new TableRow({
      tableHeader: true,
      cantSplit: true,
      children: [
        makeDocxCell('Điểm bằng số', colWidths[2], fit.bodyPt, {
          bold: true,
          align: AlignmentType.CENTER,
          padV: fit.cellPadV,
          padH: fit.cellPadH,
          lineSpacingDxa: fit.lineSpacingDxa,
        }),
        makeDocxCell('Điểm bằng chữ', colWidths[3], fit.bodyPt, {
          bold: true,
          align: AlignmentType.CENTER,
          padV: fit.cellPadV,
          padH: fit.cellPadH,
          lineSpacingDxa: fit.lineSpacingDxa,
        }),
      ],
    });

    const dataRows = sorted.map((_, idx) =>
      new TableRow({
        cantSplit: true,
        children: [
          makeDocxCell(String(idx + 1), colWidths[0], fit.bodyPt, {
            align: AlignmentType.CENTER,
            padV: fit.cellPadV,
            padH: fit.cellPadH,
            lineSpacingDxa: fit.lineSpacingDxa,
          }),
          makeDocxCell('', colWidths[1], fit.bodyPt, {
            align: AlignmentType.CENTER,
            padV: fit.cellPadV,
            padH: fit.cellPadH,
            lineSpacingDxa: fit.lineSpacingDxa,
          }),
          makeDocxCell('', colWidths[2], fit.bodyPt, {
            align: AlignmentType.CENTER,
            padV: fit.cellPadV,
            padH: fit.cellPadH,
            lineSpacingDxa: fit.lineSpacingDxa,
          }),
          makeDocxCell('', colWidths[3], fit.bodyPt, {
            align: AlignmentType.LEFT,
            padV: fit.cellPadV,
            padH: fit.cellPadH,
            lineSpacingDxa: fit.lineSpacingDxa,
          }),
          makeDocxCell('', colWidths[4], fit.bodyPt, {
            align: AlignmentType.LEFT,
            padV: fit.cellPadV,
            padH: fit.cellPadH,
            lineSpacingDxa: fit.lineSpacingDxa,
          }),
        ],
      })
    );

    const topHdrPt = Math.max(7.5, fit.hdrPt - 1);
    const metaPadV = Math.max(15, Math.round(40 * fit.scale));

    const topHeaderTable = new Table({
      width: { size: fit.contentWidthDxa, type: WidthType.DXA },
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
                  spacing: { before: 0, after: 15 },
                  children: [makeRun('UBND XÃ BA VÌ', topHdrPt)],
                }),
                new Paragraph({
                  alignment: AlignmentType.CENTER,
                  spacing: { before: 0, after: 15 },
                  children: [makeRun('TRƯỜNG TH&THCS BA VÌ', topHdrPt, { bold: true })],
                }),
                new Paragraph({
                  alignment: AlignmentType.CENTER,
                  spacing: { before: 0, after: 0 },
                  children: [makeRun(`KỲ THI: ${exam.name}`, topHdrPt)],
                }),
              ],
            }),
            new TableCell({
              width: { size: rightHdrW, type: WidthType.DXA },
              borders: NO_BORDERS,
              children: [
                new Paragraph({
                  alignment: AlignmentType.CENTER,
                  spacing: { before: 0, after: 15 },
                  children: [
                    makeRun('CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM', topHdrPt, { bold: true }),
                  ],
                }),
                new Paragraph({
                  alignment: AlignmentType.CENTER,
                  spacing: { before: 0, after: 0 },
                  children: [makeRun('Độc lập – Tự do – Hạnh Phúc', topHdrPt, { bold: true })],
                }),
              ],
            }),
          ],
        }),
      ],
    });

    const metaLineSpacing = Math.max(185, Math.round(fit.hdrPt * 22));
    const metaTable = new Table({
      width: { size: fit.contentWidthDxa, type: WidthType.DXA },
      layout: TableLayoutType.FIXED,
      borders: NO_BORDERS,
      rows: [
        new TableRow({
          children: [
            makeMetaDocxCell(
              'Điểm thi: ',
              group.siteName,
              metaLeftW,
              fit.hdrPt,
              metaPadV,
              metaLineSpacing
            ),
            makeMetaDocxCell(
              'Phòng thi: ',
              group.scopeLabel,
              metaRightW,
              fit.hdrPt,
              metaPadV,
              metaLineSpacing
            ),
          ],
        }),
        new TableRow({
          children: [
            makeMetaDocxCell(
              'Lớp: ',
              classLabel,
              metaClassW,
              fit.hdrPt,
              metaPadV,
              metaLineSpacing
            ),
            makeMetaDocxCell(
              'Trường: ',
              schoolLabel,
              metaSchoolW,
              fit.hdrPt,
              metaPadV,
              metaLineSpacing
            ),
          ],
        }),
        new TableRow({
          children: [
            makeMetaDocxCell(
              'Môn thi: ',
              group.subjectName,
              metaLeftW,
              fit.hdrPt,
              metaPadV,
              metaLineSpacing
            ),
            makeMetaDocxCell(
              'Ngày thi: ',
              group.examDate ? formatDateVN(group.examDate) : '',
              metaRightW,
              fit.hdrPt,
              metaPadV,
              metaLineSpacing
            ),
          ],
        }),
      ],
    });

    return {
      properties: buildDocxSectionProperties(fit, options.orientation),
      children: [
        topHeaderTable,
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: {
            before: Math.max(50, Math.round(130 * fit.scale)),
            after: Math.max(30, Math.round(80 * fit.scale)),
          },
          children: [makeRun('PHIẾU CHẤM BÀI', fit.hdrPt + 1, { bold: true })],
        }),
        metaTable,
        new Paragraph({
          spacing: {
            before: Math.max(20, Math.round(45 * fit.scale)),
            after: Math.max(20, Math.round(45 * fit.scale)),
          },
          children: [],
        }),
        new Table({
          width: { size: fit.contentWidthDxa, type: WidthType.DXA },
          layout: TableLayoutType.FIXED,
          rows: [headerRow1, headerRow2, ...dataRows],
        }),
        new Paragraph({
          keepNext: true,
          spacing: {
            before: Math.max(30, Math.round(90 * fit.scale)),
            after: Math.max(15, Math.round(30 * fit.scale)),
          },
          children: [],
        }),
        buildSignatureTableDocx(
          [
            { title: 'CÁN BỘ CHẤM THI 1', subtitle: '(Ký, ghi rõ họ tên)', name: '' },
            { title: 'CÁN BỘ CHẤM THI 2', subtitle: '(Ký, ghi rõ họ tên)', name: '' },
          ],
          fit.contentWidthDxa,
          fit.hdrPt,
          fit.sigGapDxa
        ),
      ],
    };
  });

  const doc = new Document({ sections });
  return Packer.toBlob(doc);
}

export async function exportGradingSheetsDocx(
  exam: Exam,
  groups: GradingExportGroup[],
  options: ExportOptions,
  fileSuffix = ''
): Promise<void> {
  const blob = await buildGradingSheetsDocxBlob(exam, groups, options);
  saveAs(blob, `Phieu_cham_bai_${sanitizeFileName(exam.name)}${fileSuffix}.docx`);
}

export async function buildGradingSheetsExcelBlob(
  exam: Exam,
  groups: GradingExportGroup[],
  options: ExportOptions
): Promise<Blob> {
  if (groups.length === 0) {
    throw new Error('Không có phiếu chấm bài để xuất tệp Excel.');
  }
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
        fitToHeight: 1,
        horizontalCentered: true,
        margins: EXCEL_A4_STD_MARGINS,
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
    ws.getCell('A3').alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };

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
  return new Blob([buffer], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
}

export async function exportGradingSheetsExcel(
  exam: Exam,
  groups: GradingExportGroup[],
  options: ExportOptions,
  fileSuffix = ''
): Promise<void> {
  const blob = await buildGradingSheetsExcelBlob(exam, groups, options);
  saveAs(blob, `Phieu_cham_bai_${sanitizeFileName(exam.name)}${fileSuffix}.xlsx`);
}

export async function buildGradingSheetsPdfBlob(
  exam: Exam,
  groups: GradingExportGroup[],
  options: ExportOptions
): Promise<Blob> {
  if (groups.length === 0) {
    throw new Error('Không có phiếu chấm bài để xuất tệp PDF.');
  }
  const [doc, scratch] = await Promise.all([
    createVietnamesePdf(options.orientation),
    createVietnamesePdf(options.orientation),
  ]);
  const fontSize = options.fontSize;

  groups.forEach((group, gIdx) => {
    const sorted = sortStudentsBySbd(group.students);
    const classLabel = formatClassLabel(sorted);
    const schoolLabel = formatSchoolLabel(sorted);

    const renderGroup = (targetDoc: jsPDF, scale: number): number => {
      const pageW = targetDoc.internal.pageSize.getWidth();
      const { left: marginLeft, right: marginRight, top: topY, bottom: marginBottom } =
        getPdfMarginsMm(scale);
      const contentW = pageW - marginLeft - marginRight;

      const hdrFactor = Math.min(1, 0.28 + 0.72 * scale);
      const topHdrPt = Math.max(6.2, (fontSize - 2) * hdrFactor);
      const titlePt = Math.max(7.2, (fontSize + 1) * hdrFactor);
      const metaPt = Math.max(6.2, (fontSize - 1) * hdrFactor);
      const hdrLineH = Math.max(2.9, 4.8 * hdrFactor);

      const tableFontPt = Math.max(4.4, (fontSize - 2) * scale);
      const padV = Math.max(0.22, 1.9 * scale);
      const padH = Math.max(0.6, 1.4 * scale);

      const leftMaxW = contentW * 0.42;
      const rightMaxW = contentW * 0.54;
      const leftCenterX = marginLeft + leftMaxW / 2;
      const rightCenterX = marginLeft + contentW - rightMaxW / 2;

      targetDoc.setFontSize(topHdrPt);
      targetDoc.setFont(PDF_FONT_FAMILY, 'normal');
      targetDoc.text('UBND XÃ BA VÌ', leftCenterX, topY, { align: 'center' });
      targetDoc.setFont(PDF_FONT_FAMILY, 'bold');
      targetDoc.text('TRƯỜNG TH&THCS BA VÌ', leftCenterX, topY + hdrLineH, { align: 'center' });
      targetDoc.setFont(PDF_FONT_FAMILY, 'normal');
      const leftEndY = drawWrappedCenterLines(
        targetDoc,
        [`KỲ THI: ${exam.name}`],
        leftCenterX,
        topY + hdrLineH * 2,
        leftMaxW,
        hdrLineH * 0.95
      );

      targetDoc.setFont(PDF_FONT_FAMILY, 'bold');
      const rightEndY = drawWrappedCenterLines(
        targetDoc,
        ['CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM', 'Độc lập – Tự do – Hạnh Phúc'],
        rightCenterX,
        topY,
        rightMaxW,
        hdrLineH
      );

      let y = Math.max(leftEndY, rightEndY) + Math.max(1.5, 2.8 * hdrFactor);
      targetDoc.setFont(PDF_FONT_FAMILY, 'bold');
      targetDoc.setFontSize(titlePt);
      targetDoc.text('PHIẾU CHẤM BÀI', pageW / 2, y, { align: 'center' });

      y += Math.max(4, 6 * hdrFactor);
      targetDoc.setFont(PDF_FONT_FAMILY, 'normal');
      targetDoc.setFontSize(metaPt);
      y = drawTwoColMetaRow(
        targetDoc,
        'Điểm thi: ',
        group.siteName,
        'Phòng thi: ',
        group.scopeLabel,
        marginLeft,
        contentW * 0.62,
        marginLeft + contentW * 0.65,
        contentW * 0.35,
        y,
        hdrLineH,
        metaPt
      );
      y = drawTwoColMetaRow(
        targetDoc,
        'Lớp: ',
        classLabel,
        'Trường: ',
        schoolLabel,
        marginLeft,
        contentW * 0.32,
        marginLeft + contentW * 0.34,
        contentW * 0.66,
        y,
        hdrLineH,
        metaPt
      );
      y = drawTwoColMetaRow(
        targetDoc,
        'Môn thi: ',
        group.subjectName,
        'Ngày thi: ',
        group.examDate ? formatDateVN(group.examDate) : '',
        marginLeft,
        contentW * 0.62,
        marginLeft + contentW * 0.65,
        contentW * 0.35,
        y,
        hdrLineH,
        metaPt
      );

      y += Math.max(0.8, 1.5 * scale);

      autoTable(targetDoc, {
        startY: y,
        margin: { left: marginLeft, right: marginRight, top: topY, bottom: marginBottom },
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
          font: PDF_FONT_FAMILY,
          fontSize: tableFontPt,
          textColor: [0, 0, 0],
          lineColor: [0, 0, 0],
          lineWidth: 0.2,
          cellPadding: { top: padV, bottom: padV, left: padH, right: padH },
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

      const finalY = (targetDoc as unknown as { lastAutoTable: { finalY: number } }).lastAutoTable
        .finalY;
      const sy = finalY + Math.max(4, 7.5 * hdrFactor);

      const c1 = marginLeft + contentW * 0.25;
      const c2 = marginLeft + contentW * 0.75;

      targetDoc.setFont(PDF_FONT_FAMILY, 'bold');
      targetDoc.setFontSize(metaPt);
      targetDoc.text('CÁN BỘ CHẤM THI 1', c1, sy, { align: 'center' });
      targetDoc.text('CÁN BỘ CHẤM THI 2', c2, sy, { align: 'center' });

      const sigSubY = sy + Math.max(3.5, 4.8 * hdrFactor);
      targetDoc.setFont(PDF_FONT_FAMILY, 'italic');
      targetDoc.setFontSize(topHdrPt);
      targetDoc.text('(Ký, ghi rõ họ tên)', c1, sigSubY, { align: 'center' });
      targetDoc.text('(Ký, ghi rõ họ tên)', c2, sigSubY, { align: 'center' });

      return sigSubY + 2;
    };

    const bestScale = findBestSinglePagePdfScale(scratch, renderGroup);
    if (gIdx > 0) doc.addPage();
    renderGroup(doc, bestScale);
  });

  return doc.output('blob');
}

export async function exportGradingSheetsPdf(
  exam: Exam,
  groups: GradingExportGroup[],
  options: ExportOptions,
  fileSuffix = ''
): Promise<void> {
  const blob = await buildGradingSheetsPdfBlob(exam, groups, options);
  saveAs(blob, `Phieu_cham_bai_${sanitizeFileName(exam.name)}${fileSuffix}.pdf`);
}

// ============================================================================
// 4. XUẤT TRỌN BỘ HỒ SƠ KỲ THI DẠNG FILE NÉN (.ZIP - MỞ BẰNG WINRAR)
// ============================================================================

export type ArchiveFormatChoice = 'all' | 'pdf' | 'docx' | 'xlsx';

export interface ExamFormsBundleData {
  attendanceGroups: AttendanceExportRoomGroup[];
  submissionGroups: SubmissionExportGroup[];
  gradingGroups: GradingExportGroup[];
  unsplitPlansCount: number;
}

export function collectAllExamFormGroups(exam: Exam, students: Student[]): ExamFormsBundleData {
  const normalized = normalizeExam(exam);
  const subjects = normalized.subjects ?? [];
  const attendanceGroups: AttendanceExportRoomGroup[] = [];
  const submissionGroups: SubmissionExportGroup[] = [];
  const gradingGroups: GradingExportGroup[] = [];
  let unsplitPlansCount = 0;

  for (const sched of subjects) {
    const targetSites: ExamSite[] = ALL_SITES.filter((st) => sched.sites.includes(st));
    for (const site of targetSites) {
      const eligible = sortStudentsBySbd(
        getStudentsForScheduleAndSite(students, sched, site, true)
      );
      const plan = normalized.roomPlans?.[getPlanKey(sched.id, site)];
      const baseStudents =
        eligible.length > 0
          ? eligible
          : plan && plan.rooms.length > 0
            ? sortStudentsBySbd(students.filter((s) => s.site === site))
            : [];
      if (baseStudents.length === 0) continue;

      const sessionLabel = normalizeSessionLabel(sched.session);

      if (plan && plan.rooms.length > 0) {
        const hasExplicit = plan.assignments && Object.keys(plan.assignments).length > 0;
        for (const room of plan.rooms) {
          const roomStus = baseStudents.filter((s) => {
            const assignedId = hasExplicit ? plan.assignments[s.id] : s.roomId;
            return assignedId === room.id;
          });
          if (roomStus.length === 0) continue;

          attendanceGroups.push({
            subjectName: sched.subjectName,
            examDate: sched.examDate,
            session: sessionLabel,
            siteName: site,
            roomLabel: room.name,
            proctor1: room.proctor1,
            proctor2: room.proctor2,
            students: roomStus,
          });

          const subEntries: Record<string, SubmissionSheetEntry> = {};
          const gradEntries: Record<string, GradingEntry> = {};
          for (const st of roomStus) {
            subEntries[st.id] = {
              studentId: st.id,
              absent: false,
              paperCount: 0,
              signed: false,
            };
            gradEntries[st.id] = {
              studentId: st.id,
              phach: '',
              score: '',
              note: '',
            };
          }

          submissionGroups.push({
            subjectName: sched.subjectName,
            examDate: sched.examDate,
            session: sessionLabel,
            durationMinutes: sched.durationMinutes,
            siteName: site,
            room,
            students: roomStus,
            sheet: {
              id: `${normalized.id}__${sched.id}__${site}__${room.id}`,
              examId: normalized.id,
              scheduleId: sched.id,
              site,
              roomId: room.id,
              proctor1: '',
              proctor2: '',
              receiver: '',
              notes: '',
              entries: subEntries,
              updatedAt: new Date().toISOString(),
            },
          });

          gradingGroups.push({
            subjectName: sched.subjectName,
            examDate: sched.examDate,
            siteName: site,
            scopeLabel: room.name,
            students: roomStus,
            sheet: {
              id: `${normalized.id}__${sched.id}__${site}__${room.id}`,
              examId: normalized.id,
              scheduleId: sched.id,
              site,
              scopeId: room.id,
              examiner1: '',
              examiner2: '',
              teamLeader: '',
              usePhach: true,
              notes: '',
              entries: gradEntries,
              updatedAt: new Date().toISOString(),
            },
          });
        }

        const unassigned = baseStudents.filter((s) => {
          const assignedId = hasExplicit ? plan.assignments[s.id] : s.roomId;
          return !assignedId;
        });
        if (unassigned.length > 0) {
          attendanceGroups.push({
            subjectName: sched.subjectName,
            examDate: sched.examDate,
            session: sessionLabel,
            siteName: site,
            roomLabel: 'Chưa xếp phòng',
            proctor1: '',
            proctor2: '',
            students: unassigned,
          });
        }
      } else {
        unsplitPlansCount += 1;
        const fallbackRoom: ExamRoom = {
          id: `${sched.id}_${site}_all`,
          name: 'Toàn điểm thi (Chưa chia phòng)',
          capacity: baseStudents.length,
          proctor1: '',
          proctor2: '',
        };

        attendanceGroups.push({
          subjectName: sched.subjectName,
          examDate: sched.examDate,
          session: sessionLabel,
          siteName: site,
          roomLabel: fallbackRoom.name,
          proctor1: '',
          proctor2: '',
          students: baseStudents,
        });

        const subEntries: Record<string, SubmissionSheetEntry> = {};
        const gradEntries: Record<string, GradingEntry> = {};
        for (const st of baseStudents) {
          subEntries[st.id] = {
            studentId: st.id,
            absent: false,
            paperCount: 0,
            signed: false,
          };
          gradEntries[st.id] = {
            studentId: st.id,
            phach: '',
            score: '',
            note: '',
          };
        }

        submissionGroups.push({
          subjectName: sched.subjectName,
          examDate: sched.examDate,
          session: sessionLabel,
          durationMinutes: sched.durationMinutes,
          siteName: site,
          room: fallbackRoom,
          students: baseStudents,
          sheet: {
            id: `${normalized.id}__${sched.id}__${site}__ALL`,
            examId: normalized.id,
            scheduleId: sched.id,
            site,
            roomId: fallbackRoom.id,
            proctor1: '',
            proctor2: '',
            receiver: '',
            notes: '',
            entries: subEntries,
            updatedAt: new Date().toISOString(),
          },
        });

        gradingGroups.push({
          subjectName: sched.subjectName,
          examDate: sched.examDate,
          siteName: site,
          scopeLabel: 'Toàn điểm thi',
          students: baseStudents,
          sheet: {
            id: `${normalized.id}__${sched.id}__${site}__ALL`,
            examId: normalized.id,
            scheduleId: sched.id,
            site,
            scopeId: 'ALL',
            examiner1: '',
            examiner2: '',
            teamLeader: '',
            usePhach: true,
            notes: '',
            entries: gradEntries,
            updatedAt: new Date().toISOString(),
          },
        });
      }
    }
  }

  return {
    attendanceGroups,
    submissionGroups,
    gradingGroups,
    unsplitPlansCount,
  };
}

export type ArchiveSiteExportMode = 'PER_SITE_FOLDERS' | 'MERGED_ALL' | ExamSite;

export async function buildExamFormsArchiveZipBlob(
  exam: Exam,
  students: Student[],
  formatChoice: ArchiveFormatChoice = 'all',
  options?: {
    attendanceOrientation?: PaperOrientation;
    sheetOrientation?: PaperOrientation;
    fontSize?: ExportFontSize;
    includeMinutes?: boolean;
    includePhach?: boolean;
    includeMergePhach?: boolean;
    phachSheets?: PhachSheet[];
    siteExportMode?: ArchiveSiteExportMode;
  }
): Promise<{
  blob: Blob;
  filename: string;
  fileCount: number;
  bundleData: ExamFormsBundleData;
}> {
  const bundleData = collectAllExamFormGroups(exam, students);
  const includeMinutes = options?.includeMinutes ?? false;
  const includePhach = options?.includePhach ?? false;
  const includeMergePhach = options?.includeMergePhach ?? false;
  const siteExportMode: ArchiveSiteExportMode = options?.siteExportMode ?? 'PER_SITE_FOLDERS';

  if (
    !includeMinutes &&
    !includePhach &&
    !includeMergePhach &&
    bundleData.attendanceGroups.length === 0 &&
    bundleData.submissionGroups.length === 0 &&
    bundleData.gradingGroups.length === 0
  ) {
    throw new Error(
      'Chưa có dữ liệu thí sinh hợp lệ để tạo gói hồ sơ. Vui lòng nhập danh sách học sinh và gán điểm thi trước.'
    );
  }

  const fontSize: ExportFontSize = options?.fontSize ?? 13;
  const attendanceOpts: ExportOptions = {
    orientation: options?.attendanceOrientation ?? 'landscape',
    fontSize,
  };
  const sheetOpts: ExportOptions = {
    orientation: options?.sheetOrientation ?? 'portrait',
    fontSize,
  };

  const slug = sanitizeFileName(exam.name) || 'Ky_thi';
  const zip = new JSZip();

  const includePdf = formatChoice === 'all' || formatChoice === 'pdf';
  const includeDocx = formatChoice === 'all' || formatChoice === 'docx';
  const includeXlsx = formatChoice === 'all' || formatChoice === 'xlsx';

  const allPhachGroups =
    includePhach || includeMergePhach
      ? collectAllPhachGroupsForExam(exam, students, options?.phachSheets ?? [])
      : [];
  const allMinutesContexts = includeMinutes ? collectDefaultMinutesContexts(exam) : [];
  const phachCfg = normalizePhachConfig(exam.phachConfig);
  const attachedBlobs = includeMinutes
    ? await Promise.all(
        ATTACHED_MINUTES_DOCUMENTS.map(async (attached) => ({
          name: attached.downloadFileName,
          blob: await fetchAttachedMinutesBlob(attached),
        }))
      )
    : [];

  let fileCount = 0;

  const writeBundleIntoRoot = async (
    root: JSZip,
    filterSite: ExamSite | null,
    suffix: string
  ) => {
    const attGroups = filterSite
      ? bundleData.attendanceGroups.filter((g) => g.siteName === filterSite)
      : bundleData.attendanceGroups;
    const subGroups = filterSite
      ? bundleData.submissionGroups.filter((g) => g.siteName === filterSite)
      : bundleData.submissionGroups;
    const gradGroups = filterSite
      ? bundleData.gradingGroups.filter((g) => g.siteName === filterSite)
      : bundleData.gradingGroups;
    const phachGroups = filterSite
      ? allPhachGroups.filter((g) => g.siteName === filterSite)
      : allPhachGroups;
    const minutesCtxs = filterSite
      ? allMinutesContexts.filter((c) => c.siteName === filterSite)
      : allMinutesContexts;

    if (attGroups.length > 0) {
      const dirAttendance = root.folder('01_Danh_sach_du_thi')!;
      if (includePdf) {
        dirAttendance.file(
          `Danh_sach_du_thi_${slug}${suffix}.pdf`,
          await buildAttendanceListPdfBlob(exam, attGroups, attendanceOpts)
        );
        fileCount += 1;
      }
      if (includeDocx) {
        dirAttendance.file(
          `Danh_sach_du_thi_${slug}${suffix}.docx`,
          await buildAttendanceListDocxBlob(exam, attGroups, attendanceOpts)
        );
        fileCount += 1;
      }
      if (includeXlsx) {
        dirAttendance.file(
          `Danh_sach_du_thi_${slug}${suffix}.xlsx`,
          await buildAttendanceListExcelBlob(exam, attGroups, attendanceOpts)
        );
        fileCount += 1;
      }
    }

    if (subGroups.length > 0) {
      const dirSubmission = root.folder('02_Phieu_thu_bai')!;
      if (includePdf) {
        dirSubmission.file(
          `Phieu_thu_bai_${slug}${suffix}.pdf`,
          await buildSubmissionSheetsPdfBlob(exam, subGroups, sheetOpts)
        );
        fileCount += 1;
      }
      if (includeDocx) {
        dirSubmission.file(
          `Phieu_thu_bai_${slug}${suffix}.docx`,
          await buildSubmissionSheetsDocxBlob(exam, subGroups, sheetOpts)
        );
        fileCount += 1;
      }
      if (includeXlsx) {
        dirSubmission.file(
          `Phieu_thu_bai_${slug}${suffix}.xlsx`,
          await buildSubmissionSheetsExcelBlob(exam, subGroups, sheetOpts)
        );
        fileCount += 1;
      }
    }

    if (gradGroups.length > 0) {
      const dirGrading = root.folder('03_Phieu_cham_bai')!;
      if (includePdf) {
        dirGrading.file(
          `Phieu_cham_bai_${slug}${suffix}.pdf`,
          await buildGradingSheetsPdfBlob(exam, gradGroups, sheetOpts)
        );
        fileCount += 1;
      }
      if (includeDocx) {
        dirGrading.file(
          `Phieu_cham_bai_${slug}${suffix}.docx`,
          await buildGradingSheetsDocxBlob(exam, gradGroups, sheetOpts)
        );
        fileCount += 1;
      }
      if (includeXlsx) {
        dirGrading.file(
          `Phieu_cham_bai_${slug}${suffix}.xlsx`,
          await buildGradingSheetsExcelBlob(exam, gradGroups, sheetOpts)
        );
        fileCount += 1;
      }
    }

    if (includeMinutes && minutesCtxs.length > 0) {
      const dirMinutes = root.folder('04_Bo_bien_ban_thi')!;
      const allTemplateIds = EXAM_MINUTES_TEMPLATES.map((t) => t.id);
      const pdfMinutesIds = allTemplateIds.filter((id) => id !== 'M14');
      if (includePdf) {
        dirMinutes.file(
          `Bo_bien_ban_thi_${slug}${suffix}.pdf`,
          await buildExamMinutesPdfBlob(minutesCtxs, pdfMinutesIds, fontSize)
        );
        fileCount += 1;
        dirMinutes.file(
          `Lich_trong_Hieu_lenh_trong_${slug}${suffix}.pdf`,
          await buildExamMinutesPdfBlob(minutesCtxs, ['M14'], fontSize)
        );
        fileCount += 1;
      }
      if (includeDocx) {
        dirMinutes.file(
          `Bo_bien_ban_thi_${slug}${suffix}.docx`,
          await buildExamMinutesDocxBlob(minutesCtxs, allTemplateIds, fontSize)
        );
        fileCount += 1;
      }
      if (includeXlsx) {
        dirMinutes.file(
          `Bo_bien_ban_thi_${slug}${suffix}.xlsx`,
          await buildExamMinutesExcelBlob(minutesCtxs, allTemplateIds, fontSize)
        );
        fileCount += 1;
      }
      for (const attached of attachedBlobs) {
        dirMinutes.file(attached.name, attached.blob);
        fileCount += 1;
      }
    }

    if (includePhach && phachGroups.length > 0) {
      const dirPhach = root.folder('05_Phieu_ghi_so_phach')!;
      if (includePdf) {
        dirPhach.file(
          `Phieu_ghi_so_phach_${slug}${suffix}.pdf`,
          await buildPhachSheetsPdfBlob(exam, phachGroups, sheetOpts, phachCfg)
        );
        fileCount += 1;
      }
      if (includeDocx) {
        dirPhach.file(
          `Phieu_ghi_so_phach_${slug}${suffix}.docx`,
          await buildPhachSheetsDocxBlob(exam, phachGroups, sheetOpts, phachCfg)
        );
        fileCount += 1;
      }
      if (includeXlsx) {
        dirPhach.file(
          `Phieu_ghi_so_phach_${slug}${suffix}.xlsx`,
          await buildPhachSheetsExcelBlob(exam, phachGroups, sheetOpts, phachCfg)
        );
        fileCount += 1;
      }
    }

    if (includeMergePhach && phachGroups.length > 0) {
      const dirMerge = root.folder('06_Phieu_ghep_phach_nhap_diem')!;
      if (includePdf) {
        dirMerge.file(
          `Phieu_ghep_phach_nhap_diem_${slug}${suffix}.pdf`,
          await buildMergePhachPdfBlob(exam, phachGroups, attendanceOpts, phachCfg)
        );
        fileCount += 1;
      }
      if (includeDocx) {
        dirMerge.file(
          `Phieu_ghep_phach_nhap_diem_${slug}${suffix}.docx`,
          await buildMergePhachDocxBlob(exam, phachGroups, attendanceOpts, phachCfg)
        );
        fileCount += 1;
      }
      if (includeXlsx) {
        dirMerge.file(
          `Phieu_ghep_phach_nhap_diem_${slug}${suffix}.xlsx`,
          await buildMergePhachExcelBlob(exam, phachGroups, attendanceOpts, phachCfg)
        );
        fileCount += 1;
      }
    }
  };

  let filenameSuffix = '';
  if (siteExportMode === 'MERGED_ALL') {
    await writeBundleIntoRoot(zip, null, '');
  } else if (siteExportMode === SITE_MAIN || siteExportMode === SITE_YEN_SON) {
    const suffix = `_${shortSiteCode(siteExportMode)}`;
    filenameSuffix = suffix;
    await writeBundleIntoRoot(zip, siteExportMode, suffix);
  } else {
    // PER_SITE_FOLDERS
    const activeSites = ALL_SITES.filter((site) => {
      return (
        bundleData.attendanceGroups.some((g) => g.siteName === site) ||
        bundleData.submissionGroups.some((g) => g.siteName === site) ||
        bundleData.gradingGroups.some((g) => g.siteName === site) ||
        allPhachGroups.some((g) => g.siteName === site) ||
        (includeMinutes && allMinutesContexts.some((c) => c.siteName === site))
      );
    });
    const sitesToExport = activeSites.length > 0 ? activeSites : [SITE_MAIN];
    for (const site of sitesToExport) {
      const folderName =
        site === SITE_MAIN ? 'DIEM_TRUONG_CHINH_HOP_NHAT' : 'PHAN_HIEU_YEN_SON';
      const siteFolder = zip.folder(folderName)!;
      await writeBundleIntoRoot(siteFolder, site, `_${shortSiteCode(site)}`);
    }
    filenameSuffix = '_Theo_diem_thi';
  }

  const blob = await zip.generateAsync({
    type: 'blob',
    compression: 'DEFLATE',
    compressionOptions: { level: 6 },
  });

  const filename = `Ho_so_thi_${slug}${filenameSuffix}.zip`;
  return { blob, filename, fileCount, bundleData };
}

export async function exportExamFormsArchiveZip(
  exam: Exam,
  students: Student[],
  formatChoice: ArchiveFormatChoice = 'all',
  options?: {
    attendanceOrientation?: PaperOrientation;
    sheetOrientation?: PaperOrientation;
    fontSize?: ExportFontSize;
    includeMinutes?: boolean;
    includePhach?: boolean;
    includeMergePhach?: boolean;
    phachSheets?: PhachSheet[];
    siteExportMode?: ArchiveSiteExportMode;
  }
): Promise<{
  filename: string;
  fileCount: number;
  bundleData: ExamFormsBundleData;
}> {
  const result = await buildExamFormsArchiveZipBlob(exam, students, formatChoice, options);
  saveAs(result.blob, result.filename);
  return {
    filename: result.filename,
    fileCount: result.fileCount,
    bundleData: result.bundleData,
  };
}
