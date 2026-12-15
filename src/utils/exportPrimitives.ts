import {
  AlignmentType,
  BorderStyle,
  LeaderType,
  Paragraph,
  TableCell,
  TabStopType,
  TextRun,
  VerticalAlign,
  WidthType,
} from 'docx';
import { jsPDF } from 'jspdf';
import type { ExamSite } from '../types/exam';
import { SITE_MAIN } from './examDefaults';

export const A4_STD_MARGINS_MM = {
  top: 20,    // 2.0 cm
  bottom: 20, // 2.0 cm
  left: 20,   // 2.0 cm
  right: 15,  // 1.5 cm
} as const;

export const EXCEL_A4_STD_MARGINS = {
  left: 0.79,   // ~2.0 cm
  right: 0.59,  // ~1.5 cm
  top: 0.79,    // ~2.0 cm
  bottom: 0.79, // ~2.0 cm
  header: 0.3,
  footer: 0.3,
} as const;

export const PDF_FONT_FAMILY = 'NotoSerif';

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

export async function loadPdfFonts() {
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

export async function registerVietnameseFonts(doc: jsPDF): Promise<jsPDF> {
  const fonts = await loadPdfFonts();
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

export async function createVietnamesePdf(
  orientation: 'portrait' | 'landscape'
): Promise<jsPDF> {
  const doc = new jsPDF({
    orientation,
    unit: 'mm',
    format: 'a4',
  });
  return registerVietnameseFonts(doc);
}

export function drawWrappedCenterLines(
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

export interface DottedFieldSegment {
  /** Leading label before the dotted blank (may be empty for full-width dotted line). */
  label: string;
  /** Optional suffix drawn right-aligned at the end of this segment's dotted fill (e.g. " bài", " tờ"). */
  suffix?: string;
  /** Fraction (0..1] of total line width where this segment ends; last segment defaults to 1. */
  stopFraction?: number;
  /** Bold styling for label text (dots remain normal weight). */
  bold?: boolean;
  /** Italic styling for label text. */
  italics?: boolean;
  /** Optional filled value instead of dots (if non-empty, draws value instead of dotted leader). */
  value?: string;
  /** Keep dotted fill disabled (just draw label + spacing up to stopFraction, e.g. static prefix). */
  noDots?: boolean;
}

/**
 * Computes exact `.` count for jsPDF so dots fill availableMm precisely without wrapping or falling short.
 */
export function buildDotsForPdfWidth(doc: jsPDF, availableMm: number): string {
  if (availableMm <= 1.2) return '';
  const dotW = doc.getTextWidth('.');
  if (dotW <= 0) return '';
  const count = Math.max(1, Math.floor((availableMm - 0.08) / dotW));
  return '.'.repeat(count);
}

/**
 * Draws a single line or multi-segment dotted fill-in line in jsPDF so the final dot (or suffix)
 * aligns accurately to xEnd (the right printable margin of A4).
 */
export function drawPdfDottedLine(
  doc: jsPDF,
  xStart: number,
  xEnd: number,
  y: number,
  fontPt: number,
  segments: DottedFieldSegment[]
): void {
  const totalW = Math.max(10, xEnd - xStart);
  doc.setFontSize(fontPt);
  let prevFrac = 0;

  segments.forEach((seg, idx) => {
    const isLast = idx === segments.length - 1;
    const stopFrac = isLast ? 1 : (seg.stopFraction ?? (idx + 1) / segments.length);
    const segStartX = xStart + totalW * prevFrac;
    const segEndX = xStart + totalW * stopFrac;
    prevFrac = stopFrac;

    const style =
      seg.bold && seg.italics
        ? 'bolditalic'
        : seg.bold
          ? 'bold'
          : seg.italics
            ? 'italic'
            : 'normal';

    let cursorX = segStartX;
    if (seg.label) {
      doc.setFont(PDF_FONT_FAMILY, style);
      doc.text(seg.label, cursorX, y);
      cursorX += doc.getTextWidth(seg.label);
    }

    if (seg.noDots) {
      return;
    }

    if (seg.value && seg.value.trim()) {
      doc.setFont(PDF_FONT_FAMILY, style);
      doc.text(seg.value, cursorX, y);
      return;
    }

    doc.setFont(PDF_FONT_FAMILY, 'normal');
    const trailingGap = isLast ? 0 : 1.4;
    let suffixW = 0;
    if (seg.suffix) {
      suffixW = doc.getTextWidth(seg.suffix);
      const suffixX = segEndX - trailingGap;
      doc.text(seg.suffix, suffixX, y, { align: 'right' });
    }

    const dotEnd = segEndX - trailingGap - suffixW;
    const availW = dotEnd - cursorX;
    const dots = buildDotsForPdfWidth(doc, availW);
    if (dots) {
      doc.text(dots, cursorX, y);
    }
  });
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

export function shortSiteCode(site?: ExamSite | string): string {
  if (!site) return '';
  return site === SITE_MAIN ? 'DC' : 'YS';
}

export function sanitizeSheetName(name: string, fallback: string, used: Set<string>): string {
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

export const THIN_BORDER = {
  style: BorderStyle.SINGLE,
  size: 4,
  color: '000000',
};

export const CELL_BORDERS = {
  top: THIN_BORDER,
  bottom: THIN_BORDER,
  left: THIN_BORDER,
  right: THIN_BORDER,
};

export const NO_BORDERS = {
  top: { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' },
  bottom: { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' },
  left: { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' },
  right: { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' },
};

export function makeRun(
  text: string,
  sizePt: number,
  opts?: { bold?: boolean; italics?: boolean; underline?: boolean }
): TextRun {
  return new TextRun({
    text,
    font: 'Times New Roman',
    size: Math.round(sizePt * 2),
    bold: opts?.bold ?? false,
    italics: opts?.italics ?? false,
    underline: opts?.underline ? {} : undefined,
    color: '000000',
  });
}

/**
 * Builds a Word Paragraph using native Tab Stops with LeaderType.DOT so dotted fill-in lines
 * automatically extend exactly to the right margin (contentWidthDxa - indentLeftDxa) with zero overflow.
 */
export function makeDocxDottedParagraph(
  contentWidthDxa: number,
  fontPt: number,
  segments: DottedFieldSegment[],
  opts?: {
    beforeDxa?: number;
    afterDxa?: number;
    indentLeftDxa?: number;
    keepNext?: boolean;
  }
): Paragraph {
  const indentLeft = opts?.indentLeftDxa ?? 0;
  const tabStops: {
    type: (typeof TabStopType)[keyof typeof TabStopType];
    position: number;
    leader?: (typeof LeaderType)[keyof typeof LeaderType];
  }[] = [];
  const children: TextRun[] = [];

  segments.forEach((seg, idx) => {
    const isLast = idx === segments.length - 1;
    const stopFrac = isLast ? 1 : (seg.stopFraction ?? (idx + 1) / segments.length);
    const stopPos = Math.max(indentLeft + 400, Math.round(contentWidthDxa * stopFrac));

    if (seg.label) {
      children.push(
        makeRun(seg.label, fontPt, { bold: seg.bold, italics: seg.italics })
      );
    }

    if (seg.noDots) {
      if (!isLast) {
        tabStops.push({
          type: TabStopType.LEFT,
          position: stopPos,
          leader: LeaderType.NONE,
        });
        children.push(makeRun('\t', fontPt));
      }
      return;
    }

    if (seg.value && seg.value.trim()) {
      children.push(
        makeRun(seg.value, fontPt, { bold: seg.bold, italics: seg.italics })
      );
      if (!isLast) {
        tabStops.push({
          type: TabStopType.LEFT,
          position: stopPos,
          leader: LeaderType.NONE,
        });
        children.push(makeRun('\t', fontPt));
      }
      return;
    }

    if (isLast) {
      // RIGHT tab stop at exact right margin fills dots cleanly up to suffix (or end of line)
      tabStops.push({
        type: TabStopType.RIGHT,
        position: contentWidthDxa,
        leader: LeaderType.DOT,
      });
      children.push(makeRun('\t', fontPt));
      if (seg.suffix) {
        children.push(makeRun(seg.suffix, fontPt));
      }
    } else if (seg.suffix) {
      // Intermediate segment with trailing text (e.g. " bài"): RIGHT dot tab before suffix, then LEFT plain tab to next segment
      const suffixStop = Math.max(indentLeft + 300, stopPos - 180);
      tabStops.push({
        type: TabStopType.RIGHT,
        position: suffixStop,
        leader: LeaderType.DOT,
      });
      children.push(makeRun('\t', fontPt));
      children.push(makeRun(seg.suffix, fontPt));
      tabStops.push({
        type: TabStopType.LEFT,
        position: stopPos,
        leader: LeaderType.NONE,
      });
      children.push(makeRun('\t', fontPt));
    } else {
      // Intermediate segment ending in dots right before next label
      tabStops.push({
        type: TabStopType.LEFT,
        position: stopPos,
        leader: LeaderType.DOT,
      });
      children.push(makeRun('\t', fontPt));
    }
  });

  return new Paragraph({
    keepNext: opts?.keepNext,
    indent: indentLeft > 0 ? { left: indentLeft } : undefined,
    spacing: { before: opts?.beforeDxa ?? 0, after: opts?.afterDxa ?? 70 },
    tabStops,
    children,
  });
}

export function makeDocxCell(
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
    vAlign?: typeof VerticalAlign.TOP | typeof VerticalAlign.CENTER | typeof VerticalAlign.BOTTOM;
  }
): TableCell {
  const padV = opts?.padV ?? 55;
  const padH = opts?.padH ?? 80;
  const lineDxa = opts?.lineSpacingDxa ?? Math.max(190, Math.round(sizePt * 20 * 1.15));
  return new TableCell({
    width: { size: widthDxa, type: WidthType.DXA },
    verticalAlign: opts?.vAlign ?? VerticalAlign.CENTER,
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
