import {
  AlignmentType,
  BorderStyle,
  Paragraph,
  TableCell,
  TextRun,
  VerticalAlign,
  WidthType,
} from 'docx';
import { jsPDF } from 'jspdf';
import type { ExamSite } from '../types/exam';
import { SITE_MAIN } from './examDefaults';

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
