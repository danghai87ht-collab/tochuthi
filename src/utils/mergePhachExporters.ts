import {
  AlignmentType,
  Document,
  Packer,
  PageOrientation,
  Paragraph,
  Table,
  TableLayoutType,
  TableRow,
  WidthType,
} from 'docx';
import ExcelJS from 'exceljs';
import autoTable from 'jspdf-autotable';
import { saveAs } from './download';
import type {
  Exam,
  ExportOptions,
  PhachConfig,
  PhachSheet,
  Student,
} from '../types/exam';
import { formatDateVN, sortStudentsBySbd } from './examAlgorithms';
import {
  A4_STD_MARGINS_MM,
  createVietnamesePdf,
  drawPdfDottedLine,
  EXCEL_A4_STD_MARGINS,
  makeDocxCell,
  makeDocxDottedParagraph,
  makeRun,
  PDF_FONT_FAMILY,
  sanitizeFileName,
  sanitizeSheetName,
  shortSiteCode,
} from './exportPrimitives';
import {
  normalizePhachConfig,
  type PhachExportGroup,
} from './phachExporters';

export type MergePhachSortMode = 'sbd' | 'phach';

const DIGIT_WORDS = [
  'không',
  'một',
  'hai',
  'ba',
  'bốn',
  'năm',
  'sáu',
  'bảy',
  'tám',
  'chín',
];

function integerToVietnameseWords(n: number): string {
  const num = Math.floor(Math.abs(n));
  if (num < 10) return DIGIT_WORDS[num];
  if (num === 10) return 'mười';
  if (num < 20) {
    const ones = num % 10;
    if (ones === 5) return 'mười lăm';
    return `mười ${DIGIT_WORDS[ones]}`;
  }
  if (num < 100) {
    const tens = Math.floor(num / 10);
    const ones = num % 10;
    const prefix = `${DIGIT_WORDS[tens]} mươi`;
    if (ones === 0) return prefix;
    if (ones === 1) return `${prefix} mốt`;
    if (ones === 4) return `${prefix} tư`;
    if (ones === 5) return `${prefix} lăm`;
    return `${prefix} ${DIGIT_WORDS[ones]}`;
  }
  return String(num);
}

function decimalDigitsToVietnameseWords(decStr: string): string {
  const trimmed = decStr.replace(/0+$/, '');
  if (!trimmed) return '';
  if (trimmed.length === 1) {
    return DIGIT_WORDS[Number(trimmed[0])] ?? trimmed;
  }
  if (trimmed.length === 2) {
    const d1 = Number(trimmed[0]);
    const d2 = Number(trimmed[1]);
    if (d1 === 0) {
      return `không ${DIGIT_WORDS[d2]}`;
    }
    const twoDigit = Number(trimmed);
    return integerToVietnameseWords(twoDigit);
  }
  return trimmed
    .split('')
    .map((ch) => DIGIT_WORDS[Number(ch)] ?? ch)
    .join(' ');
}

function capitalizeFirst(text: string): string {
  if (!text) return '';
  return text.charAt(0).toUpperCase() + text.slice(1);
}

/**
 * Parses a numeric score string accepting both comma and dot decimal separators (e.g. "8,5", "8.5", "10").
 */
export function parseNumericScore(raw?: string): number | null {
  if (!raw) return null;
  const cleaned = raw.trim().replace(',', '.');
  if (!cleaned) return null;
  if (!/^-?\d+(\.\d+)?$/.test(cleaned)) return null;
  const val = Number(cleaned);
  return Number.isFinite(val) ? val : null;
}

/**
 * Formats a numeric score into concise Vietnamese school grading wording.
 * Examples:
 *  - "10" -> "Mười"
 *  - "8" -> "Tám"
 *  - "8.5" / "8,5" -> "Tám phẩy năm"
 *  - "7.25" -> "Bảy phẩy hai lăm"
 *  - "6.05" -> "Sáu phẩy không năm"
 *  - "0" -> "Không"
 */
export function scoreToVietnameseWords(raw?: string): string {
  if (!raw) return '';
  const cleaned = raw.trim().replace(',', '.');
  if (!cleaned) return '';
  if (!/^-?\d+(\.\d+)?$/.test(cleaned)) return '';

  const negative = cleaned.startsWith('-');
  const unsigned = negative ? cleaned.slice(1) : cleaned;
  const [intPartRaw, decPartRaw = ''] = unsigned.split('.');
  const intVal = Number(intPartRaw);
  if (!Number.isFinite(intVal)) return '';

  const intWords = integerToVietnameseWords(intVal);
  const decWords = decPartRaw ? decimalDigitsToVietnameseWords(decPartRaw) : '';
  const combined = decWords ? `${intWords} phẩy ${decWords}` : intWords;
  return capitalizeFirst(negative ? `âm ${combined}` : combined);
}

export function formatScoreDisplay(raw?: string): string {
  if (!raw) return '';
  const trimmed = raw.trim();
  if (!trimmed) return '';
  return trimmed.replace('.', ',');
}

export function sortStudentsForMergePhach(
  students: Student[],
  sheet: PhachSheet,
  sortMode: MergePhachSortMode
): Student[] {
  const bySbd = sortStudentsBySbd(students);
  if (sortMode === 'sbd') return bySbd;
  return [...bySbd].sort((a, b) => {
    const pa = (sheet.entries[a.id]?.phach || '').trim();
    const pb = (sheet.entries[b.id]?.phach || '').trim();
    if (!pa && !pb) return 0;
    if (!pa) return 1;
    if (!pb) return -1;
    return pa.localeCompare(pb, 'vi', { numeric: true, sensitivity: 'base' });
  });
}

export function getMergeDisplayRowCount(studentCount: number, config: PhachConfig): number {
  if (config.padTo20Rows) return Math.max(20, studentCount);
  return Math.max(1, studentCount);
}

export function computeMergePhachStats(group: PhachExportGroup): {
  total: number;
  gradedCount: number;
  ungradedCount: number;
  avgScore: string;
  maxScore: string;
  minScore: string;
} {
  const scores: number[] = [];
  let gradedCount = 0;

  for (const stu of group.students) {
    const entry = group.sheet.entries[stu.id];
    const scoreRaw = entry?.score?.trim() || '';
    const wordsRaw = entry?.scoreWords?.trim() || '';
    if (scoreRaw || wordsRaw) gradedCount += 1;
    const parsed = parseNumericScore(scoreRaw);
    if (parsed !== null) scores.push(parsed);
  }

  const total = group.students.length;
  const ungradedCount = Math.max(0, total - gradedCount);
  if (scores.length === 0) {
    return { total, gradedCount, ungradedCount, avgScore: '—', maxScore: '—', minScore: '—' };
  }
  const sum = scores.reduce((acc, v) => acc + v, 0);
  const avg = (sum / scores.length).toFixed(2).replace('.', ',');
  const max = Math.max(...scores).toString().replace('.', ',');
  const min = Math.min(...scores).toString().replace('.', ',');
  return { total, gradedCount, ungradedCount, avgScore: avg, maxScore: max, minScore: min };
}

export function getMergePhachPrintFitStyles(
  rowCount: number,
  orientation: 'portrait' | 'landscape',
  baseFontSize: number
): Record<string, string> {
  const pageH =
    (orientation === 'landscape' ? 210 : 297) -
    (A4_STD_MARGINS_MM.top + A4_STD_MARGINS_MM.bottom);
  const fixedReserve = orientation === 'landscape' ? 66 : 78;
  const availTableH = Math.max(55, pageH - fixedReserve);
  const effectiveRows = rowCount + 2.2;
  const idealRowH = baseFontSize >= 14 ? 7.8 : 7.0;
  const neededH = effectiveRows * idealRowH;
  const ratio = neededH > availTableH ? Math.max(0.36, availTableH / neededH) : 1;

  const printFontPt = Math.max(5.8, Number((baseFontSize * Math.min(1, ratio * 1.03)).toFixed(1)));
  const cellPyPx = Math.max(1, Math.round(4 * Math.pow(ratio, 1.3)));

  return {
    '--print-font-size': `${printFontPt}pt`,
    '--print-cell-py': `${cellPyPx}px`,
    '--print-sheet-pad': '0mm',
  };
}

function getRecordedMergeCount(group: PhachExportGroup, leaveScoresBlank: boolean): string {
  if (group.sheet.mergeRecordedText?.trim()) return group.sheet.mergeRecordedText.trim();
  if (leaveScoresBlank) return '';
  const graded = group.students.filter((s) => {
    const e = group.sheet.entries[s.id];
    return Boolean(e?.score?.trim() || e?.scoreWords?.trim());
  }).length;
  return graded > 0 ? String(graded) : '';
}

function getScoreWordsDisplay(
  scoreRaw: string | undefined,
  scoreWordsRaw: string | undefined,
  leaveScoresBlank: boolean
): string {
  if (leaveScoresBlank) return '';
  if (scoreWordsRaw && scoreWordsRaw.trim()) return scoreWordsRaw.trim();
  return scoreToVietnameseWords(scoreRaw);
}

export interface MergePhachExportSettings {
  sortMode: MergePhachSortMode;
  leaveScoresBlank: boolean;
}

// ============================================================================
// WORD (.docx) EXPORT
// ============================================================================

export async function buildMergePhachDocxBlob(
  exam: Exam,
  groups: PhachExportGroup[],
  options: ExportOptions,
  config: PhachConfig,
  settings: MergePhachExportSettings = { sortMode: 'sbd', leaveScoresBlank: false }
): Promise<Blob> {
  if (groups.length === 0) {
    throw new Error('Không có phiếu ghép phách và nhập điểm để xuất tệp Word.');
  }

  const cfg = normalizePhachConfig(config);
  const isLandscape = options.orientation === 'landscape';
  const pageWidthDxa = isLandscape ? 16838 : 11906;
  const pageHeightDxa = isLandscape ? 11906 : 16838;
  const marginTopDxa = 1134;    // 2.0 cm
  const marginBottomDxa = 1134; // 2.0 cm
  const marginLeftDxa = 1134;   // 2.0 cm
  const marginRightDxa = 850;   // 1.5 cm
  const contentWidthDxa = pageWidthDxa - marginLeftDxa - marginRightDxa;

  const basePt = options.fontSize;
  const colFracs = [0.06, 0.13, 0.27, 0.11, 0.10, 0.21, 0.12];
  const colWidths = colFracs.map((f) => Math.round(contentWidthDxa * f));
  colWidths[colWidths.length - 1] +=
    contentWidthDxa - colWidths.reduce((sum, w) => sum + w, 0);

  const sections = groups.map((group) => {
    const sorted = sortStudentsForMergePhach(group.students, group.sheet, settings.sortMode);
    const totalRows = getMergeDisplayRowCount(sorted.length, cfg);
    const scaleFactor = isLandscape
      ? totalRows <= 18
        ? 0.94
        : totalRows <= 26
          ? 0.84
          : 0.74
      : totalRows <= 20
        ? 0.90
        : totalRows <= 28
          ? 0.82
          : 0.72;
    const bodyPt = Math.max(9.0, Number((basePt * scaleFactor).toFixed(1)));
    const tblPt = Math.max(8.2, Number((basePt * Math.min(0.92, scaleFactor)).toFixed(1)));
    const padV = totalRows <= 18 ? 65 : totalRows <= 28 ? 42 : 28;

    const headerLeftW = Math.round(contentWidthDxa * 0.42);
    const headerRightW = contentWidthDxa - headerLeftW;

    const topHeader = new Table({
      width: { size: contentWidthDxa, type: WidthType.DXA },
      layout: TableLayoutType.FIXED,
      columnWidths: [headerLeftW, headerRightW],
      rows: [
        new TableRow({
          children: [
            makeDocxCell('UBND XÃ BA VÌ', headerLeftW, bodyPt - 0.5, {
              align: AlignmentType.CENTER,
              noBorder: true,
              padV: 8,
              padH: 20,
            }),
            makeDocxCell('CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM', headerRightW, bodyPt - 0.5, {
              bold: true,
              align: AlignmentType.CENTER,
              noBorder: true,
              padV: 8,
              padH: 20,
            }),
          ],
        }),
        new TableRow({
          children: [
            makeDocxCell('TRƯỜNG TH&THCS BA VÌ', headerLeftW, bodyPt - 0.5, {
              bold: true,
              align: AlignmentType.CENTER,
              noBorder: true,
              padV: 8,
              padH: 20,
            }),
            makeDocxCell('Độc lập – Tự do – Hạnh phúc', headerRightW, bodyPt - 0.5, {
              bold: true,
              align: AlignmentType.CENTER,
              noBorder: true,
              padV: 8,
              padH: 20,
            }),
          ],
        }),
        new TableRow({
          children: [
            makeDocxCell('BAN LÀM PHÁCH', headerLeftW, bodyPt - 0.5, {
              bold: true,
              align: AlignmentType.CENTER,
              noBorder: true,
              padV: 8,
              padH: 20,
            }),
            makeDocxCell('', headerRightW, bodyPt - 0.5, {
              align: AlignmentType.CENTER,
              noBorder: true,
              padV: 8,
              padH: 20,
            }),
          ],
        }),
      ],
    });

    const tableRows: TableRow[] = [
      new TableRow({
        tableHeader: true,
        cantSplit: true,
        children: [
          makeDocxCell('STT', colWidths[0], tblPt, {
            bold: true,
            align: AlignmentType.CENTER,
            rowSpan: 2,
            padV,
          }),
          makeDocxCell('SỐ BÁO DANH', colWidths[1], tblPt, {
            bold: true,
            align: AlignmentType.CENTER,
            rowSpan: 2,
            padV,
          }),
          makeDocxCell('HỌ VÀ TÊN THÍ SINH', colWidths[2], tblPt, {
            bold: true,
            align: AlignmentType.CENTER,
            rowSpan: 2,
            padV,
          }),
          makeDocxCell('SỐ PHÁCH', colWidths[3], tblPt, {
            bold: true,
            align: AlignmentType.CENTER,
            rowSpan: 2,
            padV,
          }),
          makeDocxCell('ĐIỂM THI', colWidths[4] + colWidths[5], tblPt, {
            bold: true,
            align: AlignmentType.CENTER,
            columnSpan: 2,
            padV: Math.max(25, Math.round(padV * 0.8)),
          }),
          makeDocxCell('GHI CHÚ', colWidths[6], tblPt, {
            bold: true,
            align: AlignmentType.CENTER,
            rowSpan: 2,
            padV,
          }),
        ],
      }),
      new TableRow({
        tableHeader: true,
        cantSplit: true,
        children: [
          makeDocxCell('Bằng số', colWidths[4], tblPt, {
            bold: true,
            align: AlignmentType.CENTER,
            padV: Math.max(25, Math.round(padV * 0.8)),
          }),
          makeDocxCell('Bằng chữ', colWidths[5], tblPt, {
            bold: true,
            align: AlignmentType.CENTER,
            padV: Math.max(25, Math.round(padV * 0.8)),
          }),
        ],
      }),
    ];

    for (let i = 0; i < totalRows; i += 1) {
      const stu = sorted[i];
      const entry = stu ? group.sheet.entries[stu.id] : undefined;
      const scoreText = settings.leaveScoresBlank ? '' : formatScoreDisplay(entry?.score);
      const wordsText = getScoreWordsDisplay(
        entry?.score,
        entry?.scoreWords,
        settings.leaveScoresBlank
      );
      tableRows.push(
        new TableRow({
          cantSplit: true,
          children: [
            makeDocxCell(String(i + 1), colWidths[0], tblPt, {
              align: AlignmentType.CENTER,
              padV,
            }),
            makeDocxCell(stu?.sbd || '', colWidths[1], tblPt, {
              align: AlignmentType.CENTER,
              padV,
            }),
            makeDocxCell(stu?.fullName || '', colWidths[2], tblPt, {
              align: AlignmentType.LEFT,
              padV,
            }),
            makeDocxCell(cfg.leaveBlank ? '' : (entry?.phach || ''), colWidths[3], tblPt, {
              bold: true,
              align: AlignmentType.CENTER,
              padV,
            }),
            makeDocxCell(scoreText, colWidths[4], tblPt, {
              bold: true,
              align: AlignmentType.CENTER,
              padV,
            }),
            makeDocxCell(wordsText, colWidths[5], tblPt, {
              align: AlignmentType.LEFT,
              padV,
            }),
            makeDocxCell(entry?.note || '', colWidths[6], tblPt, {
              align: AlignmentType.LEFT,
              padV,
            }),
          ],
        })
      );
    }

    const dataTable = new Table({
      width: { size: contentWidthDxa, type: WidthType.DXA },
      layout: TableLayoutType.FIXED,
      columnWidths: colWidths,
      rows: tableRows,
    });

    const sigColW = Math.floor(contentWidthDxa / 3);
    const sigWidths = [sigColW, sigColW, contentWidthDxa - sigColW * 2];
    const sigTable = new Table({
      width: { size: contentWidthDxa, type: WidthType.DXA },
      layout: TableLayoutType.FIXED,
      columnWidths: sigWidths,
      rows: [
        new TableRow({
          children: [
            makeDocxCell('NGƯỜI GHÉP PHÁCH, NHẬP ĐIỂM', sigWidths[0], bodyPt - 0.5, {
              bold: true,
              align: AlignmentType.CENTER,
              noBorder: true,
              padV: 12,
              keepNext: true,
            }),
            makeDocxCell('NGƯỜI KIỂM TRA, ĐỐI CHIẾU', sigWidths[1], bodyPt - 0.5, {
              bold: true,
              align: AlignmentType.CENTER,
              noBorder: true,
              padV: 12,
              keepNext: true,
            }),
            makeDocxCell('TRƯỞNG BAN LÀM PHÁCH', sigWidths[2], bodyPt - 0.5, {
              bold: true,
              align: AlignmentType.CENTER,
              noBorder: true,
              padV: 12,
              keepNext: true,
            }),
          ],
        }),
        new TableRow({
          children: [
            makeDocxCell('(Ký, ghi rõ họ tên)', sigWidths[0], bodyPt - 1, {
              italics: true,
              align: AlignmentType.CENTER,
              noBorder: true,
              padV: 6,
            }),
            makeDocxCell('(Ký, ghi rõ họ tên)', sigWidths[1], bodyPt - 1, {
              italics: true,
              align: AlignmentType.CENTER,
              noBorder: true,
              padV: 6,
            }),
            makeDocxCell('(Ký, ghi rõ họ tên)', sigWidths[2], bodyPt - 1, {
              italics: true,
              align: AlignmentType.CENTER,
              noBorder: true,
              padV: 6,
            }),
          ],
        }),
        new TableRow({
          children: [
            makeDocxCell('', sigWidths[0], bodyPt, { noBorder: true, padV: 200 }),
            makeDocxCell('', sigWidths[1], bodyPt, { noBorder: true, padV: 200 }),
            makeDocxCell('', sigWidths[2], bodyPt, { noBorder: true, padV: 200 }),
          ],
        }),
      ],
    });

    const dateFormatted = group.examDate ? formatDateVN(group.examDate) : '';
    const recordedText = getRecordedMergeCount(group, settings.leaveScoresBlank);
    const totalReceivedText =
      group.sheet.totalReceivedText?.trim() || String(sorted.length);
    const abnormalText =
      group.sheet.mergeAbnormalText?.trim() || group.sheet.abnormalCountText?.trim() || '';
    const noteText =
      group.sheet.mergeNotes?.trim() || group.sheet.notes?.trim() || '';

    return {
      properties: {
        page: {
          size: {
            width: isLandscape ? pageHeightDxa : pageWidthDxa,
            height: isLandscape ? pageWidthDxa : pageHeightDxa,
            orientation: isLandscape ? PageOrientation.LANDSCAPE : PageOrientation.PORTRAIT,
          },
          margin: {
            top: marginTopDxa,
            bottom: marginBottomDxa,
            left: marginLeftDxa,
            right: marginRightDxa,
          },
        },
      },
      children: [
        topHeader,
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: { before: 140, after: 25 },
          children: [makeRun('PHIẾU GHÉP PHÁCH VÀ NHẬP ĐIỂM', bodyPt + 3, { bold: true })],
        }),
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: { before: 0, after: 95 },
          children: [
            makeRun('(Dùng cho Ban làm phách và Hội đồng thi)', bodyPt - 0.5, { italics: true }),
          ],
        }),
        makeDocxDottedParagraph(
          contentWidthDxa,
          bodyPt,
          [{ label: 'Kỳ thi: ', value: exam.name }],
          { afterDxa: 40 }
        ),
        makeDocxDottedParagraph(
          contentWidthDxa,
          bodyPt,
          [
            { label: 'Môn thi: ', value: group.subjectLabel, stopFraction: 0.45 },
            {
              label: 'Ngày thi: ',
              value: dateFormatted || '........../........./...........',
              noDots: !dateFormatted,
            },
          ],
          { afterDxa: 40 }
        ),
        makeDocxDottedParagraph(
          contentWidthDxa,
          bodyPt,
          [
            { label: 'Buổi thi: ', value: group.session, stopFraction: 0.45 },
            { label: 'Phòng thi: ', value: group.roomLabel },
          ],
          { afterDxa: 40 }
        ),
        makeDocxDottedParagraph(
          contentWidthDxa,
          bodyPt,
          [{ label: 'Tổng số bài thi: ', value: `${totalReceivedText} bài.` }],
          { afterDxa: 90 }
        ),
        dataTable,
        new Paragraph({ spacing: { before: 80, after: 0 }, children: [] }),
        makeDocxDottedParagraph(
          contentWidthDxa,
          bodyPt,
          [
            recordedText
              ? { label: 'Tổng số bài đã ghép phách, vào điểm: ', value: `${recordedText} bài.` }
              : {
                  label: 'Tổng số bài đã ghép phách, vào điểm: ',
                  suffix: ' bài.',
                  stopFraction: 0.55,
                },
          ],
          { afterDxa: 40 }
        ),
        makeDocxDottedParagraph(
          contentWidthDxa,
          bodyPt,
          [{ label: 'Số bài vắng / bất thường (nếu có): ', value: abnormalText }],
          { afterDxa: 40 }
        ),
        makeDocxDottedParagraph(
          contentWidthDxa,
          bodyPt,
          [{ label: 'Ghi chú: ', value: noteText }],
          { afterDxa: 130 }
        ),
        sigTable,
      ],
    };
  });

  const doc = new Document({ sections });
  return Packer.toBlob(doc);
}

export async function exportMergePhachDocx(
  exam: Exam,
  groups: PhachExportGroup[],
  options: ExportOptions,
  config: PhachConfig,
  settings?: MergePhachExportSettings,
  fileSuffix = ''
): Promise<void> {
  const blob = await buildMergePhachDocxBlob(exam, groups, options, config, settings);
  saveAs(blob, `Phieu_ghep_phach_nhap_diem_${sanitizeFileName(exam.name)}${fileSuffix}.docx`);
}

// ============================================================================
// EXCEL (.xlsx) EXPORT
// ============================================================================

export async function buildMergePhachExcelBlob(
  exam: Exam,
  groups: PhachExportGroup[],
  options: ExportOptions,
  config: PhachConfig,
  settings: MergePhachExportSettings = { sortMode: 'sbd', leaveScoresBlank: false }
): Promise<Blob> {
  if (groups.length === 0) {
    throw new Error('Không có phiếu ghép phách và nhập điểm để xuất tệp Excel.');
  }

  const cfg = normalizePhachConfig(config);
  const wb = new ExcelJS.Workbook();
  const usedNames = new Set<string>();
  const fontSize = options.fontSize;

  groups.forEach((group, gIdx) => {
    const rawLabel = `${shortSiteCode(group.siteName)}_${group.subjectName.slice(0, 6)}_${group.roomLabel}`;
    const sheetName = sanitizeSheetName(rawLabel, `Ghep_${gIdx + 1}`, usedNames);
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
      { width: 15 },
      { width: 28 },
      { width: 13 },
      { width: 12 },
      { width: 26 },
      { width: 16 },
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
    ws.getCell('D2').value = 'Độc lập – Tự do – Hạnh phúc';
    ws.getCell('D2').font = { name: 'Times New Roman', size: fontSize - 1, bold: true };
    ws.getCell('D2').alignment = { horizontal: 'center', vertical: 'middle' };

    ws.mergeCells('A3:C3');
    ws.getCell('A3').value = 'BAN LÀM PHÁCH';
    ws.getCell('A3').font = { name: 'Times New Roman', size: fontSize - 1, bold: true };
    ws.getCell('A3').alignment = { horizontal: 'center', vertical: 'middle' };

    ws.mergeCells('A5:G5');
    ws.getCell('A5').value = 'PHIẾU GHÉP PHÁCH VÀ NHẬP ĐIỂM';
    ws.getCell('A5').font = { name: 'Times New Roman', size: fontSize + 2, bold: true };
    ws.getCell('A5').alignment = { horizontal: 'center', vertical: 'middle' };

    ws.mergeCells('A6:G6');
    ws.getCell('A6').value = '(Dùng cho Ban làm phách và Hội đồng thi)';
    ws.getCell('A6').font = { name: 'Times New Roman', size: fontSize - 1, italic: true };
    ws.getCell('A6').alignment = { horizontal: 'center', vertical: 'middle' };

    ws.mergeCells('A7:G7');
    ws.getCell('A7').value = `Kỳ thi: ${exam.name}`;
    ws.getCell('A7').font = { name: 'Times New Roman', size: fontSize };

    ws.mergeCells('A8:D8');
    ws.getCell('A8').value = `Môn thi: ${group.subjectLabel}`;
    ws.getCell('A8').font = { name: 'Times New Roman', size: fontSize };
    ws.mergeCells('E8:G8');
    ws.getCell('E8').value = `Ngày thi: ${group.examDate ? formatDateVN(group.examDate) : '........../........./...........'}`;
    ws.getCell('E8').font = { name: 'Times New Roman', size: fontSize };

    ws.mergeCells('A9:D9');
    ws.getCell('A9').value = `Buổi thi: ${group.session}`;
    ws.getCell('A9').font = { name: 'Times New Roman', size: fontSize };
    ws.mergeCells('E9:G9');
    ws.getCell('E9').value = `Phòng thi: ${group.roomLabel}`;
    ws.getCell('E9').font = { name: 'Times New Roman', size: fontSize };

    const sorted = sortStudentsForMergePhach(group.students, group.sheet, settings.sortMode);
    const totalReceivedText = group.sheet.totalReceivedText?.trim() || String(sorted.length);
    ws.mergeCells('A10:G10');
    ws.getCell('A10').value = `Tổng số bài thi: ${totalReceivedText} bài.`;
    ws.getCell('A10').font = { name: 'Times New Roman', size: fontSize };

    ws.getCell('A12').value = 'STT';
    ws.getCell('B12').value = 'SỐ BÁO DANH';
    ws.getCell('C12').value = 'HỌ VÀ TÊN THÍ SINH';
    ws.getCell('D12').value = 'SỐ PHÁCH';
    ws.getCell('E12').value = 'ĐIỂM THI';
    ws.getCell('G12').value = 'GHI CHÚ';
    ws.getCell('E13').value = 'Bằng số';
    ws.getCell('F13').value = 'Bằng chữ';

    ws.mergeCells('A12:A13');
    ws.mergeCells('B12:B13');
    ws.mergeCells('C12:C13');
    ws.mergeCells('D12:D13');
    ws.mergeCells('E12:F12');
    ws.mergeCells('G12:G13');

    for (const rowIdx of [12, 13]) {
      const r = ws.getRow(rowIdx);
      r.height = 20;
      for (let c = 1; c <= 7; c += 1) {
        const cell = r.getCell(c);
        cell.font = { name: 'Times New Roman', size: fontSize - 1, bold: true };
        cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
        cell.border = {
          top: { style: 'thin' },
          bottom: { style: 'thin' },
          left: { style: 'thin' },
          right: { style: 'thin' },
        };
      }
    }

    const totalRows = getMergeDisplayRowCount(sorted.length, cfg);
    for (let i = 0; i < totalRows; i += 1) {
      const stu = sorted[i];
      const entry = stu ? group.sheet.entries[stu.id] : undefined;
      const scoreText = settings.leaveScoresBlank ? '' : formatScoreDisplay(entry?.score);
      const wordsText = getScoreWordsDisplay(
        entry?.score,
        entry?.scoreWords,
        settings.leaveScoresBlank
      );
      const r = ws.getRow(14 + i);
      r.values = [
        i + 1,
        stu?.sbd || '',
        stu?.fullName || '',
        cfg.leaveBlank ? '' : (entry?.phach || ''),
        scoreText,
        wordsText,
        entry?.note || '',
      ];
      r.height = 21;
      for (let c = 1; c <= 7; c += 1) {
        const cell = r.getCell(c);
        cell.font = {
          name: 'Times New Roman',
          size: fontSize - 1,
          bold: c === 4 || c === 5,
        };
        cell.alignment = {
          horizontal: c === 1 || c === 2 || c === 4 || c === 5 ? 'center' : 'left',
          vertical: 'middle',
          wrapText: true,
        };
        cell.border = {
          top: { style: 'thin' },
          bottom: { style: 'thin' },
          left: { style: 'thin' },
          right: { style: 'thin' },
        };
      }
    }

    const afterTable = 14 + totalRows + 1;
    const recordedText = getRecordedMergeCount(group, settings.leaveScoresBlank);
    ws.mergeCells(`A${afterTable}:G${afterTable}`);
    ws.getCell(`A${afterTable}`).value = recordedText
      ? `Tổng số bài đã ghép phách, vào điểm: ${recordedText} bài.`
      : 'Tổng số bài đã ghép phách, vào điểm: ........................ bài.';
    ws.getCell(`A${afterTable}`).font = { name: 'Times New Roman', size: fontSize - 1 };

    const abnormalText =
      group.sheet.mergeAbnormalText?.trim() || group.sheet.abnormalCountText?.trim() || '';
    ws.mergeCells(`A${afterTable + 1}:G${afterTable + 1}`);
    ws.getCell(`A${afterTable + 1}`).value = abnormalText
      ? `Số bài vắng / bất thường (nếu có): ${abnormalText}`
      : 'Số bài vắng / bất thường (nếu có): ................................................................';
    ws.getCell(`A${afterTable + 1}`).font = { name: 'Times New Roman', size: fontSize - 1 };

    const noteText =
      group.sheet.mergeNotes?.trim() || group.sheet.notes?.trim() || '';
    ws.mergeCells(`A${afterTable + 2}:G${afterTable + 2}`);
    ws.getCell(`A${afterTable + 2}`).value = noteText
      ? `Ghi chú: ${noteText}`
      : 'Ghi chú: ........................................................................................';
    ws.getCell(`A${afterTable + 2}`).font = { name: 'Times New Roman', size: fontSize - 1 };

    const sigRow = afterTable + 4;
    ws.mergeCells(`A${sigRow}:B${sigRow}`);
    ws.getCell(`A${sigRow}`).value = 'NGƯỜI GHÉP PHÁCH, NHẬP ĐIỂM';
    ws.getCell(`A${sigRow}`).font = { name: 'Times New Roman', size: fontSize - 1, bold: true };
    ws.getCell(`A${sigRow}`).alignment = { horizontal: 'center' };

    ws.mergeCells(`C${sigRow}:E${sigRow}`);
    ws.getCell(`C${sigRow}`).value = 'NGƯỜI KIỂM TRA, ĐỐI CHIẾU';
    ws.getCell(`C${sigRow}`).font = { name: 'Times New Roman', size: fontSize - 1, bold: true };
    ws.getCell(`C${sigRow}`).alignment = { horizontal: 'center' };

    ws.mergeCells(`F${sigRow}:G${sigRow}`);
    ws.getCell(`F${sigRow}`).value = 'TRƯỞNG BAN LÀM PHÁCH';
    ws.getCell(`F${sigRow}`).font = { name: 'Times New Roman', size: fontSize - 1, bold: true };
    ws.getCell(`F${sigRow}`).alignment = { horizontal: 'center' };

    ws.mergeCells(`A${sigRow + 1}:B${sigRow + 1}`);
    ws.getCell(`A${sigRow + 1}`).value = '(Ký, ghi rõ họ tên)';
    ws.getCell(`A${sigRow + 1}`).font = { name: 'Times New Roman', size: fontSize - 2, italic: true };
    ws.getCell(`A${sigRow + 1}`).alignment = { horizontal: 'center' };

    ws.mergeCells(`C${sigRow + 1}:E${sigRow + 1}`);
    ws.getCell(`C${sigRow + 1}`).value = '(Ký, ghi rõ họ tên)';
    ws.getCell(`C${sigRow + 1}`).font = { name: 'Times New Roman', size: fontSize - 2, italic: true };
    ws.getCell(`C${sigRow + 1}`).alignment = { horizontal: 'center' };

    ws.mergeCells(`F${sigRow + 1}:G${sigRow + 1}`);
    ws.getCell(`F${sigRow + 1}`).value = '(Ký, ghi rõ họ tên)';
    ws.getCell(`F${sigRow + 1}`).font = { name: 'Times New Roman', size: fontSize - 2, italic: true };
    ws.getCell(`F${sigRow + 1}`).alignment = { horizontal: 'center' };
  });

  const buffer = await wb.xlsx.writeBuffer();
  return new Blob([buffer], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
}

export async function exportMergePhachExcel(
  exam: Exam,
  groups: PhachExportGroup[],
  options: ExportOptions,
  config: PhachConfig,
  settings?: MergePhachExportSettings,
  fileSuffix = ''
): Promise<void> {
  const blob = await buildMergePhachExcelBlob(exam, groups, options, config, settings);
  saveAs(blob, `Phieu_ghep_phach_nhap_diem_${sanitizeFileName(exam.name)}${fileSuffix}.xlsx`);
}

// ============================================================================
// PDF (.pdf) EXPORT
// ============================================================================

export async function buildMergePhachPdfBlob(
  exam: Exam,
  groups: PhachExportGroup[],
  options: ExportOptions,
  config: PhachConfig,
  settings: MergePhachExportSettings = { sortMode: 'sbd', leaveScoresBlank: false }
): Promise<Blob> {
  if (groups.length === 0) {
    throw new Error('Không có phiếu ghép phách và nhập điểm để xuất tệp PDF.');
  }

  const cfg = normalizePhachConfig(config);
  const doc = await createVietnamesePdf(options.orientation);
  const pageW = doc.internal.pageSize.getWidth();
  const pageH = doc.internal.pageSize.getHeight();
  const marginLeft = A4_STD_MARGINS_MM.left;
  const marginRight = A4_STD_MARGINS_MM.right;
  const topY = A4_STD_MARGINS_MM.top;
  const bottomY = A4_STD_MARGINS_MM.bottom;
  const contentW = pageW - marginLeft - marginRight;
  const xEnd = marginLeft + contentW;
  const contentCenterX = marginLeft + contentW / 2;

  groups.forEach((group, gIdx) => {
    if (gIdx > 0) doc.addPage('a4', options.orientation);

    const sorted = sortStudentsForMergePhach(group.students, group.sheet, settings.sortMode);
    const totalRows = getMergeDisplayRowCount(sorted.length, cfg);
    const availH = pageH - topY - bottomY;

    const estNaturalH = 66 + (totalRows + 2) * 7.2;
    const scale = estNaturalH <= availH ? 1 : Math.max(0.55, availH / estNaturalH);

    const hdrPt = Math.max(8.2, Math.min(options.fontSize - 1, 11.0) * scale);
    const bodyPt = Math.max(8.0, Math.min(options.fontSize - 0.5, 11.0) * scale);
    const tblPt = Math.max(7.2, Math.min(options.fontSize - 1.5, 10.0) * scale);
    const lineH = Math.max(3.6, bodyPt * 0.43);
    const padV = Math.max(1.0, Math.min(2.3, 2.1 * scale));

    const leftCenterX = marginLeft + contentW * 0.21;
    const rightCenterX = marginLeft + contentW * 0.71;

    let y = topY;
    doc.setFontSize(hdrPt);
    doc.setFont(PDF_FONT_FAMILY, 'normal');
    doc.text('UBND XÃ BA VÌ', leftCenterX, y, { align: 'center' });
    doc.setFont(PDF_FONT_FAMILY, 'bold');
    doc.text('CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM', rightCenterX, y, { align: 'center' });

    y += lineH * 0.98;
    doc.setFont(PDF_FONT_FAMILY, 'bold');
    doc.text('TRƯỜNG TH&THCS BA VÌ', leftCenterX, y, { align: 'center' });
    doc.text('Độc lập – Tự do – Hạnh phúc', rightCenterX, y, { align: 'center' });

    y += lineH * 0.98;
    doc.text('BAN LÀM PHÁCH', leftCenterX, y, { align: 'center' });

    y += lineH * 1.4;
    doc.setFont(PDF_FONT_FAMILY, 'bold');
    doc.setFontSize(bodyPt + 2.8);
    doc.text('PHIẾU GHÉP PHÁCH VÀ NHẬP ĐIỂM', contentCenterX, y, { align: 'center' });

    y += lineH * 0.92;
    doc.setFont(PDF_FONT_FAMILY, 'italic');
    doc.setFontSize(Math.max(7.8, bodyPt - 0.5));
    doc.text('(Dùng cho Ban làm phách và Hội đồng thi)', contentCenterX, y, { align: 'center' });

    y += lineH * 1.15;
    const dateFormatted = group.examDate ? formatDateVN(group.examDate) : '';
    const totalReceivedText = group.sheet.totalReceivedText?.trim() || String(sorted.length);

    drawPdfDottedLine(doc, marginLeft, xEnd, y, bodyPt, [
      { label: 'Kỳ thi: ', value: exam.name },
    ]);
    y += lineH * 1.02;

    drawPdfDottedLine(doc, marginLeft, xEnd, y, bodyPt, [
      { label: 'Môn thi: ', value: group.subjectLabel, stopFraction: 0.45 },
      {
        label: 'Ngày thi: ',
        value: dateFormatted || '........../........./...........',
        noDots: !dateFormatted,
      },
    ]);
    y += lineH * 1.02;

    drawPdfDottedLine(doc, marginLeft, xEnd, y, bodyPt, [
      { label: 'Buổi thi: ', value: group.session, stopFraction: 0.45 },
      { label: 'Phòng thi: ', value: group.roomLabel },
    ]);
    y += lineH * 1.02;

    drawPdfDottedLine(doc, marginLeft, xEnd, y, bodyPt, [
      { label: 'Tổng số bài thi: ', value: `${totalReceivedText} bài.` },
    ]);
    y += lineH * 0.85;

    const tableBody: string[][] = [];
    for (let i = 0; i < totalRows; i += 1) {
      const stu = sorted[i];
      const entry = stu ? group.sheet.entries[stu.id] : undefined;
      tableBody.push([
        String(i + 1),
        stu?.sbd || '',
        stu?.fullName || '',
        cfg.leaveBlank ? '' : (entry?.phach || ''),
        settings.leaveScoresBlank ? '' : formatScoreDisplay(entry?.score),
        getScoreWordsDisplay(entry?.score, entry?.scoreWords, settings.leaveScoresBlank),
        entry?.note || '',
      ]);
    }

    autoTable(doc, {
      startY: y,
      margin: { left: marginLeft, right: marginRight, top: topY, bottom: bottomY },
      head: [
        [
          { content: 'STT', rowSpan: 2, styles: { valign: 'middle' } },
          { content: 'SỐ BÁO\nDANH', rowSpan: 2, styles: { valign: 'middle' } },
          { content: 'HỌ VÀ TÊN THÍ SINH', rowSpan: 2, styles: { valign: 'middle' } },
          { content: 'SỐ\nPHÁCH', rowSpan: 2, styles: { valign: 'middle' } },
          { content: 'ĐIỂM THI', colSpan: 2, styles: { halign: 'center' } },
          { content: 'GHI CHÚ', rowSpan: 2, styles: { valign: 'middle' } },
        ],
        [
          { content: 'Bằng số', styles: { halign: 'center' } },
          { content: 'Bằng chữ', styles: { halign: 'center' } },
        ],
      ],
      body: tableBody,
      theme: 'grid',
      styles: {
        font: PDF_FONT_FAMILY,
        fontSize: tblPt,
        textColor: [0, 0, 0],
        lineColor: [0, 0, 0],
        lineWidth: 0.22,
        cellPadding: { top: padV, bottom: padV, left: 2.0, right: 2.0 },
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
        1: { cellWidth: contentW * 0.13, halign: 'center' },
        2: { cellWidth: contentW * 0.27, halign: 'left' },
        3: { cellWidth: contentW * 0.11, halign: 'center', fontStyle: 'bold' },
        4: { cellWidth: contentW * 0.10, halign: 'center', fontStyle: 'bold' },
        5: { cellWidth: contentW * 0.21, halign: 'left' },
        6: { cellWidth: contentW * 0.12, halign: 'left' },
      },
      rowPageBreak: 'avoid',
    });

    y = (doc as unknown as { lastAutoTable: { finalY: number } }).lastAutoTable.finalY + lineH * 1.05;

    if (y + lineH * 6.8 > pageH - bottomY) {
      doc.addPage('a4', options.orientation);
      y = topY + lineH;
    }

    const recordedText = getRecordedMergeCount(group, settings.leaveScoresBlank);
    drawPdfDottedLine(doc, marginLeft, xEnd, y, bodyPt, [
      recordedText
        ? { label: 'Tổng số bài đã ghép phách, vào điểm: ', value: `${recordedText} bài.` }
        : {
            label: 'Tổng số bài đã ghép phách, vào điểm: ',
            suffix: ' bài.',
            stopFraction: 0.55,
          },
    ]);
    y += lineH * 1.02;

    const abnormalText =
      group.sheet.mergeAbnormalText?.trim() || group.sheet.abnormalCountText?.trim() || '';
    drawPdfDottedLine(doc, marginLeft, xEnd, y, bodyPt, [
      { label: 'Số bài vắng / bất thường (nếu có): ', value: abnormalText },
    ]);
    y += lineH * 1.02;

    const noteText =
      group.sheet.mergeNotes?.trim() || group.sheet.notes?.trim() || '';
    drawPdfDottedLine(doc, marginLeft, xEnd, y, bodyPt, [
      { label: 'Ghi chú: ', value: noteText },
    ]);
    y += lineH * 1.55;

    const sig1X = marginLeft + contentW * (1 / 6);
    const sig2X = marginLeft + contentW * (3 / 6);
    const sig3X = marginLeft + contentW * (5 / 6);

    doc.setFont(PDF_FONT_FAMILY, 'bold');
    doc.setFontSize(Math.max(7.6, bodyPt - 0.3));
    doc.text('NGƯỜI GHÉP PHÁCH, NHẬP ĐIỂM', sig1X, y, { align: 'center' });
    doc.text('NGƯỜI KIỂM TRA, ĐỐI CHIẾU', sig2X, y, { align: 'center' });
    doc.text('TRƯỞNG BAN LÀM PHÁCH', sig3X, y, { align: 'center' });

    y += lineH * 0.9;
    doc.setFont(PDF_FONT_FAMILY, 'italic');
    doc.setFontSize(Math.max(7.2, bodyPt - 1));
    doc.text('(Ký, ghi rõ họ tên)', sig1X, y, { align: 'center' });
    doc.text('(Ký, ghi rõ họ tên)', sig2X, y, { align: 'center' });
    doc.text('(Ký, ghi rõ họ tên)', sig3X, y, { align: 'center' });
  });

  return doc.output('blob');
}

export async function exportMergePhachPdf(
  exam: Exam,
  groups: PhachExportGroup[],
  options: ExportOptions,
  config: PhachConfig,
  settings?: MergePhachExportSettings,
  fileSuffix = ''
): Promise<void> {
  const blob = await buildMergePhachPdfBlob(exam, groups, options, config, settings);
  saveAs(blob, `Phieu_ghep_phach_nhap_diem_${sanitizeFileName(exam.name)}${fileSuffix}.pdf`);
}
