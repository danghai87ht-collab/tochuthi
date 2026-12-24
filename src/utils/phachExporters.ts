import {
  AlignmentType,
  Document,
  Packer,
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
  ExamScheduleItem,
  ExamSite,
  ExportOptions,
  PhachConfig,
  PhachSheet,
  PhachSheetEntry,
  Student,
} from '../types/exam';
import { formatDateVN, sortStudentsBySbd } from './examAlgorithms';
import {
  ALL_SITES,
  formatScheduleSubjectLabel,
  getPlanKey,
  getStudentsForScheduleAndSite,
  normalizeExam,
  normalizeSessionLabel,
} from './examDefaults';
import {
  A4_STD_MARGINS_MM,
  createVietnamesePdf,
  drawPdfDottedLine,
  EXCEL_A4_STD_MARGINS,
  makeDocxCell,
  makeDocxDottedParagraph,
  makeRun,
  NO_BORDERS,
  PDF_FONT_FAMILY,
  sanitizeFileName,
  sanitizeSheetName,
  shortSiteCode,
} from './exportPrimitives';

export const DEFAULT_PHACH_CONFIG: PhachConfig = {
  mode: 'sequential',
  numberingScope: 'continuous_across_rooms',
  prefix: '',
  suffix: '',
  startNumber: 1,
  digitCount: 3,
  step: 1,
  leaveBlank: false,
  padTo20Rows: false,
};

export function normalizePhachConfig(config?: Partial<PhachConfig> | null): PhachConfig {
  return {
    mode: config?.mode === 'random' ? 'random' : 'sequential',
    numberingScope:
      config?.numberingScope === 'reset_per_room'
        ? 'reset_per_room'
        : 'continuous_across_rooms',
    prefix: config?.prefix ?? '',
    suffix: config?.suffix ?? '',
    startNumber: Math.max(0, Number.isFinite(config?.startNumber) ? Number(config?.startNumber) : 1),
    digitCount: Math.max(1, Math.min(8, Math.round(Number(config?.digitCount) || 3))),
    step: Math.max(1, Math.round(Number(config?.step) || 1)),
    leaveBlank: Boolean(config?.leaveBlank),
    padTo20Rows: Boolean(config?.padTo20Rows),
  };
}

export function getPhachSheetId(
  examId: string,
  scheduleId: string,
  site: ExamSite,
  roomId: string
): string {
  return `${examId}__${scheduleId}__${site}__${roomId}`;
}

export function shortSessionLabel(session?: string): string {
  const normalized = normalizeSessionLabel(session || 'Buổi sáng');
  if (normalized === 'Buổi chiều') return 'Chiều';
  if (normalized === 'Buổi tối') return 'Tối';
  return 'Sáng';
}

export function formatPhachCode(num: number, config: PhachConfig): string {
  const digits = Math.max(1, Math.min(8, Math.round(config.digitCount) || 3));
  const padded = String(Math.max(0, Math.round(num))).padStart(digits, '0');
  return `${config.prefix ?? ''}${padded}${config.suffix ?? ''}`;
}

export function buildEmptyPhachSheet(
  examId: string,
  scheduleId: string,
  site: ExamSite,
  roomId: string,
  students: Student[]
): PhachSheet {
  const entries: Record<string, PhachSheetEntry> = {};
  for (const s of students) {
    entries[s.id] = {
      studentId: s.id,
      phach: '',
      note: '',
    };
  }
  return {
    id: getPhachSheetId(examId, scheduleId, site, roomId),
    examId,
    scheduleId,
    site,
    roomId,
    totalReceivedText: '',
    totalRecordedText: '',
    abnormalCountText: '',
    notes: '',
    entries,
    updatedAt: new Date().toISOString(),
  };
}

export interface PhachExportGroup {
  scheduleId: string;
  subjectName: string;
  subjectLabel: string;
  examDate: string;
  session: string;
  siteName: ExamSite;
  roomId: string;
  roomLabel: string;
  students: Student[];
  sheet: PhachSheet;
}

function shuffleArray<T>(items: T[]): T[] {
  const arr = [...items];
  for (let i = arr.length - 1; i > 0; i -= 1) {
    const j = Math.floor(Math.random() * (i + 1));
    [arr[i], arr[j]] = [arr[j], arr[i]];
  }
  return arr;
}

/**
 * Generates deterministic sequential or Fisher-Yates shuffled phách codes for a list of room groups.
 * Respects continuous_across_rooms vs reset_per_room, prefix, suffix, startNumber, digitCount, and step.
 */
export function generatePhachSheetsForGroups(
  groups: PhachExportGroup[],
  config: PhachConfig,
  existingSheetsMap?: Map<string, PhachSheet>
): PhachSheet[] {
  const cfg = normalizePhachConfig(config);
  const now = new Date().toISOString();

  if (cfg.numberingScope === 'reset_per_room') {
    return groups.map((group) => {
      const sorted = sortStudentsBySbd(group.students);
      const baseSheet = existingSheetsMap?.get(group.sheet.id) ?? group.sheet;
      const codes = sorted.map((_, idx) =>
        formatPhachCode(cfg.startNumber + idx * cfg.step, cfg)
      );
      const assignedCodes = cfg.mode === 'random' ? shuffleArray(codes) : codes;
      const entries: Record<string, PhachSheetEntry> = {};
      sorted.forEach((stu, idx) => {
        const prev = baseSheet.entries[stu.id];
        entries[stu.id] = {
          ...(prev ?? {}),
          studentId: stu.id,
          phach: assignedCodes[idx],
          note: prev?.note ?? '',
        };
      });
      return {
        ...baseSheet,
        entries,
        updatedAt: now,
      };
    });
  }

  // continuous_across_rooms: pool all codes sequentially across rooms
  const totalStudents = groups.reduce((sum, g) => sum + g.students.length, 0);
  const allCodes = Array.from({ length: totalStudents }, (_, idx) =>
    formatPhachCode(cfg.startNumber + idx * cfg.step, cfg)
  );
  const codePool = cfg.mode === 'random' ? shuffleArray(allCodes) : allCodes;
  let cursor = 0;

  return groups.map((group) => {
    const sorted = sortStudentsBySbd(group.students);
    const baseSheet = existingSheetsMap?.get(group.sheet.id) ?? group.sheet;
    const entries: Record<string, PhachSheetEntry> = {};
    sorted.forEach((stu) => {
      const prev = baseSheet.entries[stu.id];
      entries[stu.id] = {
        ...(prev ?? {}),
        studentId: stu.id,
        phach: codePool[cursor++] ?? '',
        note: prev?.note ?? '',
      };
    });
    return {
      ...baseSheet,
      entries,
      updatedAt: now,
    };
  });
}

/**
 * Ensures every student in a group has a display phach value (from saved sheet if present,
 * or deterministically auto-computed sequential code when leaveBlank is false).
 */
export function resolvePhachGroupsWithDefaults(
  groups: PhachExportGroup[],
  config: PhachConfig,
  savedSheets: PhachSheet[] = []
): PhachExportGroup[] {
  const cfg = normalizePhachConfig(config);
  const sheetMap = new Map(savedSheets.map((s) => [s.id, s]));

  let cursor = cfg.startNumber;
  return groups.map((group) => {
    const sorted = sortStudentsBySbd(group.students);
    const saved = sheetMap.get(group.sheet.id);
    if (cfg.numberingScope === 'reset_per_room') {
      cursor = cfg.startNumber;
    }

    const entries: Record<string, PhachSheetEntry> = {};
    sorted.forEach((stu) => {
      const savedEntry = saved?.entries?.[stu.id];
      const fallbackCode = formatPhachCode(cursor, cfg);
      cursor += cfg.step;
      entries[stu.id] = {
        ...(savedEntry ?? {}),
        studentId: stu.id,
        phach: cfg.leaveBlank
          ? ''
          : savedEntry && savedEntry.phach
            ? savedEntry.phach
            : fallbackCode,
        note: savedEntry?.note ?? '',
      };
    });

    const baseSheet = saved ?? group.sheet;
    return {
      ...group,
      students: sorted,
      sheet: {
        ...baseSheet,
        entries,
      },
    };
  });
}

export function getPhachStudentsForScope(
  exam: Exam,
  students: Student[],
  schedule: ExamScheduleItem,
  site: ExamSite,
  roomScopeId: string
): Student[] {
  const eligible = getStudentsForScheduleAndSite(students, schedule, site, true);
  const sitePool = eligible.length > 0 ? eligible : students.filter((s) => s.site === site);
  if (roomScopeId === 'ALL') {
    return sortStudentsBySbd(sitePool);
  }
  const plan = exam.roomPlans?.[getPlanKey(schedule.id, site)];
  const hasExplicitAssignments =
    plan?.assignments && Object.keys(plan.assignments).length > 0;
  return sortStudentsBySbd(
    sitePool.filter((s) => {
      const assignedId = hasExplicitAssignments ? plan!.assignments[s.id] : s.roomId;
      return assignedId === roomScopeId;
    })
  );
}

export function collectAllPhachGroupsForExam(
  exam: Exam,
  students: Student[],
  savedSheets: PhachSheet[] = []
): PhachExportGroup[] {
  const normalized = normalizeExam(exam);
  const subjects = normalized.subjects ?? [];
  const cfg = normalizePhachConfig(normalized.phachConfig);
  const rawGroups: PhachExportGroup[] = [];

  for (const sched of subjects) {
    const targetSites: ExamSite[] = ALL_SITES.filter((st) => sched.sites.includes(st));
    for (const site of targetSites) {
      const plan = normalized.roomPlans?.[getPlanKey(sched.id, site)];
      if (plan && plan.rooms.length > 0) {
        for (const room of plan.rooms) {
          const roomStus = getPhachStudentsForScope(normalized, students, sched, site, room.id);
          if (roomStus.length === 0) continue;
          rawGroups.push({
            scheduleId: sched.id,
            subjectName: sched.subjectName,
            subjectLabel: formatScheduleSubjectLabel(sched),
            examDate: sched.examDate,
            session: shortSessionLabel(sched.session),
            siteName: site,
            roomId: room.id,
            roomLabel: room.name,
            students: roomStus,
            sheet: buildEmptyPhachSheet(normalized.id, sched.id, site, room.id, roomStus),
          });
        }
      } else {
        const siteStus = getPhachStudentsForScope(normalized, students, sched, site, 'ALL');
        if (siteStus.length === 0) continue;
        rawGroups.push({
          scheduleId: sched.id,
          subjectName: sched.subjectName,
          subjectLabel: formatScheduleSubjectLabel(sched),
          examDate: sched.examDate,
          session: shortSessionLabel(sched.session),
          siteName: site,
          roomId: 'ALL',
          roomLabel: 'Toàn điểm thi',
          students: siteStus,
          sheet: buildEmptyPhachSheet(normalized.id, sched.id, site, 'ALL', siteStus),
        });
      }
    }
  }

  return resolvePhachGroupsWithDefaults(rawGroups, cfg, savedSheets);
}

export function getDisplayRowCountForPhach(studentCount: number, config: PhachConfig): number {
  if (config.padTo20Rows) {
    return Math.max(20, studentCount);
  }
  return Math.max(1, studentCount);
}

export function getPhachPrintFitStyles(
  rowCount: number,
  orientation: 'portrait' | 'landscape',
  baseFontSize: number
): Record<string, string> {
  const pageH =
    (orientation === 'landscape' ? 210 : 297) -
    (A4_STD_MARGINS_MM.top + A4_STD_MARGINS_MM.bottom);
  const fixedReserve = 76;
  const availTableH = Math.max(60, pageH - fixedReserve);
  const effectiveRows = rowCount + 1.4;
  const idealRowH = baseFontSize >= 14 ? 8.0 : 7.2;
  const neededH = effectiveRows * idealRowH;
  const ratio = neededH > availTableH ? Math.max(0.36, availTableH / neededH) : 1;

  const printFontPt = Math.max(6.0, Number((baseFontSize * Math.min(1, ratio * 1.04)).toFixed(1)));
  const cellPyPx = Math.max(1, Math.round(4 * Math.pow(ratio, 1.3)));

  return {
    '--print-font-size': `${printFontPt}pt`,
    '--print-cell-py': `${cellPyPx}px`,
    '--print-sheet-pad': '0mm',
  };
}

function getRecordedCount(group: PhachExportGroup, config: PhachConfig): string {
  if (group.sheet.totalRecordedText?.trim()) return group.sheet.totalRecordedText.trim();
  if (config.leaveBlank) return '';
  const filled = group.students.filter((s) => Boolean(group.sheet.entries[s.id]?.phach?.trim())).length;
  return filled > 0 ? String(filled) : '';
}

function getReceivedCount(group: PhachExportGroup): string {
  if (group.sheet.totalReceivedText?.trim()) return group.sheet.totalReceivedText.trim();
  return '';
}

// ============================================================================
// WORD (.docx) EXPORT
// ============================================================================

export async function buildPhachSheetsDocxBlob(
  exam: Exam,
  groups: PhachExportGroup[],
  options: ExportOptions,
  config: PhachConfig
): Promise<Blob> {
  if (groups.length === 0) {
    throw new Error('Không có phiếu ghi số phách để xuất tệp Word.');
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
  const colFracs = [0.07, 0.17, 0.40, 0.16, 0.20];
  const colWidths = colFracs.map((f) => Math.round(contentWidthDxa * f));
  colWidths[colWidths.length - 1] +=
    contentWidthDxa - colWidths.reduce((sum, w) => sum + w, 0);

  const sections = groups.map((group) => {
    const sorted = sortStudentsBySbd(group.students);
    const totalRows = getDisplayRowCountForPhach(sorted.length, cfg);
    const scaleFactor =
      totalRows <= 20
        ? 0.96
        : totalRows <= 26
          ? 0.90
          : totalRows <= 34
            ? 0.82
            : 0.74;
    const bodyPt = Math.max(9.5, Number((basePt * scaleFactor).toFixed(1)));
    const tblPt = Math.max(9, Number((basePt * Math.min(0.95, scaleFactor)).toFixed(1)));
    const padV = totalRows <= 20 ? 75 : totalRows <= 28 ? 50 : 35;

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
              padV: 10,
              padH: 20,
            }),
            makeDocxCell('CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM', headerRightW, bodyPt - 0.5, {
              bold: true,
              align: AlignmentType.CENTER,
              noBorder: true,
              padV: 10,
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
              padV: 10,
              padH: 20,
            }),
            makeDocxCell('Độc lập – Tự do – Hạnh phúc', headerRightW, bodyPt - 0.5, {
              bold: true,
              align: AlignmentType.CENTER,
              noBorder: true,
              padV: 10,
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
              padV: 10,
              padH: 20,
            }),
            makeDocxCell('', headerRightW, bodyPt - 0.5, {
              align: AlignmentType.CENTER,
              noBorder: true,
              padV: 10,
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
          makeDocxCell('STT', colWidths[0], tblPt, { bold: true, align: AlignmentType.CENTER, padV }),
          makeDocxCell('SỐ BÁO DANH', colWidths[1], tblPt, { bold: true, align: AlignmentType.CENTER, padV }),
          makeDocxCell('HỌ VÀ TÊN THÍ SINH', colWidths[2], tblPt, { bold: true, align: AlignmentType.CENTER, padV }),
          makeDocxCell('SỐ PHÁCH', colWidths[3], tblPt, { bold: true, align: AlignmentType.CENTER, padV }),
          makeDocxCell('GHI CHÚ', colWidths[4], tblPt, { bold: true, align: AlignmentType.CENTER, padV }),
        ],
      }),
    ];

    for (let i = 0; i < totalRows; i += 1) {
      const stu = sorted[i];
      const entry = stu ? group.sheet.entries[stu.id] : undefined;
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
            makeDocxCell(entry?.note || '', colWidths[4], tblPt, {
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
            makeDocxCell('NGƯỜI GHI PHIẾU', sigWidths[0], bodyPt - 0.5, {
              bold: true,
              align: AlignmentType.CENTER,
              noBorder: true,
              padV: 12,
              keepNext: true,
            }),
            makeDocxCell('NGƯỜI KIỂM TRA', sigWidths[1], bodyPt - 0.5, {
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
              padV: 8,
            }),
            makeDocxCell('(Ký, ghi rõ họ tên)', sigWidths[1], bodyPt - 1, {
              italics: true,
              align: AlignmentType.CENTER,
              noBorder: true,
              padV: 8,
            }),
            makeDocxCell('(Ký, ghi rõ họ tên)', sigWidths[2], bodyPt - 1, {
              italics: true,
              align: AlignmentType.CENTER,
              noBorder: true,
              padV: 8,
            }),
          ],
        }),
        new TableRow({
          children: [
            makeDocxCell('', sigWidths[0], bodyPt, { noBorder: true, padV: 220 }),
            makeDocxCell('', sigWidths[1], bodyPt, { noBorder: true, padV: 220 }),
            makeDocxCell('', sigWidths[2], bodyPt, { noBorder: true, padV: 220 }),
          ],
        }),
      ],
    });

    const dateFormatted = group.examDate ? formatDateVN(group.examDate) : '';
    const recordedText = getRecordedCount(group, cfg);
    const receivedText = getReceivedCount(group);

    return {
      properties: {
        page: {
          size: { width: pageWidthDxa, height: pageHeightDxa },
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
          spacing: { before: 180, after: 30 },
          children: [makeRun('PHIẾU GHI SỐ PHÁCH', bodyPt + 3, { bold: true })],
        }),
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: { before: 0, after: 110 },
          children: [makeRun('(Dùng cho Ban làm phách)', bodyPt - 0.5, { italics: true })],
        }),
        makeDocxDottedParagraph(
          contentWidthDxa,
          bodyPt,
          [{ label: 'Kỳ thi: ', value: exam.name }],
          { afterDxa: 45 }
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
          { afterDxa: 45 }
        ),
        makeDocxDottedParagraph(
          contentWidthDxa,
          bodyPt,
          [
            { label: 'Buổi thi: ', value: group.session, stopFraction: 0.45 },
            { label: 'Phòng thi: ', value: group.roomLabel },
          ],
          { afterDxa: 45 }
        ),
        makeDocxDottedParagraph(
          contentWidthDxa,
          bodyPt,
          [{ label: 'Tổng số bài thi nhận làm phách: ', value: receivedText }],
          { afterDxa: 110 }
        ),
        dataTable,
        new Paragraph({
          spacing: { before: 90, after: 0 },
          children: [],
        }),
        makeDocxDottedParagraph(
          contentWidthDxa,
          bodyPt,
          [
            recordedText
              ? { label: 'Tổng số bài đã ghi số phách: ', value: `${recordedText} bài.` }
              : {
                  label: 'Tổng số bài đã ghi số phách: ',
                  suffix: ' bài.',
                  stopFraction: 0.52,
                },
          ],
          { afterDxa: 45 }
        ),
        makeDocxDottedParagraph(
          contentWidthDxa,
          bodyPt,
          [{ label: 'Số bài bất thường (nếu có): ', value: group.sheet.abnormalCountText || '' }],
          { afterDxa: 45 }
        ),
        makeDocxDottedParagraph(
          contentWidthDxa,
          bodyPt,
          [{ label: 'Ghi chú: ', value: group.sheet.notes || '' }],
          { afterDxa: 160 }
        ),
        sigTable,
      ],
    };
  });

  const doc = new Document({ sections });
  return Packer.toBlob(doc);
}

export async function exportPhachSheetsDocx(
  exam: Exam,
  groups: PhachExportGroup[],
  options: ExportOptions,
  config: PhachConfig,
  fileSuffix = ''
): Promise<void> {
  const blob = await buildPhachSheetsDocxBlob(exam, groups, options, config);
  saveAs(blob, `Phieu_ghi_so_phach_${sanitizeFileName(exam.name)}${fileSuffix}.docx`);
}

// ============================================================================
// EXCEL (.xlsx) EXPORT
// ============================================================================

export async function buildPhachSheetsExcelBlob(
  exam: Exam,
  groups: PhachExportGroup[],
  options: ExportOptions,
  config: PhachConfig
): Promise<Blob> {
  if (groups.length === 0) {
    throw new Error('Không có phiếu ghi số phách để xuất tệp Excel.');
  }

  const cfg = normalizePhachConfig(config);
  const wb = new ExcelJS.Workbook();
  const usedNames = new Set<string>();
  const fontSize = options.fontSize;

  groups.forEach((group, gIdx) => {
    const rawLabel = `${shortSiteCode(group.siteName)}_${group.subjectName.slice(0, 7)}_${group.roomLabel}`;
    const sheetName = sanitizeSheetName(rawLabel, `Phach_${gIdx + 1}`, usedNames);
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
      { width: 7 },
      { width: 17 },
      { width: 38 },
      { width: 16 },
      { width: 20 },
    ];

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
    ws.getCell('C2').value = 'Độc lập – Tự do – Hạnh phúc';
    ws.getCell('C2').font = { name: 'Times New Roman', size: fontSize - 1, bold: true };
    ws.getCell('C2').alignment = { horizontal: 'center', vertical: 'middle' };

    ws.mergeCells('A3:B3');
    ws.getCell('A3').value = 'BAN LÀM PHÁCH';
    ws.getCell('A3').font = { name: 'Times New Roman', size: fontSize - 1, bold: true };
    ws.getCell('A3').alignment = { horizontal: 'center', vertical: 'middle' };

    ws.mergeCells('A5:E5');
    ws.getCell('A5').value = 'PHIẾU GHI SỐ PHÁCH';
    ws.getCell('A5').font = { name: 'Times New Roman', size: fontSize + 2, bold: true };
    ws.getCell('A5').alignment = { horizontal: 'center', vertical: 'middle' };

    ws.mergeCells('A6:E6');
    ws.getCell('A6').value = '(Dùng cho Ban làm phách)';
    ws.getCell('A6').font = { name: 'Times New Roman', size: fontSize - 1, italic: true };
    ws.getCell('A6').alignment = { horizontal: 'center', vertical: 'middle' };

    ws.mergeCells('A7:E7');
    ws.getCell('A7').value = `Kỳ thi: ${exam.name}`;
    ws.getCell('A7').font = { name: 'Times New Roman', size: fontSize };

    ws.mergeCells('A8:C8');
    ws.getCell('A8').value = `Môn thi: ${group.subjectLabel}`;
    ws.getCell('A8').font = { name: 'Times New Roman', size: fontSize };
    ws.mergeCells('D8:E8');
    ws.getCell('D8').value = `Ngày thi: ${group.examDate ? formatDateVN(group.examDate) : '........../........./...........'}`;
    ws.getCell('D8').font = { name: 'Times New Roman', size: fontSize };

    ws.mergeCells('A9:C9');
    ws.getCell('A9').value = `Buổi thi: ${group.session}`;
    ws.getCell('A9').font = { name: 'Times New Roman', size: fontSize };
    ws.mergeCells('D9:E9');
    ws.getCell('D9').value = `Phòng thi: ${group.roomLabel}`;
    ws.getCell('D9').font = { name: 'Times New Roman', size: fontSize };

    const receivedText = getReceivedCount(group);
    ws.mergeCells('A10:E10');
    ws.getCell('A10').value = receivedText
      ? `Tổng số bài thi nhận làm phách: ${receivedText}`
      : 'Tổng số bài thi nhận làm phách: ................................................................';
    ws.getCell('A10').font = { name: 'Times New Roman', size: fontSize };

    const headerRow = ws.getRow(12);
    headerRow.values = ['STT', 'SỐ BÁO DANH', 'HỌ VÀ TÊN THÍ SINH', 'SỐ PHÁCH', 'GHI CHÚ'];
    headerRow.height = 24;
    for (let c = 1; c <= 5; c += 1) {
      const cell = headerRow.getCell(c);
      cell.font = { name: 'Times New Roman', size: fontSize - 1, bold: true };
      cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
      cell.border = {
        top: { style: 'thin' },
        bottom: { style: 'thin' },
        left: { style: 'thin' },
        right: { style: 'thin' },
      };
    }

    const sorted = sortStudentsBySbd(group.students);
    const totalRows = getDisplayRowCountForPhach(sorted.length, cfg);
    for (let i = 0; i < totalRows; i += 1) {
      const stu = sorted[i];
      const entry = stu ? group.sheet.entries[stu.id] : undefined;
      const r = ws.getRow(13 + i);
      r.values = [
        i + 1,
        stu?.sbd || '',
        stu?.fullName || '',
        cfg.leaveBlank ? '' : (entry?.phach || ''),
        entry?.note || '',
      ];
      r.height = 21;
      for (let c = 1; c <= 5; c += 1) {
        const cell = r.getCell(c);
        cell.font = {
          name: 'Times New Roman',
          size: fontSize - 1,
          bold: c === 4,
        };
        cell.alignment = {
          horizontal: c === 1 || c === 2 || c === 4 ? 'center' : 'left',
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

    const afterTable = 13 + totalRows + 1;
    const recordedText = getRecordedCount(group, cfg);
    ws.mergeCells(`A${afterTable}:E${afterTable}`);
    ws.getCell(`A${afterTable}`).value = recordedText
      ? `Tổng số bài đã ghi số phách: ${recordedText} bài.`
      : 'Tổng số bài đã ghi số phách: ........................ bài.';
    ws.getCell(`A${afterTable}`).font = { name: 'Times New Roman', size: fontSize - 1 };

    ws.mergeCells(`A${afterTable + 1}:E${afterTable + 1}`);
    ws.getCell(`A${afterTable + 1}`).value = group.sheet.abnormalCountText?.trim()
      ? `Số bài bất thường (nếu có): ${group.sheet.abnormalCountText.trim()}`
      : 'Số bài bất thường (nếu có): ................................................................';
    ws.getCell(`A${afterTable + 1}`).font = { name: 'Times New Roman', size: fontSize - 1 };

    ws.mergeCells(`A${afterTable + 2}:E${afterTable + 2}`);
    ws.getCell(`A${afterTable + 2}`).value = group.sheet.notes?.trim()
      ? `Ghi chú: ${group.sheet.notes.trim()}`
      : 'Ghi chú: ........................................................................................';
    ws.getCell(`A${afterTable + 2}`).font = { name: 'Times New Roman', size: fontSize - 1 };

    const sigRow = afterTable + 4;
    ws.mergeCells(`A${sigRow}:B${sigRow}`);
    ws.getCell(`A${sigRow}`).value = 'NGƯỜI GHI PHIẾU';
    ws.getCell(`A${sigRow}`).font = { name: 'Times New Roman', size: fontSize - 1, bold: true };
    ws.getCell(`A${sigRow}`).alignment = { horizontal: 'center' };

    ws.getCell(`C${sigRow}`).value = 'NGƯỜI KIỂM TRA';
    ws.getCell(`C${sigRow}`).font = { name: 'Times New Roman', size: fontSize - 1, bold: true };
    ws.getCell(`C${sigRow}`).alignment = { horizontal: 'center' };

    ws.mergeCells(`D${sigRow}:E${sigRow}`);
    ws.getCell(`D${sigRow}`).value = 'TRƯỞNG BAN LÀM PHÁCH';
    ws.getCell(`D${sigRow}`).font = { name: 'Times New Roman', size: fontSize - 1, bold: true };
    ws.getCell(`D${sigRow}`).alignment = { horizontal: 'center' };

    ws.mergeCells(`A${sigRow + 1}:B${sigRow + 1}`);
    ws.getCell(`A${sigRow + 1}`).value = '(Ký, ghi rõ họ tên)';
    ws.getCell(`A${sigRow + 1}`).font = { name: 'Times New Roman', size: fontSize - 2, italic: true };
    ws.getCell(`A${sigRow + 1}`).alignment = { horizontal: 'center' };

    ws.getCell(`C${sigRow + 1}`).value = '(Ký, ghi rõ họ tên)';
    ws.getCell(`C${sigRow + 1}`).font = { name: 'Times New Roman', size: fontSize - 2, italic: true };
    ws.getCell(`C${sigRow + 1}`).alignment = { horizontal: 'center' };

    ws.mergeCells(`D${sigRow + 1}:E${sigRow + 1}`);
    ws.getCell(`D${sigRow + 1}`).value = '(Ký, ghi rõ họ tên)';
    ws.getCell(`D${sigRow + 1}`).font = { name: 'Times New Roman', size: fontSize - 2, italic: true };
    ws.getCell(`D${sigRow + 1}`).alignment = { horizontal: 'center' };
  });

  const buffer = await wb.xlsx.writeBuffer();
  return new Blob([buffer], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
}

export async function exportPhachSheetsExcel(
  exam: Exam,
  groups: PhachExportGroup[],
  options: ExportOptions,
  config: PhachConfig,
  fileSuffix = ''
): Promise<void> {
  const blob = await buildPhachSheetsExcelBlob(exam, groups, options, config);
  saveAs(blob, `Phieu_ghi_so_phach_${sanitizeFileName(exam.name)}${fileSuffix}.xlsx`);
}

// ============================================================================
// PDF (.pdf) EXPORT
// ============================================================================

export async function buildPhachSheetsPdfBlob(
  exam: Exam,
  groups: PhachExportGroup[],
  options: ExportOptions,
  config: PhachConfig
): Promise<Blob> {
  if (groups.length === 0) {
    throw new Error('Không có phiếu ghi số phách để xuất tệp PDF.');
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

    const sorted = sortStudentsBySbd(group.students);
    const totalRows = getDisplayRowCountForPhach(sorted.length, cfg);
    const availH = pageH - topY - bottomY;

    // Adaptive scaling so up to ~35 rows still fit cleanly on a single A4 page
    const estNaturalH = 68 + (totalRows + 1) * 7.8;
    const scale =
      estNaturalH <= availH ? 1 : Math.max(0.55, availH / estNaturalH);

    const hdrPt = Math.max(8.5, Math.min(options.fontSize - 1, 11.2) * scale);
    const bodyPt = Math.max(8.2, Math.min(options.fontSize - 0.5, 11.5) * scale);
    const tblPt = Math.max(7.8, Math.min(options.fontSize - 1, 10.6) * scale);
    const lineH = Math.max(3.8, bodyPt * 0.44);
    const padV = Math.max(1.1, Math.min(2.6, 2.35 * scale));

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
    doc.setFont(PDF_FONT_FAMILY, 'bold');
    doc.text('BAN LÀM PHÁCH', leftCenterX, y, { align: 'center' });

    y += lineH * 1.45;
    doc.setFont(PDF_FONT_FAMILY, 'bold');
    doc.setFontSize(bodyPt + 2.8);
    doc.text('PHIẾU GHI SỐ PHÁCH', contentCenterX, y, { align: 'center' });

    y += lineH * 0.95;
    doc.setFont(PDF_FONT_FAMILY, 'italic');
    doc.setFontSize(Math.max(8, bodyPt - 0.5));
    doc.text('(Dùng cho Ban làm phách)', contentCenterX, y, { align: 'center' });

    y += lineH * 1.2;
    const dateFormatted = group.examDate ? formatDateVN(group.examDate) : '';
    const receivedText = getReceivedCount(group);

    drawPdfDottedLine(doc, marginLeft, xEnd, y, bodyPt, [
      { label: 'Kỳ thi: ', value: exam.name },
    ]);
    y += lineH * 1.05;

    drawPdfDottedLine(doc, marginLeft, xEnd, y, bodyPt, [
      { label: 'Môn thi: ', value: group.subjectLabel, stopFraction: 0.45 },
      {
        label: 'Ngày thi: ',
        value: dateFormatted || '........../........./...........',
        noDots: !dateFormatted,
      },
    ]);
    y += lineH * 1.05;

    drawPdfDottedLine(doc, marginLeft, xEnd, y, bodyPt, [
      { label: 'Buổi thi: ', value: group.session, stopFraction: 0.45 },
      { label: 'Phòng thi: ', value: group.roomLabel },
    ]);
    y += lineH * 1.05;

    drawPdfDottedLine(doc, marginLeft, xEnd, y, bodyPt, [
      { label: 'Tổng số bài thi nhận làm phách: ', value: receivedText },
    ]);
    y += lineH * 0.9;

    const tableBody: string[][] = [];
    for (let i = 0; i < totalRows; i += 1) {
      const stu = sorted[i];
      const entry = stu ? group.sheet.entries[stu.id] : undefined;
      tableBody.push([
        String(i + 1),
        stu?.sbd || '',
        stu?.fullName || '',
        cfg.leaveBlank ? '' : (entry?.phach || ''),
        entry?.note || '',
      ]);
    }

    autoTable(doc, {
      startY: y,
      margin: { left: marginLeft, right: marginRight, top: topY, bottom: bottomY },
      head: [['STT', 'SỐ BÁO DANH', 'HỌ VÀ TÊN THÍ SINH', 'SỐ PHÁCH', 'GHI CHÚ']],
      body: tableBody,
      theme: 'grid',
      styles: {
        font: PDF_FONT_FAMILY,
        fontSize: tblPt,
        textColor: [0, 0, 0],
        lineColor: [0, 0, 0],
        lineWidth: 0.22,
        cellPadding: { top: padV, bottom: padV, left: 2.2, right: 2.2 },
        valign: 'middle',
      },
      headStyles: {
        fillColor: [255, 255, 255],
        textColor: [0, 0, 0],
        fontStyle: 'bold',
        halign: 'center',
      },
      columnStyles: {
        0: { cellWidth: contentW * 0.07, halign: 'center' },
        1: { cellWidth: contentW * 0.17, halign: 'center' },
        2: { cellWidth: contentW * 0.40, halign: 'left' },
        3: { cellWidth: contentW * 0.16, halign: 'center', fontStyle: 'bold' },
        4: { cellWidth: contentW * 0.20, halign: 'left' },
      },
      rowPageBreak: 'avoid',
    });

    y = (doc as unknown as { lastAutoTable: { finalY: number } }).lastAutoTable.finalY + lineH * 1.1;

    if (y + lineH * 7 > pageH - bottomY) {
      doc.addPage('a4', options.orientation);
      y = topY + lineH;
    }

    const recordedText = getRecordedCount(group, cfg);
    drawPdfDottedLine(doc, marginLeft, xEnd, y, bodyPt, [
      recordedText
        ? { label: 'Tổng số bài đã ghi số phách: ', value: `${recordedText} bài.` }
        : { label: 'Tổng số bài đã ghi số phách: ', suffix: ' bài.', stopFraction: 0.52 },
    ]);
    y += lineH * 1.05;

    drawPdfDottedLine(doc, marginLeft, xEnd, y, bodyPt, [
      { label: 'Số bài bất thường (nếu có): ', value: group.sheet.abnormalCountText || '' },
    ]);
    y += lineH * 1.05;

    drawPdfDottedLine(doc, marginLeft, xEnd, y, bodyPt, [
      { label: 'Ghi chú: ', value: group.sheet.notes || '' },
    ]);
    y += lineH * 1.7;

    const sig1X = marginLeft + contentW * (1 / 6);
    const sig2X = marginLeft + contentW * (3 / 6);
    const sig3X = marginLeft + contentW * (5 / 6);

    doc.setFont(PDF_FONT_FAMILY, 'bold');
    doc.setFontSize(Math.max(8, bodyPt - 0.3));
    doc.text('NGƯỜI GHI PHIẾU', sig1X, y, { align: 'center' });
    doc.text('NGƯỜI KIỂM TRA', sig2X, y, { align: 'center' });
    doc.text('TRƯỞNG BAN LÀM PHÁCH', sig3X, y, { align: 'center' });

    y += lineH * 0.9;
    doc.setFont(PDF_FONT_FAMILY, 'italic');
    doc.setFontSize(Math.max(7.5, bodyPt - 1));
    doc.text('(Ký, ghi rõ họ tên)', sig1X, y, { align: 'center' });
    doc.text('(Ký, ghi rõ họ tên)', sig2X, y, { align: 'center' });
    doc.text('(Ký, ghi rõ họ tên)', sig3X, y, { align: 'center' });
  });

  return doc.output('blob');
}

export async function exportPhachSheetsPdf(
  exam: Exam,
  groups: PhachExportGroup[],
  options: ExportOptions,
  config: PhachConfig,
  fileSuffix = ''
): Promise<void> {
  const blob = await buildPhachSheetsPdfBlob(exam, groups, options, config);
  saveAs(blob, `Phieu_ghi_so_phach_${sanitizeFileName(exam.name)}${fileSuffix}.pdf`);
}
