import { useEffect, useMemo, useState, type CSSProperties } from 'react';
import type {
  Exam,
  ExamScheduleItem,
  ExamSite,
  ExportOptions,
  FormRecord,
  GradingEntry,
  GradingSheet,
  Student,
} from '../types/exam';
import { formatDateVN, sortStudentsBySbd } from '../utils/examAlgorithms';
import {
  ALL_SITES,
  formatScheduleSubjectLabel,
  getPlanKey,
  getStudentsForScheduleAndSite,
  normalizeExam,
  normalizeSessionLabel,
  SITE_MAIN,
} from '../utils/examDefaults';
import {
  exportGradingSheetsDocx,
  exportGradingSheetsExcel,
  exportGradingSheetsPdf,
  getPrintFitStyles,
  type GradingExportGroup,
} from '../utils/exporters';
import { ExportToolbar } from './ExportToolbar';
import { DottedLine } from './DottedLine';
import { shortSiteCode } from '../utils/exportPrimitives';

interface GradingSheetPageProps {
  exam: Exam | null;
  students: Student[];
  gradingSheets?: GradingSheet[];
  onSaveGradingSheet?: (sheet: GradingSheet) => Promise<void>;
  onRecordForm: (
    type: FormRecord['type'],
    title: string,
    format: FormRecord['format']
  ) => Promise<void>;
}

function getSheetId(examId: string, scheduleId: string, site: ExamSite, scopeId: string): string {
  return `${examId}__${scheduleId}__${site}__${scopeId}`;
}

function buildEmptyGradingSheet(
  examId: string,
  scheduleId: string,
  site: ExamSite,
  scopeId: string,
  targetStudents: Student[]
): GradingSheet {
  const entries: Record<string, GradingEntry> = {};
  for (const s of targetStudents) {
    entries[s.id] = {
      studentId: s.id,
      phach: '',
      score: '',
      note: '',
    };
  }
  return {
    id: getSheetId(examId, scheduleId, site, scopeId),
    examId,
    scheduleId,
    site,
    scopeId,
    examiner1: '',
    examiner2: '',
    teamLeader: '',
    usePhach: true,
    notes: '',
    entries,
    updatedAt: new Date().toISOString(),
  };
}

export function GradingSheetPage({
  exam,
  students,
  onRecordForm,
}: GradingSheetPageProps) {
  const normalizedExam = useMemo(() => (exam ? normalizeExam(exam) : null), [exam]);
  const subjects = normalizedExam?.subjects ?? [];

  const [selectedScheduleId, setSelectedScheduleId] = useState<string>('');
  const [selectedSite, setSelectedSite] = useState<ExamSite>(SITE_MAIN);
  const [scopeId, setScopeId] = useState<string>('ALL');
  const [exportScope, setExportScope] = useState<
    | 'CURRENT'
    | 'ALL_ROOMS_SITE'
    | 'ALL_SUBJECTS_CURRENT_SITE'
    | 'ALL_SITES_SUBJECT'
    | 'WHOLE_EXAM'
  >('ALL_ROOMS_SITE');
  const [exportOptions, setExportOptions] = useState<ExportOptions>({
    orientation: 'portrait',
    fontSize: 13,
  });
  const [busyFormat, setBusyFormat] = useState<'docx' | 'xlsx' | 'pdf' | null>(null);

  useEffect(() => {
    if (!normalizedExam || subjects.length === 0) {
      setSelectedScheduleId('');
      return;
    }
    if (!selectedScheduleId || !subjects.some((s) => s.id === selectedScheduleId)) {
      setSelectedScheduleId(subjects[0].id);
    }
  }, [normalizedExam?.id, subjects.length]);

  const selectedSchedule = useMemo(
    () => subjects.find((s) => s.id === selectedScheduleId) ?? subjects[0] ?? null,
    [subjects, selectedScheduleId]
  );

  useEffect(() => {
    if (!selectedSchedule) return;
    const validSites = selectedSchedule.sites.length > 0 ? selectedSchedule.sites : [SITE_MAIN];
    if (!validSites.includes(selectedSite)) {
      setSelectedSite(validSites[0]);
    }
    setScopeId('ALL');
  }, [selectedSchedule?.id]);

  const currentPlan = useMemo(() => {
    if (!normalizedExam || !selectedSchedule) return undefined;
    return normalizedExam.roomPlans?.[getPlanKey(selectedSchedule.id, selectedSite)];
  }, [normalizedExam, selectedSchedule, selectedSite]);

  const currentPlanRooms = currentPlan?.rooms ?? [];

  useEffect(() => {
    if (scopeId !== 'ALL' && !currentPlanRooms.some((r) => r.id === scopeId)) {
      setScopeId('ALL');
    }
  }, [normalizedExam?.id, selectedSchedule?.id, selectedSite, currentPlanRooms.length]);

  const getStudentsForScope = (
    schedule: ExamScheduleItem,
    site: ExamSite,
    roomScopeId: string
  ): Student[] => {
    if (!normalizedExam) return [];
    const eligible = getStudentsForScheduleAndSite(students, schedule, site, true);
    const sitePool = eligible.length > 0 ? eligible : students.filter((s) => s.site === site);
    if (roomScopeId === 'ALL') {
      return sortStudentsBySbd(sitePool);
    }
    const plan = normalizedExam.roomPlans?.[getPlanKey(schedule.id, site)];
    const hasExplicitAssignments =
      plan?.assignments && Object.keys(plan.assignments).length > 0;
    return sortStudentsBySbd(
      sitePool.filter((s) => {
        const assignedId = hasExplicitAssignments ? plan!.assignments[s.id] : s.roomId;
        return assignedId === roomScopeId;
      })
    );
  };

  const targetStudents = useMemo(() => {
    if (!selectedSchedule) return [];
    return getStudentsForScope(selectedSchedule, selectedSite, scopeId);
  }, [normalizedExam, selectedSchedule, selectedSite, scopeId, students]);

  const scopeLabel = useMemo(() => {
    if (scopeId === 'ALL') return `Toàn điểm thi`;
    return currentPlanRooms.find((r) => r.id === scopeId)?.name || 'Phòng thi';
  }, [scopeId, currentPlanRooms]);

  const exportGroups: GradingExportGroup[] = useMemo(() => {
    if (!normalizedExam || !selectedSchedule) return [];

    const buildSiteGroups = (sched: ExamScheduleItem, site: ExamSite): GradingExportGroup[] => {
      const plan = normalizedExam.roomPlans?.[getPlanKey(sched.id, site)];
      if (plan && plan.rooms.length > 0) {
        return plan.rooms
          .map((room) => {
            const roomStus = getStudentsForScope(sched, site, room.id);
            return {
              subjectName: sched.subjectName,
              examDate: sched.examDate,
              siteName: site,
              scopeLabel: room.name,
              students: roomStus,
              sheet: buildEmptyGradingSheet(
                normalizedExam.id,
                sched.id,
                site,
                room.id,
                roomStus
              ),
            };
          })
          .filter((g) => g.students.length > 0);
      }

      const siteStus = getStudentsForScope(sched, site, 'ALL');
      if (siteStus.length === 0) return [];
      return [
        {
          subjectName: sched.subjectName,
          examDate: sched.examDate,
          siteName: site,
          scopeLabel: 'Toàn điểm thi',
          students: siteStus,
          sheet: buildEmptyGradingSheet(normalizedExam.id, sched.id, site, 'ALL', siteStus),
        },
      ];
    };

    if (exportScope === 'CURRENT') {
      return [
        {
          subjectName: selectedSchedule.subjectName,
          examDate: selectedSchedule.examDate,
          siteName: selectedSite,
          scopeLabel,
          students: targetStudents,
          sheet: buildEmptyGradingSheet(
            normalizedExam.id,
            selectedSchedule.id,
            selectedSite,
            scopeId,
            targetStudents
          ),
        },
      ].filter((g) => g.students.length > 0);
    }

    if (exportScope === 'ALL_ROOMS_SITE') {
      return buildSiteGroups(selectedSchedule, selectedSite);
    }

    if (exportScope === 'ALL_SUBJECTS_CURRENT_SITE') {
      const groups: GradingExportGroup[] = [];
      for (const sched of subjects) {
        if (sched.sites.includes(selectedSite)) {
          groups.push(...buildSiteGroups(sched, selectedSite));
        }
      }
      return groups;
    }

    if (exportScope === 'ALL_SITES_SUBJECT') {
      const groups: GradingExportGroup[] = [];
      for (const site of ALL_SITES.filter((s) => selectedSchedule.sites.includes(s))) {
        groups.push(...buildSiteGroups(selectedSchedule, site));
      }
      return groups;
    }

    // WHOLE_EXAM
    const allGroups: GradingExportGroup[] = [];
    for (const sched of subjects) {
      for (const site of ALL_SITES.filter((s) => sched.sites.includes(s))) {
        allGroups.push(...buildSiteGroups(sched, site));
      }
    }
    return allGroups;
  }, [
    normalizedExam,
    selectedSchedule,
    selectedSite,
    scopeId,
    scopeLabel,
    targetStudents,
    exportScope,
    subjects,
    students,
  ]);

  if (!normalizedExam) {
    return (
      <div className="rounded-lg border border-slate-200 bg-white p-10 text-center">
        <p className="text-base font-medium text-slate-800">Chưa chọn kỳ thi</p>
        <p className="mt-1 text-sm text-slate-500">Vui lòng chọn kỳ thi để lập phiếu chấm bài.</p>
      </div>
    );
  }

  if (students.length === 0) {
    return (
      <div className="rounded-lg border border-slate-200 bg-white p-10 text-center">
        <p className="text-base font-medium text-slate-800">Chưa có thí sinh</p>
        <p className="mt-1 text-sm text-slate-500">
          Vui lòng nhập danh sách thí sinh trước khi tạo phiếu chấm bài.
        </p>
      </div>
    );
  }

  const isSingleSiteScope =
    exportScope === 'CURRENT' ||
    exportScope === 'ALL_ROOMS_SITE' ||
    exportScope === 'ALL_SUBJECTS_CURRENT_SITE';
  const siteFileSuffix = isSingleSiteScope ? `_${shortSiteCode(selectedSite)}` : '';
  const recordScopeLabel = isSingleSiteScope ? ` - ${selectedSite}` : '';

  const handleExportWord = async () => {
    setBusyFormat('docx');
    try {
      await exportGradingSheetsDocx(
        normalizedExam,
        exportGroups,
        exportOptions,
        siteFileSuffix
      );
      await onRecordForm(
        'grading_sheet',
        `Xuất phiếu chấm bài (${exportGroups.length} phiếu${recordScopeLabel})`,
        'docx'
      );
    } finally {
      setBusyFormat(null);
    }
  };

  const handleExportExcel = async () => {
    setBusyFormat('xlsx');
    try {
      await exportGradingSheetsExcel(
        normalizedExam,
        exportGroups,
        exportOptions,
        siteFileSuffix
      );
      await onRecordForm(
        'grading_sheet',
        `Xuất phiếu chấm bài (${exportGroups.length} phiếu${recordScopeLabel})`,
        'xlsx'
      );
    } finally {
      setBusyFormat(null);
    }
  };

  const handleExportPdf = async () => {
    setBusyFormat('pdf');
    try {
      await exportGradingSheetsPdf(
        normalizedExam,
        exportGroups,
        exportOptions,
        siteFileSuffix
      );
      await onRecordForm(
        'grading_sheet',
        `Xuất phiếu chấm bài (${exportGroups.length} phiếu${recordScopeLabel})`,
        'pdf'
      );
    } finally {
      setBusyFormat(null);
    }
  };

  const handlePrint = async () => {
    await onRecordForm(
      'grading_sheet',
      `In phiếu chấm bài (${exportGroups.length} phiếu${recordScopeLabel})`,
      'print'
    );
    setTimeout(() => window.print(), 100);
  };

  return (
    <div className="space-y-5">
      {/* Subject, Site, Scope Selector */}
      <div className="no-print rounded-lg border border-slate-200 bg-white p-4">
        <div className="grid grid-cols-1 gap-3 sm:grid-cols-2 lg:grid-cols-4">
          <div>
            <label className="block text-xs font-medium text-slate-600">Môn thi</label>
            <select
              value={selectedSchedule?.id || ''}
              onChange={(e) => setSelectedScheduleId(e.target.value)}
              className="mt-1 w-full rounded-md border border-slate-300 bg-white px-3 py-1.5 text-xs font-medium focus:border-blue-800 focus:outline-none"
            >
              {subjects.map((sub) => (
                <option key={sub.id} value={sub.id}>
                  {formatScheduleSubjectLabel(sub)} — {formatDateVN(sub.examDate)} ({normalizeSessionLabel(sub.session)})
                </option>
              ))}
            </select>
          </div>

          <div>
            <label className="block text-xs font-medium text-slate-600">Điểm thi</label>
            <select
              value={selectedSite}
              onChange={(e) => setSelectedSite(e.target.value as ExamSite)}
              className="mt-1 w-full rounded-md border border-slate-300 bg-white px-3 py-1.5 text-xs font-medium focus:border-blue-800 focus:outline-none"
            >
              {(selectedSchedule?.sites || [SITE_MAIN]).map((site) => (
                <option key={site} value={site}>
                  {site}
                </option>
              ))}
            </select>
          </div>

          <div>
            <label className="block text-xs font-medium text-slate-600">Phòng thi / Phạm vi</label>
            <select
              value={scopeId}
              onChange={(e) => {
                setScopeId(e.target.value);
                setExportScope('CURRENT');
              }}
              className="mt-1 w-full rounded-md border border-slate-300 bg-white px-3 py-1.5 text-xs font-medium focus:border-blue-800 focus:outline-none"
            >
              <option value="ALL">
                Toàn điểm thi ({selectedSchedule ? getStudentsForScope(selectedSchedule, selectedSite, 'ALL').length : 0} bài)
              </option>
              {currentPlanRooms.map((r) => (
                <option key={r.id} value={r.id}>
                  {r.name} (
                  {selectedSchedule ? getStudentsForScope(selectedSchedule, selectedSite, r.id).length : 0}{' '}
                  bài)
                </option>
              ))}
            </select>
          </div>

          <div>
            <label className="block text-xs font-medium text-slate-600">Phạm vi xuất file / in</label>
            <select
              value={exportScope}
              onChange={(e) =>
                setExportScope(
                  e.target.value as
                    | 'CURRENT'
                    | 'ALL_ROOMS_SITE'
                    | 'ALL_SUBJECTS_CURRENT_SITE'
                    | 'ALL_SITES_SUBJECT'
                    | 'WHOLE_EXAM'
                )
              }
              className="mt-1 w-full rounded-md border border-slate-300 bg-white px-3 py-1.5 text-xs font-medium focus:border-blue-800 focus:outline-none"
            >
              <option value="CURRENT">Theo phạm vi đang chọn</option>
              <option value="ALL_ROOMS_SITE">Từng phòng tại {selectedSite}</option>
              <option value="ALL_SUBJECTS_CURRENT_SITE">
                Tất cả môn thi tại {selectedSite}
              </option>
              <option value="ALL_SITES_SUBJECT">
                Cả hai điểm thi (môn {selectedSchedule?.subjectName})
              </option>
              <option value="WHOLE_EXAM">Toàn bộ kỳ thi (tất cả môn &amp; điểm thi)</option>
            </select>
          </div>
        </div>

        <div className="mt-3 flex flex-wrap items-center justify-between gap-3 border-t border-slate-100 pt-3 text-xs text-slate-600">
          <span>
            Đang hiển thị{' '}
            <strong className="font-mono-num text-slate-900">{exportGroups.length}</strong> phiếu
            chấm bài theo mẫu chuẩn (đầu mục đầy đủ theo thông tin kỳ thi; phần bảng biểu gồm{' '}
            <strong>STT</strong>, <strong>Số phách</strong>,{' '}
            <strong>Điểm chấm (Điểm bằng số, Điểm bằng chữ)</strong>, <strong>Ghi chú</strong> được
            để trống).
          </span>
        </div>
      </div>

      {/* Export Toolbar */}
      <ExportToolbar
        options={exportOptions}
        onChangeOptions={setExportOptions}
        onExportWord={handleExportWord}
        onExportExcel={handleExportExcel}
        onExportPdf={handleExportPdf}
        onPrint={handlePrint}
        disabled={exportGroups.length === 0}
        busyFormat={busyFormat}
      />

      {/* Printable A4 Preview */}
      <style media="print">
        {`@page { size: A4 ${exportOptions.orientation}; margin: 20mm 15mm 20mm 20mm; }`}
      </style>
      <div className="print-only-area space-y-6">
        {exportGroups.length === 0 ? (
          <div className="rounded-lg border border-slate-200 bg-white p-10 text-center">
            <p className="text-sm font-medium text-slate-700">
              Chưa có bài thi thuộc phạm vi đã chọn để hiển thị phiếu chấm bài
            </p>
          </div>
        ) : (
          exportGroups.map((group, idx) => {
            const sorted = sortStudentsBySbd(group.students);
            const classLabel = Array.from(
              new Set(sorted.map((s) => s.className.trim()).filter(Boolean))
            )
              .sort((a, b) => a.localeCompare(b, 'vi', { numeric: true }))
              .join(', ');
            const schools = Array.from(
              new Set(sorted.map((s) => s.school.trim()).filter(Boolean))
            );
            const schoolLabel = schools.length > 0 ? schools.join(', ') : 'Trường TH&THCS Ba Vì';

            return (
              <div
                key={`${group.subjectName}_${group.siteName}_${group.scopeLabel}_${idx}`}
                className="print-page-break doc-preview-sheet mx-auto rounded-lg border border-slate-300 bg-white shadow-xs"
                style={{
                  maxWidth: exportOptions.orientation === 'landscape' ? '297mm' : '210mm',
                  padding: '20mm 15mm 20mm 20mm',
                  fontSize: `${exportOptions.fontSize}pt`,
                  ...(getPrintFitStyles(
                    sorted.length,
                    exportOptions.orientation,
                    exportOptions.fontSize,
                    'grading'
                  ) as CSSProperties),
                }}
              >
                {/* 2-column formal header matching Phiếu thu bài */}
                <div className="grid grid-cols-12 gap-4 items-start text-[0.92em]">
                  <div className="col-span-5 text-center leading-snug">
                    <div>UBND XÃ BA VÌ</div>
                    <div className="font-bold">TRƯỜNG TH&amp;THCS BA VÌ</div>
                    <div>KỲ THI: {normalizedExam.name}</div>
                  </div>
                  <div className="col-span-7 text-center font-bold leading-snug">
                    <div>CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM</div>
                    <div>Độc lập – Tự do – Hạnh Phúc</div>
                  </div>
                </div>

                {/* Title */}
                <div className="mt-4 text-center text-[1.08em] font-bold uppercase">
                  PHIẾU CHẤM BÀI
                </div>

                {/* Metadata lines matching Phiếu thu bài */}
                <div className="mt-3 space-y-1 text-[0.95em] leading-relaxed">
                  <div className="grid grid-cols-12 gap-4">
                    <div className="col-span-8">
                      <DottedLine label="Điểm thi: " value={group.siteName} />
                    </div>
                    <div className="col-span-4">
                      <DottedLine label="Phòng thi: " value={group.scopeLabel} />
                    </div>
                  </div>
                  <div className="grid grid-cols-12 gap-4">
                    <div className="col-span-4">
                      <DottedLine label="Lớp: " value={classLabel} />
                    </div>
                    <div className="col-span-8">
                      <DottedLine label="Trường: " value={schoolLabel} />
                    </div>
                  </div>
                  <div className="grid grid-cols-12 gap-4">
                    <div className="col-span-8">
                      <DottedLine label="Môn thi: " value={group.subjectName} />
                    </div>
                    <div className="col-span-4">
                      <DottedLine
                        label="Ngày thi: "
                        value={group.examDate ? formatDateVN(group.examDate) : ''}
                      />
                    </div>
                  </div>
                </div>

                {/* Empty grading table: STT, Số phách, Điểm chấm (Điểm bằng số, Điểm bằng chữ), Ghi chú */}
                <table className="mt-3 w-full text-[0.92em]">
                  <thead>
                    <tr className="bg-white text-center font-bold">
                      <th rowSpan={2} className="w-12 px-2 py-2">
                        STT
                      </th>
                      <th rowSpan={2} className="w-28 px-2 py-2">
                        Số phách
                      </th>
                      <th colSpan={2} className="px-2 py-1.5">
                        Điểm chấm
                      </th>
                      <th rowSpan={2} className="w-36 px-2 py-2">
                        Ghi chú
                      </th>
                    </tr>
                    <tr className="bg-white text-center font-bold">
                      <th className="w-28 px-2 py-1.5">Điểm bằng số</th>
                      <th className="px-2 py-1.5">Điểm bằng chữ</th>
                    </tr>
                  </thead>
                  <tbody>
                    {sorted.map((stu, sIdx) => (
                      <tr key={stu.id}>
                        <td className="px-2 py-2 text-center">{sIdx + 1}</td>
                        <td className="px-2 py-2"></td>
                        <td className="px-2 py-2"></td>
                        <td className="px-2 py-2"></td>
                        <td className="px-2 py-2"></td>
                      </tr>
                    ))}
                  </tbody>
                </table>

                {/* 2-column signatures */}
                <div className="mt-6 grid grid-cols-2 gap-8 text-center text-[0.92em]">
                  <div>
                    <div className="font-bold">CÁN BỘ CHẤM THI 1</div>
                    <div className="italic">(Ký, ghi rõ họ tên)</div>
                    <div className="mt-14" />
                  </div>
                  <div>
                    <div className="font-bold">CÁN BỘ CHẤM THI 2</div>
                    <div className="italic">(Ký, ghi rõ họ tên)</div>
                    <div className="mt-14" />
                  </div>
                </div>
              </div>
            );
          })
        )}
      </div>
    </div>
  );
}
