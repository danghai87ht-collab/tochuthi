import { useEffect, useMemo, useState, type CSSProperties } from 'react';
import type {
  Exam,
  ExamRoom,
  ExamScheduleItem,
  ExamSite,
  ExportOptions,
  FormRecord,
  Student,
  SubmissionSheet,
  SubmissionSheetEntry,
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
  exportSubmissionSheetsDocx,
  exportSubmissionSheetsExcel,
  exportSubmissionSheetsPdf,
  getPrintFitStyles,
  type SubmissionExportGroup,
} from '../utils/exporters';
import { ExportToolbar } from './ExportToolbar';
import { DottedLine, DottedSegments } from './DottedLine';
import { shortSiteCode } from '../utils/exportPrimitives';

interface SubmissionSheetPageProps {
  exam: Exam | null;
  students: Student[];
  submissionSheets?: SubmissionSheet[];
  onSaveSubmissionSheet?: (sheet: SubmissionSheet) => Promise<void>;
  onRecordForm: (
    type: FormRecord['type'],
    title: string,
    format: FormRecord['format']
  ) => Promise<void>;
}

function getSheetId(examId: string, scheduleId: string, site: ExamSite, roomId: string): string {
  return `${examId}__${scheduleId}__${site}__${roomId}`;
}

function buildEmptySheet(
  exam: Exam,
  schedule: ExamScheduleItem,
  site: ExamSite,
  room: ExamRoom,
  studentsInRoom: Student[]
): SubmissionSheet {
  const entries: Record<string, SubmissionSheetEntry> = {};
  for (const s of studentsInRoom) {
    entries[s.id] = {
      studentId: s.id,
      absent: false,
      paperCount: 0,
      signed: false,
    };
  }
  return {
    id: getSheetId(exam.id, schedule.id, site, room.id),
    examId: exam.id,
    scheduleId: schedule.id,
    site,
    roomId: room.id,
    proctor1: '',
    proctor2: '',
    receiver: '',
    notes: '',
    entries,
    updatedAt: new Date().toISOString(),
  };
}

export function SubmissionSheetPage({
  exam,
  students,
  onRecordForm,
}: SubmissionSheetPageProps) {
  const normalizedExam = useMemo(() => (exam ? normalizeExam(exam) : null), [exam]);
  const subjects = normalizedExam?.subjects ?? [];

  const [selectedScheduleId, setSelectedScheduleId] = useState<string>('');
  const [selectedSite, setSelectedSite] = useState<ExamSite>(SITE_MAIN);
  const [selectedRoomId, setSelectedRoomId] = useState<string>('');
  const [exportScope, setExportScope] = useState<
    | 'CURRENT_ROOM'
    | 'CURRENT_SITE'
    | 'ALL_SUBJECTS_CURRENT_SITE'
    | 'CURRENT_SUBJECT_ALL_SITES'
    | 'WHOLE_EXAM'
  >('CURRENT_SITE');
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
  }, [selectedSchedule?.id]);

  const currentPlan = useMemo(() => {
    if (!normalizedExam || !selectedSchedule) return undefined;
    return normalizedExam.roomPlans?.[getPlanKey(selectedSchedule.id, selectedSite)];
  }, [normalizedExam, selectedSchedule, selectedSite]);

  const currentPlanRooms = currentPlan?.rooms ?? [];

  useEffect(() => {
    if (currentPlanRooms.length > 0) {
      if (!selectedRoomId || !currentPlanRooms.some((r) => r.id === selectedRoomId)) {
        setSelectedRoomId(currentPlanRooms[0].id);
      }
    } else {
      setSelectedRoomId('');
    }
  }, [normalizedExam?.id, selectedSchedule?.id, selectedSite, currentPlanRooms.length]);

  const currentRoom = useMemo(
    () => currentPlanRooms.find((r) => r.id === selectedRoomId) ?? null,
    [currentPlanRooms, selectedRoomId]
  );

  const getStudentsInPlanRoom = (
    schedule: ExamScheduleItem,
    site: ExamSite,
    roomId: string
  ): Student[] => {
    if (!normalizedExam) return [];
    const plan = normalizedExam.roomPlans?.[getPlanKey(schedule.id, site)];
    const eligible = getStudentsForScheduleAndSite(students, schedule, site, true);
    const sitePool = eligible.length > 0 ? eligible : students.filter((s) => s.site === site);
    const hasExplicitAssignments =
      plan?.assignments && Object.keys(plan.assignments).length > 0;
    return sortStudentsBySbd(
      sitePool.filter((s) => {
        const assignedId = hasExplicitAssignments ? plan!.assignments[s.id] : s.roomId;
        return assignedId === roomId;
      })
    );
  };

  const exportGroups: SubmissionExportGroup[] = useMemo(() => {
    if (!normalizedExam || !selectedSchedule) return [];

    const buildGroupsForScheduleSite = (
      sched: ExamScheduleItem,
      site: ExamSite,
      onlyRoom?: ExamRoom | null
    ): SubmissionExportGroup[] => {
      const plan = normalizedExam.roomPlans?.[getPlanKey(sched.id, site)];
      if (!plan || plan.rooms.length === 0) return [];
      const targetRooms = onlyRoom ? [onlyRoom] : plan.rooms;

      return targetRooms
        .map((room) => {
          const roomStus = getStudentsInPlanRoom(sched, site, room.id);
          const sheet = buildEmptySheet(normalizedExam, sched, site, room, roomStus);
          return {
            subjectName: sched.subjectName,
            examDate: sched.examDate,
            session: normalizeSessionLabel(sched.session),
            durationMinutes: sched.durationMinutes,
            siteName: site,
            room,
            students: roomStus,
            sheet,
          };
        })
        .filter((g) => g.students.length > 0);
    };

    if (exportScope === 'CURRENT_ROOM') {
      return currentRoom
        ? buildGroupsForScheduleSite(selectedSchedule, selectedSite, currentRoom)
        : [];
    }

    if (exportScope === 'CURRENT_SITE') {
      return buildGroupsForScheduleSite(selectedSchedule, selectedSite);
    }

    if (exportScope === 'ALL_SUBJECTS_CURRENT_SITE') {
      const groups: SubmissionExportGroup[] = [];
      for (const sched of subjects) {
        if (sched.sites.includes(selectedSite)) {
          groups.push(...buildGroupsForScheduleSite(sched, selectedSite));
        }
      }
      return groups;
    }

    if (exportScope === 'CURRENT_SUBJECT_ALL_SITES') {
      const groups: SubmissionExportGroup[] = [];
      for (const site of ALL_SITES.filter((s) => selectedSchedule.sites.includes(s))) {
        groups.push(...buildGroupsForScheduleSite(selectedSchedule, site));
      }
      return groups;
    }

    // WHOLE_EXAM
    const allGroups: SubmissionExportGroup[] = [];
    for (const sched of subjects) {
      for (const site of ALL_SITES.filter((s) => sched.sites.includes(s))) {
        allGroups.push(...buildGroupsForScheduleSite(sched, site));
      }
    }
    return allGroups;
  }, [normalizedExam, selectedSchedule, selectedSite, currentRoom, exportScope, subjects, students]);

  if (!normalizedExam) {
    return (
      <div className="rounded-lg border border-slate-200 bg-white p-10 text-center">
        <p className="text-base font-medium text-slate-800">Chưa chọn kỳ thi</p>
        <p className="mt-1 text-sm text-slate-500">Vui lòng chọn kỳ thi để lập phiếu thu bài.</p>
      </div>
    );
  }

  const isSingleSiteScope =
    exportScope === 'CURRENT_ROOM' ||
    exportScope === 'CURRENT_SITE' ||
    exportScope === 'ALL_SUBJECTS_CURRENT_SITE';
  const siteFileSuffix = isSingleSiteScope ? `_${shortSiteCode(selectedSite)}` : '';
  const recordScopeLabel = isSingleSiteScope ? ` - ${selectedSite}` : '';

  const handleExportWord = async () => {
    setBusyFormat('docx');
    try {
      await exportSubmissionSheetsDocx(
        normalizedExam,
        exportGroups,
        exportOptions,
        siteFileSuffix
      );
      await onRecordForm(
        'submission_sheet',
        `Xuất phiếu thu bài (${exportGroups.length} phòng${recordScopeLabel})`,
        'docx'
      );
    } finally {
      setBusyFormat(null);
    }
  };

  const handleExportExcel = async () => {
    setBusyFormat('xlsx');
    try {
      await exportSubmissionSheetsExcel(
        normalizedExam,
        exportGroups,
        exportOptions,
        siteFileSuffix
      );
      await onRecordForm(
        'submission_sheet',
        `Xuất phiếu thu bài (${exportGroups.length} phòng${recordScopeLabel})`,
        'xlsx'
      );
    } finally {
      setBusyFormat(null);
    }
  };

  const handleExportPdf = async () => {
    setBusyFormat('pdf');
    try {
      await exportSubmissionSheetsPdf(
        normalizedExam,
        exportGroups,
        exportOptions,
        siteFileSuffix
      );
      await onRecordForm(
        'submission_sheet',
        `Xuất phiếu thu bài (${exportGroups.length} phòng${recordScopeLabel})`,
        'pdf'
      );
    } finally {
      setBusyFormat(null);
    }
  };

  const handlePrint = async () => {
    await onRecordForm(
      'submission_sheet',
      `In phiếu thu bài (${exportGroups.length} phòng${recordScopeLabel})`,
      'print'
    );
    setTimeout(() => window.print(), 100);
  };

  return (
    <div className="space-y-5">
      {/* Subject, Site, Room Selector */}
      <div className="no-print rounded-lg border border-slate-200 bg-white p-4">
        <div className="grid grid-cols-1 gap-3 sm:grid-cols-2 lg:grid-cols-4">
          <div>
            <label className="block text-xs font-medium text-slate-600">Môn thi &amp; Buổi thi</label>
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
            <label className="block text-xs font-medium text-slate-600">Phòng thi</label>
            <select
              value={selectedRoomId}
              onChange={(e) => setSelectedRoomId(e.target.value)}
              disabled={currentPlanRooms.length === 0}
              className="mt-1 w-full rounded-md border border-slate-300 bg-white px-3 py-1.5 text-xs font-medium disabled:bg-slate-100 focus:border-blue-800 focus:outline-none"
            >
              {currentPlanRooms.length === 0 ? (
                <option value="">Chưa chia phòng tại điểm này</option>
              ) : (
                currentPlanRooms.map((r) => (
                  <option key={r.id} value={r.id}>
                    {r.name} (
                    {selectedSchedule ? getStudentsInPlanRoom(selectedSchedule, selectedSite, r.id).length : 0}{' '}
                    TS)
                  </option>
                ))
              )}
            </select>
          </div>

          <div>
            <label className="block text-xs font-medium text-slate-600">Phạm vi xuất file / in</label>
            <select
              value={exportScope}
              onChange={(e) =>
                setExportScope(
                  e.target.value as
                    | 'CURRENT_ROOM'
                    | 'CURRENT_SITE'
                    | 'ALL_SUBJECTS_CURRENT_SITE'
                    | 'CURRENT_SUBJECT_ALL_SITES'
                    | 'WHOLE_EXAM'
                )
              }
              className="mt-1 w-full rounded-md border border-slate-300 bg-white px-3 py-1.5 text-xs font-medium focus:border-blue-800 focus:outline-none"
            >
              <option value="CURRENT_ROOM">Chỉ phòng đang chọn</option>
              <option value="CURRENT_SITE">
                Tất cả phòng của {selectedSite} (môn này)
              </option>
              <option value="ALL_SUBJECTS_CURRENT_SITE">
                Tất cả môn thi tại {selectedSite}
              </option>
              <option value="CURRENT_SUBJECT_ALL_SITES">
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
            thu bài theo mẫu chuẩn (hệ thống tự điền đầy đủ phần đầu mục và cột{' '}
            <strong>Số báo danh</strong>, <strong>Họ và tên học sinh</strong>,{' '}
            <strong>Ngày, tháng, năm sinh</strong>; các phần còn lại để trống).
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
              Chưa có phòng thi để hiển thị phiếu thu bài
            </p>
            <p className="mt-1 text-xs text-slate-500">
              Vui lòng sang mục &ldquo;Chia phòng thi&rdquo;, chọn môn và điểm thi tương ứng để chia
              phòng trước.
            </p>
          </div>
        ) : (
          exportGroups.map((group, gIdx) => {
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
                key={`${group.subjectName}_${group.siteName}_${group.room.id}_${gIdx}`}
                className="print-page-break doc-preview-sheet mx-auto rounded-lg border border-slate-300 bg-white shadow-xs"
                style={{
                  maxWidth: exportOptions.orientation === 'landscape' ? '297mm' : '210mm',
                  padding: '20mm 15mm 20mm 20mm',
                  fontSize: `${exportOptions.fontSize}pt`,
                  ...(getPrintFitStyles(
                    sorted.length,
                    exportOptions.orientation,
                    exportOptions.fontSize,
                    'submission'
                  ) as CSSProperties),
                }}
              >
                {/* 2-column formal header (no borders) */}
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
                  PHIẾU THU BÀI
                </div>

                {/* Metadata lines */}
                <div className="mt-3 space-y-1 text-[0.95em] leading-relaxed">
                  <div className="grid grid-cols-12 gap-4">
                    <div className="col-span-8">
                      <DottedLine label="Điểm thi: " value={group.siteName} />
                    </div>
                    <div className="col-span-4">
                      <DottedLine label="Phòng thi: " value={group.room.name} />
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

                {/* 7-column student table */}
                <table className="mt-3 w-full text-[0.92em]">
                  <thead>
                    <tr className="bg-white text-center font-bold">
                      <th className="w-11 px-1.5 py-2">STT</th>
                      <th className="w-24 px-1.5 py-2">Số báo danh</th>
                      <th className="px-2.5 py-2">Họ và tên học sinh</th>
                      <th className="w-28 px-1.5 py-2">Ngày, tháng, năm sinh</th>
                      <th className="w-24 px-1.5 py-2">Số tờ/ Mã đề</th>
                      <th className="w-28 px-1.5 py-2">Ký nộp bài</th>
                      <th className="w-24 px-1.5 py-2">Ghi chú</th>
                    </tr>
                  </thead>
                  <tbody>
                    {sorted.map((stu, idx) => (
                      <tr key={stu.id}>
                        <td className="px-1.5 py-1.5 text-center">{idx + 1}</td>
                        <td className="px-1.5 py-1.5 text-center">{stu.sbd || ''}</td>
                        <td className="px-2.5 py-1.5 text-left">{stu.fullName}</td>
                        <td className="px-1.5 py-1.5 text-center">{formatDateVN(stu.dob)}</td>
                        <td className="px-1.5 py-1.5"></td>
                        <td className="px-1.5 py-1.5"></td>
                        <td className="px-1.5 py-1.5"></td>
                      </tr>
                    ))}
                  </tbody>
                </table>

                {/* Summary blank lines */}
                <div className="mt-4 space-y-1 text-[0.95em] leading-relaxed">
                  <DottedSegments
                    segments={[
                      { label: 'Tổng số học sinh trong danh sách: ', stopFraction: 0.48 },
                      { label: 'Có mặt: ', stopFraction: 0.74 },
                      { label: 'Vắng mặt: ' },
                    ]}
                  />
                  <DottedSegments
                    segments={[
                      { label: 'Tổng số bài thu: ', suffix: ' bài', stopFraction: 0.46 },
                      { label: 'Tổng số tờ giấy làm bài: ', suffix: ' tờ' },
                    ]}
                  />
                  <DottedLine label="Tình trạng bài thu / các trường hợp đặc biệt: " />
                  <DottedLine />
                </div>

                {/* 2-column signatures */}
                <div className="mt-6 grid grid-cols-2 gap-8 text-center text-[0.92em]">
                  <div>
                    <div className="font-bold">CÁN BỘ COI THI 1</div>
                    <div className="italic">(Ký, ghi rõ họ tên)</div>
                    <div className="mt-14" />
                  </div>
                  <div>
                    <div className="font-bold">CÁN BỘ COI THI 2</div>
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
