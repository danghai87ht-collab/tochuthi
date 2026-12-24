import { useEffect, useMemo, useState, type CSSProperties } from 'react';
import { Check, Search, Trash2, Wand2 } from 'lucide-react';
import type {
  Exam,
  ExamScheduleItem,
  ExamSite,
  ExportOptions,
  FormRecord,
  PhachSheet,
  Student,
} from '../types/exam';
import { formatDateVN } from '../utils/examAlgorithms';
import {
  ALL_SITES,
  formatScheduleSubjectLabel,
  getPlanKey,
  normalizeExam,
  normalizeSessionLabel,
  SITE_MAIN,
} from '../utils/examDefaults';
import {
  buildEmptyPhachSheet,
  getPhachStudentsForScope,
  normalizePhachConfig,
  resolvePhachGroupsWithDefaults,
  shortSessionLabel,
  type PhachExportGroup,
} from '../utils/phachExporters';
import {
  computeMergePhachStats,
  exportMergePhachDocx,
  exportMergePhachExcel,
  exportMergePhachPdf,
  formatScoreDisplay,
  getMergeDisplayRowCount,
  getMergePhachPrintFitStyles,
  scoreToVietnameseWords,
  sortStudentsForMergePhach,
  type MergePhachSortMode,
} from '../utils/mergePhachExporters';
import { ExportToolbar } from './ExportToolbar';
import { DottedLine } from './DottedLine';
import { shortSiteCode } from '../utils/exportPrimitives';

interface MergePhachPageProps {
  exam: Exam | null;
  students: Student[];
  phachSheets: PhachSheet[];
  onSavePhachSheet: (sheet: PhachSheet) => Promise<void>;
  onSavePhachSheetsBulk: (sheets: PhachSheet[]) => Promise<void>;
  onRecordForm: (
    type: FormRecord['type'],
    title: string,
    format: FormRecord['format']
  ) => Promise<void>;
}

export function MergePhachPage({
  exam,
  students,
  phachSheets,
  onSavePhachSheet,
  onSavePhachSheetsBulk,
  onRecordForm,
}: MergePhachPageProps) {
  const normalizedExam = useMemo(() => (exam ? normalizeExam(exam) : null), [exam]);
  const subjects = normalizedExam?.subjects ?? [];
  const phachConfig = useMemo(
    () => normalizePhachConfig(normalizedExam?.phachConfig),
    [normalizedExam?.phachConfig]
  );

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
    orientation: 'landscape',
    fontSize: 13,
  });

  const [sortMode, setSortMode] = useState<MergePhachSortMode>('sbd');
  const [autoConvertWords, setAutoConvertWords] = useState<boolean>(true);
  const [leaveScoresBlank, setLeaveScoresBlank] = useState<boolean>(false);
  const [searchQuery, setSearchQuery] = useState<string>('');
  const [busyFormat, setBusyFormat] = useState<'docx' | 'xlsx' | 'pdf' | null>(null);
  const [saving, setSaving] = useState(false);
  const [savedNotice, setSavedNotice] = useState('');

  // Draft sheet state for score entry
  const [activeSheetId, setActiveSheetId] = useState<string>('');
  const [draftSheet, setDraftSheet] = useState<PhachSheet | null>(null);
  const [dirty, setDirty] = useState(false);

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

  const targetStudents = useMemo(() => {
    if (!normalizedExam || !selectedSchedule) return [];
    return getPhachStudentsForScope(
      normalizedExam,
      students,
      selectedSchedule,
      selectedSite,
      scopeId
    );
  }, [normalizedExam, selectedSchedule, selectedSite, scopeId, students]);

  const scopeLabel = useMemo(() => {
    if (scopeId === 'ALL') return 'Toàn điểm thi';
    return currentPlanRooms.find((r) => r.id === scopeId)?.name || 'Phòng thi';
  }, [scopeId, currentPlanRooms]);

  const rawExportGroups: PhachExportGroup[] = useMemo(() => {
    if (!normalizedExam || !selectedSchedule) return [];

    const buildSiteGroups = (sched: ExamScheduleItem, site: ExamSite): PhachExportGroup[] => {
      const plan = normalizedExam.roomPlans?.[getPlanKey(sched.id, site)];
      if (plan && plan.rooms.length > 0) {
        return plan.rooms
          .map((room) => {
            const roomStus = getPhachStudentsForScope(
              normalizedExam,
              students,
              sched,
              site,
              room.id
            );
            return {
              scheduleId: sched.id,
              subjectName: sched.subjectName,
              subjectLabel: formatScheduleSubjectLabel(sched),
              examDate: sched.examDate,
              session: shortSessionLabel(sched.session),
              siteName: site,
              roomId: room.id,
              roomLabel: room.name,
              students: roomStus,
              sheet: buildEmptyPhachSheet(normalizedExam.id, sched.id, site, room.id, roomStus),
            };
          })
          .filter((g) => g.students.length > 0);
      }

      const siteStus = getPhachStudentsForScope(normalizedExam, students, sched, site, 'ALL');
      if (siteStus.length === 0) return [];
      return [
        {
          scheduleId: sched.id,
          subjectName: sched.subjectName,
          subjectLabel: formatScheduleSubjectLabel(sched),
          examDate: sched.examDate,
          session: shortSessionLabel(sched.session),
          siteName: site,
          roomId: 'ALL',
          roomLabel: 'Toàn điểm thi',
          students: siteStus,
          sheet: buildEmptyPhachSheet(normalizedExam.id, sched.id, site, 'ALL', siteStus),
        },
      ];
    };

    if (exportScope === 'CURRENT') {
      return [
        {
          scheduleId: selectedSchedule.id,
          subjectName: selectedSchedule.subjectName,
          subjectLabel: formatScheduleSubjectLabel(selectedSchedule),
          examDate: selectedSchedule.examDate,
          session: shortSessionLabel(selectedSchedule.session),
          siteName: selectedSite,
          roomId: scopeId,
          roomLabel: scopeLabel,
          students: targetStudents,
          sheet: buildEmptyPhachSheet(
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
      const groups: PhachExportGroup[] = [];
      for (const sched of subjects) {
        if (sched.sites.includes(selectedSite)) {
          groups.push(...buildSiteGroups(sched, selectedSite));
        }
      }
      return groups;
    }

    if (exportScope === 'ALL_SITES_SUBJECT') {
      const groups: PhachExportGroup[] = [];
      for (const site of ALL_SITES.filter((s) => selectedSchedule.sites.includes(s))) {
        groups.push(...buildSiteGroups(selectedSchedule, site));
      }
      return groups;
    }

    const allGroups: PhachExportGroup[] = [];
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

  const exportGroups = useMemo(
    () => resolvePhachGroupsWithDefaults(rawExportGroups, phachConfig, phachSheets),
    [rawExportGroups, phachConfig, phachSheets]
  );

  // Sync active editing sheet when scope changes
  useEffect(() => {
    if (exportGroups.length === 0) {
      setActiveSheetId('');
      setDraftSheet(null);
      setDirty(false);
      return;
    }
    const found = exportGroups.find((g) => g.sheet.id === activeSheetId) ?? exportGroups[0];
    setActiveSheetId(found.sheet.id);
    setDraftSheet(structuredClone(found.sheet));
    setDirty(false);
  }, [activeSheetId, exportGroups.length, selectedScheduleId, selectedSite, scopeId, exportScope]);

  const activeGroup = useMemo(() => {
    const base = exportGroups.find((g) => g.sheet.id === activeSheetId) ?? exportGroups[0] ?? null;
    if (!base) return null;
    if (draftSheet && draftSheet.id === base.sheet.id) {
      return { ...base, sheet: draftSheet };
    }
    return base;
  }, [exportGroups, activeSheetId, draftSheet]);

  // Reflect live unsaved draft changes inside preview/export groups immediately
  const liveExportGroups = useMemo(() => {
    if (!draftSheet) return exportGroups;
    return exportGroups.map((g) => (g.sheet.id === draftSheet.id ? { ...g, sheet: draftSheet } : g));
  }, [exportGroups, draftSheet]);

  const activeStats = useMemo(
    () => (activeGroup ? computeMergePhachStats(activeGroup) : null),
    [activeGroup]
  );

  const flashNotice = (text: string) => {
    setSavedNotice(text);
    setTimeout(() => {
      setSavedNotice((curr) => (curr === text ? '' : curr));
    }, 3500);
  };

  if (!normalizedExam) {
    return (
      <div className="rounded-lg border border-slate-200 bg-white p-10 text-center">
        <p className="text-base font-medium text-slate-800">Chưa chọn kỳ thi</p>
        <p className="mt-1 text-sm text-slate-500">
          Vui lòng chọn kỳ thi để lập phiếu ghép phách và nhập điểm.
        </p>
      </div>
    );
  }

  if (students.length === 0) {
    return (
      <div className="rounded-lg border border-slate-200 bg-white p-10 text-center">
        <p className="text-base font-medium text-slate-800">Chưa có thí sinh</p>
        <p className="mt-1 text-sm text-slate-500">
          Vui lòng nhập danh sách thí sinh trước khi ghép phách và nhập điểm.
        </p>
      </div>
    );
  }

  const updateStudentField = (
    studentId: string,
    field: 'score' | 'scoreWords' | 'note',
    value: string
  ) => {
    setDraftSheet((prev) => {
      if (!prev) return prev;
      const current = prev.entries[studentId] ?? {
        studentId,
        phach: '',
        note: '',
      };
      const updated = { ...current, [field]: value };
      if (field === 'score' && autoConvertWords) {
        updated.scoreWords = scoreToVietnameseWords(value);
      }
      return {
        ...prev,
        entries: {
          ...prev.entries,
          [studentId]: updated,
        },
      };
    });
    setDirty(true);
  };

  const handleAutoFillAllWords = () => {
    if (!draftSheet || !activeGroup) return;
    const nextEntries = { ...draftSheet.entries };
    let filled = 0;
    for (const stu of activeGroup.students) {
      const entry = nextEntries[stu.id] ?? { studentId: stu.id, phach: '', note: '' };
      if (entry.score && entry.score.trim()) {
        const words = scoreToVietnameseWords(entry.score);
        if (words) {
          nextEntries[stu.id] = { ...entry, scoreWords: words };
          filled += 1;
        }
      }
    }
    setDraftSheet({ ...draftSheet, entries: nextEntries });
    setDirty(true);
    flashNotice(`Đã tự động chuyển sang chữ cho ${filled} bài thi có điểm số.`);
  };

  const handleSaveScores = async () => {
    if (!draftSheet) return;
    setSaving(true);
    try {
      const saved: PhachSheet = {
        ...draftSheet,
        updatedAt: new Date().toISOString(),
      };
      await onSavePhachSheet(saved);
      setDirty(false);
      flashNotice('Đã lưu bảng ghép phách và điểm số vào máy.');
    } finally {
      setSaving(false);
    }
  };

  const handleClearScoresInScope = async () => {
    if (liveExportGroups.length === 0) return;
    setSaving(true);
    try {
      const now = new Date().toISOString();
      const cleared = liveExportGroups.map((group) => {
        const nextEntries = { ...group.sheet.entries };
        for (const stu of group.students) {
          const prev = nextEntries[stu.id] ?? { studentId: stu.id, phach: '', note: '' };
          nextEntries[stu.id] = { ...prev, score: '', scoreWords: '' };
        }
        return {
          ...group.sheet,
          entries: nextEntries,
          mergeRecordedText: '',
          updatedAt: now,
        };
      });
      await onSavePhachSheetsBulk(cleared);
      if (draftSheet) {
        const updatedDraft = cleared.find((s) => s.id === draftSheet.id);
        if (updatedDraft) setDraftSheet(structuredClone(updatedDraft));
      }
      setDirty(false);
      flashNotice(`Đã xóa điểm số đã nhập của ${cleared.length} phiếu (giữ nguyên số phách).`);
    } finally {
      setSaving(false);
    }
  };

  const handleScoreKeyDown = (
    e: React.KeyboardEvent<HTMLInputElement>,
    rowIndex: number,
    totalRows: number
  ) => {
    if (e.key === 'Enter' || e.key === 'ArrowDown') {
      e.preventDefault();
      const next = document.querySelector<HTMLInputElement>(
        `[data-merge-score-row="${Math.min(totalRows - 1, rowIndex + 1)}"]`
      );
      next?.focus();
      next?.select();
    } else if (e.key === 'ArrowUp') {
      e.preventDefault();
      const prev = document.querySelector<HTMLInputElement>(
        `[data-merge-score-row="${Math.max(0, rowIndex - 1)}"]`
      );
      prev?.focus();
      prev?.select();
    }
  };

  const exportSettings = { sortMode, leaveScoresBlank };
  const isSingleSiteScope =
    exportScope === 'CURRENT' ||
    exportScope === 'ALL_ROOMS_SITE' ||
    exportScope === 'ALL_SUBJECTS_CURRENT_SITE';
  const siteFileSuffix = isSingleSiteScope ? `_${shortSiteCode(selectedSite)}` : '';
  const recordScopeLabel = isSingleSiteScope ? ` - ${selectedSite}` : '';

  const handleExportWord = async () => {
    setBusyFormat('docx');
    try {
      await exportMergePhachDocx(
        normalizedExam,
        liveExportGroups,
        exportOptions,
        phachConfig,
        exportSettings,
        siteFileSuffix
      );
      await onRecordForm(
        'merge_phach_sheet',
        `Xuất phiếu ghép phách & nhập điểm (${liveExportGroups.length} phiếu${recordScopeLabel})`,
        'docx'
      );
    } finally {
      setBusyFormat(null);
    }
  };

  const handleExportExcel = async () => {
    setBusyFormat('xlsx');
    try {
      await exportMergePhachExcel(
        normalizedExam,
        liveExportGroups,
        exportOptions,
        phachConfig,
        exportSettings,
        siteFileSuffix
      );
      await onRecordForm(
        'merge_phach_sheet',
        `Xuất phiếu ghép phách & nhập điểm (${liveExportGroups.length} phiếu${recordScopeLabel})`,
        'xlsx'
      );
    } finally {
      setBusyFormat(null);
    }
  };

  const handleExportPdf = async () => {
    setBusyFormat('pdf');
    try {
      await exportMergePhachPdf(
        normalizedExam,
        liveExportGroups,
        exportOptions,
        phachConfig,
        exportSettings,
        siteFileSuffix
      );
      await onRecordForm(
        'merge_phach_sheet',
        `Xuất phiếu ghép phách & nhập điểm (${liveExportGroups.length} phiếu${recordScopeLabel})`,
        'pdf'
      );
    } finally {
      setBusyFormat(null);
    }
  };

  const handlePrint = async () => {
    await onRecordForm(
      'merge_phach_sheet',
      `In phiếu ghép phách & nhập điểm (${liveExportGroups.length} phiếu${recordScopeLabel})`,
      'print'
    );
    setTimeout(() => window.print(), 100);
  };

  const editorSortedStudents =
    activeGroup && draftSheet
      ? sortStudentsForMergePhach(activeGroup.students, draftSheet, sortMode)
      : [];

  const filteredEditorStudents = searchQuery.trim()
    ? editorSortedStudents.filter((stu) => {
        const q = searchQuery.trim().toLowerCase();
        const phach = (draftSheet?.entries[stu.id]?.phach || '').toLowerCase();
        return (
          stu.fullName.toLowerCase().includes(q) ||
          stu.sbd.toLowerCase().includes(q) ||
          phach.includes(q)
        );
      })
    : editorSortedStudents;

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
                  {formatScheduleSubjectLabel(sub)} — {formatDateVN(sub.examDate)} (
                  {normalizeSessionLabel(sub.session)})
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
                Toàn điểm thi (
                {selectedSchedule
                  ? getPhachStudentsForScope(
                      normalizedExam,
                      students,
                      selectedSchedule,
                      selectedSite,
                      'ALL'
                    ).length
                  : 0}{' '}
                bài)
              </option>
              {currentPlanRooms.map((r) => (
                <option key={r.id} value={r.id}>
                  {r.name} (
                  {selectedSchedule
                    ? getPhachStudentsForScope(
                        normalizedExam,
                        students,
                        selectedSchedule,
                        selectedSite,
                        r.id
                      ).length
                    : 0}{' '}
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
      </div>

      {/* Score Entry & Merge Phach Panel (no-print) */}
      {activeGroup && draftSheet && activeStats && (
        <div className="no-print rounded-lg border border-slate-200 bg-white p-4 space-y-4">
          <div className="flex flex-wrap items-center justify-between gap-3 border-b border-slate-100 pb-3">
            <div>
              <h2 className="text-sm font-semibold text-slate-900">
                Nhập điểm &amp; ghép phách từ mẫu Phiếu ghi số phách
              </h2>
              <p className="text-xs text-slate-500">
                Dữ liệu số phách lấy trực tiếp từ mục <strong>Phiếu ghi số phách</strong>. Nhấn{' '}
                <strong>Enter</strong> hoặc mũi tên xuống để chuyển nhanh dòng kế tiếp.
              </p>
            </div>
            <div className="flex flex-wrap items-center gap-2">
              {savedNotice && (
                <div className="inline-flex items-center gap-1.5 rounded-md border border-emerald-200 bg-emerald-50 px-2.5 py-1 text-xs font-medium text-emerald-800">
                  <Check className="h-3.5 w-3.5" />
                  <span>{savedNotice}</span>
                </div>
              )}
              {dirty && (
                <span className="text-xs font-medium text-amber-700">Chưa lưu thay đổi</span>
              )}
              <button
                type="button"
                disabled={saving}
                onClick={handleSaveScores}
                className="inline-flex items-center gap-1.5 rounded-md bg-blue-900 px-3.5 py-2 text-xs font-medium text-white hover:bg-blue-950 disabled:opacity-50"
              >
                <Check className="h-3.5 w-3.5" />
                {saving ? 'Đang lưu...' : 'Lưu điểm & ghép phách'}
              </button>
            </div>
          </div>

          {/* Quick Sheet Switcher & Stats */}
          <div className="flex flex-wrap items-center justify-between gap-3">
            <div className="flex flex-wrap items-center gap-2.5">
              {exportGroups.length > 1 && (
                <select
                  value={activeSheetId}
                  onChange={(e) => setActiveSheetId(e.target.value)}
                  className="rounded-md border border-slate-300 bg-white px-2.5 py-1.5 text-xs font-medium"
                >
                  {exportGroups.map((g) => (
                    <option key={g.sheet.id} value={g.sheet.id}>
                      {g.subjectLabel} — {g.roomLabel} ({g.students.length} bài)
                    </option>
                  ))}
                </select>
              )}

              <div className="relative">
                <Search className="pointer-events-none absolute left-2.5 top-1/2 h-3.5 w-3.5 -translate-y-1/2 text-slate-400" />
                <input
                  type="text"
                  value={searchQuery}
                  onChange={(e) => setSearchQuery(e.target.value)}
                  placeholder="Tìm nhanh SBD, số phách, tên..."
                  className="w-56 rounded-md border border-slate-300 py-1.5 pl-8 pr-2.5 text-xs focus:border-blue-800 focus:outline-none"
                />
              </div>

              <select
                value={sortMode}
                onChange={(e) => setSortMode(e.target.value as MergePhachSortMode)}
                className="rounded-md border border-slate-300 bg-white px-2.5 py-1.5 text-xs"
              >
                <option value="sbd">Sắp xếp theo SBD</option>
                <option value="phach">Sắp xếp theo Số phách</option>
              </select>
            </div>

            <div className="flex flex-wrap items-center gap-3 text-xs text-slate-600">
              <span>
                Đã vào điểm:{' '}
                <strong className="font-mono-num text-emerald-700">
                  {activeStats.gradedCount}/{activeStats.total}
                </strong>
              </span>
              <span>
                Điểm TB:{' '}
                <strong className="font-mono-num text-slate-900">{activeStats.avgScore}</strong>
              </span>
              <span>
                Cao / Thấp:{' '}
                <strong className="font-mono-num text-slate-900">
                  {activeStats.maxScore} / {activeStats.minScore}
                </strong>
              </span>
            </div>
          </div>

          {/* Options row */}
          <div className="flex flex-wrap items-center justify-between gap-3 border-t border-slate-100 pt-3 text-xs text-slate-700">
            <div className="flex flex-wrap items-center gap-4">
              <label className="inline-flex cursor-pointer items-center gap-2">
                <input
                  type="checkbox"
                  checked={autoConvertWords}
                  onChange={(e) => setAutoConvertWords(e.target.checked)}
                  className="h-3.5 w-3.5 rounded text-blue-900"
                />
                <span>Tự động đọc điểm bằng chữ</span>
              </label>
              <label className="inline-flex cursor-pointer items-center gap-2">
                <input
                  type="checkbox"
                  checked={leaveScoresBlank}
                  onChange={(e) => setLeaveScoresBlank(e.target.checked)}
                  className="h-3.5 w-3.5 rounded text-blue-900"
                />
                <span>Để trống cột điểm khi in / xuất</span>
              </label>
            </div>

            <div className="flex flex-wrap items-center gap-2">
              <button
                type="button"
                onClick={handleAutoFillAllWords}
                className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-2.5 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50"
              >
                <Wand2 className="h-3.5 w-3.5 text-blue-900" />
                Điền lại toàn bộ điểm bằng chữ
              </button>
              <button
                type="button"
                disabled={saving}
                onClick={handleClearScoresInScope}
                className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-2.5 py-1.5 text-xs font-medium text-slate-600 hover:border-red-200 hover:bg-red-50 hover:text-red-700 disabled:opacity-50"
              >
                <Trash2 className="h-3.5 w-3.5" />
                Xóa điểm đã nhập
              </button>
            </div>
          </div>

          {/* Interactive Score Entry Table */}
          <div className="max-h-96 overflow-y-auto rounded-md border border-slate-200">
            <table className="w-full text-xs">
              <thead className="sticky top-0 z-10 border-b border-slate-200 bg-slate-50 text-slate-700">
                <tr>
                  <th className="w-11 px-2 py-2 text-center">STT</th>
                  <th className="w-24 px-2 py-2 text-center">SBD</th>
                  <th className="px-2 py-2 text-left">Họ và tên thí sinh</th>
                  <th className="w-24 px-2 py-2 text-center">Số phách</th>
                  <th className="w-24 px-2 py-2 text-center">Điểm bằng số</th>
                  <th className="w-56 px-2 py-2 text-left">Điểm bằng chữ</th>
                  <th className="w-40 px-2 py-2 text-left">Ghi chú</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100">
                {filteredEditorStudents.length === 0 ? (
                  <tr>
                    <td colSpan={7} className="px-4 py-6 text-center text-slate-500">
                      Không tìm thấy thí sinh hoặc số phách phù hợp.
                    </td>
                  </tr>
                ) : (
                  filteredEditorStudents.map((stu, idx) => {
                    const entry = draftSheet.entries[stu.id] ?? {
                      studentId: stu.id,
                      phach: '',
                      score: '',
                      scoreWords: '',
                      note: '',
                    };
                    return (
                      <tr key={stu.id} className="hover:bg-slate-50/80">
                        <td className="px-2 py-1.5 text-center font-mono-num text-slate-600">
                          {idx + 1}
                        </td>
                        <td className="px-2 py-1.5 text-center font-mono-num">{stu.sbd}</td>
                        <td className="px-2 py-1.5 font-medium text-slate-900">{stu.fullName}</td>
                        <td className="px-2 py-1.5 text-center font-mono-num font-semibold text-blue-900">
                          {entry.phach || '—'}
                        </td>
                        <td className="px-2 py-1.5">
                          <input
                            type="text"
                            inputMode="decimal"
                            data-merge-score-row={idx}
                            value={entry.score ?? ''}
                            onChange={(e) => updateStudentField(stu.id, 'score', e.target.value)}
                            onKeyDown={(e) =>
                              handleScoreKeyDown(e, idx, filteredEditorStudents.length)
                            }
                            placeholder="VD: 8,5"
                            className="w-full rounded border border-slate-300 px-2 py-1 text-center font-mono-num font-semibold focus:border-blue-800 focus:outline-none"
                          />
                        </td>
                        <td className="px-2 py-1.5">
                          <input
                            type="text"
                            value={entry.scoreWords ?? ''}
                            onChange={(e) =>
                              updateStudentField(stu.id, 'scoreWords', e.target.value)
                            }
                            placeholder="Tự động điền khi nhập điểm số"
                            className="w-full rounded border border-slate-300 px-2 py-1 focus:border-blue-800 focus:outline-none"
                          />
                        </td>
                        <td className="px-2 py-1.5">
                          <input
                            type="text"
                            value={entry.note ?? ''}
                            onChange={(e) => updateStudentField(stu.id, 'note', e.target.value)}
                            className="w-full rounded border border-slate-300 px-2 py-1 focus:border-blue-800 focus:outline-none"
                          />
                        </td>
                      </tr>
                    );
                  })
                )}
              </tbody>
            </table>
          </div>

          {/* Optional footer text fields */}
          <div className="grid grid-cols-1 gap-3 border-t border-slate-100 pt-3 sm:grid-cols-3">
            <div>
              <label className="block text-xs font-medium text-slate-600">
                Tổng số bài đã ghép phách, vào điểm
              </label>
              <input
                type="text"
                value={draftSheet.mergeRecordedText ?? ''}
                onChange={(e) => {
                  setDraftSheet((prev) =>
                    prev ? { ...prev, mergeRecordedText: e.target.value } : prev
                  );
                  setDirty(true);
                }}
                placeholder="Tự tính nếu để trống"
                className="mt-1 w-full rounded-md border border-slate-300 px-2.5 py-1.5 text-xs"
              />
            </div>
            <div>
              <label className="block text-xs font-medium text-slate-600">
                Số bài vắng / bất thường (nếu có)
              </label>
              <input
                type="text"
                value={draftSheet.mergeAbnormalText ?? ''}
                onChange={(e) => {
                  setDraftSheet((prev) =>
                    prev ? { ...prev, mergeAbnormalText: e.target.value } : prev
                  );
                  setDirty(true);
                }}
                placeholder="Để trống = dấu chấm"
                className="mt-1 w-full rounded-md border border-slate-300 px-2.5 py-1.5 text-xs"
              />
            </div>
            <div>
              <label className="block text-xs font-medium text-slate-600">Ghi chú cuối phiếu</label>
              <input
                type="text"
                value={draftSheet.mergeNotes ?? ''}
                onChange={(e) => {
                  setDraftSheet((prev) =>
                    prev ? { ...prev, mergeNotes: e.target.value } : prev
                  );
                  setDirty(true);
                }}
                placeholder="Để trống = dấu chấm"
                className="mt-1 w-full rounded-md border border-slate-300 px-2.5 py-1.5 text-xs"
              />
            </div>
          </div>
        </div>
      )}

      {/* Export Toolbar */}
      <ExportToolbar
        options={exportOptions}
        onChangeOptions={setExportOptions}
        onExportWord={handleExportWord}
        onExportExcel={handleExportExcel}
        onExportPdf={handleExportPdf}
        onPrint={handlePrint}
        disabled={liveExportGroups.length === 0}
        busyFormat={busyFormat}
      />

      {/* Printable A4 Preview */}
      <style media="print">
        {`@page { size: A4 ${exportOptions.orientation}; margin: 20mm 15mm 20mm 20mm; }`}
      </style>
      <div className="print-only-area space-y-6">
        {liveExportGroups.length === 0 ? (
          <div className="rounded-lg border border-slate-200 bg-white p-10 text-center">
            <p className="text-sm font-medium text-slate-700">
              Chưa có thí sinh thuộc phạm vi đã chọn để hiển thị phiếu ghép phách và nhập điểm
            </p>
          </div>
        ) : (
          liveExportGroups.map((group, idx) => {
            const sorted = sortStudentsForMergePhach(group.students, group.sheet, sortMode);
            const totalRows = getMergeDisplayRowCount(sorted.length, phachConfig);
            const gradedCount = leaveScoresBlank
              ? 0
              : sorted.filter((s) => {
                  const e = group.sheet.entries[s.id];
                  return Boolean(e?.score?.trim() || e?.scoreWords?.trim());
                }).length;
            const recordedDisplay =
              group.sheet.mergeRecordedText?.trim() ||
              (!leaveScoresBlank && gradedCount > 0 ? String(gradedCount) : '');
            const totalReceivedDisplay =
              group.sheet.totalReceivedText?.trim() || String(sorted.length);
            const abnormalDisplay =
              group.sheet.mergeAbnormalText?.trim() || group.sheet.abnormalCountText?.trim() || '';
            const noteDisplay =
              group.sheet.mergeNotes?.trim() || group.sheet.notes?.trim() || '';

            return (
              <div
                key={`${group.sheet.id}_merge_${idx}`}
                className="print-page-break doc-preview-sheet mx-auto rounded-lg border border-slate-300 bg-white shadow-xs"
                style={{
                  maxWidth: exportOptions.orientation === 'landscape' ? '297mm' : '210mm',
                  padding: '20mm 15mm 20mm 20mm',
                  fontSize: `${exportOptions.fontSize}pt`,
                  ...(getMergePhachPrintFitStyles(
                    totalRows,
                    exportOptions.orientation,
                    exportOptions.fontSize
                  ) as CSSProperties),
                }}
              >
                {/* 2-column formal header matching Phiếu ghi số phách */}
                <div className="grid grid-cols-12 gap-4 items-start text-[0.9em]">
                  <div className="col-span-5 text-center leading-snug">
                    <div>UBND XÃ BA VÌ</div>
                    <div className="font-bold">TRƯỜNG TH&amp;THCS BA VÌ</div>
                    <div className="font-bold">BAN LÀM PHÁCH</div>
                  </div>
                  <div className="col-span-7 text-center font-bold leading-snug">
                    <div>CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM</div>
                    <div>Độc lập – Tự do – Hạnh phúc</div>
                  </div>
                </div>

                {/* Title */}
                <div className="mt-4 text-center leading-snug">
                  <div className="text-[1.15em] font-bold uppercase tracking-wide">
                    PHIẾU GHÉP PHÁCH VÀ NHẬP ĐIỂM
                  </div>
                  <div className="text-[0.88em] italic">
                    (Dùng cho Ban làm phách và Hội đồng thi)
                  </div>
                </div>

                {/* Metadata lines */}
                <div className="mt-3 space-y-1 text-[0.9em] leading-relaxed">
                  <DottedLine label="Kỳ thi: " value={normalizedExam.name} />
                  <div className="grid grid-cols-12 gap-4">
                    <div className="col-span-6">
                      <DottedLine label="Môn thi: " value={group.subjectLabel} />
                    </div>
                    <div className="col-span-6">
                      <DottedLine
                        label="Ngày thi: "
                        value={
                          group.examDate
                            ? formatDateVN(group.examDate)
                            : '........../........./...........'
                        }
                      />
                    </div>
                  </div>
                  <div className="grid grid-cols-12 gap-4">
                    <div className="col-span-6">
                      <DottedLine label="Buổi thi: " value={group.session} />
                    </div>
                    <div className="col-span-6">
                      <DottedLine label="Phòng thi: " value={group.roomLabel} />
                    </div>
                  </div>
                  <DottedLine label="Tổng số bài thi: " value={`${totalReceivedDisplay} bài.`} />
                </div>

                {/* 7-column merge + score table */}
                <table className="mt-3 w-full text-[0.85em]">
                  <thead>
                    <tr className="bg-white text-center font-bold">
                      <th rowSpan={2} className="w-[6%] px-1 py-1.5">
                        STT
                      </th>
                      <th rowSpan={2} className="w-[13%] px-1.5 py-1.5">
                        SỐ BÁO DANH
                      </th>
                      <th rowSpan={2} className="w-[27%] px-2 py-1.5">
                        HỌ VÀ TÊN THÍ SINH
                      </th>
                      <th rowSpan={2} className="w-[11%] px-1.5 py-1.5">
                        SỐ PHÁCH
                      </th>
                      <th colSpan={2} className="px-1.5 py-1">
                        ĐIỂM THI
                      </th>
                      <th rowSpan={2} className="w-[12%] px-1.5 py-1.5">
                        GHI CHÚ
                      </th>
                    </tr>
                    <tr className="bg-white text-center font-bold">
                      <th className="w-[10%] px-1.5 py-1">Bằng số</th>
                      <th className="w-[21%] px-2 py-1">Bằng chữ</th>
                    </tr>
                  </thead>
                  <tbody>
                    {Array.from({ length: totalRows }, (_, rIdx) => {
                      const stu = sorted[rIdx];
                      const entry = stu ? group.sheet.entries[stu.id] : undefined;
                      const wordsText = leaveScoresBlank
                        ? ''
                        : entry?.scoreWords?.trim() || scoreToVietnameseWords(entry?.score);
                      return (
                        <tr key={stu ? stu.id : `empty_${rIdx}`}>
                          <td className="px-1 py-1.5 text-center tabular-nums">{rIdx + 1}</td>
                          <td className="px-1.5 py-1.5 text-center tabular-nums">
                            {stu?.sbd || ''}
                          </td>
                          <td className="px-2 py-1.5 text-left">{stu?.fullName || ''}</td>
                          <td className="px-1.5 py-1.5 text-center font-bold tabular-nums">
                            {phachConfig.leaveBlank ? '' : entry?.phach || ''}
                          </td>
                          <td className="px-1.5 py-1.5 text-center font-bold tabular-nums">
                            {leaveScoresBlank ? '' : formatScoreDisplay(entry?.score)}
                          </td>
                          <td className="px-2 py-1.5 text-left">{wordsText}</td>
                          <td className="px-1.5 py-1.5 text-left">{entry?.note || ''}</td>
                        </tr>
                      );
                    })}
                  </tbody>
                </table>

                {/* Footer summary lines */}
                <div className="mt-2.5 space-y-1 text-[0.88em] leading-relaxed">
                  {recordedDisplay ? (
                    <div>
                      <span>Tổng số bài đã ghép phách, vào điểm: </span>
                      <span>{recordedDisplay} bài.</span>
                    </div>
                  ) : (
                    <div className="w-1/2">
                      <DottedLine
                        label="Tổng số bài đã ghép phách, vào điểm: "
                        suffix=" bài."
                      />
                    </div>
                  )}
                  <DottedLine
                    label="Số bài vắng / bất thường (nếu có): "
                    value={abnormalDisplay}
                  />
                  <DottedLine label="Ghi chú: " value={noteDisplay} />
                </div>

                {/* 3-column signature block */}
                <div className="mt-5 grid grid-cols-3 gap-4 text-center text-[0.86em]">
                  <div>
                    <div className="font-bold">NGƯỜI GHÉP PHÁCH, NHẬP ĐIỂM</div>
                    <div className="italic">(Ký, ghi rõ họ tên)</div>
                    <div className="mt-14" />
                  </div>
                  <div>
                    <div className="font-bold">NGƯỜI KIỂM TRA, ĐỐI CHIẾU</div>
                    <div className="italic">(Ký, ghi rõ họ tên)</div>
                    <div className="mt-14" />
                  </div>
                  <div>
                    <div className="font-bold">TRƯỞNG BAN LÀM PHÁCH</div>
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
