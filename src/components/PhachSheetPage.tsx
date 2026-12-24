import { useEffect, useMemo, useState, type CSSProperties } from 'react';
import { Check, Edit3, RefreshCw, Shuffle, Trash2 } from 'lucide-react';
import type {
  Exam,
  ExamScheduleItem,
  ExamSite,
  ExportOptions,
  FormRecord,
  PhachConfig,
  PhachMode,
  PhachNumberingScope,
  PhachSheet,
  Student,
} from '../types/exam';
import { formatDateVN, sortStudentsBySbd } from '../utils/examAlgorithms';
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
  DEFAULT_PHACH_CONFIG,
  exportPhachSheetsDocx,
  exportPhachSheetsExcel,
  exportPhachSheetsPdf,
  formatPhachCode,
  generatePhachSheetsForGroups,
  getDisplayRowCountForPhach,
  getPhachPrintFitStyles,
  getPhachStudentsForScope,
  normalizePhachConfig,
  resolvePhachGroupsWithDefaults,
  shortSessionLabel,
  type PhachExportGroup,
} from '../utils/phachExporters';
import { ExportToolbar } from './ExportToolbar';
import { DottedLine } from './DottedLine';
import { shortSiteCode } from '../utils/exportPrimitives';

interface PhachSheetPageProps {
  exam: Exam | null;
  students: Student[];
  phachSheets: PhachSheet[];
  onSaveExam: (exam: Exam) => Promise<void>;
  onSavePhachSheet: (sheet: PhachSheet) => Promise<void>;
  onSavePhachSheetsBulk: (sheets: PhachSheet[]) => Promise<void>;
  onRecordForm: (
    type: FormRecord['type'],
    title: string,
    format: FormRecord['format']
  ) => Promise<void>;
}

export function PhachSheetPage({
  exam,
  students,
  phachSheets,
  onSaveExam,
  onSavePhachSheet,
  onSavePhachSheetsBulk,
  onRecordForm,
}: PhachSheetPageProps) {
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
  const [config, setConfig] = useState<PhachConfig>(DEFAULT_PHACH_CONFIG);
  const [busyFormat, setBusyFormat] = useState<'docx' | 'xlsx' | 'pdf' | null>(null);
  const [isGenerating, setIsGenerating] = useState(false);
  const [savedNotice, setSavedNotice] = useState<string>('');
  const [editOpen, setEditOpen] = useState(false);

  // Local draft for editing a single group's entries/meta
  const [editGroupKey, setEditGroupKey] = useState<string>('');
  const [draftSheet, setDraftSheet] = useState<PhachSheet | null>(null);

  useEffect(() => {
    if (!normalizedExam) return;
    setConfig(normalizePhachConfig(normalizedExam.phachConfig));
  }, [normalizedExam?.id, normalizedExam?.phachConfig]);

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
    return getPhachStudentsForScope(normalizedExam, students, selectedSchedule, selectedSite, scopeId);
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
            const roomStus = getPhachStudentsForScope(normalizedExam, students, sched, site, room.id);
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
    () => resolvePhachGroupsWithDefaults(rawExportGroups, config, phachSheets),
    [rawExportGroups, config, phachSheets]
  );

  // Keep edit draft synced when opening editor or switching target group
  useEffect(() => {
    if (!editOpen || exportGroups.length === 0) {
      setDraftSheet(null);
      return;
    }
    const found = exportGroups.find((g) => g.sheet.id === editGroupKey) ?? exportGroups[0];
    if (found.sheet.id !== editGroupKey) {
      setEditGroupKey(found.sheet.id);
    }
    setDraftSheet(structuredClone(found.sheet));
  }, [editOpen, editGroupKey, exportGroups.length]);

  const activeEditGroup = useMemo(
    () => exportGroups.find((g) => g.sheet.id === editGroupKey) ?? exportGroups[0] ?? null,
    [exportGroups, editGroupKey]
  );

  const sampleCodes = useMemo(() => {
    return [0, 1, 2].map((i) =>
      formatPhachCode(config.startNumber + i * config.step, config)
    );
  }, [config]);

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
        <p className="mt-1 text-sm text-slate-500">Vui lòng chọn kỳ thi để lập phiếu ghi số phách.</p>
      </div>
    );
  }

  if (students.length === 0) {
    return (
      <div className="rounded-lg border border-slate-200 bg-white p-10 text-center">
        <p className="text-base font-medium text-slate-800">Chưa có thí sinh</p>
        <p className="mt-1 text-sm text-slate-500">
          Vui lòng nhập danh sách thí sinh trước khi tạo phiếu ghi số phách.
        </p>
      </div>
    );
  }

  const handleGenerateAndSavePhach = async (overrideMode?: PhachMode) => {
    if (rawExportGroups.length === 0) return;
    setIsGenerating(true);
    try {
      const effectiveCfg = normalizePhachConfig({
        ...config,
        mode: overrideMode ?? config.mode,
        leaveBlank: false,
      });
      setConfig(effectiveCfg);
      const existingMap = new Map(phachSheets.map((s) => [s.id, s]));
      const generated = generatePhachSheetsForGroups(rawExportGroups, effectiveCfg, existingMap);

      await Promise.all([
        onSaveExam({
          ...normalizedExam,
          phachConfig: effectiveCfg,
          updatedAt: new Date().toISOString(),
        }),
        onSavePhachSheetsBulk(generated),
      ]);

      if (editOpen && editGroupKey) {
        const updatedDraft = generated.find((s) => s.id === editGroupKey);
        if (updatedDraft) setDraftSheet(structuredClone(updatedDraft));
      }

      const modeText =
        effectiveCfg.mode === 'random'
          ? 'ngẫu nhiên (đã trộn)'
          : 'liên tục theo danh sách dự thi';
      flashNotice(`Đã tự động tạo và lưu số phách ${modeText} cho ${generated.length} phiếu.`);
    } finally {
      setIsGenerating(false);
    }
  };

  const handleClearSavedPhach = async () => {
    if (rawExportGroups.length === 0) return;
    setIsGenerating(true);
    try {
      const existingMap = new Map(phachSheets.map((s) => [s.id, s]));
      const cleared = rawExportGroups.map((group) => {
        const prev = existingMap.get(group.sheet.id) ?? group.sheet;
        const entries = { ...prev.entries };
        for (const stu of group.students) {
          entries[stu.id] = {
            ...(entries[stu.id] ?? {}),
            studentId: stu.id,
            phach: '',
            note: entries[stu.id]?.note ?? '',
          };
        }
        return {
          ...prev,
          entries,
          updatedAt: new Date().toISOString(),
        };
      });
      await onSavePhachSheetsBulk(cleared);
      if (editOpen && editGroupKey) {
        const updatedDraft = cleared.find((s) => s.id === editGroupKey);
        if (updatedDraft) setDraftSheet(structuredClone(updatedDraft));
      }
      const nextCfg: PhachConfig = { ...config, leaveBlank: true };
      setConfig(nextCfg);
      await onSaveExam({
        ...normalizedExam,
        phachConfig: nextCfg,
        updatedAt: new Date().toISOString(),
      });
      flashNotice(`Đã chuyển sang chế độ để trống cột số phách cho ${cleared.length} phiếu.`);
    } finally {
      setIsGenerating(false);
    }
  };

  const handleToggleOption = async (key: 'leaveBlank' | 'padTo20Rows', value: boolean) => {
    const nextCfg: PhachConfig = { ...config, [key]: value };
    setConfig(nextCfg);
    await onSaveExam({
      ...normalizedExam,
      phachConfig: nextCfg,
      updatedAt: new Date().toISOString(),
    });
  };

  const handleSaveDraftSheet = async () => {
    if (!draftSheet) return;
    await onSavePhachSheet({
      ...draftSheet,
      updatedAt: new Date().toISOString(),
    });
    flashNotice('Đã lưu chỉnh sửa thủ công cho phiếu ghi số phách.');
  };

  const isSingleSiteScope =
    exportScope === 'CURRENT' ||
    exportScope === 'ALL_ROOMS_SITE' ||
    exportScope === 'ALL_SUBJECTS_CURRENT_SITE';
  const siteFileSuffix = isSingleSiteScope ? `_${shortSiteCode(selectedSite)}` : '';
  const recordScopeLabel = isSingleSiteScope ? ` - ${selectedSite}` : '';

  const handleExportWord = async () => {
    setBusyFormat('docx');
    try {
      await exportPhachSheetsDocx(
        normalizedExam,
        exportGroups,
        exportOptions,
        config,
        siteFileSuffix
      );
      await onRecordForm(
        'phach_sheet',
        `Xuất phiếu ghi số phách (${exportGroups.length} phiếu${recordScopeLabel})`,
        'docx'
      );
    } finally {
      setBusyFormat(null);
    }
  };

  const handleExportExcel = async () => {
    setBusyFormat('xlsx');
    try {
      await exportPhachSheetsExcel(
        normalizedExam,
        exportGroups,
        exportOptions,
        config,
        siteFileSuffix
      );
      await onRecordForm(
        'phach_sheet',
        `Xuất phiếu ghi số phách (${exportGroups.length} phiếu${recordScopeLabel})`,
        'xlsx'
      );
    } finally {
      setBusyFormat(null);
    }
  };

  const handleExportPdf = async () => {
    setBusyFormat('pdf');
    try {
      await exportPhachSheetsPdf(
        normalizedExam,
        exportGroups,
        exportOptions,
        config,
        siteFileSuffix
      );
      await onRecordForm(
        'phach_sheet',
        `Xuất phiếu ghi số phách (${exportGroups.length} phiếu${recordScopeLabel})`,
        'pdf'
      );
    } finally {
      setBusyFormat(null);
    }
  };

  const handlePrint = async () => {
    await onRecordForm(
      'phach_sheet',
      `In phiếu ghi số phách (${exportGroups.length} phiếu${recordScopeLabel})`,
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
                Toàn điểm thi (
                {selectedSchedule
                  ? getPhachStudentsForScope(normalizedExam, students, selectedSchedule, selectedSite, 'ALL').length
                  : 0}{' '}
                bài)
              </option>
              {currentPlanRooms.map((r) => (
                <option key={r.id} value={r.id}>
                  {r.name} (
                  {selectedSchedule
                    ? getPhachStudentsForScope(normalizedExam, students, selectedSchedule, selectedSite, r.id).length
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

      {/* Phách Auto-generation Config Card */}
      <div className="no-print rounded-lg border border-slate-200 bg-white p-4 space-y-4">
        <div className="flex flex-wrap items-center justify-between gap-2 border-b border-slate-100 pb-3">
          <div>
            <h2 className="text-sm font-semibold text-slate-900">
              Tùy chọn tạo số phách tự động theo danh sách dự thi
            </h2>
            <p className="text-xs text-slate-500">
              Xem trước định dạng:{' '}
              <span className="font-mono-num font-semibold text-blue-900">
                {config.leaveBlank ? '(Để trống cột số phách)' : sampleCodes.join(', ') + '...'}
              </span>
            </p>
          </div>
          {savedNotice && (
            <div className="inline-flex items-center gap-1.5 rounded-md border border-emerald-200 bg-emerald-50 px-2.5 py-1 text-xs font-medium text-emerald-800">
              <Check className="h-3.5 w-3.5" />
              <span>{savedNotice}</span>
            </div>
          )}
        </div>

        <div className="grid grid-cols-1 gap-3 sm:grid-cols-2 lg:grid-cols-4">
          <div>
            <label className="block text-xs font-medium text-slate-600">Kiểu đánh số phách</label>
            <select
              value={config.mode}
              onChange={(e) => setConfig((prev) => ({ ...prev, mode: e.target.value as PhachMode }))}
              className="mt-1 w-full rounded-md border border-slate-300 bg-white px-3 py-1.5 text-xs focus:border-blue-800 focus:outline-none"
            >
              <option value="sequential">Liên tục theo thứ tự SBD</option>
              <option value="random">Ngẫu nhiên (trộn phách)</option>
            </select>
          </div>

          <div>
            <label className="block text-xs font-medium text-slate-600">Phạm vi đánh số</label>
            <select
              value={config.numberingScope}
              onChange={(e) =>
                setConfig((prev) => ({
                  ...prev,
                  numberingScope: e.target.value as PhachNumberingScope,
                }))
              }
              className="mt-1 w-full rounded-md border border-slate-300 bg-white px-3 py-1.5 text-xs focus:border-blue-800 focus:outline-none"
            >
              <option value="continuous_across_rooms">Nối tiếp qua các phòng</option>
              <option value="reset_per_room">Bắt đầu lại ở từng phòng</option>
            </select>
          </div>

          <div>
            <label className="block text-xs font-medium text-slate-600">Tiền tố (tùy chọn)</label>
            <input
              type="text"
              value={config.prefix}
              onChange={(e) => setConfig((prev) => ({ ...prev, prefix: e.target.value }))}
              placeholder="Ví dụ: P, A-..."
              className="mt-1 w-full rounded-md border border-slate-300 px-3 py-1.5 text-xs focus:border-blue-800 focus:outline-none"
            />
          </div>

          <div>
            <label className="block text-xs font-medium text-slate-600">Hậu tố (tùy chọn)</label>
            <input
              type="text"
              value={config.suffix}
              onChange={(e) => setConfig((prev) => ({ ...prev, suffix: e.target.value }))}
              placeholder="Ví dụ: /T, -K1..."
              className="mt-1 w-full rounded-md border border-slate-300 px-3 py-1.5 text-xs focus:border-blue-800 focus:outline-none"
            />
          </div>

          <div>
            <label className="block text-xs font-medium text-slate-600">Số bắt đầu</label>
            <input
              type="number"
              min={0}
              value={config.startNumber}
              onChange={(e) =>
                setConfig((prev) => ({
                  ...prev,
                  startNumber: Math.max(0, Number(e.target.value) || 0),
                }))
              }
              className="mt-1 w-full rounded-md border border-slate-300 px-3 py-1.5 text-xs font-mono-num focus:border-blue-800 focus:outline-none"
            />
          </div>

          <div>
            <label className="block text-xs font-medium text-slate-600">Số chữ số</label>
            <input
              type="number"
              min={1}
              max={8}
              value={config.digitCount}
              onChange={(e) =>
                setConfig((prev) => ({
                  ...prev,
                  digitCount: Math.max(1, Math.min(8, Number(e.target.value) || 3)),
                }))
              }
              className="mt-1 w-full rounded-md border border-slate-300 px-3 py-1.5 text-xs font-mono-num focus:border-blue-800 focus:outline-none"
            />
          </div>

          <div>
            <label className="block text-xs font-medium text-slate-600">Bước nhảy</label>
            <input
              type="number"
              min={1}
              value={config.step}
              onChange={(e) =>
                setConfig((prev) => ({
                  ...prev,
                  step: Math.max(1, Number(e.target.value) || 1),
                }))
              }
              className="mt-1 w-full rounded-md border border-slate-300 px-3 py-1.5 text-xs font-mono-num focus:border-blue-800 focus:outline-none"
            />
          </div>

          <div className="flex flex-col justify-end gap-1.5 text-xs text-slate-700">
            <label className="inline-flex cursor-pointer items-center gap-2">
              <input
                type="checkbox"
                checked={config.leaveBlank}
                onChange={(e) => handleToggleOption('leaveBlank', e.target.checked)}
                className="h-3.5 w-3.5 rounded text-blue-900"
              />
              <span>Để trống cột số phách</span>
            </label>
            <label className="inline-flex cursor-pointer items-center gap-2">
              <input
                type="checkbox"
                checked={config.padTo20Rows}
                onChange={(e) => handleToggleOption('padTo20Rows', e.target.checked)}
                className="h-3.5 w-3.5 rounded text-blue-900"
              />
              <span>Đệm tối thiểu 20 dòng</span>
            </label>
          </div>
        </div>

        <div className="flex flex-wrap items-center justify-between gap-2 border-t border-slate-100 pt-3">
          <div className="flex flex-wrap items-center gap-2">
            <button
              type="button"
              disabled={isGenerating || rawExportGroups.length === 0}
              onClick={() => handleGenerateAndSavePhach()}
              className="inline-flex items-center gap-1.5 rounded-md bg-blue-900 px-3.5 py-2 text-xs font-medium text-white hover:bg-blue-950 disabled:opacity-50"
            >
              <RefreshCw className={`h-3.5 w-3.5 ${isGenerating ? 'animate-spin' : ''}`} />
              Tạo &amp; lưu số phách ({rawExportGroups.length} phiếu)
            </button>
            <button
              type="button"
              disabled={isGenerating || rawExportGroups.length === 0}
              onClick={() => handleGenerateAndSavePhach('random')}
              className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3 py-2 text-xs font-medium text-slate-800 hover:bg-slate-50 disabled:opacity-50"
            >
              <Shuffle className="h-3.5 w-3.5 text-blue-900" />
              Trộn ngẫu nhiên
            </button>
            <button
              type="button"
              disabled={exportGroups.length === 0}
              onClick={() => setEditOpen((v) => !v)}
              className={`inline-flex items-center gap-1.5 rounded-md border px-3 py-2 text-xs font-medium ${
                editOpen
                  ? 'border-blue-900 bg-blue-50 text-blue-900'
                  : 'border-slate-300 bg-white text-slate-700 hover:bg-slate-50'
              }`}
            >
              <Edit3 className="h-3.5 w-3.5" />
              {editOpen ? 'Đóng chỉnh sửa thủ công' : 'Chỉnh sửa số phách / ghi chú'}
            </button>
            <button
              type="button"
              disabled={isGenerating || rawExportGroups.length === 0}
              onClick={handleClearSavedPhach}
              className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3 py-2 text-xs font-medium text-slate-600 hover:bg-red-50 hover:border-red-200 hover:text-red-700 disabled:opacity-50"
            >
              <Trash2 className="h-3.5 w-3.5" />
              In mẫu trắng
            </button>
          </div>
          <span className="text-xs text-slate-500">
            Đang hiển thị <strong className="font-mono-num text-slate-900">{exportGroups.length}</strong> phiếu ghi số phách.
          </span>
        </div>
      </div>

      {/* Optional Manual Inline Editor Card */}
      {editOpen && activeEditGroup && draftSheet && (
        <div className="no-print rounded-lg border border-blue-200 bg-white p-4 space-y-4">
          <div className="flex flex-wrap items-center justify-between gap-3 border-b border-slate-100 pb-3">
            <div className="flex flex-wrap items-center gap-2">
              <span className="text-xs font-semibold text-slate-800">Chọn phiếu để sửa:</span>
              <select
                value={editGroupKey}
                onChange={(e) => {
                  const nextId = e.target.value;
                  setEditGroupKey(nextId);
                  const found = exportGroups.find((g) => g.sheet.id === nextId);
                  if (found) setDraftSheet(structuredClone(found.sheet));
                }}
                className="rounded-md border border-slate-300 bg-white px-2.5 py-1.5 text-xs"
              >
                {exportGroups.map((g) => (
                  <option key={g.sheet.id} value={g.sheet.id}>
                    {g.subjectLabel} — {g.siteName} — {g.roomLabel} ({g.students.length} TS)
                  </option>
                ))}
              </select>
            </div>
            <button
              type="button"
              onClick={handleSaveDraftSheet}
              className="inline-flex items-center gap-1.5 rounded-md bg-blue-900 px-3.5 py-1.5 text-xs font-medium text-white hover:bg-blue-950"
            >
              <Check className="h-3.5 w-3.5" />
              Lưu chỉnh sửa phiếu này
            </button>
          </div>

          <div className="grid grid-cols-1 gap-3 sm:grid-cols-2 lg:grid-cols-4">
            <div>
              <label className="block text-xs font-medium text-slate-600">
                Tổng số bài nhận làm phách
              </label>
              <input
                type="text"
                value={draftSheet.totalReceivedText}
                onChange={(e) =>
                  setDraftSheet((prev) =>
                    prev ? { ...prev, totalReceivedText: e.target.value } : prev
                  )
                }
                placeholder={`Để trống = dấu chấm (hoặc ${activeEditGroup.students.length})`}
                className="mt-1 w-full rounded-md border border-slate-300 px-2.5 py-1.5 text-xs"
              />
            </div>
            <div>
              <label className="block text-xs font-medium text-slate-600">
                Tổng số bài đã ghi số phách
              </label>
              <input
                type="text"
                value={draftSheet.totalRecordedText}
                onChange={(e) =>
                  setDraftSheet((prev) =>
                    prev ? { ...prev, totalRecordedText: e.target.value } : prev
                  )
                }
                placeholder="Tự tính nếu để trống"
                className="mt-1 w-full rounded-md border border-slate-300 px-2.5 py-1.5 text-xs"
              />
            </div>
            <div>
              <label className="block text-xs font-medium text-slate-600">
                Số bài bất thường (nếu có)
              </label>
              <input
                type="text"
                value={draftSheet.abnormalCountText}
                onChange={(e) =>
                  setDraftSheet((prev) =>
                    prev ? { ...prev, abnormalCountText: e.target.value } : prev
                  )
                }
                placeholder="Để trống = dấu chấm"
                className="mt-1 w-full rounded-md border border-slate-300 px-2.5 py-1.5 text-xs"
              />
            </div>
            <div>
              <label className="block text-xs font-medium text-slate-600">Ghi chú cuối phiếu</label>
              <input
                type="text"
                value={draftSheet.notes}
                onChange={(e) =>
                  setDraftSheet((prev) => (prev ? { ...prev, notes: e.target.value } : prev))
                }
                placeholder="Để trống = dấu chấm"
                className="mt-1 w-full rounded-md border border-slate-300 px-2.5 py-1.5 text-xs"
              />
            </div>
          </div>

          <div className="max-h-80 overflow-y-auto rounded-md border border-slate-200">
            <table className="w-full text-xs">
              <thead className="sticky top-0 bg-slate-50 text-slate-700 border-b border-slate-200">
                <tr>
                  <th className="w-12 px-2 py-2 text-center">STT</th>
                  <th className="w-28 px-2 py-2 text-center">SBD</th>
                  <th className="px-2 py-2 text-left">Họ và tên thí sinh</th>
                  <th className="w-36 px-2 py-2 text-center">Số phách</th>
                  <th className="w-56 px-2 py-2 text-left">Ghi chú</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100">
                {sortStudentsBySbd(activeEditGroup.students).map((stu, idx) => {
                  const entry = draftSheet.entries[stu.id] ?? {
                    studentId: stu.id,
                    phach: '',
                    note: '',
                  };
                  return (
                    <tr key={stu.id} className="hover:bg-slate-50">
                      <td className="px-2 py-1.5 text-center font-mono-num">{idx + 1}</td>
                      <td className="px-2 py-1.5 text-center font-mono-num">{stu.sbd}</td>
                      <td className="px-2 py-1.5 text-slate-900">{stu.fullName}</td>
                      <td className="px-2 py-1.5">
                        <input
                          type="text"
                          value={entry.phach}
                          onChange={(e) =>
                            setDraftSheet((prev) =>
                              prev
                                ? {
                                    ...prev,
                                    entries: {
                                      ...prev.entries,
                                      [stu.id]: { ...entry, phach: e.target.value },
                                    },
                                  }
                                : prev
                            )
                          }
                          className="w-full rounded border border-slate-300 px-2 py-1 text-center font-mono-num font-semibold"
                        />
                      </td>
                      <td className="px-2 py-1.5">
                        <input
                          type="text"
                          value={entry.note}
                          onChange={(e) =>
                            setDraftSheet((prev) =>
                              prev
                                ? {
                                    ...prev,
                                    entries: {
                                      ...prev.entries,
                                      [stu.id]: { ...entry, note: e.target.value },
                                    },
                                  }
                                : prev
                            )
                          }
                          className="w-full rounded border border-slate-300 px-2 py-1"
                        />
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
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
        disabled={exportGroups.length === 0}
        busyFormat={busyFormat}
      />

      {/* Printable A4 Preview matching attached PDF */}
      <style media="print">
        {`@page { size: A4 ${exportOptions.orientation}; margin: 20mm 15mm 20mm 20mm; }`}
      </style>
      <div className="print-only-area space-y-6">
        {exportGroups.length === 0 ? (
          <div className="rounded-lg border border-slate-200 bg-white p-10 text-center">
            <p className="text-sm font-medium text-slate-700">
              Chưa có thí sinh thuộc phạm vi đã chọn để hiển thị phiếu ghi số phách
            </p>
          </div>
        ) : (
          exportGroups.map((group, idx) => {
            const sorted = sortStudentsBySbd(group.students);
            const totalRows = getDisplayRowCountForPhach(sorted.length, config);
            const filledCount = config.leaveBlank
              ? 0
              : sorted.filter((s) => Boolean(group.sheet.entries[s.id]?.phach?.trim())).length;
            const recordedDisplay =
              group.sheet.totalRecordedText?.trim() ||
              (!config.leaveBlank && filledCount > 0 ? String(filledCount) : '');

            return (
              <div
                key={`${group.sheet.id}_${idx}`}
                className="print-page-break doc-preview-sheet mx-auto rounded-lg border border-slate-300 bg-white shadow-xs"
                style={{
                  maxWidth: exportOptions.orientation === 'landscape' ? '297mm' : '210mm',
                  padding: '20mm 15mm 20mm 20mm',
                  fontSize: `${exportOptions.fontSize}pt`,
                  ...(getPhachPrintFitStyles(
                    totalRows,
                    exportOptions.orientation,
                    exportOptions.fontSize
                  ) as CSSProperties),
                }}
              >
                {/* 2-column header matching attached PDF */}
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
                    PHIẾU GHI SỐ PHÁCH
                  </div>
                  <div className="text-[0.88em] italic">(Dùng cho Ban làm phách)</div>
                </div>

                {/* Metadata lines matching attached PDF */}
                <div className="mt-3 space-y-1 text-[0.92em] leading-relaxed">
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
                  <DottedLine
                    label="Tổng số bài thi nhận làm phách: "
                    value={group.sheet.totalReceivedText}
                  />
                </div>

                {/* 5-column table matching attached PDF */}
                <table className="mt-3 w-full text-[0.88em]">
                  <thead>
                    <tr className="bg-white text-center font-bold">
                      <th className="w-[7%] px-1.5 py-1.5">STT</th>
                      <th className="w-[17%] px-1.5 py-1.5">SỐ BÁO DANH</th>
                      <th className="w-[40%] px-2 py-1.5">HỌ VÀ TÊN THÍ SINH</th>
                      <th className="w-[16%] px-1.5 py-1.5">SỐ PHÁCH</th>
                      <th className="w-[20%] px-2 py-1.5">GHI CHÚ</th>
                    </tr>
                  </thead>
                  <tbody>
                    {Array.from({ length: totalRows }, (_, rIdx) => {
                      const stu = sorted[rIdx];
                      const entry = stu ? group.sheet.entries[stu.id] : undefined;
                      return (
                        <tr key={stu ? stu.id : `empty_${rIdx}`}>
                          <td className="px-1.5 py-1.5 text-center tabular-nums">{rIdx + 1}</td>
                          <td className="px-1.5 py-1.5 text-center tabular-nums">
                            {stu?.sbd || ''}
                          </td>
                          <td className="px-2 py-1.5 text-left">{stu?.fullName || ''}</td>
                          <td className="px-1.5 py-1.5 text-center font-bold tabular-nums">
                            {config.leaveBlank ? '' : entry?.phach || ''}
                          </td>
                          <td className="px-2 py-1.5 text-left">{entry?.note || ''}</td>
                        </tr>
                      );
                    })}
                  </tbody>
                </table>

                {/* Footer summary lines matching attached PDF */}
                <div className="mt-2.5 space-y-1 text-[0.9em] leading-relaxed">
                  {recordedDisplay ? (
                    <div>
                      <span>Tổng số bài đã ghi số phách: </span>
                      <span>{recordedDisplay} bài.</span>
                    </div>
                  ) : (
                    <div className="w-1/2">
                      <DottedLine label="Tổng số bài đã ghi số phách: " suffix=" bài." />
                    </div>
                  )}
                  <DottedLine
                    label="Số bài bất thường (nếu có): "
                    value={group.sheet.abnormalCountText}
                  />
                  <DottedLine label="Ghi chú: " value={group.sheet.notes} />
                </div>

                {/* 3-column signature block matching attached PDF */}
                <div className="mt-5 grid grid-cols-3 gap-4 text-center text-[0.88em]">
                  <div>
                    <div className="font-bold">NGƯỜI GHI PHIẾU</div>
                    <div className="italic">(Ký, ghi rõ họ tên)</div>
                    <div className="mt-14" />
                  </div>
                  <div>
                    <div className="font-bold">NGƯỜI KIỂM TRA</div>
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
