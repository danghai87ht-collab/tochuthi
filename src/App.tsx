import { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import {
  Award,
  CalendarDays,
  CheckSquare,
  ClipboardCheck,
  ClipboardList,
  DatabaseBackup,
  DoorOpen,
  FileCheck2,
  FileDigit,
  FolderArchive,
  Hash,
  LayoutDashboard,
  Menu,
  ScrollText,
  Upload,
  Users,
  X,
} from 'lucide-react';
import { saveAs } from './utils/download';
import type {
  BackupPayload,
  Exam,
  ExamSite,
  FormRecord,
  GradingSheet,
  NavSection,
  PhachSheet,
  RoomConfig,
  SbdConfig,
  Student,
  SubjectSiteRoomPlan,
  SubmissionSheet,
} from './types/exam';
import {
  addFormRecord,
  createFullBackupPayload,
  deleteExamCascade,
  deleteStudent,
  duplicateExam,
  generateId,
  getAllExams,
  getAllFormRecords,
  getAllStudents,
  getGradingSheetsByExam,
  getPhachSheetsByExam,
  getSubmissionSheetsByExam,
  replaceExamStudents,
  restoreFromBackupPayload,
  saveExam,
  saveGradingSheet,
  savePhachSheet,
  savePhachSheetsBulk,
  saveStudent,
  saveStudentsBulk,
  saveSubmissionSheet,
} from './db/examDb';
import { normalizeExam, SITE_MAIN, SITE_YEN_SON } from './utils/examDefaults';
import { OverviewPage } from './components/OverviewPage';
import { ExamsPage } from './components/ExamsPage';
import { StudentsPage } from './components/StudentsPage';
import { SbdPage } from './components/SbdPage';
import { RoomsPage } from './components/RoomsPage';
import { AttendanceListPage } from './components/AttendanceListPage';
import { SubmissionSheetPage } from './components/SubmissionSheetPage';
import { GradingSheetPage } from './components/GradingSheetPage';
import { PhachSheetPage } from './components/PhachSheetPage';
import { MergePhachPage } from './components/MergePhachPage';
import { ExamMinutesPage } from './components/ExamMinutesPage';
import { ConfirmDialog } from './components/ConfirmDialog';
import { BundleExportModal } from './components/BundleExportModal';

const ACTIVE_EXAM_KEY = 'ba_vi_active_exam_id';

const NAV_ITEMS: { id: NavSection; label: string; icon: React.ComponentType<{ className?: string }> }[] = [
  { id: 'overview', label: 'Tổng quan', icon: LayoutDashboard },
  { id: 'exams', label: 'Quản lý kỳ thi', icon: CalendarDays },
  { id: 'students', label: 'Danh sách học sinh', icon: Users },
  { id: 'sbd', label: 'Đánh số báo danh', icon: Hash },
  { id: 'rooms', label: 'Chia phòng thi', icon: DoorOpen },
  { id: 'attendance', label: 'Danh sách dự thi', icon: ClipboardList },
  { id: 'submission', label: 'Phiếu thu bài', icon: FileCheck2 },
  { id: 'grading', label: 'Phiếu chấm bài', icon: Award },
  { id: 'phach', label: 'Phiếu ghi số phách', icon: FileDigit },
  { id: 'merge_phach', label: 'Ghép phách & nhập điểm', icon: ClipboardCheck },
  { id: 'minutes', label: 'Bộ biên bản thi', icon: ScrollText },
];

export default function App() {
  const [nav, setNav] = useState<NavSection>('overview');
  const [mobileMenuOpen, setMobileMenuOpen] = useState(false);
  const [loading, setLoading] = useState(true);

  const [exams, setExams] = useState<Exam[]>([]);
  const [allStudents, setAllStudents] = useState<Student[]>([]);
  const [allForms, setAllForms] = useState<FormRecord[]>([]);
  const [activeExamId, setActiveExamId] = useState<string | null>(null);
  const [submissionSheets, setSubmissionSheets] = useState<SubmissionSheet[]>([]);
  const [gradingSheets, setGradingSheets] = useState<GradingSheet[]>([]);
  const [phachSheets, setPhachSheets] = useState<PhachSheet[]>([]);
  const [openCreateExamModal, setOpenCreateExamModal] = useState(false);
  const [bundleModalOpen, setBundleModalOpen] = useState(false);

  const restoreInputRef = useRef<HTMLInputElement>(null);
  const [pendingRestorePayload, setPendingRestorePayload] = useState<BackupPayload | null>(null);
  const [statusNotice, setStatusNotice] = useState<{ type: 'success' | 'error'; text: string } | null>(
    null
  );

  const loadAllData = useCallback(async (preferredExamId?: string | null) => {
    const [examList, stuList, formList] = await Promise.all([
      getAllExams(),
      getAllStudents(),
      getAllFormRecords(),
    ]);
    setExams(examList);
    setAllStudents(stuList);
    setAllForms(formList);

    const savedId = preferredExamId ?? localStorage.getItem(ACTIVE_EXAM_KEY);
    const validSelected =
      savedId && examList.some((e) => e.id === savedId)
        ? savedId
        : examList[0]?.id ?? null;

    setActiveExamId(validSelected);
    if (validSelected) {
      localStorage.setItem(ACTIVE_EXAM_KEY, validSelected);
      const [subs, grads, phachs] = await Promise.all([
        getSubmissionSheetsByExam(validSelected),
        getGradingSheetsByExam(validSelected),
        getPhachSheetsByExam(validSelected),
      ]);
      setSubmissionSheets(subs);
      setGradingSheets(grads);
      setPhachSheets(phachs);
    } else {
      localStorage.removeItem(ACTIVE_EXAM_KEY);
      setSubmissionSheets([]);
      setGradingSheets([]);
      setPhachSheets([]);
    }
  }, []);

  useEffect(() => {
    loadAllData().finally(() => setLoading(false));
  }, [loadAllData]);

  const handleSelectExam = async (examId: string) => {
    setActiveExamId(examId);
    localStorage.setItem(ACTIVE_EXAM_KEY, examId);
    const [subs, grads, phachs] = await Promise.all([
      getSubmissionSheetsByExam(examId),
      getGradingSheetsByExam(examId),
      getPhachSheetsByExam(examId),
    ]);
    setSubmissionSheets(subs);
    setGradingSheets(grads);
    setPhachSheets(phachs);
  };

  const activeExam = useMemo(() => {
    const found = exams.find((e) => e.id === activeExamId);
    return found ? normalizeExam(found) : null;
  }, [exams, activeExamId]);

  const activeExamStudents = useMemo(
    () =>
      allStudents
        .filter((s) => s.examId === activeExamId)
        .sort((a, b) => a.originalOrder - b.originalOrder),
    [allStudents, activeExamId]
  );

  const activeExamForms = useMemo(
    () => allForms.filter((f) => f.examId === activeExamId),
    [allForms, activeExamId]
  );

  const activeExamHeaderSummary = useMemo(() => {
    if (!activeExam) return '';
    const subCount = activeExam.subjects?.length || 1;
    const planRooms = Object.values(activeExam.roomPlans || {}).reduce(
      (sum, p) => sum + p.rooms.length,
      0
    );
    const roomCount = planRooms || activeExam.roomConfig?.rooms?.length || 0;
    const siteLabel =
      activeExam.siteMode === 'MAIN_ONLY'
        ? SITE_MAIN
        : activeExam.siteMode === 'YEN_SON_ONLY'
          ? SITE_YEN_SON
          : '2 điểm thi';
    return `${activeExam.name} · ${subCount} môn thi · ${siteLabel} · ${activeExamStudents.length} thí sinh · ${roomCount} lượt phòng`;
  }, [activeExam, activeExamStudents.length]);

  const showNotice = (type: 'success' | 'error', text: string) => {
    setStatusNotice({ type, text });
    setTimeout(() => {
      setStatusNotice((curr) => (curr?.text === text ? null : curr));
    }, 5000);
  };

  // Exam handlers
  const handleSaveExam = async (exam: Exam) => {
    await saveExam(exam);
    await loadAllData(exam.id);
  };

  const handleDeleteExam = async (examId: string) => {
    await deleteExamCascade(examId);
    const nextPreferred = activeExamId === examId ? null : activeExamId;
    await loadAllData(nextPreferred);
    showNotice('success', 'Đã xóa kỳ thi và dữ liệu liên quan.');
  };

  const handleDuplicateExam = async (exam: Exam) => {
    const copy = await duplicateExam(exam, true);
    await loadAllData(copy.id);
    showNotice('success', `Đã sao chép thành "${copy.name}".`);
  };

  // Student handlers
  const handleImportStudents = async (newStudents: Student[]) => {
    if (!activeExam) return;
    await saveStudentsBulk(newStudents);
    const nextSbdBySite = activeExam.sbdBySite
      ? {
          [SITE_MAIN]: { ...activeExam.sbdBySite[SITE_MAIN], confirmed: false },
          [SITE_YEN_SON]: { ...activeExam.sbdBySite[SITE_YEN_SON], confirmed: false },
        }
      : undefined;
    const nextRoomPlans = activeExam.roomPlans ? { ...activeExam.roomPlans } : undefined;
    if (nextRoomPlans) {
      for (const k of Object.keys(nextRoomPlans)) {
        nextRoomPlans[k] = { ...nextRoomPlans[k], locked: false };
      }
    }

    await saveExam({
      ...activeExam,
      sbdConfig: { ...activeExam.sbdConfig, confirmed: false },
      sbdBySite: nextSbdBySite,
      roomConfig: { ...activeExam.roomConfig, locked: false },
      roomPlans: nextRoomPlans,
      updatedAt: new Date().toISOString(),
    });
    await loadAllData(activeExam.id);
  };

  const handleSaveStudent = async (student: Student) => {
    await saveStudent(student);
    await loadAllData(activeExamId);
  };

  const handleDeleteStudent = async (studentId: string) => {
    await deleteStudent(studentId);
    await loadAllData(activeExamId);
  };

  const handleClearAllStudents = async () => {
    if (!activeExam) return;
    await replaceExamStudents(activeExam.id, []);
    const nextSbdBySite = activeExam.sbdBySite
      ? {
          [SITE_MAIN]: { ...activeExam.sbdBySite[SITE_MAIN], confirmed: false },
          [SITE_YEN_SON]: { ...activeExam.sbdBySite[SITE_YEN_SON], confirmed: false },
        }
      : undefined;
    await saveExam({
      ...activeExam,
      sbdConfig: { ...activeExam.sbdConfig, confirmed: false },
      sbdBySite: nextSbdBySite,
      roomConfig: { ...activeExam.roomConfig, rooms: [], locked: false },
      roomPlans: {},
      updatedAt: new Date().toISOString(),
    });
    await loadAllData(activeExam.id);
  };

  // Per-site SBD handler
  const handleApplySbdBySite = async (
    sbdBySite: Record<ExamSite, SbdConfig>,
    updatedStudents: Student[],
    appliedSites: ExamSite[]
  ) => {
    if (!activeExam) return;
    await saveStudentsBulk(updatedStudents);
    await saveExam({
      ...activeExam,
      sbdConfig: sbdBySite[SITE_MAIN] ?? activeExam.sbdConfig,
      sbdBySite,
      updatedAt: new Date().toISOString(),
    });
    await loadAllData(activeExam.id);
    showNotice(
      'success',
      `Đã áp dụng số báo danh cho ${updatedStudents.length} thí sinh (${appliedSites.join(', ')}).`
    );
  };

  // Per-(subject, site) room plan handler
  const handleSaveRoomPlan = async (
    plan: SubjectSiteRoomPlan,
    legacySync?: { roomConfig: RoomConfig; students: Student[] }
  ) => {
    if (!activeExam) return;
    if (legacySync?.students) {
      await saveStudentsBulk(legacySync.students);
    }
    const nextPlans = {
      ...(activeExam.roomPlans || {}),
      [plan.id]: plan,
    };
    await saveExam({
      ...activeExam,
      roomPlans: nextPlans,
      roomConfig: legacySync?.roomConfig ?? activeExam.roomConfig,
      updatedAt: new Date().toISOString(),
    });
    await loadAllData(activeExam.id);
  };

  // Forms handlers
  const handleSaveSubmissionSheet = async (sheet: SubmissionSheet) => {
    await saveSubmissionSheet(sheet);
    setSubmissionSheets((prev) => {
      const idx = prev.findIndex((p) => p.id === sheet.id);
      if (idx >= 0) {
        const next = [...prev];
        next[idx] = sheet;
        return next;
      }
      return [...prev, sheet];
    });
  };

  const handleSaveGradingSheet = async (sheet: GradingSheet) => {
    await saveGradingSheet(sheet);
    setGradingSheets((prev) => {
      const idx = prev.findIndex((p) => p.id === sheet.id);
      if (idx >= 0) {
        const next = [...prev];
        next[idx] = sheet;
        return next;
      }
      return [...prev, sheet];
    });
  };

  const handleSavePhachSheet = async (sheet: PhachSheet) => {
    await savePhachSheet(sheet);
    setPhachSheets((prev) => {
      const idx = prev.findIndex((p) => p.id === sheet.id);
      if (idx >= 0) {
        const next = [...prev];
        next[idx] = sheet;
        return next;
      }
      return [...prev, sheet];
    });
  };

  const handleSavePhachSheetsBulk = async (sheets: PhachSheet[]) => {
    await savePhachSheetsBulk(sheets);
    setPhachSheets((prev) => {
      const map = new Map(prev.map((p) => [p.id, p]));
      for (const s of sheets) {
        map.set(s.id, s);
      }
      return Array.from(map.values());
    });
  };

  const handleRecordForm = async (
    type: FormRecord['type'],
    title: string,
    format: FormRecord['format']
  ) => {
    if (!activeExam) return;
    const record: FormRecord = {
      id: generateId('form'),
      examId: activeExam.id,
      type,
      title,
      format,
      createdAt: new Date().toISOString(),
    };
    await addFormRecord(record);
    setAllForms((prev) => [...prev, record]);
  };

  // Backup / Restore JSON
  const handleExportFullBackup = async (examIdOnly?: string) => {
    const payload = await createFullBackupPayload(examIdOnly);
    const blob = new Blob([JSON.stringify(payload, null, 2)], {
      type: 'application/json;charset=utf-8',
    });
    const stamp = new Date().toISOString().slice(0, 10);
    const suffix = examIdOnly ? 'ky_thi' : 'toan_bo';
    saveAs(blob, `Sao_luu_to_chuc_thi_BaVi_${suffix}_${stamp}.json`);
    showNotice('success', 'Đã xuất tệp sao lưu dữ liệu JSON.');
  };

  const handleSelectRestoreFile = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file) return;
    try {
      const text = await file.text();
      const parsed = JSON.parse(text) as BackupPayload;
      if (!parsed || !Array.isArray(parsed.exams) || !Array.isArray(parsed.students)) {
        throw new Error('Tệp JSON không phải bản sao lưu hợp lệ của phần mềm.');
      }
      setPendingRestorePayload(parsed);
    } catch (err) {
      showNotice(
        'error',
        err instanceof Error ? err.message : 'Không thể đọc tệp sao lưu JSON.'
      );
    }
  };

  const handleConfirmRestore = async (mode: 'merge' | 'replace') => {
    if (!pendingRestorePayload) return;
    try {
      const res = await restoreFromBackupPayload(pendingRestorePayload, mode);
      setPendingRestorePayload(null);
      await loadAllData(pendingRestorePayload.exams[0]?.id ?? null);
      showNotice(
        'success',
        `Đã khôi phục ${res.examsRestored} kỳ thi và ${res.studentsRestored} thí sinh.`
      );
    } catch (err) {
      showNotice(
        'error',
        err instanceof Error ? err.message : 'Khôi phục dữ liệu thất bại.'
      );
    }
  };

  const currentNavLabel = NAV_ITEMS.find((i) => i.id === nav)?.label || 'Tổng quan';

  return (
    <div className="min-h-screen bg-slate-50 text-slate-900 flex">
      {/* Mobile Sidebar Overlay */}
      {mobileMenuOpen && (
        <div
          className="fixed inset-0 z-40 bg-slate-900/50 lg:hidden no-print"
          onClick={() => setMobileMenuOpen(false)}
        />
      )}

      {/* Left Sidebar Navigation */}
      <aside
        className={`no-print fixed inset-y-0 left-0 z-50 flex w-64 shrink-0 flex-col border-r border-slate-200 bg-white transition-transform duration-150 lg:static lg:translate-x-0 ${
          mobileMenuOpen ? 'translate-x-0' : '-translate-x-full'
        }`}
      >
        {/* School Title Header */}
        <div className="border-b border-slate-200 px-5 py-4">
          <div className="flex items-start justify-between gap-2">
            <div>
              <div className="font-display text-xs font-bold tracking-wide text-blue-900">
                TRƯỜNG TH&amp;THCS BA VÌ
              </div>
              <div className="mt-0.5 font-display text-sm font-bold text-slate-900">
                PHẦN MỀM TỔ CHỨC THI
              </div>
            </div>
            <button
              type="button"
              onClick={() => setMobileMenuOpen(false)}
              className="rounded p-1 text-slate-500 hover:bg-slate-100 lg:hidden"
              aria-label="Đóng menu"
            >
              <X className="h-4 w-4" />
            </button>
          </div>
        </div>

        {/* Active Exam Quick Switcher */}
        <div className="border-b border-slate-200 bg-slate-50/70 px-4 py-3">
          <label className="block text-xs font-medium text-slate-500">Kỳ thi đang làm việc</label>
          {exams.length === 0 ? (
            <button
              type="button"
              onClick={() => {
                setNav('exams');
                setOpenCreateExamModal(true);
                setMobileMenuOpen(false);
              }}
              className="mt-1.5 w-full rounded-md border border-dashed border-slate-300 bg-white px-2.5 py-1.5 text-left text-xs font-medium text-blue-900 hover:border-blue-400"
            >
              + Tạo kỳ thi đầu tiên
            </button>
          ) : (
            <select
              value={activeExamId ?? ''}
              onChange={(e) => handleSelectExam(e.target.value)}
              className="mt-1.5 w-full rounded-md border border-slate-300 bg-white px-2.5 py-1.5 text-xs font-medium text-slate-900 focus:border-blue-800 focus:outline-none"
            >
              {exams.map((exam) => {
                const subCount = exam.subjects?.length || 1;
                return (
                  <option key={exam.id} value={exam.id}>
                    {exam.name} ({subCount > 1 ? `${subCount} môn` : exam.subject})
                  </option>
                );
              })}
            </select>
          )}
        </div>

        {/* 8 Main Menu Items */}
        <nav className="flex-1 space-y-1 overflow-y-auto px-3 py-4" aria-label="Menu chính">
          {NAV_ITEMS.map((item) => {
            const Icon = item.icon;
            const active = nav === item.id;
            return (
              <button
                key={item.id}
                type="button"
                onClick={() => {
                  setNav(item.id);
                  setMobileMenuOpen(false);
                }}
                className={`flex w-full items-center gap-3 rounded-md px-3 py-2.5 text-left text-sm font-medium transition-colors whitespace-nowrap ${
                  active
                    ? 'bg-blue-900 text-white'
                    : 'text-slate-700 hover:bg-slate-100 hover:text-slate-900'
                }`}
              >
                <Icon className={`h-4 w-4 shrink-0 ${active ? 'text-white' : 'text-slate-500'}`} />
                <span className="truncate">{item.label}</span>
              </button>
            );
          })}
        </nav>

        {/* Local Backup & Restore Controls */}
        <div className="border-t border-slate-200 p-3 space-y-1.5">
          <button
            type="button"
            onClick={() => handleExportFullBackup()}
            className="flex w-full items-center gap-2 rounded-md border border-slate-300 bg-white px-3 py-2 text-xs font-medium text-slate-700 hover:bg-slate-50"
          >
            <DatabaseBackup className="h-3.5 w-3.5 text-slate-600" />
            <span>Sao lưu dữ liệu (JSON)</span>
          </button>
          <button
            type="button"
            onClick={() => restoreInputRef.current?.click()}
            className="flex w-full items-center gap-2 rounded-md border border-slate-300 bg-white px-3 py-2 text-xs font-medium text-slate-700 hover:bg-slate-50"
          >
            <Upload className="h-3.5 w-3.5 text-slate-600" />
            <span>Khôi phục dữ liệu (JSON)</span>
          </button>
          <input
            ref={restoreInputRef}
            type="file"
            accept=".json"
            onChange={handleSelectRestoreFile}
            className="hidden"
          />
        </div>
      </aside>

      {/* Main Workspace */}
      <div className="flex min-w-0 flex-1 flex-col">
        {/* Top Header */}
        <header className="no-print flex items-center justify-between gap-4 border-b border-slate-200 bg-white px-5 py-3.5">
          <div className="flex min-w-0 items-center gap-3">
            <button
              type="button"
              onClick={() => setMobileMenuOpen(true)}
              className="rounded-md p-1.5 text-slate-600 hover:bg-slate-100 lg:hidden"
              aria-label="Mở menu"
            >
              <Menu className="h-5 w-5" />
            </button>
            <div className="min-w-0">
              <h1 className="truncate font-display text-lg font-semibold text-slate-900">
                {currentNavLabel}
              </h1>
              {activeExam && (
                <p className="truncate text-xs text-slate-500">{activeExamHeaderSummary}</p>
              )}
            </div>
          </div>

          <div className="flex items-center gap-2 shrink-0">
            {activeExam && (
              <button
                type="button"
                onClick={() => setBundleModalOpen(true)}
                className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3 py-2 text-xs font-medium text-slate-800 hover:bg-slate-50 whitespace-nowrap shrink-0"
              >
                <FolderArchive className="h-3.5 w-3.5 text-blue-900" />
                Xuất hồ sơ nén
              </button>
            )}
            <button
              type="button"
              onClick={() => {
                setNav('exams');
                setOpenCreateExamModal(true);
              }}
              className="rounded-md bg-blue-900 px-3.5 py-2 text-xs font-medium text-white hover:bg-blue-950 whitespace-nowrap shrink-0"
            >
              + Kỳ thi mới
            </button>
          </div>
        </header>

        {/* Status Toast Notice */}
        {statusNotice && (
          <div
            className={`no-print mx-5 mt-4 flex items-center justify-between rounded-md border px-4 py-2.5 text-xs font-medium ${
              statusNotice.type === 'success'
                ? 'border-emerald-200 bg-emerald-50 text-emerald-800'
                : 'border-red-200 bg-red-50 text-red-700'
            }`}
          >
            <div className="flex items-center gap-2">
              <CheckSquare className="h-4 w-4 shrink-0" />
              <span>{statusNotice.text}</span>
            </div>
            <button
              type="button"
              onClick={() => setStatusNotice(null)}
              className="rounded p-0.5 hover:bg-black/5"
            >
              <X className="h-3.5 w-3.5" />
            </button>
          </div>
        )}

        {/* Active Page Content */}
        <main className="flex-1 p-5 lg:p-6">
          {loading ? (
            <div className="space-y-4">
              <div className="h-24 animate-pulse rounded-lg bg-slate-200/70" />
              <div className="h-64 animate-pulse rounded-lg bg-slate-200/70" />
            </div>
          ) : (
            <>
              {nav === 'overview' && (
                <OverviewPage
                  exams={exams}
                  allStudents={allStudents}
                  formRecordsCount={allForms.length}
                  activeExam={activeExam}
                  activeExamStudents={activeExamStudents}
                  activeExamForms={activeExamForms}
                  onSelectExam={handleSelectExam}
                  onNavigate={setNav}
                  onOpenNewExam={() => {
                    setNav('exams');
                    setOpenCreateExamModal(true);
                  }}
                  onOpenBundleExport={() => setBundleModalOpen(true)}
                />
              )}

              {nav === 'exams' && (
                <ExamsPage
                  exams={exams}
                  allStudents={allStudents}
                  activeExamId={activeExamId}
                  openCreateInitially={openCreateExamModal}
                  onClearOpenCreate={() => setOpenCreateExamModal(false)}
                  onSelectExam={handleSelectExam}
                  onSaveExam={handleSaveExam}
                  onDeleteExam={handleDeleteExam}
                  onDuplicateExam={handleDuplicateExam}
                  onExportExamJson={(id) => handleExportFullBackup(id)}
                />
              )}

              {nav === 'students' && (
                <StudentsPage
                  exam={activeExam}
                  students={activeExamStudents}
                  onImportStudents={handleImportStudents}
                  onSaveStudent={handleSaveStudent}
                  onDeleteStudent={handleDeleteStudent}
                  onClearAllStudents={handleClearAllStudents}
                />
              )}

              {nav === 'sbd' && (
                <SbdPage
                  exam={activeExam}
                  students={activeExamStudents}
                  onApplySbdBySite={handleApplySbdBySite}
                />
              )}

              {nav === 'rooms' && (
                <RoomsPage
                  exam={activeExam}
                  students={activeExamStudents}
                  onSaveRoomPlan={handleSaveRoomPlan}
                />
              )}

              {nav === 'attendance' && (
                <AttendanceListPage
                  exam={activeExam}
                  students={activeExamStudents}
                  onRecordForm={handleRecordForm}
                />
              )}

              {nav === 'submission' && (
                <SubmissionSheetPage
                  exam={activeExam}
                  students={activeExamStudents}
                  submissionSheets={submissionSheets}
                  onSaveSubmissionSheet={handleSaveSubmissionSheet}
                  onRecordForm={handleRecordForm}
                />
              )}

              {nav === 'grading' && (
                <GradingSheetPage
                  exam={activeExam}
                  students={activeExamStudents}
                  gradingSheets={gradingSheets}
                  onSaveGradingSheet={handleSaveGradingSheet}
                  onRecordForm={handleRecordForm}
                />
              )}

              {nav === 'phach' && (
                <PhachSheetPage
                  exam={activeExam}
                  students={activeExamStudents}
                  phachSheets={phachSheets}
                  onSaveExam={handleSaveExam}
                  onSavePhachSheet={handleSavePhachSheet}
                  onSavePhachSheetsBulk={handleSavePhachSheetsBulk}
                  onRecordForm={handleRecordForm}
                />
              )}

              {nav === 'merge_phach' && (
                <MergePhachPage
                  exam={activeExam}
                  students={activeExamStudents}
                  phachSheets={phachSheets}
                  onSavePhachSheet={handleSavePhachSheet}
                  onSavePhachSheetsBulk={handleSavePhachSheetsBulk}
                  onRecordForm={handleRecordForm}
                />
              )}

              {nav === 'minutes' && (
                <ExamMinutesPage
                  exam={activeExam}
                  onRecordForm={handleRecordForm}
                />
              )}
            </>
          )}
        </main>
      </div>

      {/* Backup Restore Confirmation */}
      <ConfirmDialog
        open={Boolean(pendingRestorePayload)}
        title="Khôi phục dữ liệu từ tệp JSON"
        description={`Tệp sao lưu chứa ${pendingRestorePayload?.exams.length || 0} kỳ thi và ${
          pendingRestorePayload?.students.length || 0
        } thí sinh. Bạn muốn gộp vào dữ liệu hiện có hay thay thế toàn bộ?`}
        confirmLabel="Gộp vào dữ liệu hiện có"
        cancelLabel="Hủy bỏ"
        onCancel={() => setPendingRestorePayload(null)}
        onConfirm={() => handleConfirmRestore('merge')}
      />

      {/* Full Exam Bundle Export Modal */}
      <BundleExportModal
        open={bundleModalOpen}
        exam={activeExam}
        students={activeExamStudents}
        phachSheets={phachSheets}
        onClose={() => setBundleModalOpen(false)}
        onRecordForm={handleRecordForm}
        onNotify={showNotice}
      />
    </div>
  );
}
