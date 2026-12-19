import { useEffect, useMemo, useState } from 'react';
import {
  AlertTriangle,
  Check,
  Copy,
  Download,
  Eye,
  Pencil,
  Plus,
  Trash2,
  X,
} from 'lucide-react';
import type {
  EducationLevel,
  Exam,
  ExamOrganizationMode,
  ExamScheduleItem,
  ExamSession,
  ExamSite,
  ExamSiteMode,
  ExamStatus,
  Student,
} from '../types/exam';
import { generateId } from '../db/examDb';
import { formatDateVN } from '../utils/examAlgorithms';
import {
  ALL_SITES,
  computeEndTime,
  defaultSbdForSite,
  detectScheduleRoomConflicts,
  formatScheduleSubjectLabel,
  getPresetSubjectsForLevel,
  getSitesForMode,
  normalizeExam,
  normalizeSessionLabel,
  PRIMARY_SUBJECTS,
  SECONDARY_SUBJECTS,
  SITE_MAIN,
  SITE_YEN_SON,
} from '../utils/examDefaults';
import { ConfirmDialog } from './ConfirmDialog';

interface ExamsPageProps {
  exams: Exam[];
  allStudents: Student[];
  activeExamId: string | null;
  openCreateInitially?: boolean;
  onClearOpenCreate?: () => void;
  onSelectExam: (examId: string) => void;
  onSaveExam: (exam: Exam) => Promise<void>;
  onDeleteExam: (examId: string) => Promise<void>;
  onDuplicateExam: (exam: Exam) => Promise<void>;
  onExportExamJson: (examId: string) => Promise<void>;
}

interface ExamFormState {
  name: string;
  schoolYear: string;
  level: EducationLevel;
  grade: string;
  organizationMode: ExamOrganizationMode;
  siteMode: ExamSiteMode;
  expectedCandidates: number;
  notes: string;
  status: ExamStatus;
  subjects: ExamScheduleItem[];
}

function createScheduleItem(
  subjectName: string,
  level: EducationLevel,
  grade: string,
  sites: ExamSite[],
  examDate: string
): ExamScheduleItem {
  return {
    id: generateId('sched'),
    subjectName,
    level,
    grade,
    examDate,
    session: 'Buổi sáng',
    startTime: '07:30',
    durationMinutes: 90,
    sites: [...sites],
  };
}

function getDefaultForm(): ExamFormState {
  const today = new Date().toISOString().slice(0, 10);
  return {
    name: '',
    schoolYear: '2025 - 2026',
    level: 'Cả hai',
    grade: 'Tất cả khối lớp tham gia',
    organizationMode: 'school_wide',
    siteMode: 'BOTH',
    expectedCandidates: 120,
    notes: '',
    status: 'Đang thực hiện',
    subjects: [createScheduleItem('Toán', 'Tiểu học', 'Tất cả', ALL_SITES, today)],
  };
}

export function ExamsPage({
  exams,
  allStudents,
  activeExamId,
  openCreateInitially = false,
  onClearOpenCreate,
  onSelectExam,
  onSaveExam,
  onDeleteExam,
  onDuplicateExam,
  onExportExamJson,
}: ExamsPageProps) {
  const [formOpen, setFormOpen] = useState(false);
  const [editingExam, setEditingExam] = useState<Exam | null>(null);
  const [detailExam, setDetailExam] = useState<Exam | null>(null);
  const [deleteTarget, setDeleteTarget] = useState<Exam | null>(null);
  const [form, setForm] = useState<ExamFormState>(getDefaultForm);
  const [customSubjectInput, setCustomSubjectInput] = useState('');
  const [customSubjectLevel, setCustomSubjectLevel] = useState<'Tiểu học' | 'THCS'>('Tiểu học');
  const [formError, setFormError] = useState('');

  useEffect(() => {
    if (openCreateInitially) {
      setEditingExam(null);
      setForm(getDefaultForm());
      setCustomSubjectInput('');
      setFormError('');
      setFormOpen(true);
      onClearOpenCreate?.();
    }
  }, [openCreateInitially, onClearOpenCreate]);

  const openCreate = () => {
    setEditingExam(null);
    setForm(getDefaultForm());
    setCustomSubjectInput('');
    setFormError('');
    setFormOpen(true);
  };

  const openEdit = (rawExam: Exam) => {
    const exam = normalizeExam(rawExam);
    setEditingExam(exam);
    setForm({
      name: exam.name,
      schoolYear: exam.schoolYear,
      level: exam.level,
      grade: exam.grade,
      organizationMode: exam.organizationMode ?? 'school_wide',
      siteMode: exam.siteMode ?? 'BOTH',
      expectedCandidates: exam.expectedCandidates,
      notes: exam.notes,
      status: exam.status,
      subjects: structuredClone(exam.subjects || []),
    });
    setCustomSubjectInput('');
    setFormError('');
    setFormOpen(true);
  };

  const availableSites = useMemo(() => getSitesForMode(form.siteMode), [form.siteMode]);

  const scheduleConflicts = useMemo(() => {
    const mockExam: Exam = {
      id: editingExam?.id || 'draft',
      name: form.name,
      schoolYear: form.schoolYear,
      level: form.level,
      grade: form.grade,
      organizationMode: form.organizationMode,
      siteMode: form.siteMode,
      subject: form.subjects[0]?.subjectName || '',
      examDate: form.subjects[0]?.examDate || '',
      session: form.subjects[0]?.session || 'Buổi sáng',
      startTime: form.subjects[0]?.startTime || '07:30',
      endTime: '09:00',
      durationMinutes: form.subjects[0]?.durationMinutes || 90,
      location: 'Trường TH&THCS Ba Vì',
      expectedCandidates: form.expectedCandidates,
      notes: form.notes,
      status: form.status,
      createdAt: '',
      updatedAt: '',
      sbdConfig: editingExam?.sbdConfig ?? defaultSbdForSite(SITE_MAIN),
      roomConfig: editingExam?.roomConfig ?? {
        method: 'by_max_capacity',
        roomCount: 5,
        maxPerRoom: 20,
        roomPrefix: 'Phòng',
        rooms: [],
        locked: false,
      },
      subjects: form.subjects,
      roomPlans: editingExam?.roomPlans ?? {},
    };
    return detectScheduleRoomConflicts(mockExam);
  }, [form, editingExam]);

  const isPresetSubjectSelected = (subjectName: string, targetLevel: 'Tiểu học' | 'THCS') => {
    if (form.level !== 'Cả hai') {
      return form.subjects.some((s) => s.subjectName.toLowerCase() === subjectName.toLowerCase());
    }
    return form.subjects.some(
      (s) =>
        s.subjectName.toLowerCase() === subjectName.toLowerCase() &&
        s.level === targetLevel
    );
  };

  const togglePresetSubject = (subjectName: string, targetLevel: 'Tiểu học' | 'THCS') => {
    const isBothMode = form.level === 'Cả hai';
    const effectiveLevel: EducationLevel = isBothMode ? targetLevel : form.level;
    const matchesTarget = (s: ExamScheduleItem) =>
      s.subjectName.toLowerCase() === subjectName.toLowerCase() &&
      (!isBothMode || s.level === targetLevel);

    const exists = form.subjects.some(matchesTarget);
    if (exists) {
      if (form.subjects.length === 1) return; // keep at least 1
      setForm({
        ...form,
        subjects: form.subjects.filter((s) => !matchesTarget(s)),
      });
    } else {
      const lastDate =
        form.subjects[form.subjects.length - 1]?.examDate ||
        new Date().toISOString().slice(0, 10);
      const defaultGrade =
        isBothMode || form.grade.toLowerCase().includes('tất cả')
          ? 'Tất cả'
          : form.grade;
      setForm({
        ...form,
        subjects: [
          ...form.subjects,
          createScheduleItem(subjectName, effectiveLevel, defaultGrade, availableSites, lastDate),
        ],
      });
    }
  };

  const handleAddCustomSubject = () => {
    const name = customSubjectInput.trim();
    if (!name) return;
    const isBothMode = form.level === 'Cả hai';
    const targetLevel: EducationLevel = isBothMode ? customSubjectLevel : form.level;

    if (
      form.subjects.some(
        (s) =>
          s.subjectName.toLowerCase() === name.toLowerCase() &&
          (!isBothMode || s.level === targetLevel)
      )
    ) {
      setCustomSubjectInput('');
      return;
    }
    const lastDate =
      form.subjects[form.subjects.length - 1]?.examDate || new Date().toISOString().slice(0, 10);
    const defaultGrade =
      isBothMode || form.grade.toLowerCase().includes('tất cả')
        ? 'Tất cả'
        : form.grade;
    setForm({
      ...form,
      subjects: [
        ...form.subjects,
        createScheduleItem(name, targetLevel, defaultGrade, availableSites, lastDate),
      ],
    });
    setCustomSubjectInput('');
  };

  const updateScheduleRow = (id: string, patch: Partial<ExamScheduleItem>) => {
    setForm({
      ...form,
      subjects: form.subjects.map((s) => (s.id === id ? { ...s, ...patch } : s)),
    });
  };

  const toggleScheduleSite = (id: string, site: ExamSite) => {
    setForm({
      ...form,
      subjects: form.subjects.map((s) => {
        if (s.id !== id) return s;
        const has = s.sites.includes(site);
        const nextSites = has ? s.sites.filter((x) => x !== site) : [...s.sites, site];
        return {
          ...s,
          sites: nextSites.length > 0 ? nextSites : [site],
        };
      }),
    });
  };

  const removeScheduleRow = (id: string) => {
    if (form.subjects.length <= 1) return;
    setForm({
      ...form,
      subjects: form.subjects.filter((s) => s.id !== id),
    });
  };

  const handleSiteModeChange = (nextMode: ExamSiteMode) => {
    const allowed = getSitesForMode(nextMode);
    setForm({
      ...form,
      siteMode: nextMode,
      subjects: form.subjects.map((sub) => {
        const filtered = sub.sites.filter((s) => allowed.includes(s));
        return {
          ...sub,
          sites: filtered.length > 0 ? filtered : [...allowed],
        };
      }),
    });
  };

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!form.name.trim()) {
      setFormError('Vui lòng nhập Tên kỳ thi.');
      return;
    }
    if (form.subjects.length === 0) {
      setFormError('Vui lòng chọn ít nhất 1 môn thi.');
      return;
    }

    const firstSub = form.subjects[0];
    const now = new Date().toISOString();

    const examPayload: Exam = editingExam
      ? {
          ...editingExam,
          name: form.name.trim(),
          schoolYear: form.schoolYear.trim(),
          level: form.level,
          grade: form.grade.trim(),
          organizationMode: form.organizationMode,
          siteMode: form.siteMode,
          expectedCandidates: form.expectedCandidates,
          notes: form.notes.trim(),
          status: form.status,
          subjects: form.subjects,
          subject: form.subjects.map((s) => s.subjectName).join(', '),
          examDate: firstSub.examDate,
          session: firstSub.session,
          startTime: firstSub.startTime,
          endTime: computeEndTime(firstSub.startTime, firstSub.durationMinutes),
          durationMinutes: firstSub.durationMinutes,
          location:
            form.siteMode === 'MAIN_ONLY'
              ? SITE_MAIN
              : form.siteMode === 'YEN_SON_ONLY'
              ? SITE_YEN_SON
              : `${SITE_MAIN} & ${SITE_YEN_SON}`,
          updatedAt: now,
        }
      : {
          id: generateId('exam'),
          name: form.name.trim(),
          schoolYear: form.schoolYear.trim(),
          level: form.level,
          grade: form.grade.trim(),
          organizationMode: form.organizationMode,
          siteMode: form.siteMode,
          subject: form.subjects.map((s) => s.subjectName).join(', '),
          examDate: firstSub.examDate,
          session: firstSub.session,
          startTime: firstSub.startTime,
          endTime: computeEndTime(firstSub.startTime, firstSub.durationMinutes),
          durationMinutes: firstSub.durationMinutes,
          location:
            form.siteMode === 'MAIN_ONLY'
              ? SITE_MAIN
              : form.siteMode === 'YEN_SON_ONLY'
              ? SITE_YEN_SON
              : `${SITE_MAIN} & ${SITE_YEN_SON}`,
          expectedCandidates: form.expectedCandidates,
          notes: form.notes.trim(),
          status: form.status,
          createdAt: now,
          updatedAt: now,
          sbdConfig: defaultSbdForSite(SITE_MAIN),
          sbdBySite: {
            [SITE_MAIN]: defaultSbdForSite(SITE_MAIN),
            [SITE_YEN_SON]: defaultSbdForSite(SITE_YEN_SON),
          },
          roomConfig: {
            method: 'by_max_capacity',
            roomCount: 5,
            maxPerRoom: 20,
            roomPrefix: 'Phòng',
            rooms: [],
            locked: false,
          },
          subjects: form.subjects,
          roomPlans: {},
        };

    await onSaveExam(examPayload);
    onSelectExam(examPayload.id);
    setFormOpen(false);
  };

  const presetPrimary = form.level === 'Tiểu học' || form.level === 'Cả hai';
  const presetSecondary = form.level === 'THCS' || form.level === 'Cả hai';

  return (
    <div className="space-y-6">
      <div className="flex flex-wrap items-center justify-between gap-4 rounded-lg border border-slate-200 bg-white px-5 py-4">
        <div>
          <h2 className="text-base font-semibold text-slate-900">
            Quản lý kỳ thi chung và lịch thi
          </h2>
          <p className="mt-0.5 text-sm text-slate-500">
            Hỗ trợ kỳ thi chung toàn trường với nhiều môn thi, nhiều ngày, nhiều buổi và 2 điểm thi độc lập.
          </p>
        </div>
        <button
          type="button"
          onClick={openCreate}
          className="inline-flex items-center gap-1.5 rounded-md bg-blue-900 px-4 py-2 text-sm font-medium text-white hover:bg-blue-950 whitespace-nowrap shrink-0"
        >
          <Plus className="h-4 w-4" />
          Tạo kỳ thi mới
        </button>
      </div>

      {/* Exams Table */}
      <div className="rounded-lg border border-slate-200 bg-white">
        {exams.length === 0 ? (
          <div className="px-6 py-12 text-center">
            <p className="text-sm font-medium text-slate-700">Chưa có kỳ thi nào</p>
            <p className="mt-1 text-xs text-slate-500">
              Bắt đầu bằng cách tạo kỳ thi chung mới cho Trường TH&amp;THCS Ba Vì.
            </p>
          </div>
        ) : (
          <div className="overflow-x-auto">
            <table className="w-full text-left text-sm">
              <thead className="border-b border-slate-200 bg-slate-50 text-xs font-medium text-slate-600">
                <tr>
                  <th className="px-4 py-3">Kỳ thi</th>
                  <th className="px-4 py-3">Cấp / Khối</th>
                  <th className="px-4 py-3">Môn thi &amp; Lịch thi</th>
                  <th className="px-4 py-3">Điểm thi</th>
                  <th className="px-4 py-3 text-right">Thí sinh</th>
                  <th className="px-4 py-3">Trạng thái</th>
                  <th className="px-4 py-3 text-right">Thao tác</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100">
                {exams.map((rawExam) => {
                  const exam = normalizeExam(rawExam);
                  const actualCount = allStudents.filter((s) => s.examId === exam.id).length;
                  const isActive = exam.id === activeExamId;
                  const subjectsList = exam.subjects || [];
                  const conflicts = detectScheduleRoomConflicts(exam);

                  return (
                    <tr
                      key={exam.id}
                      className={isActive ? 'bg-blue-50/40' : 'hover:bg-slate-50/70'}
                    >
                      <td className="px-4 py-3">
                        <div className="font-medium text-slate-900">{exam.name}</div>
                        <div className="text-xs text-slate-500">
                          {exam.schoolYear} ·{' '}
                          {exam.organizationMode === 'school_wide'
                            ? 'Kỳ thi chung toàn trường'
                            : 'Kỳ thi đơn lẻ'}
                        </div>
                        {conflicts.length > 0 && (
                          <div className="mt-1 inline-flex items-center gap-1 text-xs font-medium text-amber-700">
                            <AlertTriangle className="h-3.5 w-3.5" />
                            {conflicts.length} cảnh báo trùng lịch/phòng
                          </div>
                        )}
                      </td>
                      <td className="px-4 py-3 text-slate-700">
                        <div>{exam.level}</div>
                        <div className="text-xs text-slate-500">{exam.grade}</div>
                      </td>
                      <td className="px-4 py-3 text-xs text-slate-700">
                        <div className="font-medium text-slate-900">
                          {subjectsList.length} môn:{' '}
                          {subjectsList.map(formatScheduleSubjectLabel).join(', ')}
                        </div>
                        <div className="text-slate-500 font-mono-num">
                          {Array.from(new Set(subjectsList.map((s) => formatDateVN(s.examDate)))).join(' · ')}
                        </div>
                      </td>
                      <td className="px-4 py-3 text-xs text-slate-700">
                        {exam.siteMode === 'MAIN_ONLY'
                          ? SITE_MAIN
                          : exam.siteMode === 'YEN_SON_ONLY'
                          ? SITE_YEN_SON
                          : 'Cả hai điểm thi'}
                      </td>
                      <td className="px-4 py-3 text-right font-mono-num text-slate-800">
                        {actualCount} / {exam.expectedCandidates}
                      </td>
                      <td className="px-4 py-3 text-xs font-medium">
                        <span
                          className={
                            exam.status === 'Đang thực hiện'
                              ? 'text-blue-800'
                              : exam.status === 'Đã hoàn thành'
                              ? 'text-emerald-700'
                              : 'text-amber-700'
                          }
                        >
                          {exam.status}
                        </span>
                      </td>
                      <td className="px-4 py-3">
                        <div className="flex items-center justify-end gap-1.5">
                          <button
                            type="button"
                            onClick={() => onSelectExam(exam.id)}
                            className={`rounded px-2.5 py-1 text-xs font-medium whitespace-nowrap shrink-0 ${
                              isActive
                                ? 'bg-blue-900 text-white'
                                : 'border border-slate-300 bg-white text-slate-700 hover:bg-slate-50'
                            }`}
                          >
                            {isActive ? 'Đang chọn' : 'Chọn'}
                          </button>
                          <button
                            type="button"
                            onClick={() => setDetailExam(exam)}
                            title="Xem chi tiết lịch thi"
                            className="rounded p-1.5 text-slate-500 hover:bg-slate-100 hover:text-slate-900"
                          >
                            <Eye className="h-4 w-4" />
                          </button>
                          <button
                            type="button"
                            onClick={() => openEdit(exam)}
                            title="Chỉnh sửa kỳ thi & lịch thi"
                            className="rounded p-1.5 text-slate-500 hover:bg-slate-100 hover:text-slate-900"
                          >
                            <Pencil className="h-4 w-4" />
                          </button>
                          <button
                            type="button"
                            onClick={() => onDuplicateExam(exam)}
                            title="Sao chép kỳ thi"
                            className="rounded p-1.5 text-slate-500 hover:bg-slate-100 hover:text-slate-900"
                          >
                            <Copy className="h-4 w-4" />
                          </button>
                          <button
                            type="button"
                            onClick={() => onExportExamJson(exam.id)}
                            title="Sao lưu kỳ thi (JSON)"
                            className="rounded p-1.5 text-slate-500 hover:bg-slate-100 hover:text-slate-900"
                          >
                            <Download className="h-4 w-4" />
                          </button>
                          <button
                            type="button"
                            onClick={() => setDeleteTarget(exam)}
                            title="Xóa kỳ thi"
                            className="rounded p-1.5 text-red-600 hover:bg-red-50"
                          >
                            <Trash2 className="h-4 w-4" />
                          </button>
                        </div>
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
        )}
      </div>

      {/* Create / Edit School-Wide Exam Modal */}
      {formOpen && (
        <div className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/50 p-4">
          <div className="max-h-[94vh] w-full max-w-5xl overflow-y-auto rounded-lg border border-slate-200 bg-white p-6 shadow-xl">
            <div className="flex items-center justify-between border-b border-slate-200 pb-3">
              <h3 className="text-base font-semibold text-slate-900">
                {editingExam
                  ? 'Chỉnh sửa kỳ thi & lịch thi các môn'
                  : 'Tạo kỳ thi mới (Kỳ thi chung / Nhiều điểm thi)'}
              </h3>
              <button
                type="button"
                onClick={() => setFormOpen(false)}
                className="rounded p-1 text-slate-400 hover:bg-slate-100 hover:text-slate-700"
              >
                <X className="h-4 w-4" />
              </button>
            </div>

            <form onSubmit={handleSubmit} className="mt-4 space-y-6">
              {formError && (
                <div className="rounded-md border border-red-200 bg-red-50 px-3 py-2 text-xs font-medium text-red-700">
                  {formError}
                </div>
              )}

              {/* Section 1: Thông tin chung */}
              <div className="space-y-4">
                <h4 className="text-xs font-semibold uppercase tracking-wide text-slate-500">
                  1. Thông tin chung của kỳ thi
                </h4>
                <div className="grid grid-cols-1 gap-4 sm:grid-cols-3">
                  <div className="sm:col-span-2">
                    <label className="block text-xs font-medium text-slate-700">
                      Tên kỳ thi <span className="text-red-600">*</span>
                    </label>
                    <input
                      type="text"
                      required
                      value={form.name}
                      onChange={(e) => setForm({ ...form, name: e.target.value })}
                      placeholder="Ví dụ: Kỳ thi kiểm tra cuối học kỳ I toàn trường"
                      className="mt-1 w-full rounded-md border border-slate-300 px-3 py-2 text-sm focus:border-blue-800 focus:outline-none"
                    />
                  </div>

                  <div>
                    <label className="block text-xs font-medium text-slate-700">Năm học</label>
                    <input
                      type="text"
                      value={form.schoolYear}
                      onChange={(e) => setForm({ ...form, schoolYear: e.target.value })}
                      className="mt-1 w-full rounded-md border border-slate-300 px-3 py-2 text-sm focus:border-blue-800 focus:outline-none"
                    />
                  </div>

                  <div>
                    <label className="block text-xs font-medium text-slate-700">Hình thức tổ chức</label>
                    <select
                      value={form.organizationMode}
                      onChange={(e) =>
                        setForm({ ...form, organizationMode: e.target.value as ExamOrganizationMode })
                      }
                      className="mt-1 w-full rounded-md border border-slate-300 bg-white px-3 py-2 text-sm focus:border-blue-800 focus:outline-none"
                    >
                      <option value="school_wide">Kỳ thi chung toàn trường</option>
                      <option value="single">Kỳ thi đơn lẻ</option>
                    </select>
                  </div>

                  <div>
                    <label className="block text-xs font-medium text-slate-700">Cấp học</label>
                    <select
                      value={form.level}
                      onChange={(e) => setForm({ ...form, level: e.target.value as EducationLevel })}
                      className="mt-1 w-full rounded-md border border-slate-300 bg-white px-3 py-2 text-sm focus:border-blue-800 focus:outline-none"
                    >
                      <option value="Tiểu học">Tiểu học</option>
                      <option value="THCS">THCS</option>
                      <option value="Cả hai">Cả hai (Tiểu học &amp; THCS)</option>
                    </select>
                  </div>

                  <div>
                    <label className="block text-xs font-medium text-slate-700">
                      Khối lớp tham gia
                    </label>
                    <input
                      type="text"
                      value={form.grade}
                      onChange={(e) => setForm({ ...form, grade: e.target.value })}
                      placeholder="Ví dụ: Khối 6, 7, 8, 9 hoặc Tất cả"
                      className="mt-1 w-full rounded-md border border-slate-300 px-3 py-2 text-sm focus:border-blue-800 focus:outline-none"
                    />
                  </div>

                  <div>
                    <label className="block text-xs font-medium text-slate-700">
                      Điểm thi tổ chức
                    </label>
                    <select
                      value={form.siteMode}
                      onChange={(e) => handleSiteModeChange(e.target.value as ExamSiteMode)}
                      className="mt-1 w-full rounded-md border border-slate-300 bg-white px-3 py-2 text-sm focus:border-blue-800 focus:outline-none"
                    >
                      <option value="BOTH">Tổ chức đồng thời tại cả hai điểm thi</option>
                      <option value="MAIN_ONLY">Chỉ tổ chức tại {SITE_MAIN}</option>
                      <option value="YEN_SON_ONLY">Chỉ tổ chức tại PHÂN HIỆU YÊN SƠN</option>
                    </select>
                  </div>

                  <div>
                    <label className="block text-xs font-medium text-slate-700">
                      Số lượng thí sinh dự kiến
                    </label>
                    <input
                      type="number"
                      min={0}
                      value={form.expectedCandidates}
                      onChange={(e) =>
                        setForm({ ...form, expectedCandidates: Number(e.target.value) || 0 })
                      }
                      className="mt-1 w-full rounded-md border border-slate-300 px-3 py-2 text-sm font-mono-num focus:border-blue-800 focus:outline-none"
                    />
                  </div>

                  <div>
                    <label className="block text-xs font-medium text-slate-700">Trạng thái</label>
                    <select
                      value={form.status}
                      onChange={(e) => setForm({ ...form, status: e.target.value as ExamStatus })}
                      className="mt-1 w-full rounded-md border border-slate-300 bg-white px-3 py-2 text-sm focus:border-blue-800 focus:outline-none"
                    >
                      <option value="Đang chuẩn bị">Đang chuẩn bị</option>
                      <option value="Đang thực hiện">Đang thực hiện</option>
                      <option value="Đã hoàn thành">Đã hoàn thành</option>
                    </select>
                  </div>

                  <div className="sm:col-span-3">
                    <label className="block text-xs font-medium text-slate-700">Ghi chú</label>
                    <input
                      type="text"
                      value={form.notes}
                      onChange={(e) => setForm({ ...form, notes: e.target.value })}
                      placeholder="Ghi chú chung của kỳ thi..."
                      className="mt-1 w-full rounded-md border border-slate-300 px-3 py-2 text-sm focus:border-blue-800 focus:outline-none"
                    />
                  </div>
                </div>
              </div>

              {/* Section 2: Danh sách chọn môn thi */}
              <div className="space-y-3 border-t border-slate-200 pt-4">
                <h4 className="text-xs font-semibold uppercase tracking-wide text-slate-500">
                  2. Chọn danh sách môn thi ({form.subjects.length} môn đã chọn)
                </h4>

                {presetPrimary && (
                  <div>
                    <div className="text-xs font-medium text-slate-700 mb-1.5">
                      Cấp Tiểu học:
                      {form.level === 'Cả hai' && (
                        <span className="ml-1.5 font-normal text-slate-500">
                          (Chọn độc lập với cấp THCS)
                        </span>
                      )}
                    </div>
                    <div className="flex flex-wrap gap-2">
                      {PRIMARY_SUBJECTS.map((sub) => {
                        const selected = isPresetSubjectSelected(sub, 'Tiểu học');
                        return (
                          <button
                            key={`th_${sub}`}
                            type="button"
                            onClick={() => togglePresetSubject(sub, 'Tiểu học')}
                            className={`inline-flex items-center gap-1 rounded-md border px-2.5 py-1 text-xs font-medium transition-colors ${
                              selected
                                ? 'border-blue-900 bg-blue-900 text-white'
                                : 'border-slate-300 bg-white text-slate-700 hover:bg-slate-50'
                            }`}
                          >
                            {selected && <Check className="h-3 w-3" />}
                            {sub}
                          </button>
                        );
                      })}
                    </div>
                  </div>
                )}

                {presetSecondary && (
                  <div>
                    <div className="text-xs font-medium text-slate-700 mb-1.5">
                      Cấp THCS:
                      {form.level === 'Cả hai' && (
                        <span className="ml-1.5 font-normal text-slate-500">
                          (Chọn độc lập với cấp Tiểu học)
                        </span>
                      )}
                    </div>
                    <div className="flex flex-wrap gap-2">
                      {SECONDARY_SUBJECTS.map((sub) => {
                        const selected = isPresetSubjectSelected(sub, 'THCS');
                        return (
                          <button
                            key={`thcs_${sub}`}
                            type="button"
                            onClick={() => togglePresetSubject(sub, 'THCS')}
                            className={`inline-flex items-center gap-1 rounded-md border px-2.5 py-1 text-xs font-medium transition-colors ${
                              selected
                                ? 'border-blue-900 bg-blue-900 text-white'
                                : 'border-slate-300 bg-white text-slate-700 hover:bg-slate-50'
                            }`}
                          >
                            {selected && <Check className="h-3 w-3" />}
                            {sub}
                          </button>
                        );
                      })}
                    </div>
                  </div>
                )}

                {/* Add custom subject */}
                <div className="flex flex-wrap items-center gap-2 pt-1">
                  <input
                    type="text"
                    value={customSubjectInput}
                    onChange={(e) => setCustomSubjectInput(e.target.value)}
                    placeholder="Nhập tên môn học khác nếu chưa có trong danh sách..."
                    className="w-72 rounded-md border border-slate-300 px-3 py-1.5 text-xs focus:border-blue-800 focus:outline-none"
                  />
                  {form.level === 'Cả hai' && (
                    <select
                      value={customSubjectLevel}
                      onChange={(e) =>
                        setCustomSubjectLevel(e.target.value as 'Tiểu học' | 'THCS')
                      }
                      className="rounded-md border border-slate-300 bg-white px-2.5 py-1.5 text-xs font-medium focus:border-blue-800 focus:outline-none"
                    >
                      <option value="Tiểu học">Cấp Tiểu học</option>
                      <option value="THCS">Cấp THCS</option>
                    </select>
                  )}
                  <button
                    type="button"
                    onClick={handleAddCustomSubject}
                    className="inline-flex items-center gap-1 rounded-md border border-slate-300 bg-slate-50 px-3 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-100"
                  >
                    <Plus className="h-3.5 w-3.5" />
                    Thêm môn thi
                  </button>
                </div>
              </div>

              {/* Section 3: Bảng thiết lập lịch thi riêng cho từng môn */}
              <div className="space-y-3 border-t border-slate-200 pt-4">
                <div className="flex items-center justify-between">
                  <h4 className="text-xs font-semibold uppercase tracking-wide text-slate-500">
                    3. Thiết lập lịch thi riêng cho từng môn
                  </h4>
                  <span className="text-xs text-slate-500">
                    Mỗi môn có thể chọn ngày, buổi và điểm thi riêng
                  </span>
                </div>

                {scheduleConflicts.length > 0 && (
                  <div className="rounded-md border border-amber-300 bg-amber-50 p-3 space-y-1">
                    {scheduleConflicts.map((c, idx) => (
                      <div key={idx} className="flex items-start gap-2 text-xs font-medium text-amber-800">
                        <AlertTriangle className="mt-0.5 h-3.5 w-3.5 shrink-0" />
                        <span>{c.message}</span>
                      </div>
                    ))}
                  </div>
                )}

                <div className="overflow-x-auto rounded-md border border-slate-200">
                  <table className="w-full text-left text-xs">
                    <thead className="border-b border-slate-200 bg-slate-50 font-medium text-slate-700">
                      <tr>
                        <th className="px-2.5 py-2 text-center">STT</th>
                        <th className="px-2.5 py-2">Môn thi</th>
                        <th className="px-2.5 py-2">Cấp học</th>
                        <th className="px-2.5 py-2">Khối lớp</th>
                        <th className="px-2.5 py-2">Ngày thi</th>
                        <th className="px-2.5 py-2">Buổi thi</th>
                        <th className="px-2.5 py-2">Giờ BĐ</th>
                        <th className="px-2.5 py-2">Phút</th>
                        <th className="px-2.5 py-2">Địa điểm thi</th>
                        <th className="px-2.5 py-2 text-center">Xóa</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-100">
                      {form.subjects.map((sub, idx) => (
                        <tr key={sub.id}>
                          <td className="px-2.5 py-2 text-center font-mono-num">{idx + 1}</td>
                          <td className="px-2.5 py-2">
                            <input
                              type="text"
                              value={sub.subjectName}
                              onChange={(e) =>
                                updateScheduleRow(sub.id, { subjectName: e.target.value })
                              }
                              className="w-32 rounded border border-slate-300 px-2 py-1 text-xs font-medium"
                            />
                          </td>
                          <td className="px-2.5 py-2">
                            <select
                              value={sub.level}
                              onChange={(e) =>
                                updateScheduleRow(sub.id, {
                                  level: e.target.value as EducationLevel,
                                })
                              }
                              className="rounded border border-slate-300 bg-white px-2 py-1 text-xs font-medium"
                            >
                              <option value="Tiểu học">Tiểu học</option>
                              <option value="THCS">THCS</option>
                              {sub.level === 'Cả hai' && <option value="Cả hai">Cả hai</option>}
                            </select>
                          </td>
                          <td className="px-2.5 py-2">
                            <input
                              type="text"
                              value={sub.grade}
                              onChange={(e) => updateScheduleRow(sub.id, { grade: e.target.value })}
                              placeholder="Khối 9 / Tất cả"
                              className="w-28 rounded border border-slate-300 px-2 py-1 text-xs"
                            />
                          </td>
                          <td className="px-2.5 py-2">
                            <input
                              type="date"
                              value={sub.examDate}
                              onChange={(e) => updateScheduleRow(sub.id, { examDate: e.target.value })}
                              className="rounded border border-slate-300 px-2 py-1 text-xs font-mono-num"
                            />
                          </td>
                          <td className="px-2.5 py-2">
                            <select
                              value={normalizeSessionLabel(sub.session)}
                              onChange={(e) =>
                                updateScheduleRow(sub.id, {
                                  session: e.target.value as ExamSession,
                                })
                              }
                              className="rounded border border-slate-300 bg-white px-2 py-1 text-xs"
                            >
                              <option value="Buổi sáng">Buổi sáng</option>
                              <option value="Buổi chiều">Buổi chiều</option>
                              <option value="Buổi tối">Buổi tối</option>
                            </select>
                          </td>
                          <td className="px-2.5 py-2">
                            <input
                              type="time"
                              value={sub.startTime}
                              onChange={(e) =>
                                updateScheduleRow(sub.id, { startTime: e.target.value })
                              }
                              className="rounded border border-slate-300 px-2 py-1 text-xs font-mono-num"
                            />
                          </td>
                          <td className="px-2.5 py-2">
                            <input
                              type="number"
                              min={15}
                              max={300}
                              value={sub.durationMinutes}
                              onChange={(e) =>
                                updateScheduleRow(sub.id, {
                                  durationMinutes: Number(e.target.value) || 60,
                                })
                              }
                              className="w-16 rounded border border-slate-300 px-2 py-1 text-center text-xs font-mono-num"
                            />
                          </td>
                          <td className="px-2.5 py-2">
                            <div className="flex flex-col gap-1">
                              {availableSites.map((site) => (
                                <label
                                  key={site}
                                  className="inline-flex items-center gap-1.5 text-[11px] whitespace-nowrap"
                                >
                                  <input
                                    type="checkbox"
                                    checked={sub.sites.includes(site)}
                                    onChange={() => toggleScheduleSite(sub.id, site)}
                                    className="h-3.5 w-3.5 rounded border-slate-300"
                                  />
                                  <span>{site === SITE_MAIN ? 'Trường chính - Hợp nhất' : 'Yên Sơn'}</span>
                                </label>
                              ))}
                            </div>
                          </td>
                          <td className="px-2.5 py-2 text-center">
                            <button
                              type="button"
                              disabled={form.subjects.length <= 1}
                              onClick={() => removeScheduleRow(sub.id)}
                              className="rounded p-1 text-red-600 hover:bg-red-50 disabled:opacity-30"
                            >
                              <Trash2 className="h-3.5 w-3.5" />
                            </button>
                          </td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              </div>

              <div className="flex items-center justify-end gap-3 border-t border-slate-200 pt-4">
                <button
                  type="button"
                  onClick={() => setFormOpen(false)}
                  className="rounded-md border border-slate-300 bg-white px-4 py-2 text-sm font-medium text-slate-700 hover:bg-slate-50"
                >
                  Hủy bỏ
                </button>
                <button
                  type="submit"
                  className="rounded-md bg-blue-900 px-4 py-2 text-sm font-medium text-white hover:bg-blue-950"
                >
                  {editingExam ? 'Lưu thay đổi kỳ thi' : 'Lưu & Tạo kỳ thi'}
                </button>
              </div>
            </form>
          </div>
        </div>
      )}

      {/* Detail View Modal */}
      {detailExam && (
        <div className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/50 p-4">
          <div className="max-h-[90vh] w-full max-w-2xl overflow-y-auto rounded-lg border border-slate-200 bg-white p-6 shadow-xl">
            <div className="flex items-center justify-between border-b border-slate-200 pb-3">
              <h3 className="text-base font-semibold text-slate-900">Chi tiết kỳ thi &amp; lịch thi</h3>
              <button
                type="button"
                onClick={() => setDetailExam(null)}
                className="rounded p-1 text-slate-400 hover:bg-slate-100 hover:text-slate-700"
              >
                <X className="h-4 w-4" />
              </button>
            </div>
            <dl className="mt-4 grid grid-cols-2 gap-x-4 gap-y-3 text-sm">
              <div className="col-span-2">
                <dt className="text-xs text-slate-500">Tên kỳ thi</dt>
                <dd className="font-semibold text-slate-900">{detailExam.name}</dd>
              </div>
              <div>
                <dt className="text-xs text-slate-500">Năm học / Hình thức</dt>
                <dd className="text-slate-800">
                  {detailExam.schoolYear} ·{' '}
                  {detailExam.organizationMode === 'school_wide'
                    ? 'Kỳ thi chung toàn trường'
                    : 'Kỳ thi đơn lẻ'}
                </dd>
              </div>
              <div>
                <dt className="text-xs text-slate-500">Cấp học / Khối lớp</dt>
                <dd className="text-slate-800">
                  {detailExam.level} · {detailExam.grade}
                </dd>
              </div>
            </dl>

            <div className="mt-5">
              <h4 className="text-xs font-semibold uppercase tracking-wide text-slate-500">
                Lịch thi các môn
              </h4>
              <div className="mt-2 overflow-x-auto rounded border border-slate-200">
                <table className="w-full text-left text-xs">
                  <thead className="border-b border-slate-200 bg-slate-50 font-medium text-slate-700">
                    <tr>
                      <th className="px-3 py-2">STT</th>
                      <th className="px-3 py-2">Môn thi</th>
                      <th className="px-3 py-2">Cấp / Khối</th>
                      <th className="px-3 py-2">Ngày &amp; Buổi</th>
                      <th className="px-3 py-2">Giờ</th>
                      <th className="px-3 py-2">Điểm thi</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100">
                    {(detailExam.subjects || []).map((s, idx) => (
                      <tr key={s.id}>
                        <td className="px-3 py-2 font-mono-num">{idx + 1}</td>
                        <td className="px-3 py-2 font-medium text-slate-900">{s.subjectName}</td>
                        <td className="px-3 py-2">
                          {s.level} · {s.grade}
                        </td>
                        <td className="px-3 py-2 font-mono-num">
                          {formatDateVN(s.examDate)} ({normalizeSessionLabel(s.session)})
                        </td>
                        <td className="px-3 py-2 font-mono-num">
                          {s.startTime} ({s.durationMinutes}p)
                        </td>
                        <td className="px-3 py-2">{s.sites.join(', ')}</td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>

            <div className="mt-6 flex justify-end">
              <button
                type="button"
                onClick={() => setDetailExam(null)}
                className="rounded-md bg-blue-900 px-4 py-2 text-sm font-medium text-white hover:bg-blue-950"
              >
                Đóng
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Delete Confirmation */}
      <ConfirmDialog
        open={Boolean(deleteTarget)}
        danger
        title="Xác nhận xóa kỳ thi"
        description={`Bạn sắp xóa kỳ thi "${deleteTarget?.name || ''}" cùng toàn bộ danh sách thí sinh, số báo danh, phòng thi và phiếu đã tạo của kỳ thi này. Hành động này không thể hoàn tác.`}
        confirmLabel="Xóa kỳ thi"
        onCancel={() => setDeleteTarget(null)}
        onConfirm={async () => {
          if (deleteTarget) {
            await onDeleteExam(deleteTarget.id);
            setDeleteTarget(null);
          }
        }}
      />
    </div>
  );
}
