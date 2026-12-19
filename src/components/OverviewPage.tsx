import { useMemo, useState } from 'react';
import { ArrowRight, CheckCircle2, Circle, FolderArchive, Plus } from 'lucide-react';
import type { Exam, ExamSite, FormRecord, NavSection, Student } from '../types/exam';
import { formatDateVN } from '../utils/examAlgorithms';
import {
  formatScheduleSubjectLabel,
  getPlanKey,
  getSitesForMode,
  normalizeExam,
  normalizeSessionLabel,
  SITE_MAIN,
  SITE_YEN_SON,
} from '../utils/examDefaults';

interface OverviewPageProps {
  exams: Exam[];
  allStudents: Student[];
  formRecordsCount: number;
  activeExam: Exam | null;
  activeExamStudents: Student[];
  activeExamForms: FormRecord[];
  onSelectExam: (examId: string) => void;
  onNavigate: (section: NavSection) => void;
  onOpenNewExam: () => void;
  onOpenBundleExport: () => void;
}

function countExamRooms(exam: Exam): number {
  const norm = normalizeExam(exam);
  const planValues = Object.values(norm.roomPlans ?? {});
  if (planValues.length > 0) {
    return planValues.reduce((sum, p) => sum + p.rooms.length, 0);
  }
  return norm.roomConfig?.rooms?.length || 0;
}

export function OverviewPage({
  exams,
  allStudents,
  formRecordsCount,
  activeExam,
  activeExamStudents,
  activeExamForms,
  onSelectExam,
  onNavigate,
  onOpenNewExam,
  onOpenBundleExport,
}: OverviewPageProps) {
  const [filterSubjectId, setFilterSubjectId] = useState<string>('ALL');
  const [filterDate, setFilterDate] = useState<string>('ALL');
  const [filterSite, setFilterSite] = useState<string>('ALL');

  const normalizedActive = useMemo(
    () => (activeExam ? normalizeExam(activeExam) : null),
    [activeExam]
  );

  const totalExams = exams.length;
  const inProgressExams = exams.filter((e) => e.status === 'Đang thực hiện').length;
  const totalCandidates = allStudents.length;
  const totalRooms = exams.reduce((sum, e) => sum + countExamRooms(e), 0);

  const metrics = [
    { label: 'Tổng số kỳ thi', value: totalExams, note: 'Lưu trữ cục bộ' },
    { label: 'Kỳ thi đang thực hiện', value: inProgressExams, note: 'Đang tổ chức' },
    { label: 'Tổng số thí sinh', value: totalCandidates, note: 'Trên tất cả kỳ thi' },
    { label: 'Tổng số phòng thi', value: totalRooms, note: 'Đã thiết lập' },
    { label: 'Tổng số phiếu đã tạo', value: formRecordsCount, note: 'Biểu mẫu & xuất file' },
  ];

  // Multi-site overview statistics for selected exam
  const schoolWideStats = useMemo(() => {
    if (!normalizedActive) return null;
    const subjects = normalizedActive.subjects ?? [];
    const plans = normalizedActive.roomPlans ?? {};

    const uniqueDates = Array.from(new Set(subjects.map((s) => s.examDate).filter(Boolean))).sort();

    const filteredSubjects = subjects.filter((sub) => {
      if (filterSubjectId !== 'ALL' && sub.id !== filterSubjectId) return false;
      if (filterDate !== 'ALL' && sub.examDate !== filterDate) return false;
      if (filterSite !== 'ALL' && !sub.sites.includes(filterSite as ExamSite)) return false;
      return true;
    });

    const filteredDates = new Set(filteredSubjects.map((s) => s.examDate).filter(Boolean));
    const filteredSessions = new Set(
      filteredSubjects.map((s) => `${s.examDate}__${normalizeSessionLabel(s.session)}`)
    );

    const calcSiteStats = (site: ExamSite) => {
      const siteStudents = activeExamStudents.filter((s) => s.site === site).length;
      const siteSubjects = filteredSubjects.filter((sub) => sub.sites.includes(site));
      const siteRooms = siteSubjects.reduce((sum, sub) => {
        const p = plans[getPlanKey(sub.id, site)];
        return sum + (p?.rooms.length || 0);
      }, 0);
      const siteSessions = new Set(
        siteSubjects.map((sub) => `${sub.examDate}__${normalizeSessionLabel(sub.session)}`)
      );
      return {
        students: siteStudents,
        rooms: siteRooms,
        subjects: siteSubjects.length,
        shifts: siteSessions.size,
      };
    };

    const mainStats = calcSiteStats(SITE_MAIN);
    const yenSonStats = calcSiteStats(SITE_YEN_SON);

    const totalFilteredStudents =
      filterSite === SITE_MAIN
        ? mainStats.students
        : filterSite === SITE_YEN_SON
        ? yenSonStats.students
        : activeExamStudents.length;

    const totalFilteredRooms =
      filterSite === SITE_MAIN
        ? mainStats.rooms
        : filterSite === SITE_YEN_SON
        ? yenSonStats.rooms
        : mainStats.rooms + yenSonStats.rooms;

    return {
      allSubjects: subjects,
      uniqueDates,
      subjectCount: filteredSubjects.length,
      studentCount: totalFilteredStudents,
      roomCount: totalFilteredRooms,
      dayCount: filteredDates.size,
      sessionCount: filteredSessions.size,
      mainStats,
      yenSonStats,
    };
  }, [normalizedActive, activeExamStudents, filterSubjectId, filterDate, filterSite]);

  const hasStudents = activeExamStudents.length > 0;
  const activeSites = normalizedActive ? getSitesForMode(normalizedActive.siteMode) : [SITE_MAIN];
  const hasSbd =
    hasStudents &&
    activeExamStudents.every((s) => Boolean(s.sbd)) &&
    activeSites.some((site) => Boolean(normalizedActive?.sbdBySite?.[site]?.confirmed));
  const hasRooms =
    hasStudents &&
    Object.values(normalizedActive?.roomPlans ?? {}).some((p) => p.rooms.length > 0);

  const workflowSteps: { title: string; done: boolean; target: NavSection; detail: string }[] = [
    {
      title: '1. Tạo kỳ thi & Lịch thi chung',
      done: Boolean(normalizedActive),
      target: 'exams',
      detail: normalizedActive
        ? `${normalizedActive.name} · ${normalizedActive.subjects?.length || 1} môn`
        : 'Chưa chọn kỳ thi',
    },
    {
      title: '2. Tải danh sách học sinh',
      done: hasStudents,
      target: 'students',
      detail: hasStudents ? `${activeExamStudents.length} thí sinh` : 'Chưa nhập danh sách',
    },
    {
      title: '3. Đánh số báo danh theo điểm',
      done: hasSbd,
      target: 'sbd',
      detail: hasSbd ? 'Đã xác nhận SBD' : 'Chưa xác nhận SBD',
    },
    {
      title: '4. Chia phòng theo môn & điểm',
      done: hasRooms,
      target: 'rooms',
      detail: hasRooms ? `${countExamRooms(normalizedActive!)} lượt phòng thi` : 'Chưa chia phòng',
    },
    {
      title: '5. Danh sách thí sinh dự thi',
      done: hasRooms,
      target: 'attendance',
      detail: hasRooms ? 'Sẵn sàng in & xuất file' : 'Chờ chia phòng',
    },
    {
      title: '6. Phiếu thu bài & Phiếu chấm bài',
      done: activeExamForms.length > 0,
      target: 'submission',
      detail:
        activeExamForms.length > 0
          ? `${activeExamForms.length} lượt lập / xuất phiếu`
          : 'Lập phiếu theo từng điểm thi',
    },
  ];

  return (
    <div className="space-y-6">
      {/* KPI Row - 5 global indicators */}
      <div className="grid grid-cols-1 gap-4 sm:grid-cols-2 lg:grid-cols-5">
        {metrics.map((m) => (
          <div key={m.label} className="rounded-lg border border-slate-200 bg-white px-4 py-4">
            <p className="text-xs font-medium text-slate-500">{m.label}</p>
            <p className="mt-2 font-mono-num text-2xl font-semibold text-slate-900">
              {m.value.toLocaleString('vi-VN')}
            </p>
            <p className="mt-1 text-xs text-slate-400">{m.note}</p>
          </div>
        ))}
      </div>

      {/* School-wide Multi-Site Exam Overview Section */}
      {normalizedActive && schoolWideStats && (
        <div className="rounded-lg border border-slate-200 bg-white p-5 space-y-5">
          <div className="flex flex-wrap items-center justify-between gap-4 border-b border-slate-100 pb-4">
            <div>
              <h2 className="text-base font-semibold text-slate-900">
                Tổng quan kỳ thi chung: {normalizedActive.name}
              </h2>
              <p className="mt-0.5 text-xs text-slate-500">
                Năm học {normalizedActive.schoolYear} · Cấp học: {normalizedActive.level} · Theo dõi độc lập theo từng điểm thi
              </p>
            </div>

            <div className="flex flex-wrap items-center gap-2">
              <select
                value={filterSubjectId}
                onChange={(e) => setFilterSubjectId(e.target.value)}
                aria-label="Lọc theo môn thi"
                className="rounded-md border border-slate-300 bg-white px-2.5 py-1.5 text-xs"
              >
                <option value="ALL">Tất cả môn thi ({schoolWideStats.allSubjects.length})</option>
                {schoolWideStats.allSubjects.map((sub) => (
                  <option key={sub.id} value={sub.id}>
                    {formatScheduleSubjectLabel(sub)} ({formatDateVN(sub.examDate)})
                  </option>
                ))}
              </select>

              <select
                value={filterDate}
                onChange={(e) => setFilterDate(e.target.value)}
                aria-label="Lọc theo ngày thi"
                className="rounded-md border border-slate-300 bg-white px-2.5 py-1.5 text-xs font-mono-num"
              >
                <option value="ALL">Tất cả ngày thi</option>
                {schoolWideStats.uniqueDates.map((d) => (
                  <option key={d} value={d}>
                    {formatDateVN(d)}
                  </option>
                ))}
              </select>

              <select
                value={filterSite}
                onChange={(e) => setFilterSite(e.target.value)}
                aria-label="Lọc theo điểm thi"
                className="rounded-md border border-slate-300 bg-white px-2.5 py-1.5 text-xs"
              >
                <option value="ALL">Cả hai điểm thi</option>
                <option value={SITE_MAIN}>{SITE_MAIN}</option>
                <option value={SITE_YEN_SON}>{SITE_YEN_SON}</option>
              </select>
            </div>
          </div>

          {/* 5 General Metrics for Selected Exam */}
          <div className="grid grid-cols-2 gap-3 sm:grid-cols-5">
            <div className="rounded-md border border-slate-200 bg-slate-50/70 px-3.5 py-3">
              <p className="text-xs text-slate-500">Tổng số môn thi</p>
              <p className="mt-1 font-mono-num text-xl font-semibold text-slate-900">
                {schoolWideStats.subjectCount}
              </p>
            </div>
            <div className="rounded-md border border-slate-200 bg-slate-50/70 px-3.5 py-3">
              <p className="text-xs text-slate-500">Tổng số thí sinh</p>
              <p className="mt-1 font-mono-num text-xl font-semibold text-blue-900">
                {schoolWideStats.studentCount}
              </p>
            </div>
            <div className="rounded-md border border-slate-200 bg-slate-50/70 px-3.5 py-3">
              <p className="text-xs text-slate-500">Tổng số phòng thi</p>
              <p className="mt-1 font-mono-num text-xl font-semibold text-slate-900">
                {schoolWideStats.roomCount}
              </p>
            </div>
            <div className="rounded-md border border-slate-200 bg-slate-50/70 px-3.5 py-3">
              <p className="text-xs text-slate-500">Số ngày tổ chức thi</p>
              <p className="mt-1 font-mono-num text-xl font-semibold text-slate-900">
                {schoolWideStats.dayCount}
              </p>
            </div>
            <div className="rounded-md border border-slate-200 bg-slate-50/70 px-3.5 py-3">
              <p className="text-xs text-slate-500">Số buổi thi</p>
              <p className="mt-1 font-mono-num text-xl font-semibold text-slate-900">
                {schoolWideStats.sessionCount}
              </p>
            </div>
          </div>

          {/* Breakdown by Site */}
          <div className="grid grid-cols-1 gap-4 md:grid-cols-2">
            {(
              [
                { title: SITE_MAIN, data: schoolWideStats.mainStats },
                { title: SITE_YEN_SON, data: schoolWideStats.yenSonStats },
              ] as const
            ).map((siteBlock) => (
              <div
                key={siteBlock.title}
                className="rounded-md border border-slate-200 bg-white p-4"
              >
                <div className="flex items-center justify-between border-b border-slate-100 pb-2.5">
                  <h3 className="text-sm font-semibold text-blue-900">{siteBlock.title}</h3>
                  <span className="text-xs text-slate-500">Dữ liệu độc lập</span>
                </div>
                <div className="mt-3 grid grid-cols-4 gap-3 text-center">
                  <div>
                    <div className="text-xs text-slate-500">Thí sinh</div>
                    <div className="mt-0.5 font-mono-num text-lg font-semibold text-slate-900">
                      {siteBlock.data.students}
                    </div>
                  </div>
                  <div>
                    <div className="text-xs text-slate-500">Phòng thi</div>
                    <div className="mt-0.5 font-mono-num text-lg font-semibold text-slate-900">
                      {siteBlock.data.rooms}
                    </div>
                  </div>
                  <div>
                    <div className="text-xs text-slate-500">Môn thi</div>
                    <div className="mt-0.5 font-mono-num text-lg font-semibold text-slate-900">
                      {siteBlock.data.subjects}
                    </div>
                  </div>
                  <div>
                    <div className="text-xs text-slate-500">Ca thi</div>
                    <div className="mt-0.5 font-mono-num text-lg font-semibold text-slate-900">
                      {siteBlock.data.shifts}
                    </div>
                  </div>
                </div>
              </div>
            ))}
          </div>
        </div>
      )}

      {/* Active Exam Workflow Checklist */}
      <div className="rounded-lg border border-slate-200 bg-white p-5">
        <div className="flex flex-wrap items-center justify-between gap-4 border-b border-slate-100 pb-4">
          <div>
            <h2 className="text-base font-semibold text-slate-900">
              Quy trình tổ chức kỳ thi đang chọn
            </h2>
            <p className="mt-0.5 text-sm text-slate-500">
              {normalizedActive
                ? `${normalizedActive.name} · ${normalizedActive.subjects?.length || 1} môn thi`
                : 'Chưa có kỳ thi nào được chọn. Hãy tạo kỳ thi mới để bắt đầu.'}
            </p>
          </div>
          {!normalizedActive ? (
            <button
              type="button"
              onClick={onOpenNewExam}
              className="inline-flex items-center gap-1.5 rounded-md bg-blue-900 px-3.5 py-2 text-xs font-medium text-white hover:bg-blue-950 whitespace-nowrap shrink-0"
            >
              <Plus className="h-4 w-4" />
              Tạo kỳ thi mới
            </button>
          ) : (
            <div className="flex flex-wrap items-center gap-2">
              <button
                type="button"
                onClick={onOpenBundleExport}
                className="inline-flex items-center gap-1.5 rounded-md bg-blue-900 px-3.5 py-2 text-xs font-medium text-white hover:bg-blue-950 whitespace-nowrap shrink-0"
              >
                <FolderArchive className="h-3.5 w-3.5" />
                Xuất trọn bộ hồ sơ nén
              </button>
              <button
                type="button"
                onClick={() => onNavigate('exams')}
                className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3.5 py-2 text-xs font-medium text-slate-700 hover:bg-slate-50 whitespace-nowrap shrink-0"
              >
                Quản lý kỳ thi
                <ArrowRight className="h-3.5 w-3.5" />
              </button>
            </div>
          )}
        </div>

        <div className="mt-4 grid grid-cols-1 gap-3 md:grid-cols-2 lg:grid-cols-3">
          {workflowSteps.map((step) => (
            <button
              key={step.title}
              type="button"
              onClick={() => onNavigate(step.target)}
              className="flex items-start gap-3 rounded-md border border-slate-200 bg-slate-50/60 p-3.5 text-left transition-colors hover:border-blue-300 hover:bg-blue-50/40"
            >
              {step.done ? (
                <CheckCircle2 className="mt-0.5 h-4 w-4 shrink-0 text-emerald-600" />
              ) : (
                <Circle className="mt-0.5 h-4 w-4 shrink-0 text-slate-400" />
              )}
              <div className="min-w-0 flex-1">
                <p className="text-sm font-medium text-slate-900">{step.title}</p>
                <p className="mt-0.5 truncate text-xs text-slate-500">{step.detail}</p>
              </div>
            </button>
          ))}
        </div>
      </div>

      {/* Exam List Table */}
      <div className="rounded-lg border border-slate-200 bg-white">
        <div className="flex flex-wrap items-center justify-between gap-3 border-b border-slate-200 px-5 py-4">
          <div>
            <h2 className="text-base font-semibold text-slate-900">Danh sách các kỳ thi</h2>
            <p className="mt-0.5 text-xs text-slate-500">
              Dữ liệu từng kỳ thi được quản lý độc lập trên trình duyệt.
            </p>
          </div>
          <button
            type="button"
            onClick={onOpenNewExam}
            className="inline-flex items-center gap-1.5 rounded-md bg-blue-900 px-3.5 py-2 text-xs font-medium text-white hover:bg-blue-950 whitespace-nowrap shrink-0"
          >
            <Plus className="h-4 w-4" />
            Thêm kỳ thi
          </button>
        </div>

        {exams.length === 0 ? (
          <div className="px-6 py-12 text-center">
            <p className="text-sm font-medium text-slate-700">Chưa có kỳ thi nào trong hệ thống</p>
            <p className="mt-1 text-xs text-slate-500">
              Nhấn &ldquo;Thêm kỳ thi&rdquo; để khởi tạo kỳ thi chung cho Trường TH&amp;THCS Ba Vì.
            </p>
          </div>
        ) : (
          <div className="overflow-x-auto">
            <table className="w-full text-left text-sm">
              <thead className="border-b border-slate-200 bg-slate-50 text-xs font-medium text-slate-600">
                <tr>
                  <th className="px-4 py-3">Tên kỳ thi</th>
                  <th className="px-4 py-3">Số môn thi</th>
                  <th className="px-4 py-3">Cấp / Khối</th>
                  <th className="px-4 py-3">Điểm thi</th>
                  <th className="px-4 py-3 text-right">Thí sinh</th>
                  <th className="px-4 py-3 text-right">Phòng</th>
                  <th className="px-4 py-3">Trạng thái</th>
                  <th className="px-4 py-3 text-right">Thao tác</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100">
                {exams.map((exam) => {
                  const norm = normalizeExam(exam);
                  const stuCount = allStudents.filter((s) => s.examId === exam.id).length;
                  const roomCount = countExamRooms(norm);
                  const isActive = activeExam?.id === exam.id;
                  const sitesLabel =
                    norm.siteMode === 'MAIN_ONLY'
                      ? 'Điểm trường chính - Hợp nhất'
                      : norm.siteMode === 'YEN_SON_ONLY'
                      ? 'Phân hiệu Yên Sơn'
                      : 'Cả hai điểm thi';

                  return (
                    <tr
                      key={exam.id}
                      className={isActive ? 'bg-blue-50/40' : 'hover:bg-slate-50/70'}
                    >
                      <td className="px-4 py-3 font-medium text-slate-900">
                        <div>{exam.name}</div>
                        <div className="text-xs font-normal text-slate-500">
                          Năm học {exam.schoolYear} ·{' '}
                          {norm.organizationMode === 'school_wide'
                            ? 'Kỳ thi chung toàn trường'
                            : 'Kỳ thi đơn lẻ'}
                        </div>
                      </td>
                      <td className="px-4 py-3 text-slate-700">
                        {norm.subjects?.length || 1} môn
                      </td>
                      <td className="px-4 py-3 text-slate-600">
                        {exam.level} · {exam.grade}
                      </td>
                      <td className="px-4 py-3 text-xs text-slate-700">{sitesLabel}</td>
                      <td className="px-4 py-3 text-right font-mono-num text-slate-900">
                        {stuCount}
                      </td>
                      <td className="px-4 py-3 text-right font-mono-num text-slate-900">
                        {roomCount}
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
                      <td className="px-4 py-3 text-right">
                        <button
                          type="button"
                          onClick={() => {
                            onSelectExam(exam.id);
                            onNavigate('students');
                          }}
                          className={`rounded-md px-3 py-1.5 text-xs font-medium transition-colors whitespace-nowrap shrink-0 ${
                            isActive
                              ? 'bg-blue-900 text-white'
                              : 'border border-slate-300 bg-white text-slate-700 hover:bg-slate-50'
                          }`}
                        >
                          {isActive ? 'Đang làm việc' : 'Chọn làm việc'}
                        </button>
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
        )}
      </div>
    </div>
  );
}
