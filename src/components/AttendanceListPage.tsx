import { useEffect, useMemo, useState, type CSSProperties } from 'react';
import { Search } from 'lucide-react';
import type { Exam, ExamSite, ExportOptions, FormRecord, Student } from '../types/exam';
import { formatDateVN, sortStudentsBySbd } from '../utils/examAlgorithms';
import {
  ALL_SITES,
  formatExamSubjectsList,
  formatScheduleSubjectLabel,
  getPlanKey,
  getStudentsForScheduleAndSite,
  normalizeExam,
  normalizeSessionLabel,
  SITE_MAIN,
  SITE_YEN_SON,
} from '../utils/examDefaults';
import { shortSiteCode } from '../utils/exportPrimitives';
import {
  exportAttendanceListDocx,
  exportAttendanceListExcel,
  exportAttendanceListPdf,
  getPrintFitStyles,
  type AttendanceExportRoomGroup,
} from '../utils/exporters';
import { ExportToolbar } from './ExportToolbar';
import { DottedLine } from './DottedLine';

interface AttendanceListPageProps {
  exam: Exam | null;
  students: Student[];
  onRecordForm: (
    type: FormRecord['type'],
    title: string,
    format: FormRecord['format']
  ) => Promise<void>;
}

export function AttendanceListPage({ exam, students, onRecordForm }: AttendanceListPageProps) {
  const normalizedExam = useMemo(() => (exam ? normalizeExam(exam) : null), [exam]);
  const subjects = normalizedExam?.subjects ?? [];

  const [subjectFilter, setSubjectFilter] = useState<string>('ALL_SUBJECTS');
  const [dateFilter, setDateFilter] = useState<string>('ALL_DATES');
  const [sessionFilter, setSessionFilter] = useState<string>('ALL_SESSIONS');
  const [siteFilter, setSiteFilter] = useState<'ALL_SITES' | ExamSite>('ALL_SITES');
  const [roomFilter, setRoomFilter] = useState<string>('ALL_ROOMS');
  const [classFilter, setClassFilter] = useState<string>('ALL');
  const [searchQuery, setSearchQuery] = useState<string>('');
  const [exportOptions, setExportOptions] = useState<ExportOptions>({
    orientation: 'landscape',
    fontSize: 13,
  });
  const [busyFormat, setBusyFormat] = useState<'docx' | 'xlsx' | 'pdf' | null>(null);

  useEffect(() => {
    setSubjectFilter('ALL_SUBJECTS');
    setDateFilter('ALL_DATES');
    setSessionFilter('ALL_SESSIONS');
    setSiteFilter('ALL_SITES');
    setRoomFilter('ALL_ROOMS');
    setClassFilter('ALL');
  }, [normalizedExam?.id]);

  const dateOptions = useMemo(() => {
    const set = new Set(subjects.map((s) => s.examDate).filter(Boolean));
    return Array.from(set).sort();
  }, [subjects]);

  const classOptions = useMemo(() => {
    const set = new Set(students.map((s) => s.className).filter(Boolean));
    return Array.from(set).sort((a, b) => a.localeCompare(b, 'vi', { numeric: true }));
  }, [students]);

  const matchingSchedules = useMemo(() => {
    return subjects.filter((sub) => {
      if (subjectFilter !== 'ALL_SUBJECTS' && sub.id !== subjectFilter) return false;
      if (dateFilter !== 'ALL_DATES' && sub.examDate !== dateFilter) return false;
      if (
        sessionFilter !== 'ALL_SESSIONS' &&
        normalizeSessionLabel(sub.session) !== sessionFilter
      ) {
        return false;
      }
      return true;
    });
  }, [subjects, subjectFilter, dateFilter, sessionFilter]);

  const availableRoomsForDropdown = useMemo(() => {
    if (!normalizedExam) return [];
    const list: { key: string; label: string }[] = [];
    const seen = new Set<string>();

    for (const sub of matchingSchedules) {
      const targetSites =
        siteFilter === 'ALL_SITES'
          ? sub.sites
          : sub.sites.filter((st) => st === siteFilter);

      for (const site of targetSites) {
        const plan = normalizedExam.roomPlans?.[getPlanKey(sub.id, site)];
        if (plan) {
          for (const room of plan.rooms) {
            if (!seen.has(room.id)) {
              seen.add(room.id);
              const shortSite = site === SITE_MAIN ? 'Trường chính - Hợp nhất' : 'Yên Sơn';
              list.push({
                key: room.id,
                label: `${room.name} (${sub.subjectName} - ${shortSite})`,
              });
            }
          }
        }
      }
    }
    return list;
  }, [normalizedExam, matchingSchedules, siteFilter]);

  const exportGroups: AttendanceExportRoomGroup[] = useMemo(() => {
    if (!normalizedExam) return [];
    const q = searchQuery.trim().toLowerCase();

    const matchesStudentFilters = (s: Student) => {
      if (classFilter !== 'ALL' && s.className !== classFilter) return false;
      if (q) {
        const hit =
          s.fullName.toLowerCase().includes(q) ||
          s.sbd.toLowerCase().includes(q) ||
          s.className.toLowerCase().includes(q);
        if (!hit) return false;
      }
      return true;
    };

    const result: AttendanceExportRoomGroup[] = [];

    for (const sub of matchingSchedules) {
      const sitesToInclude: ExamSite[] =
        siteFilter === 'ALL_SITES'
          ? ALL_SITES.filter((st) => sub.sites.includes(st))
          : sub.sites.includes(siteFilter)
            ? [siteFilter]
            : [];

      for (const site of sitesToInclude) {
        const plan = normalizedExam.roomPlans?.[getPlanKey(sub.id, site)];
        const siteEligible = sortStudentsBySbd(
          getStudentsForScheduleAndSite(students, sub, site, true)
        );
        // Fallback if filter by grade yielded 0 but site has students (e.g. legacy non-numeric class)
        const baseSiteStudents =
          siteEligible.length > 0
            ? siteEligible
            : sortStudentsBySbd(students.filter((s) => s.site === site));

        if (plan && plan.rooms.length > 0) {
          const hasExplicitAssignments =
            plan.assignments && Object.keys(plan.assignments).length > 0;

          for (const room of plan.rooms) {
            if (roomFilter !== 'ALL_ROOMS' && room.id !== roomFilter) continue;

            const roomStudents = baseSiteStudents.filter((s) => {
              const assignedId = hasExplicitAssignments ? plan.assignments[s.id] : s.roomId;
              return assignedId === room.id && matchesStudentFilters(s);
            });

            if (roomStudents.length > 0) {
              result.push({
                subjectName: sub.subjectName,
                examDate: sub.examDate,
                session: normalizeSessionLabel(sub.session),
                siteName: site,
                roomLabel: room.name,
                proctor1: room.proctor1,
                proctor2: room.proctor2,
                students: roomStudents,
              });
            }
          }

          if (roomFilter === 'ALL_ROOMS') {
            const unassigned = baseSiteStudents.filter((s) => {
              const assignedId = hasExplicitAssignments ? plan.assignments[s.id] : s.roomId;
              return !assignedId && matchesStudentFilters(s);
            });
            if (unassigned.length > 0) {
              result.push({
                subjectName: sub.subjectName,
                examDate: sub.examDate,
                session: normalizeSessionLabel(sub.session),
                siteName: site,
                roomLabel: 'Chưa xếp phòng',
                proctor1: '',
                proctor2: '',
                students: unassigned,
              });
            }
          }
        } else if (roomFilter === 'ALL_ROOMS') {
          const filtered = baseSiteStudents.filter(matchesStudentFilters);
          if (filtered.length > 0) {
            result.push({
              subjectName: sub.subjectName,
              examDate: sub.examDate,
              session: normalizeSessionLabel(sub.session),
              siteName: site,
              roomLabel: 'Toàn điểm thi (Chưa chia phòng)',
              proctor1: '',
              proctor2: '',
              students: filtered,
            });
          }
        }
      }
    }

    return result;
  }, [
    normalizedExam,
    matchingSchedules,
    siteFilter,
    roomFilter,
    classFilter,
    searchQuery,
    students,
  ]);

  if (!normalizedExam) {
    return (
      <div className="rounded-lg border border-slate-200 bg-white p-10 text-center">
        <p className="text-base font-medium text-slate-800">Chưa chọn kỳ thi</p>
        <p className="mt-1 text-sm text-slate-500">
          Vui lòng chọn kỳ thi để xem và xuất danh sách thí sinh dự thi.
        </p>
      </div>
    );
  }

  const totalDisplayedStudents = exportGroups.reduce((sum, g) => sum + g.students.length, 0);
  const allExamSubjectsText = formatExamSubjectsList(normalizedExam);
  const siteFileSuffix = siteFilter !== 'ALL_SITES' ? `_${shortSiteCode(siteFilter)}` : '';

  const handleExportWord = async () => {
    setBusyFormat('docx');
    try {
      await exportAttendanceListDocx(normalizedExam, exportGroups, exportOptions, siteFileSuffix);
      await onRecordForm(
        'attendance_list',
        `Danh sách dự thi (${exportGroups.length} phòng/nhóm${siteFilter !== 'ALL_SITES' ? ` · ${siteFilter}` : ''})`,
        'docx'
      );
    } finally {
      setBusyFormat(null);
    }
  };

  const handleExportExcel = async () => {
    setBusyFormat('xlsx');
    try {
      await exportAttendanceListExcel(normalizedExam, exportGroups, exportOptions, siteFileSuffix);
      await onRecordForm(
        'attendance_list',
        `Danh sách dự thi (${exportGroups.length} phòng/nhóm${siteFilter !== 'ALL_SITES' ? ` · ${siteFilter}` : ''})`,
        'xlsx'
      );
    } finally {
      setBusyFormat(null);
    }
  };

  const handleExportPdf = async () => {
    setBusyFormat('pdf');
    try {
      await exportAttendanceListPdf(normalizedExam, exportGroups, exportOptions, siteFileSuffix);
      await onRecordForm(
        'attendance_list',
        `Danh sách dự thi (${exportGroups.length} phòng/nhóm${siteFilter !== 'ALL_SITES' ? ` · ${siteFilter}` : ''})`,
        'pdf'
      );
    } finally {
      setBusyFormat(null);
    }
  };

  const handlePrint = async () => {
    await onRecordForm(
      'attendance_list',
      `In danh sách dự thi (${exportGroups.length} phòng/nhóm)`,
      'print'
    );
    window.print();
  };

  return (
    <div className="space-y-5">
      {/* Filter & Scope Controls */}
      <div className="no-print rounded-lg border border-slate-200 bg-white p-4">
        <div className="grid grid-cols-1 gap-3 sm:grid-cols-2 lg:grid-cols-3 xl:grid-cols-6">
          <div>
            <label className="block text-xs font-medium text-slate-700">Môn thi</label>
            <select
              value={subjectFilter}
              onChange={(e) => {
                setSubjectFilter(e.target.value);
                setRoomFilter('ALL_ROOMS');
              }}
              className="mt-1 w-full rounded-md border border-slate-300 bg-white px-2.5 py-2 text-xs focus:border-blue-800 focus:outline-none"
            >
              <option value="ALL_SUBJECTS">Tất cả môn ({subjects.length})</option>
              {subjects.map((sub) => (
                <option key={sub.id} value={sub.id}>
                  {formatScheduleSubjectLabel(sub)} ({formatDateVN(sub.examDate)})
                </option>
              ))}
            </select>
          </div>

          <div>
            <label className="block text-xs font-medium text-slate-700">Ngày thi</label>
            <select
              value={dateFilter}
              onChange={(e) => setDateFilter(e.target.value)}
              className="mt-1 w-full rounded-md border border-slate-300 bg-white px-2.5 py-2 text-xs focus:border-blue-800 focus:outline-none"
            >
              <option value="ALL_DATES">Tất cả ngày thi</option>
              {dateOptions.map((d) => (
                <option key={d} value={d}>
                  {formatDateVN(d)}
                </option>
              ))}
            </select>
          </div>

          <div>
            <label className="block text-xs font-medium text-slate-700">Buổi thi</label>
            <select
              value={sessionFilter}
              onChange={(e) => setSessionFilter(e.target.value)}
              className="mt-1 w-full rounded-md border border-slate-300 bg-white px-2.5 py-2 text-xs focus:border-blue-800 focus:outline-none"
            >
              <option value="ALL_SESSIONS">Tất cả các buổi</option>
              <option value="Buổi sáng">Buổi sáng</option>
              <option value="Buổi chiều">Buổi chiều</option>
              <option value="Buổi tối">Buổi tối</option>
            </select>
          </div>

          <div>
            <label className="block text-xs font-medium text-slate-700">Điểm thi</label>
            <select
              value={siteFilter}
              onChange={(e) => {
                setSiteFilter(e.target.value as 'ALL_SITES' | ExamSite);
                setRoomFilter('ALL_ROOMS');
              }}
              className="mt-1 w-full rounded-md border border-slate-300 bg-white px-2.5 py-2 text-xs focus:border-blue-800 focus:outline-none"
            >
              <option value="ALL_SITES">Tất cả điểm thi (tách trang)</option>
              <option value={SITE_MAIN}>{SITE_MAIN}</option>
              <option value={SITE_YEN_SON}>{SITE_YEN_SON}</option>
            </select>
          </div>

          <div>
            <label className="block text-xs font-medium text-slate-700">Phòng thi</label>
            <select
              value={roomFilter}
              onChange={(e) => setRoomFilter(e.target.value)}
              className="mt-1 w-full rounded-md border border-slate-300 bg-white px-2.5 py-2 text-xs focus:border-blue-800 focus:outline-none"
            >
              <option value="ALL_ROOMS">Tất cả các phòng</option>
              {availableRoomsForDropdown.map((r) => (
                <option key={r.key} value={r.key}>
                  {r.label}
                </option>
              ))}
            </select>
          </div>

          <div>
            <label className="block text-xs font-medium text-slate-700">Lớp &amp; Tìm kiếm</label>
            <div className="mt-1 flex gap-1.5">
              <select
                value={classFilter}
                onChange={(e) => setClassFilter(e.target.value)}
                className="w-24 rounded-md border border-slate-300 bg-white px-2 py-2 text-xs focus:border-blue-800 focus:outline-none"
              >
                <option value="ALL">Lớp</option>
                {classOptions.map((c) => (
                  <option key={c} value={c}>
                    {c}
                  </option>
                ))}
              </select>
              <div className="relative flex-1">
                <Search className="pointer-events-none absolute left-2 top-1/2 h-3.5 w-3.5 -translate-y-1/2 text-slate-400" />
                <input
                  type="text"
                  value={searchQuery}
                  onChange={(e) => setSearchQuery(e.target.value)}
                  placeholder="Tên/SBD..."
                  className="w-full rounded-md border border-slate-300 py-2 pl-7 pr-2 text-xs focus:border-blue-800 focus:outline-none"
                />
              </div>
            </div>
          </div>
        </div>

        <div className="mt-3 flex flex-wrap items-center justify-between gap-2 border-t border-slate-100 pt-2.5 text-xs text-slate-600">
          <span>
            Đang hiển thị <strong className="font-mono-num text-slate-900">{exportGroups.length}</strong>{' '}
            danh sách phòng/điểm thi ({totalDisplayedStudents} lượt thí sinh). Hai điểm thi luôn được
            tách bảng riêng khi xem và xuất tệp.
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

      {/* A4 Document Preview */}
      <style media="print">
        {`@page { size: A4 ${exportOptions.orientation}; margin: 20mm 15mm 20mm 20mm; }`}
      </style>
      {exportGroups.length === 0 ? (
        <div className="rounded-lg border border-slate-200 bg-white p-10 text-center">
          <p className="text-sm font-medium text-slate-700">Không có danh sách thí sinh phù hợp</p>
          <p className="mt-1 text-xs text-slate-500">
            Kiểm tra lại bộ lọc hoặc đảm bảo thí sinh đã được gán Điểm thi và chia phòng.
          </p>
        </div>
      ) : (
        <div className="print-only-area space-y-6">
          {exportGroups.map((group, idx) => (
            <div
              key={`${group.subjectName}_${group.siteName}_${group.roomLabel}_${idx}`}
              className="print-page-break doc-preview-sheet mx-auto rounded-lg border border-slate-300 bg-white shadow-xs"
              style={{
                maxWidth: exportOptions.orientation === 'landscape' ? '297mm' : '210mm',
                padding: '20mm 15mm 20mm 20mm',
                fontSize: `${exportOptions.fontSize}pt`,
                ...(getPrintFitStyles(
                  group.students.length,
                  exportOptions.orientation,
                  exportOptions.fontSize,
                  'attendance'
                ) as CSSProperties),
              }}
            >
              {/* Header 2 columns - no borders */}
              <div className="grid grid-cols-12 gap-4 items-start">
                <div className="col-span-5 text-center font-bold leading-snug">
                  <div>ỦY BAN NHÂN XÃ BA VÌ</div>
                  <div>TRƯỜNG TH&amp;THCS BA VÌ</div>
                  <div>
                    {group.siteName ? (
                      `ĐỊA ĐIỂM THI: ${group.siteName}`
                    ) : (
                      <DottedLine label="ĐỊA ĐIỂM THI: " labelClassName="font-bold" />
                    )}
                  </div>
                </div>
                <div className="col-span-7 text-center font-bold leading-snug">
                  <div className="text-[1.08em]">DANH SÁCH HỌC SINH DỰ THI</div>
                  <div>KỲ THI {normalizedExam.name}</div>
                  <div className="mt-4">Phòng thi số: {group.roomLabel}</div>
                </div>
              </div>

              <table className="mt-4 w-full text-[0.94em]">
                <thead>
                  <tr className="bg-white text-center font-bold">
                    <th className="w-[5%] px-2 py-2">TT</th>
                    <th className="w-[11%] px-2 py-2">Số báo danh</th>
                    <th className="w-[24%] px-3 py-2">Họ và tên thí sinh</th>
                    <th className="w-[13%] px-2 py-2">Ngày tháng năm sinh</th>
                    <th className="w-[12%] px-2 py-2">Lớp</th>
                    <th className="w-[23%] px-2 py-2">Môn thi</th>
                    <th className="w-[12%] px-2 py-2">Ghi chú</th>
                  </tr>
                </thead>
                <tbody>
                  {group.students.map((stu, sIdx) => (
                    <tr key={stu.id}>
                      <td className="px-2 py-1.5 text-center">{sIdx + 1}</td>
                      <td className="px-2 py-1.5 text-center">{stu.sbd || ''}</td>
                      <td className="px-3 py-1.5 text-left">{stu.fullName}</td>
                      <td className="px-2 py-1.5 text-center">{stu.dob}</td>
                      <td className="px-2 py-1.5 text-center">
                        {stu.className ? `Lớp ${stu.className}` : stu.school || ''}
                      </td>
                      <td className="px-2 py-1.5 text-left">{allExamSubjectsText}</td>
                      <td className="px-2 py-1.5 text-left">{stu.note || ''}</td>
                    </tr>
                  ))}
                </tbody>
              </table>

              <div className="mt-4 grid grid-cols-2 items-start text-[0.95em]">
                <div className="pl-2">
                  Bảng này có {group.students.length} thí sinh đủ ĐK dự thi
                </div>
                <div className="text-center">
                  <div className="italic">Ba Vì, ngày ...... tháng ...... năm ......</div>
                  <div className="mt-1 font-bold uppercase">TRƯỞNG BAN COI THI</div>
                </div>
              </div>
            </div>
          ))}
        </div>
      )}
    </div>
  );
}
