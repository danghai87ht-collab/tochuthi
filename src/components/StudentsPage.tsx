import { useMemo, useRef, useState } from 'react';
import {
  AlertCircle,
  AlertTriangle,
  CheckCircle2,
  Download,
  Pencil,
  Plus,
  Search,
  Trash2,
  Upload,
  X,
} from 'lucide-react';
import type { Exam, ExamSite, Student } from '../types/exam';
import { generateId } from '../db/examDb';
import { SITE_MAIN, SITE_YEN_SON } from '../utils/examDefaults';
import {
  buildValidatedPreview,
  downloadSampleStudentExcel,
  parseStudentFile,
  previewRowsToStudents,
  type ColumnMapping,
  type ParsedSpreadsheet,
} from '../utils/studentImport';
import { ConfirmDialog } from './ConfirmDialog';

interface StudentsPageProps {
  exam: Exam | null;
  students: Student[];
  onImportStudents: (newStudents: Student[]) => Promise<void>;
  onSaveStudent: (student: Student) => Promise<void>;
  onDeleteStudent: (studentId: string) => Promise<void>;
  onClearAllStudents: () => Promise<void>;
}

const FIELD_LABELS: { key: keyof ColumnMapping; label: string; required?: boolean }[] = [
  { key: 'stt', label: 'STT' },
  { key: 'fullName', label: 'Họ và tên', required: true },
  { key: 'dob', label: 'Ngày sinh' },
  { key: 'gender', label: 'Giới tính' },
  { key: 'className', label: 'Lớp' },
  { key: 'level', label: 'Cấp học' },
  { key: 'site', label: 'Điểm thi', required: true },
  { key: 'school', label: 'Trường (tùy chọn)' },
  { key: 'note', label: 'Ghi chú' },
];

export function StudentsPage({
  exam,
  students,
  onImportStudents,
  onSaveStudent,
  onDeleteStudent,
  onClearAllStudents,
}: StudentsPageProps) {
  const fileInputRef = useRef<HTMLInputElement>(null);
  const [parsed, setParsed] = useState<ParsedSpreadsheet | null>(null);
  const [mapping, setMapping] = useState<ColumnMapping>({
    stt: '',
    fullName: '',
    dob: '',
    gender: '',
    className: '',
    level: '',
    site: '',
    school: '',
    note: '',
  });
  const [excludedRows, setExcludedRows] = useState<Set<number>>(new Set());
  const [importError, setImportError] = useState('');
  const [importSuccessMsg, setImportSuccessMsg] = useState('');

  const [searchQuery, setSearchQuery] = useState('');
  const [classFilter, setClassFilter] = useState('ALL');
  const [siteFilter, setSiteFilter] = useState('ALL');
  const [levelFilter, setLevelFilter] = useState('ALL');
  const [editingStudent, setEditingStudent] = useState<Student | null>(null);
  const [isNewStudentModal, setIsNewStudentModal] = useState(false);
  const [studentForm, setStudentForm] = useState({
    fullName: '',
    dob: '',
    gender: 'Nam',
    className: '',
    level: 'THCS' as 'Tiểu học' | 'THCS' | '',
    site: '' as ExamSite | '',
    school: 'Trường TH&THCS Ba Vì',
    note: '',
  });
  const [clearConfirmOpen, setClearConfirmOpen] = useState(false);

  const previewRows = useMemo(() => {
    if (!parsed) return [];
    const base = buildValidatedPreview(parsed.rows, mapping, students);
    return base.map((row) => ({
      ...row,
      selected: excludedRows.has(row.rowIndex) ? false : !row.isBlankError && !row.isDuplicate,
    }));
  }, [parsed, mapping, students, excludedRows]);

  const previewStats = useMemo(() => {
    const total = previewRows.length;
    const valid = previewRows.filter((r) => r.isValid).length;
    const blankErrors = previewRows.filter((r) => r.isBlankError).length;
    const duplicates = previewRows.filter((r) => r.isDuplicate).length;
    const missingOrInvalidSite = previewRows.filter(
      (r) => !r.isBlankError && !r.isDuplicate && (r.isMissingSite || r.isInvalidSite)
    ).length;
    const selected = previewRows.filter((r) => r.selected).length;
    return { total, valid, blankErrors, duplicates, missingOrInvalidSite, selected };
  }, [previewRows]);

  const classOptions = useMemo(() => {
    const set = new Set(students.map((s) => s.className).filter(Boolean));
    return Array.from(set).sort((a, b) => a.localeCompare(b, 'vi', { numeric: true }));
  }, [students]);

  const filteredStudents = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    return students.filter((s) => {
      if (classFilter !== 'ALL' && s.className !== classFilter) return false;
      if (levelFilter !== 'ALL' && (s.level || '') !== levelFilter) return false;
      if (siteFilter === 'MISSING' && Boolean(s.site)) return false;
      if (
        siteFilter !== 'ALL' &&
        siteFilter !== 'MISSING' &&
        (s.site || '') !== siteFilter
      ) {
        return false;
      }
      if (!q) return true;
      return (
        s.fullName.toLowerCase().includes(q) ||
        s.className.toLowerCase().includes(q) ||
        s.sbd.toLowerCase().includes(q)
      );
    });
  }, [students, searchQuery, classFilter, siteFilter, levelFilter]);

  const siteSummary = useMemo(() => {
    let mainCount = 0;
    let yenSonCount = 0;
    let missingSiteCount = 0;
    for (const s of students) {
      if (s.site === SITE_MAIN) mainCount += 1;
      else if (s.site === SITE_YEN_SON) yenSonCount += 1;
      else missingSiteCount += 1;
    }
    return { mainCount, yenSonCount, missingSiteCount };
  }, [students]);

  if (!exam) {
    return (
      <div className="rounded-lg border border-slate-200 bg-white p-10 text-center">
        <p className="text-base font-medium text-slate-800">Chưa chọn kỳ thi</p>
        <p className="mt-1 text-sm text-slate-500">
          Vui lòng tạo hoặc chọn một kỳ thi ở mục &ldquo;Quản lý kỳ thi&rdquo; trước khi tải danh sách học sinh.
        </p>
      </div>
    );
  }

  const handleFileChange = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file) return;

    setImportError('');
    setImportSuccessMsg('');
    try {
      const result = await parseStudentFile(file);
      setParsed(result);
      setMapping(result.detectedMapping);
      setExcludedRows(new Set());
    } catch (err) {
      setImportError(err instanceof Error ? err.message : 'Không thể đọc tệp đã chọn.');
    }
  };

  const handleConfirmImport = async () => {
    if (!mapping.fullName) {
      setImportError('Vui lòng ghép cột "Họ và tên" trước khi xác nhận nhập.');
      return;
    }
    const maxOrder = students.reduce((m, s) => Math.max(m, s.originalOrder), 0);
    const toImport = previewRowsToStudents(previewRows, exam.id, maxOrder);
    if (toImport.length === 0) {
      setImportError('Không có dòng học sinh hợp lệ nào được chọn để nhập.');
      return;
    }
    await onImportStudents(toImport);
    const missingImported = toImport.filter((s) => !s.site).length;
    setImportSuccessMsg(
      missingImported > 0
        ? `Đã nhập ${toImport.length} học sinh vào kỳ thi "${exam.name}". Lưu ý: Có ${missingImported} học sinh chưa có điểm thi — vui lòng bổ sung trực tiếp trong bảng bên dưới.`
        : `Đã nhập thành công ${toImport.length} học sinh vào kỳ thi "${exam.name}".`
    );
    setParsed(null);
    setExcludedRows(new Set());
  };

  const toggleRowSelect = (rowIndex: number, currentlySelected: boolean) => {
    setExcludedRows((prev) => {
      const next = new Set(prev);
      if (currentlySelected) next.add(rowIndex);
      else next.delete(rowIndex);
      return next;
    });
  };

  const openAddManual = () => {
    setEditingStudent(null);
    setIsNewStudentModal(true);
    setStudentForm({
      fullName: '',
      dob: '',
      gender: 'Nam',
      className: '',
      level: exam.level === 'Tiểu học' ? 'Tiểu học' : 'THCS',
      site: '',
      school: 'Trường TH&THCS Ba Vì',
      note: '',
    });
  };

  const openEditStudent = (stu: Student) => {
    setEditingStudent(stu);
    setIsNewStudentModal(false);
    setStudentForm({
      fullName: stu.fullName,
      dob: stu.dob,
      gender: stu.gender || 'Nam',
      className: stu.className,
      level: stu.level || '',
      site: stu.site || '',
      school: stu.school || 'Trường TH&THCS Ba Vì',
      note: stu.note,
    });
  };

  const handleInlineSiteChange = async (stu: Student, nextSite: ExamSite | '') => {
    await onSaveStudent({
      ...stu,
      site: nextSite,
    });
  };

  const handleSaveModal = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!studentForm.fullName.trim()) return;

    if (editingStudent) {
      await onSaveStudent({
        ...editingStudent,
        fullName: studentForm.fullName.trim(),
        dob: studentForm.dob.trim(),
        gender: studentForm.gender.trim(),
        className: studentForm.className.trim(),
        level: studentForm.level,
        site: studentForm.site,
        school: studentForm.school.trim(),
        note: studentForm.note.trim(),
      });
      setEditingStudent(null);
    } else {
      const maxOrder = students.reduce((m, s) => Math.max(m, s.originalOrder), 0);
      await onSaveStudent({
        id: generateId('stu'),
        examId: exam.id,
        originalOrder: maxOrder + 1,
        fullName: studentForm.fullName.trim(),
        dob: studentForm.dob.trim(),
        gender: studentForm.gender.trim(),
        className: studentForm.className.trim(),
        level: studentForm.level,
        site: studentForm.site,
        school: studentForm.school.trim(),
        note: studentForm.note.trim(),
        sbd: '',
        roomId: '',
        roomName: '',
      });
      setIsNewStudentModal(false);
    }
  };

  return (
    <div className="space-y-6">
      {/* Top Action Bar */}
      <div className="rounded-lg border border-slate-200 bg-white p-5">
        <div className="flex flex-wrap items-center justify-between gap-4">
          <div>
            <h2 className="text-base font-semibold text-slate-900">
              Tải lên và quản lý danh sách học sinh theo điểm thi
            </h2>
            <p className="mt-0.5 text-sm text-slate-500">
              Kỳ thi: <strong className="text-slate-800">{exam.name}</strong> · Tổng:{' '}
              <strong className="font-mono-num text-blue-900">{students.length}</strong> ·{' '}
              <span>{SITE_MAIN}: <strong className="font-mono-num">{siteSummary.mainCount}</strong></span> ·{' '}
              <span>{SITE_YEN_SON}: <strong className="font-mono-num">{siteSummary.yenSonCount}</strong></span>
            </p>
          </div>

          <div className="flex flex-wrap items-center gap-2">
            <button
              type="button"
              onClick={() => downloadSampleStudentExcel(12)}
              className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3 py-2 text-xs font-medium text-slate-700 hover:bg-slate-50 whitespace-nowrap shrink-0"
            >
              <Download className="h-3.5 w-3.5" />
              Tải file Excel mẫu (chuẩn 2 điểm thi)
            </button>
            <button
              type="button"
              onClick={() => downloadSampleStudentExcel(120)}
              className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3 py-2 text-xs font-medium text-slate-700 hover:bg-slate-50 whitespace-nowrap shrink-0"
            >
              <Download className="h-3.5 w-3.5" />
              Tải file mẫu (120 HS: 80/40)
            </button>
            <button
              type="button"
              onClick={openAddManual}
              className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3 py-2 text-xs font-medium text-slate-700 hover:bg-slate-50 whitespace-nowrap shrink-0"
            >
              <Plus className="h-3.5 w-3.5" />
              Thêm 1 học sinh
            </button>
            <button
              type="button"
              onClick={() => fileInputRef.current?.click()}
              className="inline-flex items-center gap-1.5 rounded-md bg-blue-900 px-3.5 py-2 text-xs font-medium text-white hover:bg-blue-950 whitespace-nowrap shrink-0"
            >
              <Upload className="h-3.5 w-3.5" />
              Tải file Excel / CSV
            </button>
            <input
              ref={fileInputRef}
              type="file"
              accept=".xlsx,.xls,.csv"
              onChange={handleFileChange}
              className="hidden"
            />
          </div>
        </div>

        {siteSummary.missingSiteCount > 0 && (
          <div className="mt-4 flex items-center justify-between gap-3 rounded-md border border-amber-300 bg-amber-50 px-3.5 py-2.5 text-xs font-medium text-amber-800">
            <div className="flex items-center gap-2">
              <AlertTriangle className="h-4 w-4 shrink-0" />
              <span>
                Cảnh báo: Có <strong className="font-mono-num">{siteSummary.missingSiteCount}</strong> học sinh chưa được phân Điểm thi. Hệ thống không tự gán điểm thi — vui lòng bổ sung trực tiếp ở cột &ldquo;Điểm thi&rdquo; trước khi đánh số báo danh và chia phòng.
              </span>
            </div>
            <button
              type="button"
              onClick={() => setSiteFilter('MISSING')}
              className="rounded border border-amber-400 bg-white px-2.5 py-1 text-xs font-medium text-amber-900 hover:bg-amber-100 whitespace-nowrap shrink-0"
            >
              Lọc DS chưa có điểm thi
            </button>
          </div>
        )}

        {importError && (
          <div className="mt-4 flex items-center gap-2 rounded-md border border-red-200 bg-red-50 px-3.5 py-2.5 text-xs font-medium text-red-700">
            <AlertCircle className="h-4 w-4 shrink-0" />
            <span>{importError}</span>
          </div>
        )}

        {importSuccessMsg && (
          <div className="mt-4 flex items-center gap-2 rounded-md border border-emerald-200 bg-emerald-50 px-3.5 py-2.5 text-xs font-medium text-emerald-800">
            <CheckCircle2 className="h-4 w-4 shrink-0" />
            <span>{importSuccessMsg}</span>
          </div>
        )}
      </div>

      {/* Preview & Column Mapping Panel */}
      {parsed && (
        <div className="rounded-lg border border-blue-200 bg-white p-5 space-y-5">
          <div className="flex flex-wrap items-center justify-between gap-3 border-b border-slate-200 pb-3">
            <div>
              <h3 className="text-base font-semibold text-slate-900">
                Xem trước và ghép cột dữ liệu: {parsed.fileName}
              </h3>
              <p className="mt-0.5 text-xs text-slate-500">
                Giữ nguyên chính xác họ tên tiếng Việt và điểm thi từ tệp nguồn. Học sinh thiếu điểm thi sẽ được cảnh báo để bổ sung.
              </p>
            </div>
            <button
              type="button"
              onClick={() => setParsed(null)}
              className="rounded-md border border-slate-300 px-3 py-1.5 text-xs font-medium text-slate-600 hover:bg-slate-50"
            >
              Đóng xem trước
            </button>
          </div>

          <div className="grid grid-cols-2 gap-3 sm:grid-cols-3 lg:grid-cols-5">
            {FIELD_LABELS.map((field) => (
              <div key={field.key}>
                <label className="block text-xs font-medium text-slate-700">
                  {field.label} {field.required && <span className="text-red-600">*</span>}
                </label>
                <select
                  value={mapping[field.key]}
                  onChange={(e) => setMapping({ ...mapping, [field.key]: e.target.value })}
                  className="mt-1 w-full rounded-md border border-slate-300 bg-white px-2 py-1.5 text-xs focus:border-blue-800 focus:outline-none"
                >
                  <option value="">-- Không ghép --</option>
                  {parsed.headers.map((h) => (
                    <option key={h} value={h}>
                      {h}
                    </option>
                  ))}
                </select>
              </div>
            ))}
          </div>

          <div className="flex flex-wrap items-center justify-between gap-4 rounded-md border border-slate-200 bg-slate-50 px-4 py-3 text-xs">
            <div className="flex flex-wrap items-center gap-4">
              <span>
                Tổng dòng: <strong className="font-mono-num">{previewStats.total}</strong>
              </span>
              <span className="text-emerald-700">
                Đủ thông tin &amp; điểm thi: <strong className="font-mono-num">{previewStats.valid}</strong>
              </span>
              <span className={previewStats.missingOrInvalidSite > 0 ? 'text-amber-700 font-medium' : 'text-slate-600'}>
                Thiếu / Sai điểm thi: <strong className="font-mono-num">{previewStats.missingOrInvalidSite}</strong>
              </span>
              <span className={previewStats.blankErrors > 0 ? 'text-red-700 font-medium' : 'text-slate-600'}>
                Thiếu Họ tên: <strong className="font-mono-num">{previewStats.blankErrors}</strong>
              </span>
              <span className={previewStats.duplicates > 0 ? 'text-amber-700 font-medium' : 'text-slate-600'}>
                Trùng lặp: <strong className="font-mono-num">{previewStats.duplicates}</strong>
              </span>
            </div>

            <button
              type="button"
              onClick={handleConfirmImport}
              disabled={previewStats.selected === 0}
              className="rounded-md bg-blue-900 px-4 py-2 text-xs font-medium text-white hover:bg-blue-950 disabled:cursor-not-allowed disabled:opacity-50 whitespace-nowrap shrink-0"
            >
              Xác nhận nhập {previewStats.selected} học sinh
            </button>
          </div>

          <div className="max-h-96 overflow-auto rounded-md border border-slate-200">
            <table className="w-full text-left text-xs">
              <thead className="sticky top-0 border-b border-slate-200 bg-slate-100 font-medium text-slate-700">
                <tr>
                  <th className="px-3 py-2 text-center">Nhập</th>
                  <th className="px-3 py-2 text-center">STT</th>
                  <th className="px-3 py-2">Họ và tên</th>
                  <th className="px-3 py-2">Ngày sinh</th>
                  <th className="px-3 py-2">Lớp</th>
                  <th className="px-3 py-2">Cấp học</th>
                  <th className="px-3 py-2">Điểm thi</th>
                  <th className="px-3 py-2">Kiểm tra dữ liệu</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100">
                {previewRows.map((row) => (
                  <tr
                    key={row.rowIndex}
                    className={
                      row.isBlankError
                        ? 'bg-red-50/60'
                        : row.isDuplicate || row.isMissingSite || row.isInvalidSite
                        ? 'bg-amber-50/60'
                        : 'hover:bg-slate-50'
                    }
                  >
                    <td className="px-3 py-2 text-center">
                      <input
                        type="checkbox"
                        disabled={row.isBlankError}
                        checked={row.selected}
                        onChange={() => toggleRowSelect(row.rowIndex, row.selected)}
                        className="h-3.5 w-3.5 rounded border-slate-300"
                      />
                    </td>
                    <td className="px-3 py-2 text-center font-mono-num">{row.stt}</td>
                    <td className="px-3 py-2 font-medium text-slate-900">{row.fullName || '—'}</td>
                    <td className="px-3 py-2 font-mono-num text-slate-700">{row.dob || '—'}</td>
                    <td className="px-3 py-2 text-slate-700">{row.className || '—'}</td>
                    <td className="px-3 py-2 text-slate-700">{row.level || '—'}</td>
                    <td className="px-3 py-2 font-medium text-slate-900">
                      {row.site || (row.siteRaw ? <span className="text-red-700">{row.siteRaw}</span> : '—')}
                    </td>
                    <td className="px-3 py-2">
                      {row.issues.length === 0 ? (
                        <span className="text-emerald-700 font-medium">Hợp lệ</span>
                      ) : (
                        <span className={row.isBlankError ? 'text-red-700 font-medium' : 'text-amber-700 font-medium'}>
                          {row.issues.join('; ')}
                        </span>
                      )}
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </div>
      )}

      {/* Existing Students Table */}
      <div className="rounded-lg border border-slate-200 bg-white">
        <div className="flex flex-wrap items-center justify-between gap-3 border-b border-slate-200 px-5 py-3.5">
          <div className="flex flex-wrap items-center gap-2.5">
            <div className="relative">
              <Search className="pointer-events-none absolute left-3 top-1/2 h-3.5 w-3.5 -translate-y-1/2 text-slate-400" />
              <input
                type="text"
                value={searchQuery}
                onChange={(e) => setSearchQuery(e.target.value)}
                placeholder="Tìm họ tên, lớp hoặc SBD..."
                className="w-56 rounded-md border border-slate-300 py-1.5 pl-8 pr-3 text-xs focus:border-blue-800 focus:outline-none"
              />
            </div>

            <select
              value={siteFilter}
              onChange={(e) => setSiteFilter(e.target.value)}
              className="rounded-md border border-slate-300 bg-white px-2.5 py-1.5 text-xs focus:border-blue-800 focus:outline-none"
            >
              <option value="ALL">Tất cả điểm thi ({students.length})</option>
              <option value={SITE_MAIN}>{SITE_MAIN} ({siteSummary.mainCount})</option>
              <option value={SITE_YEN_SON}>{SITE_YEN_SON} ({siteSummary.yenSonCount})</option>
              {siteSummary.missingSiteCount > 0 && (
                <option value="MISSING">Chưa phân điểm thi ({siteSummary.missingSiteCount})</option>
              )}
            </select>

            <select
              value={levelFilter}
              onChange={(e) => setLevelFilter(e.target.value)}
              className="rounded-md border border-slate-300 bg-white px-2.5 py-1.5 text-xs focus:border-blue-800 focus:outline-none"
            >
              <option value="ALL">Tất cả cấp học</option>
              <option value="Tiểu học">Tiểu học</option>
              <option value="THCS">THCS</option>
            </select>

            <select
              value={classFilter}
              onChange={(e) => setClassFilter(e.target.value)}
              className="rounded-md border border-slate-300 bg-white px-2.5 py-1.5 text-xs focus:border-blue-800 focus:outline-none"
            >
              <option value="ALL">Tất cả các lớp</option>
              {classOptions.map((cls) => (
                <option key={cls} value={cls}>
                  Lớp {cls}
                </option>
              ))}
            </select>
          </div>

          {students.length > 0 && (
            <button
              type="button"
              onClick={() => setClearConfirmOpen(true)}
              className="inline-flex items-center gap-1 rounded-md border border-red-200 bg-white px-3 py-1.5 text-xs font-medium text-red-700 hover:bg-red-50 whitespace-nowrap shrink-0"
            >
              <Trash2 className="h-3.5 w-3.5" />
              Xóa toàn bộ danh sách
            </button>
          )}
        </div>

        {students.length === 0 ? (
          <div className="px-6 py-12 text-center">
            <p className="text-sm font-medium text-slate-700">Kỳ thi chưa có danh sách học sinh</p>
            <p className="mt-1 text-xs text-slate-500">
              Tải file Excel mẫu gồm cột &ldquo;Cấp học&rdquo; và &ldquo;Điểm thi&rdquo;, điền dữ liệu và tải lên.
            </p>
          </div>
        ) : (
          <div className="overflow-x-auto">
            <table className="w-full text-left text-sm">
              <thead className="border-b border-slate-200 bg-slate-50 text-xs font-medium text-slate-600">
                <tr>
                  <th className="px-3 py-2.5 text-center">STT</th>
                  <th className="px-3 py-2.5">SBD</th>
                  <th className="px-3 py-2.5">Họ và tên</th>
                  <th className="px-3 py-2.5">Ngày sinh</th>
                  <th className="px-3 py-2.5">Lớp</th>
                  <th className="px-3 py-2.5">Cấp học</th>
                  <th className="px-3 py-2.5">Điểm thi</th>
                  <th className="px-3 py-2.5 text-right">Thao tác</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100">
                {filteredStudents.map((stu, idx) => (
                  <tr
                    key={stu.id}
                    className={!stu.site ? 'bg-amber-50/50' : 'hover:bg-slate-50/70'}
                  >
                    <td className="px-3 py-2 text-center font-mono-num text-xs text-slate-500">
                      {idx + 1}
                    </td>
                    <td className="px-3 py-2 font-mono-num text-xs font-semibold text-blue-900">
                      {stu.sbd || '—'}
                    </td>
                    <td className="px-3 py-2 font-medium text-slate-900">{stu.fullName}</td>
                    <td className="px-3 py-2 font-mono-num text-xs text-slate-700">{stu.dob || '—'}</td>
                    <td className="px-3 py-2 text-xs font-medium text-slate-800">{stu.className || '—'}</td>
                    <td className="px-3 py-2 text-xs text-slate-700">{stu.level || '—'}</td>
                    <td className="px-3 py-2">
                      <select
                        value={stu.site || ''}
                        onChange={(e) =>
                          handleInlineSiteChange(stu, (e.target.value as ExamSite | '') || '')
                        }
                        className={`rounded border px-2 py-1 text-xs font-medium ${
                          !stu.site
                            ? 'border-amber-400 bg-amber-50 text-amber-900'
                            : 'border-slate-300 bg-white text-slate-800'
                        }`}
                      >
                        <option value="">-- Chưa phân điểm thi --</option>
                        <option value={SITE_MAIN}>{SITE_MAIN}</option>
                        <option value={SITE_YEN_SON}>{SITE_YEN_SON}</option>
                      </select>
                    </td>
                    <td className="px-3 py-2 text-right">
                      <div className="inline-flex items-center gap-1">
                        <button
                          type="button"
                          onClick={() => openEditStudent(stu)}
                          title="Sửa thông tin"
                          className="rounded p-1.5 text-slate-500 hover:bg-slate-100 hover:text-slate-900"
                        >
                          <Pencil className="h-3.5 w-3.5" />
                        </button>
                        <button
                          type="button"
                          onClick={() => onDeleteStudent(stu.id)}
                          title="Xóa khỏi kỳ thi"
                          className="rounded p-1.5 text-red-600 hover:bg-red-50"
                        >
                          <Trash2 className="h-3.5 w-3.5" />
                        </button>
                      </div>
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        )}
      </div>

      {/* Add / Edit Single Student Modal */}
      {(editingStudent || isNewStudentModal) && (
        <div className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/50 p-4">
          <div className="w-full max-w-md rounded-lg border border-slate-200 bg-white p-6 shadow-xl">
            <div className="flex items-center justify-between border-b border-slate-200 pb-3">
              <h3 className="text-base font-semibold text-slate-900">
                {editingStudent ? 'Cập nhật thông tin thí sinh' : 'Thêm học sinh dự thi'}
              </h3>
              <button
                type="button"
                onClick={() => {
                  setEditingStudent(null);
                  setIsNewStudentModal(false);
                }}
                className="rounded p-1 text-slate-400 hover:bg-slate-100"
              >
                <X className="h-4 w-4" />
              </button>
            </div>
            <form onSubmit={handleSaveModal} className="mt-4 space-y-3">
              <div>
                <label className="block text-xs font-medium text-slate-700">
                  Họ và tên <span className="text-red-600">*</span>
                </label>
                <input
                  type="text"
                  required
                  value={studentForm.fullName}
                  onChange={(e) => setStudentForm({ ...studentForm, fullName: e.target.value })}
                  className="mt-1 w-full rounded-md border border-slate-300 px-3 py-2 text-sm focus:border-blue-800 focus:outline-none"
                />
              </div>
              <div className="grid grid-cols-2 gap-3">
                <div>
                  <label className="block text-xs font-medium text-slate-700">Ngày sinh</label>
                  <input
                    type="text"
                    value={studentForm.dob}
                    onChange={(e) => setStudentForm({ ...studentForm, dob: e.target.value })}
                    placeholder="dd/mm/yyyy"
                    className="mt-1 w-full rounded-md border border-slate-300 px-3 py-2 text-sm font-mono-num focus:border-blue-800 focus:outline-none"
                  />
                </div>
                <div>
                  <label className="block text-xs font-medium text-slate-700">Giới tính</label>
                  <select
                    value={studentForm.gender}
                    onChange={(e) => setStudentForm({ ...studentForm, gender: e.target.value })}
                    className="mt-1 w-full rounded-md border border-slate-300 bg-white px-3 py-2 text-sm focus:border-blue-800 focus:outline-none"
                  >
                    <option value="Nam">Nam</option>
                    <option value="Nữ">Nữ</option>
                  </select>
                </div>
              </div>
              <div className="grid grid-cols-2 gap-3">
                <div>
                  <label className="block text-xs font-medium text-slate-700">Lớp</label>
                  <input
                    type="text"
                    value={studentForm.className}
                    onChange={(e) => setStudentForm({ ...studentForm, className: e.target.value })}
                    placeholder="9A"
                    className="mt-1 w-full rounded-md border border-slate-300 px-3 py-2 text-sm focus:border-blue-800 focus:outline-none"
                  />
                </div>
                <div>
                  <label className="block text-xs font-medium text-slate-700">Cấp học</label>
                  <select
                    value={studentForm.level}
                    onChange={(e) =>
                      setStudentForm({
                        ...studentForm,
                        level: e.target.value as 'Tiểu học' | 'THCS' | '',
                      })
                    }
                    className="mt-1 w-full rounded-md border border-slate-300 bg-white px-3 py-2 text-sm focus:border-blue-800 focus:outline-none"
                  >
                    <option value="">-- Chọn cấp --</option>
                    <option value="Tiểu học">Tiểu học</option>
                    <option value="THCS">THCS</option>
                  </select>
                </div>
              </div>
              <div>
                <label className="block text-xs font-medium text-slate-700">
                  Điểm thi <span className="text-red-600">*</span>
                </label>
                <select
                  value={studentForm.site}
                  onChange={(e) =>
                    setStudentForm({ ...studentForm, site: e.target.value as ExamSite | '' })
                  }
                  className="mt-1 w-full rounded-md border border-slate-300 bg-white px-3 py-2 text-sm focus:border-blue-800 focus:outline-none"
                >
                  <option value="">-- Chưa phân điểm thi --</option>
                  <option value={SITE_MAIN}>{SITE_MAIN}</option>
                  <option value={SITE_YEN_SON}>{SITE_YEN_SON}</option>
                </select>
              </div>
              <div>
                <label className="block text-xs font-medium text-slate-700">Ghi chú</label>
                <input
                  type="text"
                  value={studentForm.note}
                  onChange={(e) => setStudentForm({ ...studentForm, note: e.target.value })}
                  className="mt-1 w-full rounded-md border border-slate-300 px-3 py-2 text-sm focus:border-blue-800 focus:outline-none"
                />
              </div>
              <div className="flex justify-end gap-2 border-t border-slate-200 pt-4">
                <button
                  type="button"
                  onClick={() => {
                    setEditingStudent(null);
                    setIsNewStudentModal(false);
                  }}
                  className="rounded-md border border-slate-300 bg-white px-4 py-2 text-xs font-medium text-slate-700 hover:bg-slate-50"
                >
                  Hủy
                </button>
                <button
                  type="submit"
                  className="rounded-md bg-blue-900 px-4 py-2 text-xs font-medium text-white hover:bg-blue-950"
                >
                  Lưu thông tin
                </button>
              </div>
            </form>
          </div>
        </div>
      )}

      <ConfirmDialog
        open={clearConfirmOpen}
        danger
        title="Xác nhận xóa toàn bộ danh sách học sinh"
        description={`Bạn sắp xóa toàn bộ ${students.length} học sinh khỏi kỳ thi "${exam.name}". Hành động này không thể hoàn tác.`}
        confirmLabel="Xóa toàn bộ"
        onCancel={() => setClearConfirmOpen(false)}
        onConfirm={async () => {
          await onClearAllStudents();
          setClearConfirmOpen(false);
        }}
      />
    </div>
  );
}
