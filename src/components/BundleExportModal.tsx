import { useMemo, useState } from 'react';
import {
  AlertTriangle,
  Archive,
  CheckCircle2,
  FileDown,
  FolderArchive,
  X,
} from 'lucide-react';
import type { Exam, ExportFontSize, FormRecord, PhachSheet, Student } from '../types/exam';
import {
  collectAllExamFormGroups,
  exportExamFormsArchiveZip,
  type ArchiveFormatChoice,
  type ArchiveSiteExportMode,
} from '../utils/exporters';
import { SITE_MAIN, SITE_YEN_SON } from '../utils/examDefaults';
import {
  ATTACHED_MINUTES_DOCUMENTS,
  EXAM_MINUTES_TEMPLATES,
} from '../utils/minutesExporters';

interface BundleExportModalProps {
  open: boolean;
  exam: Exam | null;
  students: Student[];
  phachSheets?: PhachSheet[];
  onClose: () => void;
  onRecordForm: (
    type: FormRecord['type'],
    title: string,
    format: FormRecord['format']
  ) => Promise<void>;
  onNotify: (type: 'success' | 'error', text: string) => void;
}

const FORMAT_OPTIONS: { value: ArchiveFormatChoice; label: string; desc: string }[] = [
  {
    value: 'all',
    label: 'Tất cả định dạng (PDF + Word + Excel)',
    desc: 'Gồm 9 tệp (3 loại biểu mẫu × 3 định dạng), phân sẵn 3 thư mục.',
  },
  {
    value: 'pdf',
    label: 'Chỉ định dạng PDF (.pdf)',
    desc: 'Gồm 3 tệp PDF chuẩn phông chữ tiếng Việt, sẵn sàng in ngay.',
  },
  {
    value: 'docx',
    label: 'Chỉ định dạng Word (.docx)',
    desc: 'Gồm 3 tệp Word dễ chỉnh sửa bổ sung trên Microsoft Word.',
  },
  {
    value: 'xlsx',
    label: 'Chỉ định dạng Excel (.xlsx)',
    desc: 'Gồm 3 tệp Excel chia từng sheet theo phòng thi và điểm thi.',
  },
];

export function BundleExportModal({
  open,
  exam,
  students,
  phachSheets = [],
  onClose,
  onRecordForm,
  onNotify,
}: BundleExportModalProps) {
  const [formatChoice, setFormatChoice] = useState<ArchiveFormatChoice>('all');
  const [siteExportMode, setSiteExportMode] =
    useState<ArchiveSiteExportMode>('PER_SITE_FOLDERS');
  const [fontSize, setFontSize] = useState<ExportFontSize>(13);
  const [includeMinutes, setIncludeMinutes] = useState<boolean>(true);
  const [includePhach, setIncludePhach] = useState<boolean>(true);
  const [includeMergePhach, setIncludeMergePhach] = useState<boolean>(true);
  const [busy, setBusy] = useState(false);
  const [errorMsg, setErrorMsg] = useState('');

  const bundleSummary = useMemo(() => {
    if (!exam || !open) return null;
    return collectAllExamFormGroups(exam, students);
  }, [exam, students, open]);

  const siteStats = useMemo(() => {
    if (!bundleSummary) return null;
    const countFor = (site: string) => ({
      attendance: bundleSummary.attendanceGroups.filter((g) => g.siteName === site).length,
      submission: bundleSummary.submissionGroups.filter((g) => g.siteName === site).length,
      grading: bundleSummary.gradingGroups.filter((g) => g.siteName === site).length,
    });
    return {
      main: countFor(SITE_MAIN),
      yenSon: countFor(SITE_YEN_SON),
    };
  }, [bundleSummary]);

  if (!open || !exam || !bundleSummary || !siteStats) return null;

  const isSingleSite = siteExportMode === SITE_MAIN || siteExportMode === SITE_YEN_SON;
  const visibleAttendanceCount =
    siteExportMode === SITE_MAIN
      ? siteStats.main.attendance
      : siteExportMode === SITE_YEN_SON
        ? siteStats.yenSon.attendance
        : bundleSummary.attendanceGroups.length;
  const visibleSubmissionCount =
    siteExportMode === SITE_MAIN
      ? siteStats.main.submission
      : siteExportMode === SITE_YEN_SON
        ? siteStats.yenSon.submission
        : bundleSummary.submissionGroups.length;
  const visibleGradingCount =
    siteExportMode === SITE_MAIN
      ? siteStats.main.grading
      : siteExportMode === SITE_YEN_SON
        ? siteStats.yenSon.grading
        : bundleSummary.gradingGroups.length;

  const hasStudentForms =
    visibleAttendanceCount > 0 || visibleSubmissionCount > 0 || visibleGradingCount > 0;
  const hasData = hasStudentForms || includeMinutes;

  const siteModeOptions: { value: ArchiveSiteExportMode; label: string; desc: string }[] = [
    {
      value: 'PER_SITE_FOLDERS',
      label: 'Tách riêng từng điểm thi (mỗi điểm 1 thư mục riêng)',
      desc: `${SITE_MAIN}: ${siteStats.main.attendance} phòng · ${SITE_YEN_SON}: ${siteStats.yenSon.attendance} phòng (tất cả môn thi).`,
    },
    {
      value: SITE_MAIN,
      label: `Chỉ xuất ${SITE_MAIN} (tất cả môn thi)`,
      desc: `Gồm ${siteStats.main.attendance} phòng danh sách, ${siteStats.main.submission} phiếu thu bài, ${siteStats.main.grading} phiếu chấm/phách.`,
    },
    {
      value: SITE_YEN_SON,
      label: `Chỉ xuất ${SITE_YEN_SON} (tất cả môn thi)`,
      desc: `Gồm ${siteStats.yenSon.attendance} phòng danh sách, ${siteStats.yenSon.submission} phiếu thu bài, ${siteStats.yenSon.grading} phiếu chấm/phách.`,
    },
    {
      value: 'MERGED_ALL',
      label: 'Gộp chung cả hai điểm thi (cấu trúc cũ)',
      desc: `Gồm toàn bộ ${bundleSummary.attendanceGroups.length} phòng/nhóm trong cùng một bộ thư mục.`,
    },
  ];

  const handleDownloadArchive = async () => {
    setBusy(true);
    setErrorMsg('');
    try {
      const res = await exportExamFormsArchiveZip(exam, students, formatChoice, {
        attendanceOrientation: 'landscape',
        sheetOrientation: 'portrait',
        fontSize,
        includeMinutes,
        includePhach,
        includeMergePhach,
        phachSheets,
        siteExportMode,
      });

      const recordedFormat: FormRecord['format'] =
        formatChoice === 'docx' || formatChoice === 'xlsx' || formatChoice === 'pdf'
          ? formatChoice
          : 'pdf';

      await onRecordForm(
        'attendance_list',
        `Xuất gói hồ sơ nén (${res.filename} · ${res.fileCount} tệp)`,
        recordedFormat
      );
      onNotify(
        'success',
        `Đã xuất gói hồ sơ "${res.filename}" (${res.fileCount} tệp). Bạn có thể giải nén trực tiếp bằng WinRAR.`
      );
      onClose();
    } catch (err) {
      const msg = err instanceof Error ? err.message : 'Không thể tạo tệp nén hồ sơ kỳ thi.';
      setErrorMsg(msg);
      onNotify('error', msg);
    } finally {
      setBusy(false);
    }
  };

  return (
    <div className="no-print fixed inset-0 z-50 flex items-center justify-center bg-slate-900/50 p-4">
      <div className="max-h-[92vh] w-full max-w-xl overflow-y-auto rounded-lg border border-slate-200 bg-white p-6 shadow-xl">
        <div className="flex items-start justify-between gap-3 border-b border-slate-200 pb-3.5">
          <div className="flex items-center gap-2.5">
            <div className="flex h-9 w-9 shrink-0 items-center justify-center rounded-md bg-blue-50 text-blue-900">
              <FolderArchive className="h-5 w-5" />
            </div>
            <div>
              <h3 className="text-base font-semibold text-slate-900">
                Xuất toàn bộ hồ sơ kỳ thi dạng file nén
              </h3>
              <p className="text-xs text-slate-500">Kỳ thi: {exam.name}</p>
            </div>
          </div>
          <button
            type="button"
            disabled={busy}
            onClick={onClose}
            className="rounded p-1 text-slate-400 hover:bg-slate-100 hover:text-slate-700 disabled:opacity-50"
            aria-label="Đóng"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        <div className="mt-4 space-y-4">
          {/* Site export mode selector */}
          <div>
            <label className="block text-xs font-semibold text-slate-700 mb-2">
              Điểm thi xuất hồ sơ (tất cả môn thi)
            </label>
            <div className="space-y-2">
              {siteModeOptions.map((opt) => (
                <label
                  key={opt.value}
                  className={`flex cursor-pointer items-start gap-2.5 rounded-md border px-3 py-2 text-xs transition-colors ${
                    siteExportMode === opt.value
                      ? 'border-blue-900 bg-blue-50/50'
                      : 'border-slate-200 bg-white hover:bg-slate-50'
                  }`}
                >
                  <input
                    type="radio"
                    name="archiveSiteMode"
                    value={opt.value}
                    checked={siteExportMode === opt.value}
                    onChange={() => setSiteExportMode(opt.value)}
                    className="mt-0.5 h-3.5 w-3.5 text-blue-900"
                  />
                  <div>
                    <div className="font-medium text-slate-900">{opt.label}</div>
                    <div className="text-[11px] text-slate-500">{opt.desc}</div>
                  </div>
                </label>
              ))}
            </div>
          </div>

          {/* Folder overview */}
          <div className="rounded-md border border-slate-200 bg-slate-50 p-3.5 text-xs">
            <div className="font-semibold text-slate-800 mb-2">
              Thành phần bên trong gói nén
              {siteExportMode === 'PER_SITE_FOLDERS'
                ? ' (trong từng thư mục điểm thi)'
                : isSingleSite
                  ? ` (${siteExportMode})`
                  : ''}
              :
            </div>
            <ul className="space-y-1.5 text-slate-700">
              <li className="flex items-center justify-between gap-2">
                <span className="flex items-center gap-1.5">
                  <CheckCircle2 className="h-3.5 w-3.5 text-emerald-600 shrink-0" />
                  <span>
                    <strong>01_Danh_sach_du_thi/</strong> — Danh sách dự thi (Khổ A4 ngang)
                  </span>
                </span>
                <span className="font-mono-num font-semibold text-slate-900">
                  {visibleAttendanceCount} phòng/nhóm
                </span>
              </li>
              <li className="flex items-center justify-between gap-2">
                <span className="flex items-center gap-1.5">
                  <CheckCircle2 className="h-3.5 w-3.5 text-emerald-600 shrink-0" />
                  <span>
                    <strong>02_Phieu_thu_bai/</strong> — Phiếu thu bài (Khổ A4 dọc)
                  </span>
                </span>
                <span className="font-mono-num font-semibold text-slate-900">
                  {visibleSubmissionCount} phiếu
                </span>
              </li>
              <li className="flex items-center justify-between gap-2">
                <span className="flex items-center gap-1.5">
                  <CheckCircle2 className="h-3.5 w-3.5 text-emerald-600 shrink-0" />
                  <span>
                    <strong>03_Phieu_cham_bai/</strong> — Phiếu chấm bài (Khổ A4 dọc)
                  </span>
                </span>
                <span className="font-mono-num font-semibold text-slate-900">
                  {visibleGradingCount} phiếu
                </span>
              </li>
              <li className="flex items-center justify-between gap-2 pt-1 border-t border-slate-200/80">
                <label className="flex cursor-pointer items-center gap-1.5">
                  <input
                    type="checkbox"
                    checked={includeMinutes}
                    onChange={(e) => setIncludeMinutes(e.target.checked)}
                    className="h-3.5 w-3.5 rounded text-blue-900"
                  />
                  <span>
                    <strong>04_Bo_bien_ban_thi/</strong> — Bộ biên bản (Mẫu M1 – M13), Mẫu M14 (file PDF riêng) &amp; 2 file PDF quy định gốc
                  </span>
                </label>
                <span className="font-mono-num font-semibold text-slate-900">
                  {includeMinutes
                    ? `${EXAM_MINUTES_TEMPLATES.length - 1} mẫu + M14 PDF + ${ATTACHED_MINUTES_DOCUMENTS.length} PDF gốc`
                    : 'Bỏ qua'}
                </span>
              </li>
              <li className="flex items-center justify-between gap-2 pt-1 border-t border-slate-200/80">
                <label className="flex cursor-pointer items-center gap-1.5">
                  <input
                    type="checkbox"
                    checked={includePhach}
                    onChange={(e) => setIncludePhach(e.target.checked)}
                    className="h-3.5 w-3.5 rounded text-blue-900"
                  />
                  <span>
                    <strong>05_Phieu_ghi_so_phach/</strong> — Phiếu ghi số phách (Khổ A4 dọc)
                  </span>
                </label>
                <span className="font-mono-num font-semibold text-slate-900">
                  {includePhach ? `${visibleGradingCount} phiếu` : 'Bỏ qua'}
                </span>
              </li>
              <li className="flex items-center justify-between gap-2 pt-1 border-t border-slate-200/80">
                <label className="flex cursor-pointer items-center gap-1.5">
                  <input
                    type="checkbox"
                    checked={includeMergePhach}
                    onChange={(e) => setIncludeMergePhach(e.target.checked)}
                    className="h-3.5 w-3.5 rounded text-blue-900"
                  />
                  <span>
                    <strong>06_Phieu_ghep_phach_nhap_diem/</strong> — Phiếu ghép phách &amp; nhập điểm (Khổ A4 ngang)
                  </span>
                </label>
                <span className="font-mono-num font-semibold text-slate-900">
                  {includeMergePhach ? `${visibleGradingCount} phiếu` : 'Bỏ qua'}
                </span>
              </li>
            </ul>
          </div>

          {!hasData && (
            <div className="flex items-start gap-2 rounded-md border border-red-200 bg-red-50 px-3.5 py-2.5 text-xs text-red-800">
              <AlertTriangle className="mt-0.5 h-4 w-4 shrink-0 text-red-700" />
              <span>
                Kỳ thi chưa có thí sinh được gán Điểm thi. Vui lòng nhập danh sách học sinh và gán
                Điểm thi trước khi xuất gói hồ sơ.
              </span>
            </div>
          )}

          {hasData && bundleSummary.unsplitPlansCount > 0 && (
            <div className="flex items-start gap-2 rounded-md border border-amber-300 bg-amber-50 px-3.5 py-2.5 text-xs text-amber-900">
              <AlertTriangle className="mt-0.5 h-4 w-4 shrink-0 text-amber-700" />
              <span>
                Có <strong>{bundleSummary.unsplitPlansCount}</strong> lượt môn/điểm thi chưa thực
                hiện chia phòng. Hệ thống sẽ tạm gom theo nhóm &ldquo;Toàn điểm thi&rdquo; cho các
                phần chưa chia phòng.
              </span>
            </div>
          )}

          {/* Format choice */}
          <div>
            <label className="block text-xs font-semibold text-slate-700 mb-2">
              Chọn định dạng tệp trong gói nén
            </label>
            <div className="space-y-2">
              {FORMAT_OPTIONS.map((opt) => (
                <label
                  key={opt.value}
                  className={`flex cursor-pointer items-start gap-2.5 rounded-md border px-3 py-2.5 text-xs transition-colors ${
                    formatChoice === opt.value
                      ? 'border-blue-900 bg-blue-50/50'
                      : 'border-slate-200 bg-white hover:bg-slate-50'
                  }`}
                >
                  <input
                    type="radio"
                    name="archiveFormat"
                    value={opt.value}
                    checked={formatChoice === opt.value}
                    onChange={() => setFormatChoice(opt.value)}
                    className="mt-0.5 h-3.5 w-3.5 text-blue-900"
                  />
                  <div>
                    <div className="font-medium text-slate-900">{opt.label}</div>
                    <div className="text-[11px] text-slate-500">{opt.desc}</div>
                  </div>
                </label>
              ))}
            </div>
          </div>

          {/* Font size option */}
          <div className="flex items-center justify-between rounded-md border border-slate-200 px-3.5 py-2.5">
            <span className="text-xs font-medium text-slate-700">Cỡ chữ biểu mẫu:</span>
            <div className="inline-flex rounded-md border border-slate-200 bg-slate-50 p-0.5">
              {([13, 14] as ExportFontSize[]).map((sz) => (
                <button
                  key={sz}
                  type="button"
                  onClick={() => setFontSize(sz)}
                  className={`rounded px-2.5 py-1 text-xs font-medium font-mono-num transition-colors ${
                    fontSize === sz
                      ? 'bg-white text-slate-900 shadow-xs'
                      : 'text-slate-600 hover:text-slate-900'
                  }`}
                >
                  {sz}pt
                </button>
              ))}
            </div>
          </div>

          <p className="text-[11px] text-slate-500 leading-relaxed">
            Gói hồ sơ được nén theo chuẩn <strong>.zip</strong> (tương thích hoàn toàn để mở và
            giải nén bằng <strong>WinRAR</strong>, 7-Zip hoặc Windows Explorer).
          </p>

          {errorMsg && (
            <div className="rounded-md border border-red-200 bg-red-50 px-3 py-2 text-xs text-red-700">
              {errorMsg}
            </div>
          )}
        </div>

        <div className="mt-6 flex items-center justify-end gap-2.5 border-t border-slate-200 pt-4">
          <button
            type="button"
            disabled={busy}
            onClick={onClose}
            className="rounded-md border border-slate-300 bg-white px-4 py-2 text-xs font-medium text-slate-700 hover:bg-slate-50 disabled:opacity-50"
          >
            Hủy bỏ
          </button>
          <button
            type="button"
            disabled={!hasData || busy}
            onClick={handleDownloadArchive}
            className="inline-flex items-center gap-1.5 rounded-md bg-blue-900 px-4 py-2 text-xs font-medium text-white hover:bg-blue-950 disabled:cursor-not-allowed disabled:opacity-50"
          >
            {busy ? (
              <>
                <Archive className="h-3.5 w-3.5 animate-pulse" />
                Đang đóng gói hồ sơ...
              </>
            ) : (
              <>
                <FileDown className="h-3.5 w-3.5" />
                Tải file nén (.zip — mở bằng WinRAR)
              </>
            )}
          </button>
        </div>
      </div>
    </div>
  );
}
