import { Fragment, useEffect, useMemo, useState, type CSSProperties } from 'react';
import { Download, Eye, FileDown, FileSpreadsheet, FileText, Printer, X } from 'lucide-react';
import type { Exam, ExamSite, ExportFontSize, FormRecord } from '../types/exam';
import { formatDateVN } from '../utils/examAlgorithms';
import {
  ALL_SITES,
  formatScheduleSubjectLabel,
  normalizeExam,
  normalizeSessionLabel,
  SITE_MAIN,
} from '../utils/examDefaults';
import {
  ATTACHED_MINUTES_DOCUMENTS,
  buildDrumCommandRows,
  downloadAttachedMinutesDoc,
  EXAM_MINUTES_TEMPLATES,
  exportExamMinutesDocx,
  exportExamMinutesExcel,
  exportExamMinutesPdf,
  extractDatePartsVN,
  sortSchedulesForDrum,
  type AttachedMinutesDocument,
  type ExamMinutesTemplateId,
  type MinutesExportContext,
} from '../utils/minutesExporters';
import { DottedLine, DottedSegments } from './DottedLine';

interface ExamMinutesPageProps {
  exam: Exam | null;
  onRecordForm: (
    type: FormRecord['type'],
    title: string,
    format: FormRecord['format']
  ) => Promise<void>;
}

const ALL_TEMPLATE_IDS: ExamMinutesTemplateId[] = EXAM_MINUTES_TEMPLATES.map((t) => t.id);

function MinutesSheetHeader({
  code,
  examName,
  siteName,
}: {
  code: string;
  examName: string;
  siteName: string;
}) {
  return (
    <div>
      <div className="text-right font-bold text-[0.92em]">{code}</div>
      <div className="mt-0.5 grid grid-cols-12 gap-3 items-start text-[0.94em] leading-snug">
        <div className="col-span-5 text-center font-bold">
          <div>UBND XÃ BA VÌ</div>
          <div>KỲ THI: {examName}</div>
          <div>ĐIỂM THI: {siteName}</div>
        </div>
        <div className="col-span-7 text-center font-bold">
          <div>CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM</div>
          <div className="inline-block border-b border-black pb-0.5">Độc lập – Tự do – Hạnh phúc</div>
        </div>
      </div>
    </div>
  );
}

export function ExamMinutesPage({ exam, onRecordForm }: ExamMinutesPageProps) {
  const normalizedExam = useMemo(() => (exam ? normalizeExam(exam) : null), [exam]);
  const subjects = normalizedExam?.subjects ?? [];

  const [subjectScope, setSubjectScope] = useState<string>('');
  const [siteScope, setSiteScope] = useState<'ALL_SITES' | ExamSite>(SITE_MAIN);
  const [selectedTemplates, setSelectedTemplates] = useState<ExamMinutesTemplateId[]>(ALL_TEMPLATE_IDS);
  const [fontSize, setFontSize] = useState<ExportFontSize>(13);
  const [busyFormat, setBusyFormat] = useState<'docx' | 'xlsx' | 'pdf' | null>(null);
  const [viewingDoc, setViewingDoc] = useState<AttachedMinutesDocument | null>(null);
  const [downloadingDocId, setDownloadingDocId] = useState<string | null>(null);

  useEffect(() => {
    if (!normalizedExam) return;
    if (subjects.length > 0) {
      setSubjectScope(subjects[0].id);
      setSiteScope(subjects[0].sites[0] ?? SITE_MAIN);
    } else {
      setSubjectScope('');
      setSiteScope(SITE_MAIN);
    }
  }, [normalizedExam?.id]);

  const activeSubject = useMemo(
    () => subjects.find((s) => s.id === subjectScope) ?? subjects[0] ?? null,
    [subjects, subjectScope]
  );

  const exportContexts: MinutesExportContext[] = useMemo(() => {
    if (!normalizedExam) return [];
    const targetSubjects =
      subjectScope === 'ALL_SUBJECTS' ? subjects : activeSubject ? [activeSubject] : [];

    const result: MinutesExportContext[] = [];
    if (targetSubjects.length === 0) {
      const targetSites = siteScope === 'ALL_SITES' ? ALL_SITES : [siteScope];
      for (const st of targetSites) {
        result.push({
          examName: normalizedExam.name,
          siteName: st,
          examDate: normalizedExam.examDate,
          subjectName: normalizedExam.subject || 'Toán',
          schedules: sortSchedulesForDrum(subjects.filter((s) => s.sites.includes(st))),
        });
      }
      return result;
    }

    for (const sub of targetSubjects) {
      const allowedSites = ALL_SITES.filter((st) => sub.sites.includes(st));
      const targetSites =
        siteScope === 'ALL_SITES'
          ? allowedSites
          : allowedSites.includes(siteScope)
            ? [siteScope]
            : [siteScope];
      for (const st of targetSites) {
        result.push({
          examName: normalizedExam.name,
          siteName: st,
          examDate: sub.examDate,
          subjectName: sub.subjectName,
          schedules: sortSchedulesForDrum(subjects.filter((s) => s.sites.includes(st))),
        });
      }
    }
    return result;
  }, [normalizedExam, subjects, subjectScope, activeSubject, siteScope]);

  const toggleTemplate = (id: ExamMinutesTemplateId) => {
    setSelectedTemplates((prev) =>
      prev.includes(id) ? prev.filter((item) => item !== id) : [...prev, id]
    );
  };

  const orderedSelectedTemplates = useMemo(
    () => ALL_TEMPLATE_IDS.filter((id) => selectedTemplates.includes(id)),
    [selectedTemplates]
  );

  if (!normalizedExam) {
    return (
      <div className="rounded-lg border border-slate-200 bg-white p-10 text-center">
        <p className="text-base font-medium text-slate-800">Chưa chọn kỳ thi</p>
        <p className="mt-1 text-sm text-slate-500">
          Vui lòng chọn kỳ thi để xem và xuất bộ biên bản phục vụ coi thi (Mẫu M1 – M14).
        </p>
      </div>
    );
  }

  const canExport = exportContexts.length > 0 && orderedSelectedTemplates.length > 0;

  const handleExportWord = async () => {
    if (!canExport) return;
    setBusyFormat('docx');
    try {
      await exportExamMinutesDocx(
        normalizedExam.name,
        exportContexts,
        orderedSelectedTemplates,
        fontSize
      );
      await onRecordForm(
        'exam_minutes',
        `Xuất bộ biên bản thi (${orderedSelectedTemplates.length} mẫu × ${exportContexts.length} lượt)`,
        'docx'
      );
    } finally {
      setBusyFormat(null);
    }
  };

  const handleExportExcel = async () => {
    if (!canExport) return;
    setBusyFormat('xlsx');
    try {
      await exportExamMinutesExcel(
        normalizedExam.name,
        exportContexts,
        orderedSelectedTemplates,
        fontSize
      );
      await onRecordForm(
        'exam_minutes',
        `Xuất bộ biên bản thi (${orderedSelectedTemplates.length} mẫu × ${exportContexts.length} lượt)`,
        'xlsx'
      );
    } finally {
      setBusyFormat(null);
    }
  };

  const handleExportPdf = async () => {
    if (!canExport) return;
    setBusyFormat('pdf');
    try {
      await exportExamMinutesPdf(
        normalizedExam.name,
        exportContexts,
        orderedSelectedTemplates,
        fontSize
      );
      await onRecordForm(
        'exam_minutes',
        `Xuất bộ biên bản thi (${orderedSelectedTemplates.length} mẫu × ${exportContexts.length} lượt)`,
        'pdf'
      );
    } finally {
      setBusyFormat(null);
    }
  };

  const handlePrint = async () => {
    if (!canExport) return;
    await onRecordForm(
      'exam_minutes',
      `In bộ biên bản thi (${orderedSelectedTemplates.length} mẫu × ${exportContexts.length} lượt)`,
      'print'
    );
    window.print();
  };

  return (
    <div className="space-y-5">
      <style media="print">{`
        @page minutes-portrait { size: A4 portrait; margin: 20mm 15mm 20mm 20mm; }
        @page minutes-landscape { size: A4 landscape; margin: 20mm 15mm 20mm 20mm; }
        .minutes-portrait-sheet { page: minutes-portrait; }
        .minutes-landscape-sheet { page: minutes-landscape; }
      `}</style>

      {/* Filters & Template Selector */}
      <div className="no-print rounded-lg border border-slate-200 bg-white p-4 space-y-4">
        <div className="grid grid-cols-1 gap-3 md:grid-cols-2">
          <div>
            <label className="block text-xs font-medium text-slate-700">
              Môn thi &amp; Ngày thi áp dụng
            </label>
            <select
              value={subjectScope}
              onChange={(e) => setSubjectScope(e.target.value)}
              className="mt-1 w-full rounded-md border border-slate-300 bg-white px-3 py-2 text-xs font-medium focus:border-blue-800 focus:outline-none"
            >
              {subjects.map((sub) => (
                <option key={sub.id} value={sub.id}>
                  {formatScheduleSubjectLabel(sub)} — Ngày {formatDateVN(sub.examDate)} ({normalizeSessionLabel(sub.session)})
                </option>
              ))}
              {subjects.length > 1 && (
                <option value="ALL_SUBJECTS">Tất cả các môn thi ({subjects.length} môn)</option>
              )}
            </select>
          </div>

          <div>
            <label className="block text-xs font-medium text-slate-700">Điểm thi</label>
            <select
              value={siteScope}
              onChange={(e) => setSiteScope(e.target.value as 'ALL_SITES' | ExamSite)}
              className="mt-1 w-full rounded-md border border-slate-300 bg-white px-3 py-2 text-xs font-medium focus:border-blue-800 focus:outline-none"
            >
              {ALL_SITES.map((st) => (
                <option key={st} value={st}>
                  {st}
                </option>
              ))}
              <option value="ALL_SITES">Cả hai điểm thi (tách từng bộ)</option>
            </select>
          </div>
        </div>

        <div className="border-t border-slate-100 pt-3">
          <div className="flex flex-wrap items-center justify-between gap-2 mb-2.5">
            <span className="text-xs font-semibold text-slate-800">
              Chọn mẫu biên bản trong bộ (Mẫu M1 – M14):
            </span>
            <div className="flex items-center gap-2">
              <button
                type="button"
                onClick={() => setSelectedTemplates(ALL_TEMPLATE_IDS)}
                className="rounded border border-slate-300 bg-white px-2.5 py-1 text-xs font-medium text-slate-700 hover:bg-slate-50 whitespace-nowrap"
              >
                Chọn tất cả ({ALL_TEMPLATE_IDS.length} mẫu)
              </button>
              <button
                type="button"
                onClick={() => setSelectedTemplates([])}
                className="rounded border border-slate-300 bg-white px-2.5 py-1 text-xs font-medium text-slate-700 hover:bg-slate-50 whitespace-nowrap"
              >
                Bỏ chọn
              </button>
            </div>
          </div>

          <div className="grid grid-cols-1 gap-2 sm:grid-cols-2 lg:grid-cols-3">
            {EXAM_MINUTES_TEMPLATES.map((tpl) => {
              const checked = selectedTemplates.includes(tpl.id);
              return (
                <label
                  key={tpl.id}
                  className={`flex cursor-pointer items-start gap-2 rounded-md border px-2.5 py-2 text-xs transition-colors ${
                    checked
                      ? 'border-blue-900 bg-blue-50/50 text-slate-900'
                      : 'border-slate-200 bg-white text-slate-600 hover:bg-slate-50'
                  }`}
                >
                  <input
                    type="checkbox"
                    checked={checked}
                    onChange={() => toggleTemplate(tpl.id)}
                    className="mt-0.5 h-3.5 w-3.5 rounded text-blue-900"
                  />
                  <div className="min-w-0">
                    <div className="font-semibold text-slate-900">
                      {tpl.code} · {tpl.orientation === 'landscape' ? 'A4 ngang' : 'A4 dọc'}
                    </div>
                    <div className="truncate text-[11px] text-slate-500" title={tpl.title}>
                      {tpl.title}
                    </div>
                  </div>
                </label>
              );
            })}
          </div>
        </div>

        <div className="border-t border-slate-100 pt-2.5 text-xs text-slate-600">
          Mẫu biên bản giữ nguyên nguyên bản quy định; hệ thống tự động điền{' '}
          <strong className="text-slate-900">Kỳ thi</strong>,{' '}
          <strong className="text-slate-900">Điểm thi</strong>,{' '}
          <strong className="text-slate-900">Ngày thi</strong> và{' '}
          <strong className="text-slate-900">Môn thi</strong> theo thông tin đã chọn.
        </div>
      </div>

      {/* Original Attached PDF Regulations (Unmodified, not converted to templates) */}
      <div className="no-print rounded-lg border border-slate-200 bg-white p-4 space-y-3">
        <div>
          <h3 className="text-xs font-semibold text-slate-800">
            Tài liệu quy định đính kèm nguyên bản (PDF gốc)
          </h3>
          <p className="mt-0.5 text-[11px] text-slate-500">
            Giữ nguyên 100% nội dung và định dạng file gốc, không tạo thành biểu mẫu. Tự động kèm theo trong thư mục{' '}
            <strong className="text-slate-700">04_Bo_bien_ban_thi/</strong> khi xuất gói hồ sơ nén.
          </p>
        </div>

        <div className="grid grid-cols-1 gap-3 md:grid-cols-2">
          {ATTACHED_MINUTES_DOCUMENTS.map((docItem) => (
            <div
              key={docItem.id}
              className="flex flex-wrap items-center justify-between gap-3 rounded-md border border-slate-200 bg-slate-50/70 px-3.5 py-2.5"
            >
              <div className="flex min-w-0 items-center gap-2.5">
                <div className="flex h-8 w-8 shrink-0 items-center justify-center rounded border border-red-200 bg-red-50 text-red-700">
                  <FileText className="h-4 w-4" />
                </div>
                <div className="min-w-0">
                  <div className="truncate text-xs font-semibold text-slate-900">
                    {docItem.title}
                  </div>
                  <div className="truncate text-[11px] text-slate-500">{docItem.subtitle}</div>
                </div>
              </div>

              <div className="flex items-center gap-1.5 shrink-0">
                <button
                  type="button"
                  onClick={() => setViewingDoc(docItem)}
                  className="inline-flex items-center gap-1 rounded-md border border-slate-300 bg-white px-2.5 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50 whitespace-nowrap"
                >
                  <Eye className="h-3.5 w-3.5" />
                  Xem bản gốc
                </button>
                <button
                  type="button"
                  disabled={downloadingDocId === docItem.id}
                  onClick={async () => {
                    setDownloadingDocId(docItem.id);
                    try {
                      await downloadAttachedMinutesDoc(docItem);
                      await onRecordForm(
                        'exam_minutes',
                        `Tải file gốc: ${docItem.title}`,
                        'pdf'
                      );
                    } finally {
                      setDownloadingDocId(null);
                    }
                  }}
                  className="inline-flex items-center gap-1 rounded-md border border-red-300 bg-white px-2.5 py-1.5 text-xs font-medium text-red-800 hover:bg-red-50 disabled:opacity-50 whitespace-nowrap"
                >
                  <Download className="h-3.5 w-3.5" />
                  {downloadingDocId === docItem.id ? 'Đang tải...' : 'Tải PDF gốc'}
                </button>
              </div>
            </div>
          ))}
        </div>
      </div>

      {/* Export Toolbar */}
      <div className="no-print flex flex-wrap items-center justify-between gap-4 rounded-lg border border-slate-200 bg-white px-4 py-3">
        <div className="flex items-center gap-3">
          <span className="text-xs font-medium text-slate-600 whitespace-nowrap">
            Cỡ chữ (Times New Roman):
          </span>
          <div className="inline-flex rounded-md border border-slate-200 bg-slate-50 p-0.5">
            {([13, 14] as ExportFontSize[]).map((sz) => (
              <button
                key={sz}
                type="button"
                onClick={() => setFontSize(sz)}
                className={`rounded px-2.5 py-1 text-xs font-medium transition-colors whitespace-nowrap shrink-0 font-mono-num ${
                  fontSize === sz
                    ? 'bg-white text-slate-900 shadow-xs'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                {sz}pt
              </button>
            ))}
          </div>
          <span className="hidden sm:inline text-xs text-slate-500 tabular-nums">
            {orderedSelectedTemplates.length} mẫu · {exportContexts.length} lượt môn/điểm
          </span>
        </div>

        <div className="flex flex-wrap items-center gap-2">
          <button
            type="button"
            disabled={!canExport || busyFormat !== null}
            onClick={handleExportWord}
            className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3 py-1.5 text-xs font-medium text-slate-800 transition-colors hover:bg-slate-50 disabled:cursor-not-allowed disabled:opacity-50 whitespace-nowrap shrink-0"
          >
            <FileText className="h-3.5 w-3.5 text-blue-800" />
            {busyFormat === 'docx' ? 'Đang xuất Word...' : 'Xuất Word (.docx)'}
          </button>

          <button
            type="button"
            disabled={!canExport || busyFormat !== null}
            onClick={handleExportExcel}
            className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3 py-1.5 text-xs font-medium text-slate-800 transition-colors hover:bg-slate-50 disabled:cursor-not-allowed disabled:opacity-50 whitespace-nowrap shrink-0"
          >
            <FileSpreadsheet className="h-3.5 w-3.5 text-emerald-700" />
            {busyFormat === 'xlsx' ? 'Đang xuất Excel...' : 'Xuất Excel (.xlsx)'}
          </button>

          <button
            type="button"
            disabled={!canExport || busyFormat !== null}
            onClick={handleExportPdf}
            className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3 py-1.5 text-xs font-medium text-slate-800 transition-colors hover:bg-slate-50 disabled:cursor-not-allowed disabled:opacity-50 whitespace-nowrap shrink-0"
          >
            <FileDown className="h-3.5 w-3.5 text-red-700" />
            {busyFormat === 'pdf' ? 'Đang xuất PDF...' : 'Xuất PDF (.pdf)'}
          </button>

          <button
            type="button"
            disabled={!canExport}
            onClick={handlePrint}
            className="inline-flex items-center gap-1.5 rounded-md bg-blue-900 px-3.5 py-1.5 text-xs font-medium text-white transition-colors hover:bg-blue-950 disabled:cursor-not-allowed disabled:opacity-50 whitespace-nowrap shrink-0"
          >
            <Printer className="h-3.5 w-3.5" />
            In trực tiếp
          </button>
        </div>
      </div>

      {/* Live Preview Sheets */}
      {!canExport ? (
        <div className="rounded-lg border border-slate-200 bg-white p-10 text-center">
          <p className="text-sm font-medium text-slate-700">Chưa chọn mẫu biên bản nào</p>
          <p className="mt-1 text-xs text-slate-500">
            Vui lòng tích chọn ít nhất một mẫu biên bản ở phía trên để xem trước và xuất tệp.
          </p>
        </div>
      ) : (
        <div className="print-only-area space-y-6">
          {(() => {
            const seenM14Sites = new Set<string>();
            return exportContexts.map((ctx, cIdx) => {
              const dp = extractDatePartsVN(ctx.examDate);
              const subjectText = ctx.subjectName || '';
              const baseSheetPt = fontSize === 14 ? 12.5 : 11.5;

              return orderedSelectedTemplates.map((tplId) => {
                if (tplId === 'M14') {
                  const siteKey = String(ctx.siteName || '');
                  if (seenM14Sites.has(siteKey)) return null;
                  seenM14Sites.add(siteKey);
                }
                const meta = EXAM_MINUTES_TEMPLATES.find((t) => t.id === tplId)!;
                const isLandscape = meta.orientation === 'landscape';
                const sheetClass = isLandscape ? 'minutes-landscape-sheet' : 'minutes-portrait-sheet';
                const isCompact = tplId === 'M2' || tplId === 'M4' || tplId === 'M5' || tplId === 'M6_M7' || tplId === 'M10' || tplId === 'M11';
                const printFitVars = {
                  '--print-font-size': `${tplId === 'M6_M7' ? 10 : isLandscape ? 10 : isCompact ? 10.5 : fontSize === 14 ? 13 : 12}pt`,
                  '--print-cell-py': tplId === 'M2' || tplId === 'M4' || tplId === 'M5' ? '2px' : '3px',
                  '--print-sheet-pad': '0mm',
                } as CSSProperties;

                return (
                  <div
                    key={`${cIdx}_${tplId}`}
                    className={`print-page-break doc-preview-sheet ${sheetClass} mx-auto rounded-lg border border-slate-300 bg-white shadow-xs`}
                    style={{
                      maxWidth: isLandscape ? '297mm' : '210mm',
                      padding: '20mm 15mm 20mm 20mm',
                      fontSize: `${baseSheetPt}pt`,
                      ...(tplId === 'M14' ? { breakInside: 'auto', pageBreakInside: 'auto' } : {}),
                      ...printFitVars,
                    }}
                  >
                  {tplId === 'M1' && (
                    <div className="space-y-3">
                      <MinutesSheetHeader code="Mẫu M1" examName={ctx.examName} siteName={ctx.siteName} />
                      <div className="text-center font-bold">
                        Buổi thi thứ: ............. ngày thi: {dp.full}
                      </div>
                      <div className="text-center font-bold">DANH SÁCH CÁN BỘ COI THI VẮNG MẶT</div>
                      <table className="text-[0.92em]">
                        <thead>
                          <tr className="text-center font-bold">
                            <th className="w-12 px-2 py-1.5">TT</th>
                            <th className="px-2 py-1.5">Họ và tên</th>
                            <th className="px-2 py-1.5">Đơn vị công tác</th>
                            <th className="px-2 py-1.5">Lý do vắng</th>
                          </tr>
                        </thead>
                        <tbody>
                          {Array.from({ length: 10 }, (_, i) => (
                            <tr key={i}>
                              <td className="px-2 py-1.5 text-center">{i + 1}.</td>
                              <td className="px-2 py-1.5"></td>
                              <td className="px-2 py-1.5"></td>
                              <td className="px-2 py-1.5"></td>
                            </tr>
                          ))}
                        </tbody>
                      </table>

                      <div className="pt-1 text-center font-bold">
                        DANH SÁCH CÁN BỘ COI THI ĐƯỢC BỔ SUNG
                      </div>
                      <table className="text-[0.92em]">
                        <thead>
                          <tr className="text-center font-bold">
                            <th className="w-12 px-2 py-1.5">TT</th>
                            <th className="px-2 py-1.5">Họ và tên</th>
                            <th className="px-2 py-1.5">Đơn vị công tác</th>
                            <th className="px-2 py-1.5">Ghi chú</th>
                          </tr>
                        </thead>
                        <tbody>
                          {Array.from({ length: 10 }, (_, i) => (
                            <tr key={i}>
                              <td className="px-2 py-1.5 text-center">{i + 1}.</td>
                              <td className="px-2 py-1.5"></td>
                              <td className="px-2 py-1.5"></td>
                              <td className="px-2 py-1.5"></td>
                            </tr>
                          ))}
                        </tbody>
                      </table>
                      <div className="text-[0.92em]">
                        <strong>Ghi chú:</strong>{' '}
                        <span className="italic">
                          chỉ ghi những biến động về Cán bộ Coi thi so với buổi thi trước
                        </span>
                      </div>
                    </div>
                  )}

                  {tplId === 'M2' && (
                    <div className="space-y-2.5">
                      <MinutesSheetHeader code="Mẫu M2" examName={ctx.examName} siteName={ctx.siteName} />
                      <div className="text-center font-bold leading-snug">
                        <div>BIÊN BẢN PHÂN CÔNG COI THI, GIÁM SÁT</div>
                        <div>VÀ CÁCH ĐÁNH SỐ BÁO DANH TRONG PHÒNG THI</div>
                      </div>
                      <div className="text-center font-bold">
                        Buổi thi thứ: ............. ngày thi: {dp.full}
                      </div>
                      <div className="space-y-1 text-[0.94em]">
                        <DottedLine label="1. Cách đánh số báo danh: Cách " />
                        <div>2. Coi thi, Giám sát:</div>
                      </div>
                      <table className="text-[0.9em]">
                        <thead>
                          <tr className="text-center font-bold">
                            <th className="w-10 px-1.5 py-1">TT</th>
                            <th className="w-20 px-1.5 py-1">Phòng thi số</th>
                            <th className="px-2 py-1">Họ tên Cán bộ Coi thi 1</th>
                            <th className="px-2 py-1">Họ tên Cán bộ Coi thi 2</th>
                            <th className="px-2 py-1">Họ tên Giám sát</th>
                          </tr>
                        </thead>
                        <tbody>
                          {Array.from({ length: 20 }, (_, i) => (
                            <tr key={i}>
                              <td className="px-1.5 py-1 text-center">{i + 1}</td>
                              <td className="px-1.5 py-1"></td>
                              <td className="px-2 py-1"></td>
                              <td className="px-2 py-1"></td>
                              <td className="px-2 py-1"></td>
                            </tr>
                          ))}
                        </tbody>
                      </table>
                      <div className="grid grid-cols-2 pt-2 text-center">
                        <div />
                        <div>
                          <div className="font-bold">TRƯỞNG ĐIỂM THI</div>
                          <div className="italic text-[0.92em]">(Họ tên và chữ ký)</div>
                        </div>
                      </div>
                    </div>
                  )}

                  {tplId === 'M3' && (
                    <div className="space-y-3">
                      <MinutesSheetHeader code="Mẫu M3" examName={ctx.examName} siteName={ctx.siteName} />
                      <div className="pt-2 text-center font-bold">
                        BIÊN BẢN XÁC NHẬN NIÊM PHONG BỘ ĐỀ THI
                      </div>
                      <div className="text-center font-bold">
                        Buổi thi thứ: ............. ngày thi: {dp.full}
                      </div>
                      <div className="space-y-2 leading-relaxed">
                        <div>
                          Hồi: ...... giờ ...... ngày {dp.day} tháng {dp.month} năm {dp.year}; tại
                          phòng làm việc chung của Điểm thi.
                        </div>
                        <DottedLine label="1. Họ và tên Cán bộ Coi thi: " />
                        <div className="pl-5">
                          <DottedLine label="Đơn vị công tác: " />
                        </div>
                        <DottedLine label="2. Họ và tên Cán bộ Coi thi: " />
                        <div className="pl-5">
                          <DottedLine label="Đơn vị công tác: " />
                        </div>
                        <DottedLine label="3. Họ và tên giám sát thi: " />
                        <div className="pl-5">
                          <DottedLine label="Đơn vị công tác: " />
                        </div>
                        <div className="font-bold pt-1">Xác nhận tình trạng niêm phong Gói đựng đề thi:</div>
                        <DottedLine />
                        <DottedLine />
                        <DottedLine />
                        <div className="pt-1">Họ tên, chữ ký của các thành viên chứng kiến:</div>
                        <DottedLine />
                        <DottedLine />
                        <DottedLine />
                      </div>
                      <div className="grid grid-cols-2 pt-3 text-center">
                        <div />
                        <div>
                          <div className="italic">
                            Ba Vì, ngày {dp.day} tháng {dp.month} năm {dp.year}
                          </div>
                          <div className="font-bold">TRƯỞNG ĐIỂM THI</div>
                          <div className="italic text-[0.92em]">(Họ tên và chữ ký)</div>
                        </div>
                      </div>
                    </div>
                  )}

                  {tplId === 'M4' && (
                    <div className="space-y-2.5">
                      <MinutesSheetHeader code="Mẫu M4" examName={ctx.examName} siteName={ctx.siteName} />
                      <div className="text-center font-bold leading-snug">
                        <div>BIÊN BẢN</div>
                        <div>GIAO ĐỀ THI CHO CÁN BỘ COI THI</div>
                      </div>
                      <div className="text-center font-bold">
                        Buổi thi thứ: ............. ngày thi: {dp.full}
                      </div>
                      <div className="text-[0.94em] space-y-1">
                        <DottedSegments
                          segments={[
                            { label: 'Họ tên người giao: ', stopFraction: 0.46 },
                            { label: 'Chức vụ: ', stopFraction: 0.76 },
                            { label: 'Chữ ký: ', stopFraction: 1.0 },
                          ]}
                        />
                        <div>
                          Đã tiến hành giao đề thi cho các Cán bộ Coi thi{' '}
                          <span className="italic">(Cán bộ Coi thi ghi tình trạng niêm phong túi đề thi)</span>
                        </div>
                      </div>
                      <table className="text-[0.9em]">
                        <thead>
                          <tr className="text-center font-bold">
                            <th className="w-10 px-1.5 py-1">TT</th>
                            <th className="w-20 px-1.5 py-1">Phòng thi số</th>
                            <th className="px-2 py-1">Họ tên người nhận</th>
                            <th className="w-20 px-1.5 py-1">Số túi đề</th>
                            <th className="w-36 px-2 py-1">Tình trạng niêm phong</th>
                            <th className="w-24 px-1.5 py-1">Ký nhận</th>
                          </tr>
                        </thead>
                        <tbody>
                          {Array.from({ length: 20 }, (_, i) => (
                            <tr key={i}>
                              <td className="px-1.5 py-1 text-center">{i + 1}</td>
                              <td className="px-1.5 py-1"></td>
                              <td className="px-2 py-1"></td>
                              <td className="px-1.5 py-1"></td>
                              <td className="px-2 py-1"></td>
                              <td className="px-1.5 py-1"></td>
                            </tr>
                          ))}
                        </tbody>
                      </table>
                      <div className="text-[0.94em] pt-1">
                        <DottedLine label="Các hiện tượng đặc biệt (nếu có): " />
                      </div>
                    </div>
                  )}

                  {tplId === 'M5' && (
                    <div className="space-y-2.5">
                      <MinutesSheetHeader code="Mẫu M5" examName={ctx.examName} siteName={ctx.siteName} />
                      <div className="text-center font-bold">BIÊN BẢN THU BÀI THI</div>
                      <div className="text-center font-bold">
                        Buổi thi thứ: ............. ngày thi: {dp.full} &nbsp;&nbsp;&nbsp; Môn thi:{' '}
                        {subjectText || '........................'}
                      </div>
                      <div className="text-[0.94em] space-y-1">
                        <DottedLine label="Họ và tên người nhận bài thi: " />
                        <DottedSegments
                          segments={[
                            { label: 'Chức vụ Điểm thi: ', stopFraction: 0.54 },
                            { label: 'Chữ ký: ', stopFraction: 1.0 },
                          ]}
                        />
                      </div>
                      <table className="text-[0.9em]">
                        <thead>
                          <tr className="text-center font-bold">
                            <th className="w-16 px-1.5 py-1.5">Phòng thi</th>
                            <th className="w-16 px-1.5 py-1.5">Số đề thi thừa</th>
                            <th className="w-16 px-1.5 py-1.5">Số bài thi</th>
                            <th className="w-16 px-1.5 py-1.5">Số tờ giấy thi</th>
                            <th className="px-2 py-1.5">Họ tên người nộp bài</th>
                            <th className="w-24 px-1.5 py-1.5">Ký nộp</th>
                          </tr>
                        </thead>
                        <tbody>
                          {Array.from({ length: 11 }, (_, i) => (
                            <Fragment key={i}>
                              <tr>
                                <td rowSpan={2} className="px-1.5 py-1" />
                                <td rowSpan={2} className="px-1.5 py-1" />
                                <td rowSpan={2} className="px-1.5 py-1" />
                                <td rowSpan={2} className="px-1.5 py-1" />
                                <td className="px-2 py-1">Cán bộ Coi thi 1:</td>
                                <td className="px-1.5 py-1" />
                              </tr>
                              <tr>
                                <td className="px-2 py-1">Cán bộ Coi thi 2:</td>
                                <td className="px-1.5 py-1" />
                              </tr>
                            </Fragment>
                          ))}
                        </tbody>
                      </table>
                    </div>
                  )}

                  {tplId === 'M6_M7' && (
                    <div className="space-y-4 text-[0.94em]">
                      <div className="space-y-1.5">
                        <MinutesSheetHeader code="Mẫu M6" examName={ctx.examName} siteName={ctx.siteName} />
                        <div className="text-center font-bold leading-snug">
                          <div>BIÊN BẢN</div>
                          <div>Vi phạm của học sinh</div>
                        </div>
                        <div className="space-y-1.5">
                          <DottedLine
                            label={`Hồi ...... giờ ...... ngày ${dp.full}, trong giờ thi môn: `}
                            value={subjectText}
                          />
                          <DottedLine label="Họ và tên học sinh vi phạm: " />
                          <DottedSegments
                            segments={[
                              { label: 'Số báo danh: ', stopFraction: 0.55 },
                              { label: ', tại Phòng thi số: ', stopFraction: 1.0 },
                            ]}
                          />
                          <DottedLine label="Hiện tượng: " />
                          <DottedLine />
                          <DottedLine label="Tài liệu thu được: " />
                          <DottedLine label="Biện pháp đã giải quyết: " />
                          <DottedLine label="Đề nghị hình thức kỷ luật: " />
                        </div>
                        <div className="grid grid-cols-4 gap-2 pt-2 text-center text-[0.92em]">
                          {[
                            ['Học sinh vi phạm', '(họ tên, chữ ký)'],
                            ['Cán bộ Coi thi 1', '(họ tên, chữ ký)'],
                            ['Cán bộ Coi thi 2', '(họ tên, chữ ký)'],
                            ['Giám sát Coi thi', '(họ tên, chữ ký)'],
                          ].map(([t, sub]) => (
                            <div key={t}>
                              <div className="font-bold">{t}</div>
                              <div className="italic">{sub}</div>
                            </div>
                          ))}
                        </div>
                      </div>

                      <hr className="border-t-2 border-black my-4" />

                      <div className="space-y-1.5">
                        <MinutesSheetHeader code="Mẫu M7" examName={ctx.examName} siteName={ctx.siteName} />
                        <div className="text-center font-bold leading-snug">
                          <div>BIÊN BẢN</div>
                          <div>Vi phạm của cán bộ làm thi</div>
                        </div>
                        <div className="space-y-1.5">
                          <DottedLine
                            label={`Hồi ...... giờ ...... ngày ${dp.full}, trong giờ thi môn: `}
                            value={subjectText}
                          />
                          <DottedLine label="Họ và tên người vi phạm quy chế thi: " />
                          <DottedSegments
                            segments={[
                              { label: 'Chức vụ, nơi công tác: ', stopFraction: 0.56 },
                              { label: ', Chức vụ trong Điểm thi: ', stopFraction: 1.0 },
                            ]}
                          />
                          <DottedLine label="Hiện tượng vi phạm: " />
                          <DottedLine label="Biện pháp đã giải quyết: " />
                          <DottedLine label="Đề nghị hình thức kỷ luật: " />
                        </div>
                        <div className="grid grid-cols-4 gap-2 pt-2 text-center text-[0.92em]">
                          {[
                            ['Người vi phạm', '(họ tên, chữ ký)'],
                            ['Người chứng kiến', '(họ tên, chữ ký)'],
                            ['Giám sát thi', '(họ tên, chữ ký)'],
                            ['Trưởng điểm thi', '(họ tên, ký và đóng dấu)'],
                          ].map(([t, sub]) => (
                            <div key={t}>
                              <div className="font-bold">{t}</div>
                              <div className="italic">{sub}</div>
                            </div>
                          ))}
                        </div>
                      </div>
                    </div>
                  )}

                  {tplId === 'M8' && (
                    <div className="space-y-2.5">
                      <MinutesSheetHeader code="Mẫu M8" examName={ctx.examName} siteName={ctx.siteName} />
                      <div className="pt-1 text-center font-bold leading-snug">
                        <div>BIÊN BẢN</div>
                        <div>Về sự việc bất thường xảy ra trong phòng thi</div>
                      </div>
                      <div className="space-y-1.5 leading-relaxed pt-2">
                        <div>
                          Hồi ............ giờ ........... phút ngày {dp.day} tháng {dp.month} năm {dp.year}.
                        </div>
                        <DottedSegments
                          segments={[
                            { label: 'Trong giờ thi môn: ', value: subjectText, stopFraction: 0.58 },
                            { label: 'Phòng thi số: ', stopFraction: 1.0 },
                          ]}
                        />
                        <DottedLine label="đã xảy ra sự việc như sau: " />
                        {Array.from({ length: 7 }, (_, i) => (
                          <DottedLine key={`a_${i}`} />
                        ))}
                        <DottedLine label="Biện pháp đã giải quyết: " />
                        {Array.from({ length: 10 }, (_, i) => (
                          <DottedLine key={`b_${i}`} />
                        ))}
                      </div>
                      <div className="grid grid-cols-4 gap-2 pt-3 text-center text-[0.92em]">
                        {[
                          'Cán bộ Coi thi số 1',
                          'Cán bộ Coi thi số 2',
                          'Giám sát Phòng thi',
                          'Trưởng Điểm thi',
                        ].map((t) => (
                          <div key={t}>
                            <div className="font-bold">{t}</div>
                            <div className="italic">(họ tên, chữ ký)</div>
                          </div>
                        ))}
                      </div>
                    </div>
                  )}

                  {tplId === 'M9' && (
                    <div className="space-y-3">
                      <MinutesSheetHeader code="Mẫu M9" examName={ctx.examName} siteName={ctx.siteName} />
                      <div className="pt-2 text-center leading-snug">
                        <div className="font-bold">BIÊN BẢN XÁC NHẬN</div>
                        <div className="font-bold">NIÊM PHONG TÚI ĐỀ THI</div>
                        <div className="italic">(dùng tại Phòng thi)</div>
                      </div>
                      <div className="text-center font-bold">
                        Buổi thi thứ: ............. ngày thi: {dp.full}
                      </div>
                      <div className="pl-16 font-bold space-y-1">
                        <DottedLine label="Môn thi: " value={subjectText} />
                        <DottedLine label="Phòng thi số: " />
                      </div>
                      <div className="space-y-2 leading-relaxed pt-1">
                        <div>
                          Hồi: ......... giờ ...... ngày {dp.day} tháng {dp.month} năm {dp.year};
                        </div>
                        <div className="font-bold">Xác nhận tình trạng niêm phong túi đề thi:</div>
                        <DottedLine />
                        <DottedLine />
                        <DottedLine />
                        <div className="font-bold pt-1">Họ tên, chữ ký của các học sinh chứng kiến:</div>
                        <DottedLine label="1. Họ và tên học sinh thứ nhất: " />
                        <DottedSegments
                          segments={[
                            { label: 'Số báo danh: ', stopFraction: 0.46 },
                            { label: 'chữ ký: ', stopFraction: 1.0 },
                          ]}
                        />
                        <DottedLine label="2. Họ và tên học sinh thứ hai: " />
                        <DottedSegments
                          segments={[
                            { label: 'Số báo danh: ', stopFraction: 0.46 },
                            { label: 'chữ ký: ', stopFraction: 1.0 },
                          ]}
                        />
                      </div>
                      <div className="grid grid-cols-2 gap-6 pt-5 text-center">
                        <div>
                          <div className="font-bold">CÁN BỘ COI THI SỐ 1</div>
                          <div className="italic">(Họ tên và chữ ký)</div>
                        </div>
                        <div>
                          <div className="font-bold">CÁN BỘ COI THI SỐ 2</div>
                          <div className="italic">(Họ tên và chữ ký)</div>
                        </div>
                      </div>
                    </div>
                  )}

                  {tplId === 'M10' && (
                    <div className="space-y-2.5">
                      <MinutesSheetHeader code="Mẫu M10" examName={ctx.examName} siteName={ctx.siteName} />
                      <div className="grid grid-cols-12">
                        <div className="col-span-5" />
                        <div className="col-span-7 text-center font-bold">
                          <div>BIÊN BẢN NIÊM PHONG, MỞ NIÊM PHONG</div>
                          <div>TỦ ĐỰNG ĐỀ THI, BÀI THI</div>
                        </div>
                      </div>
                      <table className="text-[0.9em]">
                        <thead>
                          <tr className="text-center font-bold">
                            <th className="w-20 px-1.5 py-2">Ngày tháng</th>
                            <th className="w-16 px-1.5 py-2">Giờ</th>
                            <th className="w-40 px-2 py-2">Hiện trạng trước khi mở niêm phong</th>
                            <th className="px-2 py-2">Lý do mở niêm phong</th>
                            <th className="w-52 px-2 py-2">Họ tên, chữ ký người chứng kiến</th>
                            <th className="w-56 px-2 py-2">Ghi chú</th>
                          </tr>
                        </thead>
                        <tbody>
                          {Array.from({ length: 6 }, (_, i) => (
                            <tr key={i}>
                              <td className="px-1.5 py-2"></td>
                              <td className="px-1.5 py-2"></td>
                              <td className="px-2 py-2"></td>
                              <td className="px-2 py-2"></td>
                              <td className="px-2 py-2"></td>
                              <td className="px-2 py-2">
                                Sau khi mở niêm phong tủ đã tiến hành niêm phong lại vào hồi ............... cùng ngày.
                              </td>
                            </tr>
                          ))}
                        </tbody>
                      </table>
                      <div className="grid grid-cols-12 pt-2 text-center">
                        <div className="col-span-7" />
                        <div className="col-span-5">
                          <div className="font-bold">TRƯỞNG ĐIỂM THI</div>
                          <div className="italic text-[0.92em]">(Ký và ghi rõ họ tên)</div>
                        </div>
                      </div>
                    </div>
                  )}

                  {tplId === 'M11' && (
                    <div className="space-y-2.5">
                      <MinutesSheetHeader code="Mẫu M11" examName={ctx.examName} siteName={ctx.siteName} />
                      <div className="grid grid-cols-12">
                        <div className="col-span-5" />
                        <div className="col-span-7 text-center font-bold">
                          <div>BIÊN BẢN TRỰC</div>
                          <div>BẢO MẬT ĐỀ THI, BÀI THI</div>
                        </div>
                      </div>
                      <table className="text-[0.9em]">
                        <thead>
                          <tr className="text-center font-bold">
                            <th className="w-20 px-1.5 py-2">Ngày</th>
                            <th className="w-36 px-1.5 py-2">Từ (h) - đến (h)</th>
                            <th className="w-44 px-2 py-2">Họ tên người trực</th>
                            <th className="px-2 py-2">Tình hình trong thời gian trực</th>
                            <th className="w-24 px-1.5 py-2">Ký bàn giao</th>
                            <th className="w-48 px-2 py-2">Họ tên, chữ ký người nhận ca trực</th>
                          </tr>
                        </thead>
                        <tbody>
                          {Array.from({ length: 12 }, (_, i) => (
                            <tr key={i}>
                              <td className="px-1.5 py-1.5"></td>
                              <td className="px-1.5 py-1.5 text-center">......h.... - ......h....</td>
                              <td className="px-2 py-1.5"></td>
                              <td className="px-2 py-1.5"></td>
                              <td className="px-1.5 py-1.5"></td>
                              <td className="px-2 py-1.5"></td>
                            </tr>
                          ))}
                        </tbody>
                      </table>
                      <div className="grid grid-cols-12 pt-2 text-center">
                        <div className="col-span-7" />
                        <div className="col-span-5">
                          <div className="font-bold">TRƯỞNG ĐIỂM THI</div>
                          <div className="italic text-[0.92em]">(ký và ghi rõ họ tên)</div>
                        </div>
                      </div>
                    </div>
                  )}

                  {tplId === 'M12' && (
                    <div className="space-y-3">
                      <MinutesSheetHeader code="Mẫu M12" examName={ctx.examName} siteName={ctx.siteName} />
                      <div className="pt-2 text-center font-bold leading-snug">
                        <div>DANH SÁCH HỌC SINH VI PHẠM</div>
                        <div>BỊ HUỶ KẾT QUẢ BÀI THI</div>
                      </div>
                      <div className="text-center font-bold">
                        Buổi thi thứ: ............. ngày thi: {dp.full}
                      </div>
                      <table className="text-[0.94em]">
                        <thead>
                          <tr className="text-center font-bold">
                            <th className="w-10 px-1.5 py-2">TT</th>
                            <th className="w-20 px-1.5 py-2">Phòng thi</th>
                            <th className="w-20 px-1.5 py-2">SBD</th>
                            <th className="px-2 py-2">Họ và tên</th>
                            <th className="w-28 px-1.5 py-2">Ngày sinh</th>
                            <th className="w-36 px-2 py-2">Ghi chú</th>
                          </tr>
                        </thead>
                        <tbody>
                          {Array.from({ length: 5 }, (_, i) => (
                            <tr key={i}>
                              <td className="px-1.5 py-2 text-center">{i + 1}</td>
                              <td className="px-1.5 py-2"></td>
                              <td className="px-1.5 py-2"></td>
                              <td className="px-2 py-2"></td>
                              <td className="px-1.5 py-2"></td>
                              <td className="px-2 py-2"></td>
                            </tr>
                          ))}
                        </tbody>
                      </table>
                      <div className="pl-6">Danh sách này có .............. học sinh.</div>
                      <div className="grid grid-cols-2 gap-6 pt-3 text-center">
                        <div>
                          <div className="font-bold">THƯ KÝ ĐIỂM THI</div>
                          <div className="italic">(Ký và ghi rõ họ tên)</div>
                        </div>
                        <div>
                          <div className="font-bold">TRƯỞNG ĐIỂM THI</div>
                          <div className="italic">(Ký và ghi rõ họ tên)</div>
                        </div>
                      </div>
                    </div>
                  )}

                  {tplId === 'M13' && (
                    <div className="space-y-3">
                      <MinutesSheetHeader code="Mẫu M13" examName={ctx.examName} siteName={ctx.siteName} />
                      <div className="pt-2 text-center font-bold">DANH SÁCH HỌC SINH VẮNG THI</div>
                      <div className="text-center font-bold">
                        Buổi thi thứ: ............. ngày thi: {dp.full}
                      </div>
                      <table className="text-[0.92em]">
                        <thead>
                          <tr className="text-center font-bold">
                            <th className="w-10 px-1.5 py-1.5">TT</th>
                            <th className="w-16 px-1.5 py-1.5">Môn</th>
                            <th className="w-20 px-1.5 py-1.5">Phòng thi</th>
                            <th className="w-20 px-1.5 py-1.5">SBD</th>
                            <th className="px-2 py-1.5">Họ và tên</th>
                            <th className="w-24 px-1.5 py-1.5">Ngày sinh</th>
                            <th className="w-36 px-2 py-1.5">Lý do vắng thi</th>
                          </tr>
                        </thead>
                        <tbody>
                          {Array.from({ length: 10 }, (_, i) => (
                            <tr key={i}>
                              <td className="px-1.5 py-1.5 text-center">{i + 1}</td>
                              <td className="px-1.5 py-1.5"></td>
                              <td className="px-1.5 py-1.5"></td>
                              <td className="px-1.5 py-1.5"></td>
                              <td className="px-2 py-1.5"></td>
                              <td className="px-1.5 py-1.5"></td>
                              <td className="px-2 py-1.5"></td>
                            </tr>
                          ))}
                        </tbody>
                      </table>
                      <div className="pl-6">Danh sách này có .............. học sinh.</div>
                      <div className="grid grid-cols-2 gap-6 pt-3 text-center">
                        <div>
                          <div className="font-bold">THƯ KÝ ĐIỂM THI</div>
                          <div className="italic">(Ký và ghi rõ họ tên)</div>
                        </div>
                        <div>
                          <div className="font-bold">TRƯỞNG ĐIỂM THI</div>
                          <div className="italic">(Ký và ghi rõ họ tên)</div>
                        </div>
                      </div>
                    </div>
                  )}

                  {tplId === 'M14' && (
                    <div className="space-y-4">
                      <div className="text-right font-bold text-[0.92em]">Mẫu M14</div>
                      <div className="space-y-0.5 text-center font-bold leading-snug">
                        <div className="text-[1.02em]">ỦY BAN NHÂN DÂN XÃ BA VÌ</div>
                        <div className="text-[1.04em]">KỲ THI: {ctx.examName}</div>
                        <div className="text-[0.94em]">ĐIỂM THI: {ctx.siteName}</div>
                      </div>
                      <div className="pt-3 text-center text-[1.28em] font-bold uppercase tracking-wide">
                        HIỆU LỆNH TRỐNG
                      </div>
                      <div className="space-y-5 pt-1">
                        {sortSchedulesForDrum(
                          ctx.schedules && ctx.schedules.length > 0
                            ? ctx.schedules
                            : [
                                {
                                  id: 'fallback',
                                  subjectName: ctx.subjectName || 'Toán',
                                  level: 'Cả hai',
                                  grade: 'Tất cả',
                                  examDate: ctx.examDate,
                                  session: 'Buổi sáng',
                                  startTime: '07:30',
                                  durationMinutes: 90,
                                  sites: [],
                                },
                              ]
                        ).map((sched) => {
                          const rows = buildDrumCommandRows(sched.startTime, sched.durationMinutes);
                          const dateStr = sched.examDate
                            ? formatDateVN(sched.examDate)
                            : '............';
                          const gradePart = sched.grade ? ` – Khối: ${sched.grade}` : '';
                          return (
                            <div
                              key={sched.id}
                              style={{ breakInside: 'avoid', pageBreakInside: 'avoid' }}
                              className="space-y-1.5"
                            >
                              <div className="font-bold text-[0.98em]">
                                Môn: {formatScheduleSubjectLabel(sched)}
                                {gradePart} | Ngày {dateStr} ({normalizeSessionLabel(sched.session)})
                                {' – '}Làm bài: {sched.durationMinutes} phút
                              </div>
                              <table className="w-full text-[1.02em]">
                                <thead>
                                  <tr className="text-center font-bold">
                                    <th className="w-[17%] px-2 py-2.5 align-middle">Thời gian</th>
                                    <th className="w-[62%] px-3 py-2.5 align-middle">
                                      Nội dung hiệu lệnh
                                    </th>
                                    <th className="w-[21%] px-2 py-2.5 align-middle">
                                      Hiệu lệnh
                                      <br />
                                      trống
                                    </th>
                                  </tr>
                                </thead>
                                <tbody>
                                  {rows.map((r, rIdx) => (
                                    <tr key={rIdx}>
                                      <td className="px-2 py-2.5 text-center font-bold tabular-nums">
                                        {r.time}
                                      </td>
                                      <td className="px-3 py-2.5 text-left">{r.content}</td>
                                      <td className="px-2 py-2.5 text-center">{r.signal}</td>
                                    </tr>
                                  ))}
                                </tbody>
                              </table>
                            </div>
                          );
                        })}
                      </div>
                    </div>
                  )}
                </div>
                );
              });
            });
          })()}
        </div>
      )}

      {/* Inline Original PDF Viewer Modal */}
      {viewingDoc && (
        <div className="no-print fixed inset-0 z-50 flex items-center justify-center bg-slate-900/60 p-4">
          <div className="flex h-[90vh] w-full max-w-5xl flex-col overflow-hidden rounded-lg border border-slate-200 bg-white shadow-2xl">
            <div className="flex items-center justify-between gap-3 border-b border-slate-200 px-4 py-3">
              <div className="min-w-0">
                <h3 className="truncate text-sm font-semibold text-slate-900">
                  {viewingDoc.title}
                </h3>
                <p className="truncate text-xs text-slate-500">{viewingDoc.subtitle}</p>
              </div>
              <div className="flex items-center gap-2 shrink-0">
                <button
                  type="button"
                  disabled={downloadingDocId === viewingDoc.id}
                  onClick={async () => {
                    setDownloadingDocId(viewingDoc.id);
                    try {
                      await downloadAttachedMinutesDoc(viewingDoc);
                      await onRecordForm(
                        'exam_minutes',
                        `Tải file gốc: ${viewingDoc.title}`,
                        'pdf'
                      );
                    } finally {
                      setDownloadingDocId(null);
                    }
                  }}
                  className="inline-flex items-center gap-1.5 rounded-md border border-red-300 bg-white px-3 py-1.5 text-xs font-medium text-red-800 hover:bg-red-50 disabled:opacity-50"
                >
                  <Download className="h-3.5 w-3.5" />
                  Tải PDF gốc
                </button>
                <button
                  type="button"
                  onClick={() => setViewingDoc(null)}
                  className="rounded p-1.5 text-slate-500 hover:bg-slate-100 hover:text-slate-800"
                  aria-label="Đóng"
                >
                  <X className="h-4 w-4" />
                </button>
              </div>
            </div>
            <div className="flex-1 bg-slate-100">
              <object
                data={viewingDoc.url}
                type="application/pdf"
                className="h-full w-full"
              >
                <div className="flex h-full flex-col items-center justify-center gap-3 p-6 text-center text-sm text-slate-700">
                  <p>Trình duyệt không hỗ trợ xem trực tiếp tệp PDF trong khung này.</p>
                  <button
                    type="button"
                    onClick={() => downloadAttachedMinutesDoc(viewingDoc)}
                    className="inline-flex items-center gap-1.5 rounded-md bg-blue-900 px-4 py-2 text-xs font-medium text-white hover:bg-blue-950"
                  >
                    <Download className="h-3.5 w-3.5" />
                    Tải PDF gốc về máy
                  </button>
                </div>
              </object>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}
