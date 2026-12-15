import { FileSpreadsheet, FileText, Printer, FileDown } from 'lucide-react';
import type { ExportFontSize, ExportOptions, PaperOrientation } from '../types/exam';

interface ExportToolbarProps {
  options: ExportOptions;
  onChangeOptions: (next: ExportOptions) => void;
  onExportWord: () => Promise<void> | void;
  onExportExcel?: () => Promise<void> | void;
  onExportPdf: () => Promise<void> | void;
  onPrint: () => void;
  disabled?: boolean;
  busyFormat?: 'docx' | 'xlsx' | 'pdf' | null;
}

export function ExportToolbar({
  options,
  onChangeOptions,
  onExportWord,
  onExportExcel,
  onExportPdf,
  onPrint,
  disabled = false,
  busyFormat = null,
}: ExportToolbarProps) {
  return (
    <>
      <style media="print">{`@page { size: A4 ${options.orientation}; margin: 8mm; }`}</style>
      <div className="no-print flex flex-wrap items-center justify-between gap-4 rounded-lg border border-slate-200 bg-white px-4 py-3">
      <div className="flex flex-wrap items-center gap-4">
        <div className="flex items-center gap-2">
          <span className="text-xs font-medium text-slate-600 whitespace-nowrap">Khổ giấy A4:</span>
          <div className="inline-flex rounded-md border border-slate-200 bg-slate-50 p-0.5">
            {(['portrait', 'landscape'] as PaperOrientation[]).map((ori) => (
              <button
                key={ori}
                type="button"
                onClick={() => onChangeOptions({ ...options, orientation: ori })}
                className={`rounded px-2.5 py-1 text-xs font-medium transition-colors whitespace-nowrap shrink-0 ${
                  options.orientation === ori
                    ? 'bg-white text-slate-900 shadow-xs'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                {ori === 'portrait' ? 'Dọc' : 'Ngang'}
              </button>
            ))}
          </div>
        </div>

        <div className="flex items-center gap-2">
          <span className="text-xs font-medium text-slate-600 whitespace-nowrap">Cỡ chữ (Times New Roman):</span>
          <div className="inline-flex rounded-md border border-slate-200 bg-slate-50 p-0.5">
            {([13, 14] as ExportFontSize[]).map((sz) => (
              <button
                key={sz}
                type="button"
                onClick={() => onChangeOptions({ ...options, fontSize: sz })}
                className={`rounded px-2.5 py-1 text-xs font-medium transition-colors whitespace-nowrap shrink-0 font-mono-num ${
                  options.fontSize === sz
                    ? 'bg-white text-slate-900 shadow-xs'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                {sz}pt
              </button>
            ))}
          </div>
        </div>
      </div>

      <div className="flex flex-wrap items-center gap-2">
        <button
          type="button"
          disabled={disabled || busyFormat !== null}
          onClick={onExportWord}
          className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3 py-1.5 text-xs font-medium text-slate-800 transition-colors hover:bg-slate-50 disabled:cursor-not-allowed disabled:opacity-50 whitespace-nowrap shrink-0"
        >
          <FileText className="h-3.5 w-3.5 text-blue-800" />
          {busyFormat === 'docx' ? 'Đang xuất Word...' : 'Xuất Word (.docx)'}
        </button>

        {onExportExcel && (
          <button
            type="button"
            disabled={disabled || busyFormat !== null}
            onClick={onExportExcel}
            className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3 py-1.5 text-xs font-medium text-slate-800 transition-colors hover:bg-slate-50 disabled:cursor-not-allowed disabled:opacity-50 whitespace-nowrap shrink-0"
          >
            <FileSpreadsheet className="h-3.5 w-3.5 text-emerald-700" />
            {busyFormat === 'xlsx' ? 'Đang xuất Excel...' : 'Xuất Excel (.xlsx)'}
          </button>
        )}

        <button
          type="button"
          disabled={disabled || busyFormat !== null}
          onClick={onExportPdf}
          className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3 py-1.5 text-xs font-medium text-slate-800 transition-colors hover:bg-slate-50 disabled:cursor-not-allowed disabled:opacity-50 whitespace-nowrap shrink-0"
        >
          <FileDown className="h-3.5 w-3.5 text-red-700" />
          {busyFormat === 'pdf' ? 'Đang xuất PDF...' : 'Xuất PDF (.pdf)'}
        </button>

        <button
          type="button"
          disabled={disabled}
          onClick={onPrint}
          className="inline-flex items-center gap-1.5 rounded-md bg-blue-900 px-3.5 py-1.5 text-xs font-medium text-white transition-colors hover:bg-blue-950 disabled:cursor-not-allowed disabled:opacity-50 whitespace-nowrap shrink-0"
        >
          <Printer className="h-3.5 w-3.5" />
          In trực tiếp
        </button>
      </div>
    </div>
    </>
  );
}
