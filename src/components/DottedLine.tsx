import type { DottedFieldSegment } from '../utils/exportPrimitives';

const DOT_FILL_BUFFER = '.'.repeat(360);

interface DottedLineProps {
  label?: string;
  value?: string;
  suffix?: string;
  className?: string;
  labelClassName?: string;
}

/**
 * Renders a single line whose dotted blank fills automatically from the end of `label`
 * all the way to the right edge of its container (A4 content margin).
 */
export function DottedLine({
  label,
  value,
  suffix,
  className = '',
  labelClassName = '',
}: DottedLineProps) {
  if (value && value.trim()) {
    return (
      <div className={`w-full ${className}`}>
        {label ? <span className={`whitespace-pre ${labelClassName}`}>{label}</span> : null}
        <span>{value}</span>
      </div>
    );
  }

  return (
    <div className={`flex w-full items-baseline overflow-hidden ${className}`}>
      {label ? (
        <span className={`shrink-0 whitespace-pre ${labelClassName}`}>{label}</span>
      ) : null}
      <span
        aria-hidden="true"
        className="min-w-[14px] flex-1 overflow-hidden whitespace-nowrap select-none tracking-[0.03em]"
      >
        {DOT_FILL_BUFFER}
      </span>
      {suffix ? <span className="shrink-0 whitespace-pre">{suffix}</span> : null}
    </div>
  );
}

interface DottedSegmentsProps {
  segments: DottedFieldSegment[];
  className?: string;
}

/**
 * Renders multiple labeled dotted blanks on one line, proportioned cleanly by stopFraction
 * and terminating flush at the right margin of the A4 content area.
 */
export function DottedSegments({ segments, className = '' }: DottedSegmentsProps) {
  let prevFrac = 0;

  return (
    <div className={`flex w-full items-baseline overflow-hidden ${className}`}>
      {segments.map((seg, idx) => {
        const isLast = idx === segments.length - 1;
        const stopFrac = isLast ? 1 : (seg.stopFraction ?? (idx + 1) / segments.length);
        const widthPct = Math.max(5, (stopFrac - prevFrac) * 100);
        prevFrac = stopFrac;

        const labelStyleClass = `${seg.bold ? 'font-bold ' : ''}${seg.italics ? 'italic ' : ''}`;

        return (
          <div
            key={`${idx}_${seg.label}`}
            style={{ width: `${widthPct}%` }}
            className={`flex shrink-0 items-baseline overflow-hidden ${isLast ? '' : 'pr-1.5'}`}
          >
            {seg.label ? (
              <span className={`shrink-0 whitespace-pre ${labelStyleClass}`}>{seg.label}</span>
            ) : null}
            {seg.noDots ? (
              <span className="flex-1" />
            ) : seg.value && seg.value.trim() ? (
              <span className={`truncate ${labelStyleClass}`}>{seg.value}</span>
            ) : (
              <>
                <span
                  aria-hidden="true"
                  className="min-w-[10px] flex-1 overflow-hidden whitespace-nowrap select-none tracking-[0.03em]"
                >
                  {DOT_FILL_BUFFER}
                </span>
                {seg.suffix ? <span className="shrink-0 whitespace-pre">{seg.suffix}</span> : null}
              </>
            )}
          </div>
        );
      })}
    </div>
  );
}
