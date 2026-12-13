import { useEffect, useRef, useState, type ReactNode } from 'react';
import { loadLibrary } from '../core/templateLibrary';
import type { Severity } from '../types';
import { SEVERITY_LABEL } from '../core/diagnostics';

export function LibrarySummary() {
  const ref = useRef<HTMLSpanElement>(null);
  const [caption, setCaption] = useState('全国真实高校/省级标准空表');
  useEffect(() => {
    const observer = new IntersectionObserver(([entry]) => {
      if (!entry.isIntersecting) return;
      observer.disconnect();
      void loadLibrary().then((data) => {
        setCaption(`${Object.keys(data.scenario_counts).length} 大场景 · ${data.total_files} 份全国真实高校/省级标准空表`);
      }).catch(() => { /* 打开目录时可重试 */ });
    });
    if (ref.current) observer.observe(ref.current);
    return () => observer.disconnect();
  }, []);
  return <span ref={ref} className="tabular-nums">{caption}</span>;
}

/* ------------------------------------------------------------------ */
/* Severity                                                            */
/* ------------------------------------------------------------------ */

/**
 * 语义色只出现在 6px 圆点与紧凑数字徽标上 —— 绝不铺满荧光底块。
 */
const SEVERITY_DOT: Record<Severity, string> = {
  error: 'bg-error',
  warning: 'bg-warning',
  pass: 'bg-pass',
};

export function SeverityChip({ severity, count }: { severity: Severity; count?: number }) {
  return (
    <span className="inline-flex items-center gap-1.5 rounded-md border border-line bg-surface px-2 py-0.5 text-2xs font-medium text-ink">
      <span className={`h-1.5 w-1.5 shrink-0 rounded-full ${SEVERITY_DOT[severity]}`} aria-hidden />
      <span className="text-muted">{SEVERITY_LABEL[severity]}</span>
      {count !== undefined && <span className="tabular-nums font-mono text-ink">{count}</span>}
    </span>
  );
}

/** 6px 语义圆点 + 数字 —— 行内最紧凑的状态标记。 */
export function SeverityDot({ severity, count }: { severity: Severity; count?: number }) {
  return (
    <span className="inline-flex items-center gap-1 text-2xs tabular-nums text-muted">
      <span className={`h-1.5 w-1.5 shrink-0 rounded-full ${SEVERITY_DOT[severity]}`} aria-hidden />
      {count !== undefined && <span className="font-mono text-ink">{count}</span>}
    </span>
  );
}

/* ------------------------------------------------------------------ */
/* Buttons                                                             */
/* ------------------------------------------------------------------ */

interface ButtonProps {
  children: ReactNode;
  onClick?: () => void;
  variant?: 'primary' | 'secondary' | 'ghost';
  size?: 'sm' | 'md';
  disabled?: boolean;
  icon?: ReactNode;
  className?: string;
  type?: 'button' | 'submit';
  title?: string;
  ariaLabel?: string;
  /** 悬停预演：鼠标移入 / 移出时通知外部（用于左侧单元格淡色预览）。 */
  onHoverChange?: (hovering: boolean) => void;
}

const VARIANT: Record<NonNullable<ButtonProps['variant']>, string> = {
  primary:
    'border-accent bg-accent text-white hover:bg-accent-hover disabled:border-line disabled:bg-surface disabled:text-subtle',
  secondary:
    'border-line bg-surface text-ink hover:border-muted/40 hover:bg-canvas disabled:text-subtle disabled:hover:border-line disabled:hover:bg-surface',
  ghost: 'border-transparent bg-transparent text-muted hover:text-ink disabled:text-subtle/60',
};

export function Button({
  children,
  onClick,
  variant = 'secondary',
  size = 'md',
  disabled,
  icon,
  className = '',
  type = 'button',
  title,
  ariaLabel,
  onHoverChange,
}: ButtonProps) {
  return (
    <button
      type={type}
      onClick={onClick}
      disabled={disabled}
      title={title}
      aria-label={ariaLabel}
      onMouseEnter={() => onHoverChange?.(true)}
      onMouseLeave={() => onHoverChange?.(false)}
      onFocus={() => onHoverChange?.(true)}
      onBlur={() => onHoverChange?.(false)}
      className={`inline-flex items-center justify-center gap-1.5 rounded-md border font-medium transition-transform duration-150 active:scale-[0.98] disabled:cursor-not-allowed disabled:active:scale-100 ${
        size === 'sm' ? 'px-3 py-1 text-xs' : 'px-4 py-2 text-sm'
      } ${VARIANT[variant]} ${className}`}
    >
      {icon}
      {children}
    </button>
  );
}

/* ------------------------------------------------------------------ */
/* Segmented control                                                    */
/* ------------------------------------------------------------------ */

export interface SegmentOption<T extends string> {
  value: T;
  label: string;
  count?: number;
}

interface SegmentedProps<T extends string> {
  options: SegmentOption<T>[];
  value: T;
  onChange: (value: T) => void;
  ariaLabel: string;
  size?: 'sm' | 'md';
}

export function Segmented<T extends string>({
  options,
  value,
  onChange,
  ariaLabel,
  size = 'md',
}: SegmentedProps<T>) {
  return (
    <div
      role="tablist"
      aria-label={ariaLabel}
      className="inline-flex w-full rounded-lg border border-line bg-canvas p-0.5 sm:w-auto"
    >
      {options.map((option) => {
        const active = option.value === value;
        return (
          <button
            key={option.value}
            role="tab"
            type="button"
            aria-selected={active}
            onClick={() => onChange(option.value)}
            className={`flex flex-1 items-center justify-center gap-1.5 whitespace-nowrap rounded-md transition-transform duration-150 active:scale-[0.98] sm:flex-initial ${
              size === 'sm' ? 'px-2.5 py-1 text-xs' : 'px-3 py-1.5 text-sm'
            } ${active ? 'bg-surface text-ink ring-1 ring-line' : 'text-muted hover:text-ink'}`}
          >
            <span>{option.label}</span>
            {option.count !== undefined && (
              <span className="font-mono text-2xs tabular-nums text-subtle">{option.count}</span>
            )}
          </button>
        );
      })}
    </div>
  );
}

/* ------------------------------------------------------------------ */
/* Misc                                                                */
/* ------------------------------------------------------------------ */

export function Stat({
  label,
  value,
  hint,
  tone,
}: {
  label: string;
  value: ReactNode;
  hint?: string;
  tone?: 'error' | 'warning' | 'pass' | 'default';
}) {
  const toneClass =
    tone === 'error'
      ? 'text-error'
      : tone === 'warning'
        ? 'text-warning'
        : tone === 'pass'
          ? 'text-pass'
          : 'text-ink';
  return (
    <div className="flex flex-col gap-0.5 border-l border-line pl-3 first:border-l-0 first:pl-0">
      <span className="text-2xs uppercase tracking-wide text-subtle">{label}</span>
      <span className={`font-mono text-lg font-semibold leading-tight tabular-nums ${toneClass}`}>
        {value}
      </span>
      {hint && <span className="text-2xs text-subtle">{hint}</span>}
    </div>
  );
}

export function SectionTitle({ children, right }: { children: ReactNode; right?: ReactNode }) {
  return (
    <div className="flex items-center justify-between gap-2">
      <h2 className="text-xs font-semibold uppercase tracking-wide text-subtle">{children}</h2>
      {right}
    </div>
  );
}

/** 「纯本地离线运行 · 文件不出本机」极轻状态字：6px 静态翠绿圆点 + 一行字。 */
export function LocalOnlyNote({ className = '' }: { className?: string }) {
  return (
    <p className={`flex items-center gap-1.5 text-2xs text-subtle ${className}`}>
      <span className="h-1.5 w-1.5 shrink-0 rounded-full bg-pass" aria-hidden />
      纯本地离线运行 · 文件不出本机
    </p>
  );
}
