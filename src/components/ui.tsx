import type { ReactNode } from 'react';
import { AlertTriangle, Check, CircleAlert } from 'lucide-react';
import type { Severity } from '../types';
import { SEVERITY_LABEL } from '../core/diagnostics';

/* ------------------------------------------------------------------ */
/* Severity                                                            */
/* ------------------------------------------------------------------ */

const SEVERITY_STYLE: Record<Severity, { chip: string; icon: ReactNode }> = {
  error: {
    chip: 'border-error/30 bg-error/5 text-error',
    icon: <CircleAlert className="h-3.5 w-3.5 shrink-0" strokeWidth={1.5} aria-hidden />,
  },
  warning: {
    chip: 'border-warning/30 bg-warning/5 text-warning',
    icon: <AlertTriangle className="h-3.5 w-3.5 shrink-0" strokeWidth={1.5} aria-hidden />,
  },
  pass: {
    chip: 'border-pass/30 bg-pass/5 text-pass',
    icon: <Check className="h-3.5 w-3.5 shrink-0" strokeWidth={1.5} aria-hidden />,
  },
};

export function SeverityChip({ severity, count }: { severity: Severity; count?: number }) {
  const style = SEVERITY_STYLE[severity];
  return (
    <span
      className={`inline-flex items-center gap-1 rounded-sm border px-1.5 py-0.5 text-2xs font-medium ${style.chip}`}
    >
      {style.icon}
      <span>{SEVERITY_LABEL[severity]}</span>
      {count !== undefined && <span className="tabular font-mono">{count}</span>}
    </span>
  );
}

export function severityIcon(severity: Severity): ReactNode {
  return SEVERITY_STYLE[severity].icon;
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
}

const VARIANT: Record<NonNullable<ButtonProps['variant']>, string> = {
  primary:
    'border-accent bg-accent text-white hover:bg-accent/90 disabled:border-line disabled:bg-surface disabled:text-muted',
  secondary:
    'border-line bg-canvas text-ink hover:border-ink/30 hover:bg-surface disabled:text-muted disabled:hover:border-line disabled:hover:bg-canvas',
  ghost: 'border-transparent bg-transparent text-muted hover:text-ink disabled:text-muted/60',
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
}: ButtonProps) {
  return (
    <button
      type={type}
      onClick={onClick}
      disabled={disabled}
      title={title}
      aria-label={ariaLabel}
      className={`inline-flex items-center justify-center gap-1.5 rounded border font-medium transition-colors duration-150 disabled:cursor-not-allowed ${
        size === 'sm' ? 'px-2 py-1 text-xs' : 'px-3 py-1.5 text-sm'
      } ${VARIANT[variant]} ${className}`}
    >
      {icon}
      {children}
    </button>
  );
}

/* ------------------------------------------------------------------ */
/* Segmented control                                                   */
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
      className="inline-flex w-full rounded border border-line bg-surface p-0.5 sm:w-auto"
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
            className={`flex flex-1 items-center justify-center gap-1.5 whitespace-nowrap rounded-sm transition-colors duration-150 sm:flex-initial ${
              size === 'sm' ? 'px-2 py-1 text-xs' : 'px-3 py-1.5 text-sm'
            } ${
              active
                ? 'bg-canvas text-ink shadow-panel ring-1 ring-line'
                : 'text-muted hover:text-ink'
            }`}
          >
            <span>{option.label}</span>
            {option.count !== undefined && (
              <span className="tabular font-mono text-2xs text-muted">{option.count}</span>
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
      <span className="text-2xs uppercase tracking-wide text-muted">{label}</span>
      <span className={`tabular text-lg font-semibold leading-tight ${toneClass}`}>{value}</span>
      {hint && <span className="text-2xs text-muted">{hint}</span>}
    </div>
  );
}

export function SectionTitle({ children, right }: { children: ReactNode; right?: ReactNode }) {
  return (
    <div className="flex items-center justify-between gap-2">
      <h2 className="text-xs font-semibold uppercase tracking-wide text-muted">{children}</h2>
      {right}
    </div>
  );
}
