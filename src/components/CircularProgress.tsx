import { useEffect, useRef, useState } from 'react';

export type CircularTone = 'accent' | 'pass' | 'warning' | 'error' | 'muted';

const TONE_STROKE: Record<CircularTone, string> = {
  accent: 'var(--accent)',
  pass: 'var(--pass)',
  warning: 'var(--warning)',
  error: 'var(--error)',
  muted: 'var(--subtle)',
};

export interface CircularProgressProps {
  value: number;
  max?: number;
  size?: number;
  strokeWidth?: number;
  tone?: CircularTone;
  label?: string;
  caption?: string;
  ariaLabel?: string;
  className?: string;
}

function usePrefersReducedMotion(): boolean {
  const [reduced, setReduced] = useState(() =>
    typeof window !== 'undefined' && window.matchMedia('(prefers-reduced-motion: reduce)').matches,
  );
  useEffect(() => {
    const query = window.matchMedia('(prefers-reduced-motion: reduce)');
    const onChange = (event: MediaQueryListEvent): void => setReduced(event.matches);
    query.addEventListener('change', onChange);
    return () => query.removeEventListener('change', onChange);
  }, []);
  return reduced;
}

function useAnimatedNumber(target: number, reduced: boolean): number {
  const [display, setDisplay] = useState(target);
  const current = useRef(target);

  useEffect(() => {
    const from = current.current;
    if (reduced) {
      current.current = target;
      setDisplay(target);
      return;
    }
    if (from === target) return;
    let frame = 0;
    const started = performance.now();
    const tick = (now: number): void => {
      const progress = Math.min(1, (now - started) / 240);
      const next = from + (target - from) * (1 - (1 - progress) ** 3);
      current.current = next;
      setDisplay(next);
      if (progress < 1) frame = window.requestAnimationFrame(tick);
    };
    frame = window.requestAnimationFrame(tick);
    return () => window.cancelAnimationFrame(frame);
  }, [target, reduced]);

  return reduced ? target : display;
}

export function CircularProgress({
  value,
  max = 100,
  size = 52,
  strokeWidth = 3,
  tone = 'accent',
  label,
  caption,
  ariaLabel,
  className = '',
}: CircularProgressProps) {
  const reduced = usePrefersReducedMotion();
  const safeMax = max > 0 ? max : 1;
  const clamped = Math.max(0, Math.min(safeMax, value));
  const ratio = clamped / safeMax;
  const radius = (size - strokeWidth) / 2;
  const circumference = 2 * Math.PI * radius;
  const numericLabel = label !== undefined && /^\d+(?:\.\d+)?%?$/.test(label);
  const animated = useAnimatedNumber(numericLabel ? parseFloat(label) : clamped, reduced);
  const center = label === undefined
    ? `${Math.round((animated / safeMax) * 100)}%`
    : numericLabel ? `${Math.round(animated)}${label.endsWith('%') ? '%' : ''}` : label;

  return (
    <div
      role="img"
      aria-label={ariaLabel ?? `进度 ${Math.round(ratio * 100)}%`}
      className={`relative inline-flex shrink-0 items-center justify-center ${className}`}
      style={{ width: size, height: size }}
    >
      <svg width={size} height={size} viewBox={`0 0 ${size} ${size}`} className="-rotate-90" aria-hidden>
        <circle cx={size / 2} cy={size / 2} r={radius} fill="none" stroke="var(--border)" strokeWidth={strokeWidth} />
        <circle
          cx={size / 2}
          cy={size / 2}
          r={radius}
          fill="none"
          stroke={TONE_STROKE[tone]}
          strokeWidth={strokeWidth}
          strokeLinecap="round"
          strokeDasharray={circumference}
          strokeDashoffset={circumference * (1 - ratio)}
        />
      </svg>
      <span className="absolute inset-0 flex flex-col items-center justify-center font-mono leading-none">
        <span className="font-semibold text-ink" style={{ fontSize: Math.max(10, Math.round(size * 0.3)) }}>
          {center}
        </span>
        {caption && <span className="mt-0.5 text-[9px] text-muted">{caption}</span>}
      </span>
    </div>
  );
}
