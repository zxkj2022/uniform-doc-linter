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
  /** 覆盖环中央标签；数字标签随数值滚动。 */
  label?: string | number;
  caption?: string;
  ariaLabel?: string;
  className?: string;
}

function usePrefersReducedMotion(): boolean {
  const [reduced, setReduced] = useState(
    () => typeof window !== 'undefined' && window.matchMedia('(prefers-reduced-motion: reduce)').matches,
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
    if (reduced) {
      current.current = target;
      setDisplay(target);
      return;
    }
    const from = current.current;
    if (from === target) return;
    let frame = 0;
    const started = performance.now();
    const tick = (now: number): void => {
      const progress = Math.max(0, Math.min(1, (now - started) / 240));
      const eased = 1 - (1 - progress) ** 3;
      current.current = from + (target - from) * eased;
      setDisplay(current.current);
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
  const animated = useAnimatedNumber(clamped, reduced);
  const center = typeof label === 'number'
    ? Math.round(animated)
    : label ?? `${Math.round((animated / safeMax) * 100)}%`;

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
      <span className="absolute inset-0 flex flex-col items-center justify-center leading-none" aria-hidden>
        <span className="font-mono font-semibold tabular-nums text-ink" style={{ fontSize: Math.max(10, Math.round(size * 0.3)) }}>
          {center}
        </span>
        {caption && <span className="mt-0.5 font-mono text-[9px] tabular-nums text-subtle">{caption}</span>}
      </span>
    </div>
  );
}
