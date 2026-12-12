import { useEffect, useRef, useState } from 'react';

export type CircularTone = 'accent' | 'pass' | 'warning' | 'error' | 'muted';

export interface CircularProgressProps {
  /** 当前值（会被 clamp 到 `[0, max]`）。 */
  value: number;
  /** 满分 / 满值。 */
  max?: number;
  /** 直径（px）。 */
  size?: number;
  /** 细弧线宽（px）。 */
  strokeWidth?: number;
  /** 细弧语义色。 */
  tone?: CircularTone;
  /** 中心主数字；缺省时显示百分比。 */
  label?: string;
  /** 中心辅助小字（如 `/ 100`、`合规率`）。 */
  caption?: string;
  /** 无障碍名称。 */
  ariaLabel?: string;
  className?: string;
}

function usePrefersReducedMotion(): boolean {
  const [reduced, setReduced] = useState(false);
  useEffect(() => {
    if (typeof window === 'undefined' || !window.matchMedia) return;
    const query = window.matchMedia('(prefers-reduced-motion: reduce)');
    setReduced(query.matches);
    const onChange = (event: MediaQueryListEvent): void => setReduced(event.matches);
    query.addEventListener('change', onChange);
    return () => query.removeEventListener('change', onChange);
  }, []);
  return reduced;
}

function useAnimatedNumber(target: number): number {
  const reduced = usePrefersReducedMotion();
  const [display, setDisplay] = useState(target);
  const fromRef = useRef(target);

  useEffect(() => {
    const from = fromRef.current;
    if (from === target || reduced) {
      fromRef.current = target;
      setDisplay(target);
      return;
    }
    let frame = 0;
    const started = performance.now();
    const tick = (now: number): void => {
      const progress = Math.min(1, Math.max(0, now - started) / 240);
      // ease-out：先快后慢，落在目标值上。
      const eased = 1 - (1 - progress) ** 3;
      const next = from + (target - from) * eased;
      fromRef.current = next;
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
  const safeMax = max > 0 ? max : 1;
  const clamped = Math.max(0, Math.min(safeMax, value));
  const ratio = clamped / safeMax;

  const radius = (size - strokeWidth) / 2;
  const circumference = 2 * Math.PI * radius;
  const dashOffset = circumference * (1 - ratio);

  const animated = useAnimatedNumber(clamped, reduced);
  const center = useMemo(() => {
    if (label !== undefined) return label;
    return `${Math.round((animated / safeMax) * 100)}%`;
  }, [label, animated, safeMax]);

  return (
    <div
      role="img"
      aria-label={ariaLabel ?? `进度 ${Math.round(ratio * 100)}%`}
      className={`relative inline-flex shrink-0 items-center justify-center ${className}`}
      style={{ width: size, height: size }}
    >
      <svg
        width={size}
        height={size}
        viewBox={`0 0 ${size} ${size}`}
        className="-rotate-90"
        aria-hidden
      >
        <circle
          cx={size / 2}
          cy={size / 2}
          r={radius}
          fill="none"
          stroke={TRACK_STROKE}
          strokeWidth={strokeWidth}
        />
        <circle
          cx={size / 2}
          cy={size / 2}
          r={radius}
          fill="none"
          stroke={TONE_STROKE[tone]}
          strokeWidth={strokeWidth}
          strokeLinecap="round"
          strokeDasharray={circumference}
          strokeDashoffset={dashOffset}
          style={{
            transition: reduced ? 'none' : 'stroke-dashoffset 350ms ease-out',
          }}
        />
      </svg>
      <span className="absolute inset-0 flex flex-col items-center justify-center leading-none">
        <span
          className="font-semibold tabular-nums text-ink"
          style={{ fontSize: Math.max(10, Math.round(size * 0.3)) }}
        >
          {center}
        </span>
        {caption && (
          <span className="mt-0.5 text-[9px] tabular-nums text-subtle">{caption}</span>
        )}
      </span>
    </div>
  );
}
