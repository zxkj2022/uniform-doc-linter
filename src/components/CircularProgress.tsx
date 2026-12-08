/**
 * CircularProgress.tsx — 纯 SVG 细圆环百分比 / 得分组件.
 *
 * 对标 Tremor `ProgressCircle` 的克制语言 + Magic UI `AnimatedCircularProgressBar`
 * 的 `stroke-dashoffset` 过渡，**零第三方依赖**（纯 React + SVG）。
 *
 * 设计约束：
 *  - 圆角端点（`strokeLinecap="round"`）、暖灰轨道（`#E7E5E4`）；
 *  - 只动 `stroke-dashoffset`（`350ms ease-out`），尊重 `prefers-reduced-motion`；
 *  - 中心数字一律 `tabular-nums`，滚升过程不抖动；
 *  - 语义色只出现在这条细弧上，绝不铺满底色。
 */
import { useEffect, useMemo, useRef, useState } from 'react';

export type CircularTone = 'accent' | 'pass' | 'warning' | 'error' | 'muted';

const TONE_STROKE: Record<CircularTone, string> = {
  accent: '#1E3A5F',
  pass: '#15803D',
  warning: '#B45309',
  error: '#DC2626',
  muted: '#71717A',
};

/** 暖灰轨道，与全站 1px 细边框同色。 */
const TRACK_STROKE = '#E7E5E4';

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

/** 约 350ms 内把数字从旧值滚到新值，只在渲染层做，不触碰任何业务数据。 */
function useAnimatedNumber(target: number, reduced: boolean, durationMs = 350): number {
  const [display, setDisplay] = useState(target);
  const fromRef = useRef(target);

  useEffect(() => {
    const from = fromRef.current;
    if (from === target) return;
    if (reduced) {
      fromRef.current = target;
      setDisplay(target);
      return;
    }
    let frame = 0;
    const started = performance.now();
    const tick = (now: number): void => {
      const progress = Math.min(1, (now - started) / durationMs);
      // ease-out：先快后慢，落在目标值上。
      const eased = 1 - (1 - progress) ** 3;
      const next = from + (target - from) * eased;
      setDisplay(next);
      if (progress < 1) frame = window.requestAnimationFrame(tick);
      else fromRef.current = target;
    };
    frame = window.requestAnimationFrame(tick);
    return () => {
      window.cancelAnimationFrame(frame);
      fromRef.current = target;
    };
  }, [target, reduced, durationMs]);

  return display;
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
