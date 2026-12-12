import { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import {
  ArrowRight,
  Check,
  CircleAlert,
  FileCheck2,
  FileText,
  MoveHorizontal,
} from 'lucide-react';
import { SCENARIO_MATRIX } from '../rules/presets';
import {
  SCENARIO_GROUPS,
  scenarioGroupOfPreset,
  type ScenarioGroupId,
} from '../core/templateGenerator';
import { CircularProgress } from './CircularProgress';
import { LocalOnlyNote } from './ui';

/* ------------------------------------------------------------------ */
/* 演示数据：3 处必须改 + 1 处建议改，3 秒立住产品记忆点                  */
/* ------------------------------------------------------------------ */

interface DemoRow {
  label: string;
  before: string;
  after: string;
  issue: string;
}

const DEMO_ROWS: DemoRow[] = [
  {
    label: '文件名',
    before: '新建 Word 文档.docx',
    after: '2024010102-陆知行-国家奖学金申请表.docx',
    issue: '没按学院要求命名',
  },
  { label: '民族', before: '汉', after: '汉族', issue: '少写了一个「族」字' },
  { label: '政治面貌', before: '团员', after: '共青团员', issue: '写的是简称' },
  { label: '出生年月', before: '2005年9月', after: '2005.09', issue: '写法和其他人不一样' },
];

interface LandingViewProps {
  /** 直达学生自查（空状态）。 */
  onEnterStudent: () => void;
  /** 载入典型翻车样表并进入学生自查。 */
  onWatchDemo: () => void;
  onEnterMonitor: () => void;
  onEnterAffairs: () => void;
  /** 切换规则预设并直接进入学生自查。 */
  onPickPreset: (presetId: string) => void;
  /** 打开「标准空表与避坑指南」。 */
  onOpenTemplateHub: () => void;
  busy: boolean;
}

/* ------------------------------------------------------------------ */
/* Hero 可拖拽「修复前 / 修复后」Split Slider                            */
/* ------------------------------------------------------------------ */

const SLIDER_MIN = 0;
const SLIDER_MAX = 100;
const SLIDER_STEP = 2;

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

/**
 * 对标 `react-compare-slider` / `img-comparison-slider` 的交互标准：
 * 鼠标拖拽、触控滑动、键盘 ←/→ 无障碍调节（`aria-valuenow` 完整），
 * 并在 `prefers-reduced-motion` 下关闭自动演示。
 */
function HeroCompareSlider() {
  const reducedMotion = usePrefersReducedMotion();
  const [position, setPosition] = useState(34);
  const [dragging, setDragging] = useState(false);
  const containerRef = useRef<HTMLDivElement>(null);
  const introTimeoutRef = useRef<number | null>(null);
  const introFrameRef = useRef<number | null>(null);

  const cancelIntro = useCallback((): void => {
    if (introTimeoutRef.current !== null) {
      window.clearTimeout(introTimeoutRef.current);
      introTimeoutRef.current = null;
    }
    if (introFrameRef.current !== null) {
      window.cancelAnimationFrame(introFrameRef.current);
      introFrameRef.current = null;
    }
  }, []);

  const updateFromClientX = useCallback((clientX: number): void => {
    const node = containerRef.current;
    if (!node) return;
    const rect = node.getBoundingClientRect();
    if (rect.width <= 0) return;
    const ratio = ((clientX - rect.left) / rect.width) * 100;
    setPosition(Math.max(SLIDER_MIN, Math.min(SLIDER_MAX, Math.round(ratio))));
  }, []);

  // 首屏微动引导：约 0.6s 后中线做一次轻柔阻尼微动（45% → 56% → 50%），
  // 用户一旦主动拖动 / 点击 / 键盘调节立即中断；prefers-reduced-motion 下关闭。
  useEffect(() => {
    if (reducedMotion) return;
    const keyframes: [number, number][] = [
      [45, 0],
      [56, 160],
      [50, 320],
    ];
    introTimeoutRef.current = window.setTimeout(() => {
      const start = performance.now();
      const step = (now: number): void => {
        const elapsed = now - start;
        const last = keyframes[keyframes.length - 1];
        let next = last[0];
        for (let i = 0; i < keyframes.length - 1; i += 1) {
          const [fromPos, fromT] = keyframes[i];
          const [toPos, toT] = keyframes[i + 1];
          if (elapsed >= fromT && elapsed <= toT) {
            const p = (elapsed - fromT) / (toT - fromT);
            const eased = p < 0.5 ? 2 * p * p : 1 - Math.pow(-2 * p + 2, 2) / 2;
            next = fromPos + (toPos - fromPos) * eased;
            break;
          }
          if (elapsed > toT) next = toPos;
        }
        setPosition(Math.round(next));
        if (elapsed < last[1]) {
          introFrameRef.current = window.requestAnimationFrame(step);
        }
      };
      introFrameRef.current = window.requestAnimationFrame(step);
    }, 600);
    return () => {
      cancelIntro();
    };
  }, [reducedMotion, cancelIntro]);

  useEffect(() => {
    if (!dragging) return;
    const onMove = (event: PointerEvent): void => {
      event.preventDefault();
      updateFromClientX(event.clientX);
    };
    const onUp = (): void => setDragging(false);
    window.addEventListener('pointermove', onMove);
    window.addEventListener('pointerup', onUp);
    window.addEventListener('pointercancel', onUp);
    return () => {
      window.removeEventListener('pointermove', onMove);
      window.removeEventListener('pointerup', onUp);
      window.removeEventListener('pointercancel', onUp);
    };
  }, [dragging, updateFromClientX]);

  const onKeyDown = (event: React.KeyboardEvent<HTMLDivElement>): void => {
    cancelIntro();
    if (event.key === 'ArrowLeft') {
      event.preventDefault();
      setPosition((value) => Math.max(SLIDER_MIN, value - SLIDER_STEP));
      return;
    }
    if (event.key === 'ArrowRight') {
      event.preventDefault();
      setPosition((value) => Math.min(SLIDER_MAX, value + SLIDER_STEP));
      return;
    }
    if (event.key === 'Home') {
      event.preventDefault();
      setPosition(SLIDER_MIN);
      return;
    }
    if (event.key === 'End') {
      event.preventDefault();
      setPosition(SLIDER_MAX);
    }
  };

  const fixed = position >= 50;

  return (
    <div className="card-surface overflow-hidden">
      <div className="flex flex-wrap items-center gap-x-2 gap-y-1 border-b border-line px-4 py-2.5">
        <span className="text-2xs font-medium text-muted">修复前 / 修复后</span>
        <span className="ml-auto inline-flex min-w-0 items-center gap-1 text-2xs text-subtle">
          <MoveHorizontal className="h-3.5 w-3.5 shrink-0" strokeWidth={1.75} aria-hidden />
          <span className="truncate">拖动中线，看红框错格被擦成规范公文</span>
        </span>
      </div>

      <div
        role="slider"
        tabIndex={0}
        aria-label="修复前后对比滑块"
        aria-valuemin={SLIDER_MIN}
        aria-valuemax={SLIDER_MAX}
        aria-valuenow={position}
        aria-valuetext={`分割位置 ${position}%`}
        onKeyDown={onKeyDown}
        onPointerDown={(event) => {
          event.preventDefault();
          cancelIntro();
          setDragging(true);
          updateFromClientX(event.clientX);
        }}
        className="select-none px-4 py-4 outline-none focus-visible:ring-2 focus-visible:ring-inset focus-visible:ring-accent"
        style={{ touchAction: 'pan-y' }}
      >
        {/*
          两层图层与分割中线共用同一个定位坐标系（无内边距的 relative 容器），
          保证「裁切边界」与「中线手柄」像素级对齐。
        */}
        <div ref={containerRef} className="relative">
          {/* 底层：修复后的工整公文版面 */}
          <div className="border border-line bg-surface">
            <div className="flex h-[60px] items-center gap-3 overflow-hidden border-b border-line px-3">
              <CircularProgress
                value={100}
                size={44}
                strokeWidth={3}
                tone="pass"
                label="100"
                caption="分"
              />
              <div className="min-w-0">
                <p className="truncate text-xs font-semibold text-ink">合规通关 · Word 打开零乱版</p>
                <p className="mt-0.5 truncate text-2xs text-muted">
                  2024010102-陆知行-国家奖学金申请表.docx
                </p>
              </div>
            </div>
            <ul className="divide-y divide-line">
              {DEMO_ROWS.map((row) => (
                <li key={`after-${row.label}`} className="flex h-[38px] items-center gap-3 px-3">
                  <span className="w-16 shrink-0 text-2xs text-subtle">{row.label}</span>
                  <span className="min-w-0 flex-1 truncate font-mono text-xs text-ink">
                    {row.after}
                  </span>
                  <Check className="h-3.5 w-3.5 shrink-0 text-pass" strokeWidth={2} aria-hidden />
                </li>
              ))}
            </ul>
          </div>

          {/* 上层：标注了红框与批注线的翻车申请表（按分割位置裁切） */}
          <div
            aria-hidden
            className="pointer-events-none absolute inset-0 overflow-hidden border border-line bg-surface"
            style={{ clipPath: `inset(0 ${100 - position}% 0 0)` }}
          >
            <div className="flex h-[60px] items-center gap-3 overflow-hidden border-b border-line px-3">
              <CircularProgress
                value={60}
                size={44}
                strokeWidth={3}
                tone="error"
                label="60"
                caption="分"
              />
              <div className="min-w-0">
                <p className="flex items-center gap-1.5 truncate text-xs font-semibold text-ink">
                  <CircleAlert
                    className="h-3.5 w-3.5 shrink-0 text-error"
                    strokeWidth={1.75}
                    aria-hidden
                  />
                  <span className="truncate">3 处必须改 + 1 处建议改</span>
                </p>
                <p className="mt-0.5 truncate text-2xs text-muted">新建 Word 文档.docx</p>
              </div>
            </div>
            <ul className="divide-y divide-line">
              {DEMO_ROWS.map((row, index) => (
                <li key={`before-${row.label}`} className="flex h-[38px] items-center gap-3 px-3">
                  <span className="w-16 shrink-0 text-2xs text-subtle">{row.label}</span>
                  <span className="min-w-0 flex-1 truncate font-mono text-xs text-ink">
                    <span className="border-l-2 border-error pl-1.5">{row.before}</span>
                  </span>
                  <span className="tabular-nums shrink-0 font-mono text-2xs text-error">
                    {index + 1}
                  </span>
                </li>
              ))}
            </ul>
          </div>

          {/* 分割中线 + 手柄（与 clip-path 共享同一坐标系） */}
          <div
            aria-hidden
            className="pointer-events-none absolute inset-y-0 w-[2px] -translate-x-1/2 bg-accent"
            style={{ left: `${position}%` }}
          >
            <span className="absolute left-1/2 top-1/2 flex h-7 w-7 -translate-x-1/2 -translate-y-1/2 items-center justify-center rounded-full border border-line bg-surface shadow-panel">
              <MoveHorizontal className="h-3.5 w-3.5 text-accent" strokeWidth={2} />
            </span>
          </div>
        </div>
      </div>

      <p className="border-t border-line px-4 py-2.5 text-2xs text-subtle">
        {fixed
          ? '只改写填错的那几格，字体、边框、页眉页脚一律不动。'
          : '左：翻车原稿（红框 = 会被退回的错格）· 右：一键无损精校后的公文版面。'}
      </p>
    </div>
  );
}

export function LandingView({
  onEnterStudent,
  onWatchDemo,
  onEnterMonitor,
  onEnterAffairs,
  onPickPreset,
  onOpenTemplateHub,
  busy,
}: LandingViewProps) {
  const [group, setGroup] = useState<ScenarioGroupId | 'all'>('all');
  const matrix = useMemo(
    () =>
      group === 'all'
        ? SCENARIO_MATRIX
        : SCENARIO_MATRIX.filter((entry) => scenarioGroupOfPreset(entry.presetId) === group),
    [group],
  );

  const roles = [
    {
      key: 'student',
      title: '学生自查',
      body: '拖表秒检、原地改错、一键无损修复，交表前自己先过一遍。',
      action: onEnterStudent,
    },
    {
      key: 'monitor',
      title: '班委批审',
      body: '拖进全班压缩包，秒揪假 .docx 与错学号，一键复制群催改清单，花名册对账查缺交。',
      action: onEnterMonitor,
    },
    {
      key: 'affairs',
      title: '学工部 / 辅导员',
      body: '粘贴群通知秒变学院标准，发个专属链接让全院统一尺子，顺手导出审核台账。',
      action: onEnterAffairs,
    },
  ];

  return (
    <div className="mx-auto w-full max-w-[1200px] px-4 pb-16 sm:px-6">
      {/* ---------------- 第 1 屏：Hero ---------------- */}
      <section aria-label="首屏" className="py-12 sm:py-16 lg:py-20">
        <div className="grid items-center gap-10 lg:grid-cols-12 lg:gap-12">
          <div className="min-w-0 lg:col-span-5">
            <p className="text-2xs font-medium uppercase tracking-[0.14em] text-subtle">
              高校表格格式质检 · 纯浏览器本地运行
            </p>

            <h1 className="mt-5 text-3xl font-semibold leading-[1.16] tracking-tight text-ink sm:text-[2.75rem] lg:text-[3.25rem]">
              大学四年的 Word 表格，
              <span className="mt-1 block border-b-2 border-accent pb-1 font-bold text-accent">
                一次填对，零返工
              </span>
            </h1>

            <p className="mt-5 max-w-xl text-sm leading-relaxed text-muted sm:text-base">
              填错民族、漏改文件名、表格多出空白页？拖进来 3 秒标出每一处硬伤，原地无损修好，字体边框一律不乱。
            </p>

            {/* Hero 只留 1 个高对比主按钮 + 1 个克制纯文字链接 */}
            <div className="mt-7 flex flex-wrap items-center gap-x-5 gap-y-3">
              <button
                type="button"
                onClick={onEnterStudent}
                className="inline-flex items-center gap-2 rounded-full bg-accent px-5 py-3 text-sm font-semibold text-white transition-transform transition-colors duration-150 hover:bg-accent-hover active:scale-[0.98]"
              >
                <FileCheck2 className="h-4 w-4" strokeWidth={1.75} aria-hidden />
                上传表格立即体检
              </button>
              <button
                type="button"
                onClick={onWatchDemo}
                disabled={busy}
                className="text-sm font-medium text-muted underline-offset-4 transition-colors duration-150 hover:text-ink hover:underline disabled:cursor-not-allowed disabled:opacity-60"
              >
                先用翻车样表试一把 →
              </button>
            </div>

            <LocalOnlyNote className="mt-5" />
          </div>

          <div className="min-w-0 lg:col-span-7">
            <HeroCompareSlider />
          </div>
        </div>
      </section>

      {/* ---------------- 第 2 屏：三端协同（留白 + 1px 细分割线索引） ---------------- */}
      <section aria-label="三端协同" className="border-t border-line py-12 sm:py-16">
        <div className="grid gap-8 lg:grid-cols-12">
          <div className="lg:col-span-4">
            <h2 className="text-xl font-semibold tracking-tight text-ink sm:text-2xl">
              三端各干各的活
            </h2>
            <p className="mt-2 text-sm leading-relaxed text-muted">
              学生自查 → 班委批审 → 学工部定标准发全院，三方用的是同一把尺子。
            </p>
          </div>
          <ul className="min-w-0 divide-y divide-line border-t border-line lg:col-span-8">
            {roles.map((role, index) => (
              <li key={role.key}>
                <button
                  type="button"
                  onClick={role.action}
                  className="group flex w-full items-start gap-4 py-4 text-left transition-colors duration-150 hover:bg-canvas"
                >
                  <span className="tabular-nums pt-1 font-mono text-2xs text-subtle">
                    {String(index + 1).padStart(2, '0')}
                  </span>
                  <span className="min-w-0 flex-1">
                    <span className="block text-sm font-semibold text-ink">{role.title}</span>
                    <span className="mt-1 block text-xs leading-relaxed text-muted">
                      {role.body}
                    </span>
                  </span>
                  <ArrowRight
                    className="mt-1 h-4 w-4 shrink-0 text-subtle transition-transform duration-150 group-hover:translate-x-0.5 group-hover:text-ink"
                    strokeWidth={1.75}
                    aria-hidden
                  />
                </button>
              </li>
            ))}
          </ul>
        </div>
      </section>

      {/* ---------------- 第 3 屏：9 类高频表格（杂志编排式双栏清单） ---------------- */}
      <section aria-label="大一到大四表格索引" className="border-t border-line py-12 sm:py-16">
        <div className="flex flex-wrap items-end justify-between gap-3">
          <div>
            <h2 className="text-xl font-semibold tracking-tight text-ink sm:text-2xl">
              大一到大四 · 9 张最常翻车的表
            </h2>
            <p className="mt-2 max-w-2xl text-sm leading-relaxed text-muted">
              点哪张就自动切换到对应的检查标准，直接进入体检；「懒人直传 · 自动认表」也可以什么都不选。
            </p>
          </div>
          <button
            type="button"
            onClick={onOpenTemplateHub}
            className="inline-flex items-center gap-1.5 text-xs font-medium text-accent underline-offset-4 transition-colors duration-150 hover:text-accent-hover hover:underline"
          >
            <FileText className="h-3.5 w-3.5" strokeWidth={1.75} aria-hidden />
            标准空表与避坑指南
          </button>
        </div>

        <div className="mt-4 flex flex-wrap items-center gap-x-4 gap-y-1.5">
          <button
            type="button"
            aria-pressed={group === 'all'}
            onClick={() => setGroup('all')}
            className={`text-xs font-medium transition-colors duration-150 ${
              group === 'all' ? 'text-ink underline underline-offset-4' : 'text-subtle hover:text-ink'
            }`}
          >
            全部 9 类
          </button>
          {SCENARIO_GROUPS.map((item) => (
            <button
              key={item.id}
              type="button"
              aria-pressed={group === item.id}
              onClick={() => setGroup(item.id)}
              className={`text-xs font-medium transition-colors duration-150 ${
                group === item.id ? 'text-ink underline underline-offset-4' : 'text-subtle hover:text-ink'
              }`}
            >
              {item.label}
            </button>
          ))}
        </div>

        <ol className="mt-6 grid gap-x-10 border-t border-line sm:grid-cols-2">
          {matrix.map((entry, index) => (
            <li key={entry.presetId} className="border-b border-line">
              <button
                type="button"
                onClick={() => onPickPreset(entry.presetId)}
                className="group flex w-full items-start gap-4 py-4 text-left transition-colors duration-150 hover:bg-canvas"
              >
                <span className="tabular-nums pt-1 font-mono text-2xs text-subtle">
                  {String(index + 1).padStart(2, '0')}
                </span>
                <span className="min-w-0 flex-1">
                  <span className="flex flex-wrap items-baseline gap-2">
                    <span className="text-sm font-semibold text-ink">{entry.title}</span>
                    <span className="text-2xs text-subtle">{entry.grade}</span>
                  </span>
                  <span className="mt-1 block text-xs leading-relaxed text-muted">
                    {entry.tagline}
                  </span>
                  <span className="mt-1.5 flex items-start gap-1.5 text-2xs leading-relaxed text-muted">
                    <span className="mt-1 h-1.5 w-1.5 shrink-0 rounded-full bg-warning" aria-hidden />
                    最易踩坑：{entry.pitfall}
                  </span>
                </span>
                <ArrowRight
                  className="mt-1 h-4 w-4 shrink-0 text-subtle transition-transform duration-150 group-hover:translate-x-0.5 group-hover:text-ink"
                  strokeWidth={1.75}
                  aria-hidden
                />
              </button>
            </li>
          ))}
        </ol>
      </section>

      <footer className="border-t border-line pt-6">
        <LocalOnlyNote />
        <p className="mt-2 text-2xs leading-relaxed text-subtle">
          UniForm · 格度 — 全部解析、校验与修复都在你自己的浏览器内存里完成，文档不会上传到任何服务器。
        </p>
      </footer>
    </div>
  );
}
