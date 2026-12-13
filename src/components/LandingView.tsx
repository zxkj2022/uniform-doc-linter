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
import { BrandLogo } from './BrandLogo';
import { LibrarySummary, LocalOnlyNote } from './ui';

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

function CompareRows({ before = false }: { before?: boolean }) {
  return (
    <ul className="divide-y divide-slate-200/80 overflow-hidden rounded-[8px] border border-slate-200 bg-white text-xs">
      {DEMO_ROWS.map((row) => (
        <li
          key={row.label}
          className={`grid h-11 grid-cols-2 first:h-14 first:text-2xs sm:h-12 sm:first:h-12 sm:first:text-xs ${
            before ? 'bg-red-50/60 shadow-[inset_3px_0_0_#F87171]' : ''
          }`}
        >
          <span className="flex items-center gap-1.5 pl-2.5 pr-1 sm:gap-3 sm:pl-4">
            <span className="w-12 shrink-0 text-muted sm:w-16">{row.label}</span>
            {before && (
              <span className="min-w-0 text-balance break-words font-medium text-ink" title={row.issue}>
                {row.before}
              </span>
            )}
          </span>
          <span className="flex items-center justify-end gap-1 px-2 text-right sm:gap-3 sm:pr-4">
            {before ? (
              <CircleAlert className="h-4 w-4 shrink-0 text-error" aria-hidden />
            ) : (
              <>
                <span className="min-w-0 text-balance break-words font-medium text-ink min-[375px]:break-keep">
                  {row.after}
                </span>
                <Check className="h-4 w-4 shrink-0 rounded-full bg-green-50 p-0.5 text-pass" strokeWidth={2.5} aria-hidden />
              </>
            )}
          </span>
        </li>
      ))}
    </ul>
  );
}

/**
 * 对标 `react-compare-slider` / `img-comparison-slider` 的交互标准：
 * 鼠标拖拽、触控滑动、键盘 ←/→ 无障碍调节（`aria-valuenow` 完整）。
 */
function HeroCompareSlider() {
  const [position, setPosition] = useState(50);
  const [dragging, setDragging] = useState(false);
  const containerRef = useRef<HTMLDivElement>(null);

  const updateFromClientX = useCallback((clientX: number): void => {
    const node = containerRef.current;
    if (!node) return;
    const rect = node.getBoundingClientRect();
    if (rect.width <= 0) return;
    const ratio = ((clientX - rect.left) / rect.width) * 100;
    setPosition(Math.max(SLIDER_MIN, Math.min(SLIDER_MAX, Math.round(ratio))));
  }, []);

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

  return (
    <figure className="overflow-hidden rounded-2xl border border-slate-200/90 bg-white shadow-[0_14px_40px_-14px_rgba(15,23,42,0.12)]">
      <div className="flex items-center justify-between gap-2 bg-ink px-4 py-2.5 text-xs text-slate-200">
        <span className="inline-flex items-center gap-2 font-medium">
          <BrandLogo variant="dark" size={18} />
          修复前 / 修复后
        </span>
        <span className="inline-flex items-center gap-1.5 text-slate-300">
          <MoveHorizontal className="h-3.5 w-3.5" aria-hidden />
          拖动中线对比
        </span>
      </div>

      {/* 分数独立于滑块裁切区，窄屏下说明移到分数下方。 */}
      <div className="grid grid-cols-2 gap-2 px-4 py-3 text-xs leading-5 text-muted sm:py-4">
        <p>
          <span className="font-semibold text-error"><strong className="tabular-nums text-xl">60</strong> 分</span>
          <span className="hidden sm:inline"> · </span>
          <span className="block sm:inline">3 处必须改 + 1 处建议改</span>
        </p>
        <p className="text-right">
          <span className="font-semibold text-pass"><strong className="tabular-nums text-xl">100</strong> 分</span>
          <span className="hidden sm:inline"> · </span>
          <span className="block sm:inline">0 错误，可直接交</span>
        </p>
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
          setDragging(true);
          updateFromClientX(event.clientX);
        }}
        className="mx-4 mb-4 cursor-ew-resize select-none rounded-[8px]"
        style={{ touchAction: 'pan-y' }}
      >
        {/*
          两层图层与分割中线共用同一个定位坐标系（无内边距的 relative 容器），
          保证「裁切边界」与「中线手柄」像素级对齐。
        */}
        <div ref={containerRef} className="relative">
          <CompareRows />
          <div
            aria-hidden
            className="pointer-events-none absolute inset-0"
            style={{ clipPath: `inset(0 ${100 - position}% 0 0)` }}
          >
            <CompareRows before />
          </div>

          {/* 分割中线 + 手柄（与 clip-path 共享同一坐标系） */}
          <div
            aria-hidden
            className="pointer-events-none absolute inset-y-0 w-0.5 -translate-x-1/2 bg-accent"
            style={{ left: `${position}%` }}
          >
            <span className="absolute left-1/2 top-1/2 flex h-8 w-8 -translate-x-1/2 -translate-y-1/2 items-center justify-center rounded-[999px] border border-accent bg-white shadow-sm">
              <MoveHorizontal className="h-4 w-4 text-accent" aria-hidden />
            </span>
          </div>
        </div>
      </div>

      <figcaption className="border-t border-slate-100 bg-slate-50/90 px-4 py-2 text-xs text-slate-500">
        只改写填错的单元格，保留原有字体、边框和页眉页脚。
      </figcaption>
    </figure>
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
      body: <>上传 Word 表格，逐格查看错误提示。<br />一键修正格式，保留原有排版。</>,
      cta: '进入自查',
      action: onEnterStudent,
    },
    {
      key: 'monitor',
      title: '班委批审',
      body: <>批量检查全班文件，按花名册查缺交。<br />复制催改清单，直接发到班级群。</>,
      cta: '批量批审',
      action: onEnterMonitor,
    },
    {
      key: 'affairs',
      title: '学工部 / 辅导员',
      body: <>粘贴通知，生成全院统一的检查标准。<br />分享专属链接，导出审核台账。</>,
      cta: '配置标准',
      action: onEnterAffairs,
    },
  ];

  return (
    <div className="mx-auto w-full max-w-[1248px] px-4 pb-16 sm:px-6">
      {/* ---------------- 第 1 屏：Hero ---------------- */}
      <section aria-label="首屏" className="hero-grid py-8 sm:py-12 lg:py-14">
        <div className="grid items-center gap-7 lg:grid-cols-[46fr_54fr] lg:gap-10 xl:gap-12">
          <div className="min-w-0">
            <p className="inline-flex items-center gap-2 rounded-[999px] border border-slate-200/80 bg-white px-3 py-1 text-xs text-slate-600">
              <span className="h-1.5 w-1.5 rounded-full bg-signal" aria-hidden />
              高校表格格式质检 · 纯浏览器本地运行
            </p>

            <h1 className="mt-4 text-[clamp(1.5rem,8.6vw,3.25rem)] font-bold leading-[1.18] tracking-[-0.035em] text-ink sm:mt-5 lg:text-[min(4.08vw,3.25rem)]">
              <span className="block whitespace-nowrap">大学四年的 Word 表格</span>
              <span className="mt-1 block whitespace-nowrap">
                一次填对，<span className="bg-gradient-to-r from-[#2563EB] to-[#06B6D4] bg-clip-text text-transparent">零返工</span>
              </span>
            </h1>

            <p className="mt-4 text-pretty text-sm leading-6 text-muted sm:mt-5 sm:text-base sm:leading-7">
              民族少写一个「族」、文件名没改、表格多出空白页？
              <span className="min-[380px]:block">拖入 Word 表格，定位错格并一键修复，保留原有排版。</span>
            </p>

            <div className="mt-5 grid gap-2.5 text-[13px] min-[360px]:grid-cols-2 sm:mt-7 sm:flex sm:gap-3 sm:text-sm">
              <button
                type="button"
                onClick={onEnterStudent}
                className="inline-flex h-11 items-center justify-center gap-1.5 rounded-[10px] bg-accent px-2 font-semibold text-white shadow-sm hover:bg-accent-hover motion-safe:transition-transform motion-safe:duration-200 motion-safe:active:scale-[0.98] sm:gap-2 sm:px-5"
              >
                <FileCheck2 className="h-4 w-4" strokeWidth={1.75} aria-hidden />
                上传表格立即体检
              </button>
              <button
                type="button"
                onClick={onWatchDemo}
                disabled={busy}
                className="inline-flex h-11 items-center justify-center gap-1.5 rounded-[10px] border border-slate-200/90 bg-white px-2 font-medium text-ink hover:border-slate-300 hover:bg-slate-50 disabled:cursor-not-allowed disabled:opacity-60 sm:gap-2 sm:px-5"
              >
                先用翻车样表试一把
                <ArrowRight className="h-4 w-4" strokeWidth={1.75} aria-hidden />
              </button>
            </div>
          </div>

          <div className="min-w-0">
            <HeroCompareSlider />
          </div>
        </div>
      </section>

      <section aria-label="三端协同" className="pb-10 sm:pb-12">
        <h2 className="text-xl font-semibold tracking-tight text-ink sm:text-2xl">三端各干各的活</h2>
        <ul className="mt-4 grid gap-3 sm:mt-5 sm:gap-5 md:grid-cols-3">
          {roles.map((role, index) => (
            <li key={role.key}>
              <button
                type="button"
                onClick={role.action}
                className="flex h-full w-full flex-col items-start rounded-2xl border border-slate-200/80 bg-white p-5 text-left hover:border-accent/40 motion-safe:transition-[border-color,transform] motion-safe:duration-[180ms] motion-safe:hover:-translate-y-0.5"
              >
                <span className="flex items-center gap-3 text-base font-semibold text-ink">
                  <span className="tabular-nums rounded-[6px] bg-blue-50 px-2 py-1 text-xs font-medium text-accent" aria-hidden>
                    {String(index + 1).padStart(2, '0')}
                  </span>
                  {role.title}
                </span>
                <span className="mt-3 flex-1 text-balance text-sm leading-6 text-muted md:max-lg:[&_br]:hidden">
                  {role.body}
                </span>
                <span className="mt-4 inline-flex items-center gap-1.5 self-end text-[13px] font-medium text-accent">
                  {role.cta}
                  <ArrowRight className="h-3.5 w-3.5" strokeWidth={1.75} aria-hidden />
                </span>
              </button>
            </li>
          ))}
        </ul>
      </section>

      {/* ---------------- 第 3 屏：9 类高频表格（杂志编排式双栏清单） ---------------- */}
      <section aria-label="大一到大四表格索引" className="border-t border-line py-12 sm:py-16">
        <div className="flex flex-wrap items-end justify-between gap-3">
          <div>
            <h2 className="text-xl font-semibold tracking-tight text-ink tabular-nums sm:text-2xl">
              大一到大四 · 9 张最常翻车的表
            </h2>
            <p className="mt-2 max-w-2xl text-sm leading-relaxed text-muted">
              点哪张就自动切换到对应的检查标准，直接进入体检；「懒人直传 · 自动认表」也可以什么都不选。
            </p>
          </div>
          <button
            type="button"
            onClick={onOpenTemplateHub}
            className="inline-flex items-center gap-1.5 rounded-[10px] text-xs font-medium text-muted underline-offset-4 hover:text-ink hover:underline"
          >
            <FileText className="h-3.5 w-3.5" strokeWidth={1.75} aria-hidden />
            <span className="text-left">
              <span className="block font-semibold text-ink">标准空表与避坑指南</span>
              <LibrarySummary />
            </span>
          </button>
        </div>

        <div className="mt-4 flex flex-wrap items-center gap-x-4 gap-y-1.5">
          <button
            type="button"
            aria-pressed={group === 'all'}
            onClick={() => setGroup('all')}
            className={`rounded-[10px] text-xs font-medium tabular-nums ${
              group === 'all' ? 'text-accent underline underline-offset-4' : 'text-subtle hover:text-ink'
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
              className={`rounded-[10px] text-xs font-medium tabular-nums ${
                group === item.id ? 'text-accent underline underline-offset-4' : 'text-subtle hover:text-ink'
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
                className="group flex w-full items-start gap-4 rounded-[10px] py-4 text-left hover:bg-canvas"
              >
                <span className="tabular-nums pt-1 font-mono text-2xs text-subtle">
                  {String(index + 1).padStart(2, '0')}
                </span>
                <span className="min-w-0 flex-1">
                  <span className="flex flex-wrap items-baseline gap-2">
                    <span className="text-sm font-semibold text-ink">{entry.title}</span>
                    <span className="text-2xs text-subtle tabular-nums">{entry.grade}</span>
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
                  className="mt-1 h-4 w-4 shrink-0 text-subtle group-hover:text-ink motion-safe:transition-transform motion-safe:duration-200 motion-safe:group-hover:translate-x-0.5"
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
