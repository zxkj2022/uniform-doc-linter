import { useCallback, useEffect, useRef, useState, useSyncExternalStore } from 'react';
import { getOutboundBytes, subscribeOutbound } from '../core/noticeTraffic';
import {
  ArrowRight,
  Check,
  CircleAlert,
  FileCheck2,
  FileCode2,
  FileSpreadsheet,
  FileText,
  IdCard,
  MoveHorizontal,
  ScanLine,
  SquareCheckBig,
} from 'lucide-react';
import { SCENARIO_MATRIX } from '../rules/presets';
import {
  SCENARIO_GROUPS,
  scenarioGroupOfPreset,
  type ScenarioGroupId,
} from '../core/templateGenerator';
import { BrandLogo } from './BrandLogo';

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
  { label: '出生年月', before: '2005/9/15', after: '2005年09月', issue: '只需填写年月，月份要补足两位' },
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

function CompareValue({ value }: { value: string }) {
  if (!value.endsWith('.docx')) return <span className="whitespace-nowrap font-medium text-ink">{value}</span>;
  return (
    <span className="inline-flex min-w-0 max-w-full whitespace-nowrap font-medium text-ink" title={value}>
      <span className="truncate">{value.slice(0, -8)}</span>
      <span className="shrink-0">{value.slice(-8)}</span>
    </span>
  );
}

function CompareRows({ before = false }: { before?: boolean }) {
  return (
    <ul className="divide-y divide-slate-200/80 overflow-hidden rounded-[8px] border border-slate-200 bg-white text-xs">
      {DEMO_ROWS.map((row) => (
        <li
          key={row.label}
          className={`group grid h-14 grid-cols-2 sm:h-[52px] sm:text-[13px] ${
            before ? 'bg-red-50/60 shadow-[inset_3px_0_0_#F87171]' : ''
          }`}
        >
          {/* 拖柄半径 16px，中央两行在两侧各多留 12px。 */}
          <span className="flex min-w-0 flex-col justify-center gap-0.5 pl-3 pr-7 group-first:pr-3 group-last:pr-3 sm:flex-row sm:items-center sm:justify-start sm:gap-3 sm:pl-5" title={before ? row.issue : undefined}>
            <span className="shrink-0 text-2xs text-muted sm:w-14 sm:text-xs">{row.label}</span>
            {before && <CompareValue value={row.before} />}
          </span>
          <span className="flex min-w-0 items-center justify-end gap-2 pl-7 pr-3 text-right group-first:pl-3 group-last:pl-3 sm:gap-3 sm:pr-5">
            {before ? (
              <CircleAlert className="h-4 w-4 shrink-0 text-error" aria-hidden />
            ) : (
              <>
                <CompareValue value={row.after} />
                <Check className="h-4 w-4 shrink-0 rounded-full bg-emerald-50 p-0.5 text-pass" strokeWidth={2.5} aria-hidden />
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
      <div className="flex items-center justify-between gap-2 border-b border-slate-200 bg-slate-50 px-5 py-3 text-xs text-ink sm:px-6">
        <span className="inline-flex items-center gap-2 font-semibold">
          <BrandLogo size={18} />
          修复前 / 修复后
        </span>
        <span className="inline-flex items-center gap-1.5 text-muted">
          <MoveHorizontal className="h-3.5 w-3.5" aria-hidden />
          拖动中线对比
        </span>
      </div>

      {/* 分数独立于滑块裁切区，窄屏下说明移到分数下方。 */}
      <div className="grid grid-cols-2 gap-2 px-5 py-4 text-xs leading-5 text-muted sm:px-6 sm:py-5">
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
        className="mx-5 mb-5 cursor-ew-resize select-none rounded-[8px] sm:mx-6 sm:mb-6"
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

      <figcaption className="border-t border-slate-200 bg-slate-50 px-5 py-3 text-xs leading-5 text-muted sm:px-6">
        只改写填错的单元格，保留原有字体、边框和页眉页脚。
      </figcaption>
    </figure>
  );
}

const SCENARIO_CARDS = SCENARIO_MATRIX.map((entry) => ({
  ...entry,
  group: scenarioGroupOfPreset(entry.presetId),
}));
const SCENARIO_FILTERS = [
  { id: 'all' as const, label: `全部 ${SCENARIO_CARDS.length} 类` },
  ...SCENARIO_GROUPS,
];
const VERIFIED_TEMPLATE_COUNT = 90;
const CAPABILITIES = [
  [FileCode2, 'OOXML', 'OOXML 原地无损写回', '只改错格，清理网页灰底，保留框线、字体与手签留白。'],
  [ScanLine, 'ONNX SIMD', '端侧离线 ONNX OCR', 'Web Worker 独立推理，模型缓存后断网也能识别通知与花名册截图，零上传。'],
  [IdCard, '0B UPLOAD', '本地档案卡一键预填', `11 项基础信息仅存本机。${VERIFIED_TEMPLATE_COUNT} 份真表和自备空表，只填高置信度的空格。`],
  [FileCheck2, 'DOCX DIFF', '原版空表基准校准', '对照原表查结构改动，校验算术与时间链，保留原有行高与字体。'],
  [FileSpreadsheet, 'ZIP / CSV', '批量代修 + 防乱码汇总', '全班口径校准与雷同预警，一键代修打包 ZIP。18 位身份证号按文本保护。'],
  [SquareCheckBig, 'XML SCAN', '隐形暗雷与方框打勾', '全层盲审透视，查修订、批注与作者信息。在预览区点 □ 就能变成 ☑。'],
] as const;

function TrustBadges() {
  const bytes = useSyncExternalStore(subscribeOutbound, getOutboundBytes);
  const ready = typeof DOMParser !== 'undefined' && typeof Worker !== 'undefined' && typeof WebAssembly !== 'undefined';
  return (
    <ul aria-label="本页隐私与引擎状态" aria-live="polite" className="flex max-w-full flex-wrap gap-2 font-mono text-xs tabular-nums text-slate-600">
      <li className="rounded-lg border border-slate-200/80 bg-white px-2.5 py-1" title="本页主动请求在线解析的通知内容字节数，学生表格始终在本机处理">文档外发 {bytes} B</li>
      <li className="inline-flex items-center gap-1.5 rounded-lg border border-slate-200/80 bg-white px-2.5 py-1" title="本地运行环境，OCR 模型在首次使用时按需加载">
        <span className={`h-1.5 w-1.5 rounded-full ${ready ? 'bg-pass' : 'bg-warning'}`} aria-hidden />
        端侧离线引擎{ready ? '就绪' : '环境不完整'}
      </li>
      <li className="rounded-lg border border-slate-200/80 bg-white px-2.5 py-1">{VERIFIED_TEMPLATE_COUNT} 份真表 + 26 份通知验证</li>
    </ul>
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
  const matrix = group === 'all' ? SCENARIO_CARDS : SCENARIO_CARDS.filter((entry) => entry.group === group);

  const roles = [
    {
      key: 'student',
      title: '学生自查',
      body: `从 ${VERIFIED_TEMPLATE_COUNT} 份真表中选一份，或用本校空表。本地档案卡一键预填，点方框打勾。`,
      tag: '修订 / 批注暗雷清理',
      cta: '进入自查',
      action: onEnterStudent,
    },
    {
      key: 'monitor',
      title: '班委批审',
      body: '截图 OCR 导入花名册，核对缺交和重交。一键批量无损代修，重命名后打包 ZIP。',
      tag: '防科学计数法 CSV 汇总表',
      cta: '批量批审',
      action: onEnterMonitor,
    },
    {
      key: 'affairs',
      title: '学工部 / 辅导员',
      body: '拖入通知原件或用截图离线 OCR，一键生成 #rule= 链接与装袋清单。',
      tag: '四维规则编译',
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
                一次填对，<span className="bg-gradient-to-r from-accent-hover to-accent bg-clip-text text-transparent">零返工</span>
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
        <ul className="mt-4 grid auto-rows-fr gap-3 sm:mt-5 sm:gap-5 md:grid-cols-3">
          {roles.map((role, index) => (
            <li key={role.key}>
              <button
                type="button"
                onClick={role.action}
                className="group flex h-full w-full flex-col justify-between rounded-2xl border border-slate-200 bg-white p-5 text-left hover:border-accent/40"
              >
                <span className="flex items-center gap-3 text-base font-semibold text-ink">
                  <span className="tabular-nums rounded-[6px] bg-blue-50 px-2 py-1 text-xs font-medium text-accent" aria-hidden>
                    {String(index + 1).padStart(2, '0')}
                  </span>
                  {role.title}
                </span>
                <span className="mt-3 flex-1 text-pretty text-sm leading-6 text-muted">{role.body}</span>
                <span className="mt-4 flex items-center justify-between gap-2">
                  <span className="text-xs text-slate-500">{role.tag}</span>
                  <span className="inline-flex shrink-0 items-center gap-1.5 rounded-[8px] bg-blue-50 px-3 py-2 text-[13px] font-semibold text-accent-hover group-hover:bg-blue-100">
                    {role.cta}
                    <ArrowRight className="h-3.5 w-3.5 motion-safe:transition-transform motion-safe:duration-200 motion-safe:group-hover:translate-x-0.5" strokeWidth={1.75} aria-hidden />
                  </span>
                </span>
              </button>
            </li>
          ))}
        </ul>
      </section>

      <section aria-labelledby="capabilities-title" className="pb-10 sm:pb-12">
        <h2 id="capabilities-title" className="text-xl font-semibold tracking-tight text-ink sm:text-2xl">6 项高校专属硬核细节</h2>
        <ol className="mt-4 grid gap-px border border-slate-300 bg-slate-300 sm:mt-5 sm:grid-cols-2 lg:grid-cols-3">
          {CAPABILITIES.map(([Icon, spec, title, detail]) => (
            <li key={spec} className="bg-canvas p-5 sm:p-6">
              <div className="flex items-center justify-between">
                <Icon className="h-5 w-5 text-accent" strokeWidth={1.6} aria-hidden />
                <span className="font-mono text-2xs font-medium tracking-wider text-muted">{spec}</span>
              </div>
              <h3 className="mt-3 text-base font-semibold text-ink">{title}</h3>
              <p className="mt-1.5 text-pretty text-[13px] leading-5 text-muted">{detail}</p>
            </li>
          ))}
        </ol>
      </section>
      <section aria-label="大一到大四表格索引" className="pb-10 sm:pb-12">
        <div className="flex flex-col items-start justify-between gap-4 md:flex-row">
          <div className="min-w-0">
            <h2 className="font-sans text-xl font-bold tracking-tight text-[#0F172A] sm:text-2xl">
              大一到大四 · 9 张最常翻车的表
            </h2>
            <p className="mt-2 text-sm leading-6 text-slate-600">
              选一张表，按对应标准自查。也可以直接上传，让系统自动认表。
            </p>
          </div>
          <button
            type="button"
            aria-haspopup="dialog"
            onClick={onOpenTemplateHub}
            className="group inline-flex max-w-full flex-none items-center gap-2 rounded-xl border border-slate-200/90 bg-white px-4 py-3 text-sm font-semibold text-[#0F172A] shadow-sm hover:border-[#2563EB]/45 motion-safe:transition-[all] motion-safe:duration-[180ms]"
          >
            <FileText className="h-4 w-4 shrink-0 text-[#2563EB]" strokeWidth={1.75} aria-hidden />
            <span>标准空表与避坑指南</span>
            <span className="rounded-[6px] bg-blue-50 px-1.5 py-0.5 font-mono text-xs tabular-nums text-[#2563EB]" aria-hidden>
              {VERIFIED_TEMPLATE_COUNT}
            </span>
            <span className="sr-only">{SCENARIO_CARDS.length} 大场景 · {VERIFIED_TEMPLATE_COUNT} 份全国真实高校/省级标准空表</span>
            <ArrowRight
              className="h-4 w-4 shrink-0 text-slate-500 group-hover:text-[#2563EB] motion-safe:transition-[color,transform] motion-safe:duration-[180ms] motion-safe:group-hover:translate-x-0.5"
              strokeWidth={1.75}
              aria-hidden
            />
          </button>
        </div>

        <div
          role="group"
          aria-label="按场景筛选"
          className="mt-5 flex w-fit max-w-full flex-wrap items-center gap-0.5 rounded-[10px] bg-slate-200/60 p-1"
        >
          {SCENARIO_FILTERS.map((item) => (
            <button
              key={item.id}
              type="button"
              aria-pressed={group === item.id}
              onClick={() => setGroup(item.id)}
              className="rounded-[7px] px-2 py-1.5 text-xs font-medium leading-5 text-slate-600 hover:text-[#0F172A] aria-pressed:bg-white aria-pressed:text-[#0F172A] aria-pressed:shadow-sm sm:px-3.5 sm:text-[13px]"
            >
              {item.label}
            </button>
          ))}
        </div>

        <ol className="mt-4 grid grid-cols-1 gap-4 md:auto-rows-fr md:grid-cols-2 lg:grid-cols-3 lg:gap-x-5">
          {matrix.map((entry) => (
            <li key={entry.presetId} className="min-w-0">
              <button
                type="button"
                data-preset-id={entry.presetId}
                onClick={() => onPickPreset(entry.presetId)}
                className="group flex h-full w-full flex-col items-stretch justify-between gap-4 rounded-2xl border border-slate-200/80 bg-white p-5 text-left hover:border-[#2563EB]/40 motion-safe:transition-[all] motion-safe:duration-[180ms] motion-safe:hover:-translate-y-0.5"
              >
                <span>
                  <span className="flex items-center gap-2">
                    <span className="text-xs font-medium text-slate-500">
                      {entry.grade}
                    </span>
                    <ArrowRight
                      className="ml-auto h-4 w-4 shrink-0 text-slate-400 group-hover:text-[#2563EB] motion-safe:transition-[color,transform] motion-safe:duration-[180ms] motion-safe:group-hover:translate-x-0.5"
                      strokeWidth={1.75}
                      aria-hidden
                    />
                  </span>
                  <span className="mt-2 block text-lg font-bold leading-7 text-ink">{entry.title}</span>
                  <span className="mt-1 block text-sm leading-5 text-slate-600">{entry.tagline}</span>
                </span>
                <span className="border-l-2 border-amber-400/70 pl-2 text-xs leading-4 text-muted">
                  最易踩坑：{entry.pitfall}
                </span>
              </button>
            </li>
          ))}
        </ol>
      </section>

      <footer className="flex flex-col items-start justify-between gap-4 border-t border-slate-200/80 pt-6 lg:flex-row lg:items-center">
        <div className="min-w-0">
          <p className="flex items-center gap-1.5 text-sm font-bold tracking-tight text-[#0F172A]">
            <BrandLogo size={20} />
            格度 <span className="font-mono text-xs font-medium tracking-normal text-slate-600">UniForm</span>
          </p>
          <p className="mt-1.5 text-xs leading-5 text-slate-600">
            学生表格只在本机浏览器中检查和修复，姓名、学号等个人信息不会上传。
          </p>
        </div>
        <TrustBadges />
      </footer>
    </div>
  );
}
