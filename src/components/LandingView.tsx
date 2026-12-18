import { useLayoutEffect, useRef, useState, useSyncExternalStore, type CSSProperties, type PointerEvent } from 'react';
import {
  ArrowRight,
  Check,
  FileCheck2,
  FileCode2,
  FileSpreadsheet,
  FileText,
  IdCard,
  Landmark,
  ScanLine,
  ShieldCheck,
  SquareCheckBig,
  Upload,
  UserRoundCheck,
  UsersRound,
} from 'lucide-react';
import { getOutboundBytes, subscribeOutbound } from '../core/noticeTraffic';
import { SCENARIO_MATRIX } from '../rules/presets';
import {
  SCENARIO_GROUPS,
  scenarioGroupOfPreset,
  type ScenarioGroupId,
} from '../core/templateGenerator';
import { BrandLogo } from './BrandLogo';

interface LandingViewProps {
  onEnterStudent: () => void;
  onWatchDemo: () => void;
  onEnterMonitor: () => void;
  onEnterAffairs: () => void;
  onPickPreset: (presetId: string) => void;
  onOpenTemplateHub: () => void;
  busy: boolean;
}

const DEMO_ROWS = [
  { label: '文件名', before: '新建 Word文档.docx', after: '2024010102-陆知行-国家奖学金申请表.docx', issue: '缺学号与姓名' },
  { label: '民族', before: '汉', after: '汉族', issue: '缺“族”字' },
  { label: '政治面貌', before: '团员', after: '共青团员', issue: '非法定全称' },
  { label: '出生年月', before: '2005/9/15', after: '2005年09月', issue: '斜杠日期' },
];
const DEMO_STATES = [
  { key: 'before', name: '修复前', score: 60, status: '3 处必须改 + 1 处建议改' },
  { key: 'after', name: '修复后', score: 100, status: '0 错误，可直接交' },
] as const;
type DemoMode = 'auto' | 'compare' | (typeof DEMO_STATES)[number]['key'];

function DemoValue({ text }: { text: string }) {
  return text.endsWith('.docx') ? (
    <span title={text} className="flex min-w-0 max-w-full">
      <span className="truncate">{text.slice(0, -5)}</span><span>.docx</span>
    </span>
  ) : <span>{text}</span>;
}

function HeroInspectionCard() {
  const [mode, setMode] = useState<DemoMode>('auto');
  const [position, setPosition] = useState(50);
  function move(value: number) {
    const next = Math.max(0, Math.min(100, Math.round(value)));
    setPosition(next);
    setMode(next === 0 ? 'after' : next === 100 ? 'before' : next === 50 ? 'auto' : 'compare');
  }
  function drag(event: PointerEvent<HTMLDivElement>) {
    const box = event.currentTarget.getBoundingClientRect();
    move((event.clientX - box.left) / box.width * 100);
  }
  return (
    <div className="hero-card-glow relative isolate min-w-0">
      <figure aria-label="实时无损体检演示" data-mode={mode}
        className="inspection-card overflow-hidden rounded-xl border border-line bg-surface text-ink">
        <div className="flex flex-wrap items-center justify-between gap-1.5 border-b border-line bg-[#f8fafc] px-3 py-2.5 shadow-[inset_0_1px_var(--highlight)] dark:bg-instrument/70 sm:px-5 sm:py-3">
          <span className="inline-flex items-center gap-1.5 text-xs font-semibold sm:gap-2 sm:text-sm">
            <BrandLogo size={20} />
            实时无损体检演示
          </span>
          <div role="group" aria-label="定格修复效果，再次点击恢复自动演示"
            className="relative isolate grid grid-cols-2 rounded-lg border border-line-strong/70 bg-line/20 p-0.5 dark:bg-canvas/60">
            <span className="demo-step demo-switch" aria-hidden />
            {DEMO_STATES.map(({ key, name, score }) => (
              <button type="button" key={key} aria-pressed={mode === key}
                title={mode === key ? '恢复自动演示' : `定格${name}的表格`}
                onClick={() => move(mode === key ? 50 : key === 'before' ? 100 : 0)}
                className="h-7 rounded-md px-1 text-2xs font-medium transition-colors hover:text-signal-ink sm:px-3 sm:text-xs">
                {name} <span className="font-mono font-semibold tabular-nums">{score}</span>
              </button>
            ))}
          </div>
        </div>

        <ul className="sr-only">
          {DEMO_ROWS.map(row => <li key={row.label}>{row.label}：{row.before}，{row.issue}；修复后：{row.after}</li>)}
        </ul>
        <div className="px-3 pb-3 sm:px-5 sm:pb-5">
          <div aria-hidden className="flex items-center gap-2 py-1 sm:gap-3">
            <div className="h-10 shrink-0 overflow-hidden">
              <div className="demo-score">
                {[60, 70, 80, 90, 100].map(score => (
                  <div key={score} className={`flex h-10 items-baseline gap-1.5 font-semibold leading-10 ${score === 60 ? 'text-error' : 'text-pass'}`}>
                    <strong className="font-mono text-[28px] leading-10 tracking-tight tabular-nums sm:text-[34px]">{score}</strong>
                    <span className="text-xs sm:text-sm">分</span>
                  </div>
                ))}
              </div>
            </div>
            <span className="h-3.5 w-px bg-line-strong" />
            <div className="grid whitespace-nowrap text-xs font-medium sm:text-sm">
              {DEMO_STATES.map(({ key, status }) => (
                <span key={key} className={`demo-step demo-${key} col-start-1 row-start-1 ${key === 'before' ? 'text-error' : 'text-pass'}`}>{status}</span>
              ))}
            </div>
            <div className="demo-ruler relative ml-auto h-4 w-[24%] max-w-36 max-[380px]:hidden">
              <span className="demo-step demo-before absolute inset-y-0 left-0 w-3/5 bg-error" />
              <span className="demo-step demo-after absolute inset-0 bg-pass" />
            </div>
          </div>
          <div className="grid grid-cols-2 gap-x-3 pb-2 text-center text-xs font-medium">
            {DEMO_STATES.map(({ key, score, status }) => (
              <p key={key} className={key === 'before' ? 'text-error' : 'text-pass'}>
                {score} 分 · <span className="block sm:inline">{status}</span>
              </p>
            ))}
          </div>
          <div role="slider" aria-label="修复前后对比滑块" aria-valuemin={0} aria-valuemax={100}
            aria-valuenow={position} aria-valuetext={`修复前 ${position}%，修复后 ${100 - position}%`} tabIndex={0}
            onPointerDown={event => {
              if (!event.isPrimary || event.button !== 0) return;
              event.currentTarget.setPointerCapture(event.pointerId);
              drag(event);
            }}
            onPointerMove={event => { if (event.currentTarget.hasPointerCapture(event.pointerId)) drag(event); }}
            onKeyDown={event => {
              const keys: Record<string, number> = { Home: 0, End: 100, ArrowLeft: position - 5, ArrowRight: position + 5 };
              if (!Object.hasOwn(keys, event.key)) return;
              event.preventDefault();
              move(keys[event.key]);
            }}
            className="relative cursor-ew-resize touch-pan-y select-none overflow-hidden rounded-lg border border-line">
            <div className="relative grid" style={{ '--split': `${position}%` } as CSSProperties}>
              {(['after', 'before'] as const).map(side => (
                <ul key={side} aria-hidden className="col-start-1 row-start-1 min-w-0 divide-y divide-line"
                  style={{ clipPath: side === 'before' ? 'inset(0 calc(100% - var(--split)) 0 0)' : 'inset(0 0 0 var(--split))' }}>
                  {DEMO_ROWS.map(row => (
                    <li key={row.label} className={`inspection-row grid h-11 grid-cols-2 text-xs sm:text-sm ${side === 'before' ? 'bg-error/[0.035]' : 'bg-pass/[0.035]'}`}>
                      <div className="flex items-center justify-between gap-2 pl-2 pr-8 max-sm:flex-col max-sm:items-start max-sm:justify-center max-sm:gap-0">
                        <span className="shrink-0 text-2xs text-muted">{row.label}</span>
                        <DemoValue text={row[side]} />
                      </div>
                      <div className="flex items-center justify-between gap-2 pl-8 pr-2">
                        <DemoValue text={row[side]} />
                        {side === 'after' ? <Check className="size-4 shrink-0 text-pass" /> : <span className="shrink-0 text-2xs text-error">{row.issue}</span>}
                      </div>
                    </li>
                  ))}
                </ul>
              ))}
              <span className="pointer-events-none absolute inset-y-0 grid w-0.5 -translate-x-1/2 place-content-center bg-accent" style={{ left: 'var(--split)' }}>
                <span className="grid size-7 place-content-center rounded-full bg-accent text-white">↔</span>
              </span>
              <span className="demo-scanline pointer-events-none absolute inset-0" />
            </div>
          </div>
        </div>
        <figcaption className="flex items-center gap-2 border-t border-line bg-canvas/60 px-3 py-3 text-2xs leading-5 text-muted sm:px-5 sm:text-xs">
          <ShieldCheck className="size-4 shrink-0" strokeWidth={1.75} aria-hidden />
          只改写填错的单元格，保留原有字体、边框和页眉页脚。
        </figcaption>
      </figure>
    </div>
  );
}

const SCENARIO_CARDS = SCENARIO_MATRIX.map((entry, index) => ({
  ...entry,
  code: `SC-${String(index + 1).padStart(2, '0')}`,
  group: scenarioGroupOfPreset(entry.presetId),
}));
const SCENARIO_FILTERS = [
  { id: 'all' as const, label: `全部 ${SCENARIO_CARDS.length} 类` },
  ...SCENARIO_GROUPS,
];
const VERIFIED_TEMPLATE_COUNT = 90;
const SECTION_HEADING = 'text-xl font-bold tracking-tight text-ink sm:text-2xl';

function CheckExample() {
  const [checked, setChecked] = useState(false);
  return (
    <button type="button" aria-pressed={checked} aria-label="同意推荐" onClick={() => setChecked(!checked)}
      className="inline-flex h-8 items-center gap-2 rounded-md border border-line-strong bg-surface px-3 text-xs text-ink transition-colors hover:border-accent/40 aria-pressed:border-pass/50 aria-pressed:bg-pass/[0.06] aria-pressed:text-pass">
      <span className="w-4 text-base leading-none" aria-hidden>{checked ? '☑' : '□'}</span> 同意推荐
    </button>
  );
}

const CAPABILITIES = [
  {
    Icon: FileCode2, spec: 'OOXML', title: 'OOXML 原地无损写回',
    detail: '只改错格，清理网页灰底，保留框线、字体与手签留白。',
    visual: <><code className="text-error">&lt;w:t&gt;2005/9/15&lt;/w:t&gt;</code> → <code className="text-pass">&lt;w:t&gt;2005年09月&lt;/w:t&gt;</code></>,
  },
  {
    Icon: ScanLine, spec: 'ONNX SIMD', title: '端侧离线 ONNX OCR',
    detail: 'Web Worker 独立推理，模型缓存后断网也能识别通知与花名册截图，零上传。',
    visual: <>IMG → <span className="text-signal-ink">Worker (SIMD)</span> → TEXT · <span className="text-pass">0B</span></>,
  },
  {
    Icon: IdCard, spec: '0B UPLOAD', title: '本地档案卡一键预填',
    detail: `11 项基础信息仅存本机。${VERIFIED_TEMPLATE_COUNT} 份真表和自备空表，只填高置信度的空格。`,
    visual: <>11 项本机字段 → <span className="text-signal-ink">68/90</span> 真表高置信命中</>,
  },
  {
    Icon: FileCheck2, spec: 'DOCX DIFF', title: '原版空表基准校准',
    detail: '对照原表查结构改动，校验算术与时间链，保留原有行高与字体。',
    visual: <>字体 <span className="text-pass">✓</span>　行高 <span className="text-pass">✓</span> ｜ 表结构 Diff 监控</>,
  },
  {
    Icon: FileSpreadsheet, spec: 'ZIP / CSV', title: '批量代修 + 防乱码汇总',
    detail: '全班口径校准与雷同预警，一键代修打包 ZIP。18 位身份证号按文本保护。',
    visual: <><s className="text-error">3.20E+17</s> → <span className="text-pass">320102…201X ✓</span></>,
  },
  {
    Icon: SquareCheckBig, spec: 'XML SCAN', title: '隐形暗雷与方框打勾',
    detail: '全层盲审透视，查修订、批注与作者信息。在预览区点 □ 就能变成 ☑。',
    visual: <CheckExample />,
  },
];

// 用仅执行 i8x16.splat 的最小模块检测 SIMD，不提前加载 OCR 模型。
const engineReady = typeof DOMParser !== 'undefined' && typeof Worker !== 'undefined' &&
  typeof WebAssembly !== 'undefined' && WebAssembly.validate(new Uint8Array([
    0, 97, 115, 109, 1, 0, 0, 0, 1, 5, 1, 96, 0, 1, 123, 3, 2, 1, 0, 10, 8, 1, 6, 0, 65, 0, 253, 15, 11,
  ]));

function TelemetryBar() {
  const bytes = useSyncExternalStore(subscribeOutbound, getOutboundBytes);
  return (
    <footer className="border-t border-line bg-surface">
      <div className="mx-auto flex max-w-[1248px] flex-col gap-4 px-4 py-5 sm:px-6 lg:flex-row lg:items-center lg:justify-between">
        <div className="flex items-center gap-1.5 text-sm font-semibold text-ink" title="学生表格只在本机浏览器中检查和修复，姓名、学号等个人信息不会上传。">
          <BrandLogo size={20} /> 格度 <span className="font-mono text-xs font-medium text-muted">UniForm</span>
        </div>
        <ul aria-label="本页隐私与引擎状态" aria-live="polite" className="flex flex-col gap-3 font-mono text-xs tabular-nums text-muted sm:flex-row sm:gap-0 sm:divide-x sm:divide-line-strong">
          <li className="sm:pr-5" title="本页主动请求在线解析的通知内容字节数，学生表格始终在本机处理">文档外发 <strong className="font-medium text-ink">{bytes} B</strong></li>
          <li className="flex items-center gap-2 sm:px-5" title="本地运行环境，OCR 模型在首次使用时按需加载">
            <span aria-hidden className={`relative size-1.5 rounded-full ${engineReady ? 'engine-ready bg-pass' : 'bg-warning'}`} />
            <span title={engineReady ? 'WASM SIMD 可用' : undefined}>端侧离线引擎{engineReady ? '就绪' : '环境不完整'}</span>
          </li>
          <li className="sm:pl-5">{VERIFIED_TEMPLATE_COUNT} 份真表 + 26 份通知验证</li>
        </ul>
      </div>
    </footer>
  );
}

function useReveal() {
  const root = useRef<HTMLDivElement>(null);
  useLayoutEffect(() => {
    if (!window.IntersectionObserver || matchMedia('(prefers-reduced-motion: reduce)').matches) return;
    const observer = new IntersectionObserver(entries => {
      for (const entry of entries) {
        if (entry.intersectionRatio < 0.12) continue;
        entry.target.classList.remove('pending-reveal');
        observer.unobserve(entry.target);
      }
    }, { threshold: 0.12 });
    root.current!.querySelectorAll('.band > :first-child, .band li').forEach(node => {
      node.classList.add('pending-reveal');
      observer.observe(node);
    });
    return () => observer.disconnect();
  }, []);
  return root;
}

const card = 'group relative flex h-full w-full flex-col overflow-hidden rounded-xl border border-line bg-surface p-5 text-left transition-all duration-200 ease-out motion-safe:hover:-translate-y-1 hover:shadow-lift hover:border-accent/40 before:absolute before:inset-x-0 before:top-0 before:h-0.5 before:bg-accent before:opacity-0 before:transition-opacity before:duration-200 hover:before:opacity-100 focus-visible:before:opacity-100';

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
  const revealRoot = useReveal();
  const matrix = group === 'all' ? SCENARIO_CARDS : SCENARIO_CARDS.filter((entry) => entry.group === group);
  const roles = [
    {
      code: '01 / STUDENT', Icon: UserRoundCheck, title: '学生自查',
      body: `从 ${VERIFIED_TEMPLATE_COUNT} 份真表中选一份，或用本校空表。本地档案卡一键预填，点方框打勾。`,
      tag: '修订 / 批注暗雷清理', cta: '进入自查', action: onEnterStudent,
    },
    {
      code: '02 / MONITOR', Icon: UsersRound, title: '班委批审',
      body: '截图 OCR 导入花名册，核对缺交和重交。一键批量无损代修，重命名后打包 ZIP。',
      tag: '防科学计数法 CSV 汇总表', cta: '批量批审', action: onEnterMonitor,
    },
    {
      code: '03 / COUNSELOR', Icon: Landmark, title: '学工部 / 辅导员',
      body: '拖入通知原件或用截图离线 OCR，一键生成 #rule= 链接与装袋清单。',
      tag: '四维规则编译', cta: '配置标准', action: onEnterAffairs,
    },
  ];

  return (
    <>
      <div ref={revealRoot}>
        <section aria-label="首屏" className="hero-grid mx-auto grid max-w-[1248px] items-center px-4 sm:px-6 gap-7 py-8 sm:gap-10 sm:py-12 lg:grid-cols-[46fr_54fr] lg:py-10 xl:gap-12">
          <div className="min-w-0">
            <p className="inline-flex items-center gap-2 rounded-full border border-line bg-surface px-3 py-1 text-xs font-medium text-muted sm:text-[13px]">
              <span className="h-3 w-0.5 bg-accent" aria-hidden />
              高校表格格式质检 · 纯浏览器本地运行
            </p>
            <h1 className="mt-4 text-[clamp(1.5rem,8.6vw,3.25rem)] font-bold leading-[1.18] tracking-[-0.035em] text-ink sm:mt-5 lg:text-[min(4.08vw,3.25rem)]">
              <span className="block whitespace-nowrap">大学四年的 Word 表格</span>
              <span className="mt-1 block whitespace-nowrap">一次填对，<span className="text-signal-ink bg-gradient-to-r from-accent to-cyan bg-clip-text text-transparent">零返工</span></span>
            </h1>
            <p className="mt-4 text-pretty text-sm leading-6 text-muted sm:mt-5 sm:text-base sm:leading-7">
              民族少写一个「族」、文件名没改、表格多出空白页？
              <span className="min-[380px]:block">拖入 Word 表格，定位错格并一键修复，保留原有排版。</span>
            </p>
            <div className="mt-5 grid gap-2.5 text-[13px] min-[360px]:grid-cols-2 sm:mt-7 sm:flex sm:gap-3 sm:text-sm">
              <button type="button" onClick={onEnterStudent}
                className="cta-sheen relative inline-flex h-11 items-center justify-center gap-1.5 overflow-hidden rounded-lg bg-accent px-2 font-semibold text-white sm:h-12 sm:gap-2 sm:px-5">
                <Upload className="size-4" strokeWidth={1.85} aria-hidden /> 上传表格立即体检
              </button>
              <button type="button" onClick={onWatchDemo} disabled={busy}
                className="inline-flex h-11 items-center justify-center gap-1.5 rounded-lg border border-line-strong bg-surface px-2 font-medium text-ink transition-colors hover:border-accent/40 disabled:cursor-not-allowed disabled:opacity-60 sm:h-12 sm:gap-2 sm:px-5">
                先用翻车样表试一把 <ArrowRight className="size-4" strokeWidth={1.75} aria-hidden />
              </button>
            </div>
          </div>
          <HeroInspectionCard />
        </section>

        <section aria-label="三端协同" className="band role-band border-t border-line bg-surface px-4 py-10 sm:px-6 sm:pt-8 sm:pb-12">
          <div><p className="eyebrow">01 · 三端协同</p>
            <h2 className={SECTION_HEADING}>三端各干各的活</h2>
          </div>
          <ul className="mt-4 grid auto-rows-fr gap-3 sm:mt-5 sm:gap-5 md:grid-cols-3">
            {roles.map(({ code, title, Icon, body, tag, cta, action }) => (
              <li key={code}>
                <button type="button" onClick={action}
                  className={`${card} sm:p-6 md:max-lg:p-4`}>
                  <span className="flex w-full items-center justify-between font-mono text-xs font-medium tracking-wider text-signal-ink">
                    {code}<Icon className="size-[22px] opacity-80 transition-opacity duration-200 group-hover:opacity-100" strokeWidth={1.6} aria-hidden />
                  </span>
                  <span className="mt-3 text-lg font-semibold text-ink">{title}</span>
                  <span className="mt-2 flex-1 text-pretty text-sm leading-6 text-muted">{body}</span>
                  <span className="mt-5 flex w-full flex-wrap items-center justify-between gap-2 border-t border-line pt-4">
                    <span className="text-xs text-muted">{tag}</span>
                    <span className="inline-flex items-center gap-1.5 text-[13px] font-semibold text-signal-ink">
                      {cta}<ArrowRight className="size-3.5 motion-safe:transition-transform duration-200 motion-safe:group-hover:translate-x-1" aria-hidden />
                    </span>
                  </span>
                </button>
              </li>
            ))}
          </ul>
        </section>

        <section aria-labelledby="capabilities-title" className="band border-t border-line bg-canvas px-4 py-10 sm:px-6 sm:py-12">
          <div><p className="eyebrow">02 · 检查能力</p>
            <h2 id="capabilities-title" className={SECTION_HEADING}>6 项高校专属硬核细节</h2>
          </div>
          <ol className="mt-4 grid grid-cols-1 gap-px border border-line-strong bg-line-strong sm:mt-5 sm:grid-cols-2 lg:grid-cols-3 dark:border-line dark:bg-line">
            {CAPABILITIES.map(({ Icon, spec, title, detail, visual }) => (
              <li key={spec} className="flex min-w-0 flex-col bg-surface p-5 transition-colors hover:bg-canvas/80 dark:hover:bg-instrument/40 xl:p-6">
                <div className="flex items-center justify-between">
                  <Icon className="size-5 text-signal-ink" strokeWidth={1.6} aria-hidden />
                  <span className="font-mono text-2xs font-medium tracking-wider text-muted">{spec}</span>
                </div>
                <h3 className="mt-3 text-base font-semibold text-ink">{title}</h3>
                <p className="mb-4 mt-1.5 flex-1 text-pretty text-[13px] leading-[1.65] text-muted">{detail}</p>
                <div className="micro-visual font-mono text-xs text-muted">
                  <div className="whitespace-nowrap leading-8">{visual}</div>
                </div>
              </li>
            ))}
          </ol>
        </section>

        <section aria-label="大一到大四表格索引" className="band border-t border-line bg-surface px-4 py-10 sm:px-6 sm:py-12">
          <div className="flex flex-col items-start justify-between gap-4 md:flex-row">
            <div>
              <p className="eyebrow">03 · 校园场景</p>
              <h2 className={SECTION_HEADING}>大一到大四 · 9 张最常翻车的表</h2>
              <p className="mt-2 text-sm leading-6 text-muted">选一张表，按对应标准自查。也可以直接上传，让系统自动认表。</p>
            </div>
            <button type="button" aria-haspopup="dialog" onClick={onOpenTemplateHub}
              className="group inline-flex max-w-full flex-none items-center gap-2 rounded-lg border border-line bg-surface px-4 py-3 text-sm font-semibold text-ink transition-colors hover:border-accent/40">
              <FileText className="size-4 shrink-0 text-signal-ink" strokeWidth={1.75} aria-hidden />
              标准空表与避坑指南
              <span className="rounded-md bg-signal-soft px-1.5 py-0.5 font-mono text-xs tabular-nums text-signal-ink" aria-hidden>{VERIFIED_TEMPLATE_COUNT}</span>
              <span className="sr-only">{SCENARIO_CARDS.length} 大场景 · {VERIFIED_TEMPLATE_COUNT} 份全国真实高校/省级标准空表</span>
              <ArrowRight className="size-4 shrink-0 text-muted group-hover:text-signal-ink" strokeWidth={1.75} aria-hidden />
            </button>
          </div>
          <div className="mt-5 flex justify-center">
            <div role="group" aria-label="按场景筛选" className="segments flex w-fit max-w-full flex-wrap items-center gap-0.5 rounded-lg bg-instrument p-1">
              {SCENARIO_FILTERS.map(item => (
                <button key={item.id} type="button" aria-pressed={group === item.id} onClick={() => setGroup(item.id)}
                  className="rounded-md px-2 py-1.5 text-xs font-medium leading-5 text-ink/70 hover:text-ink dark:text-muted dark:hover:text-ink sm:px-3.5 sm:text-[13px]">
                  {item.label}
                </button>
              ))}
            </div>
          </div>
          <ol key={group} className="scenario-grid mt-4 grid grid-cols-1 auto-rows-fr gap-4 md:grid-cols-2 lg:grid-cols-3 lg:gap-x-5">
            {matrix.map(entry => (
              <li key={entry.presetId} className="min-w-0">
                <button type="button" data-preset-id={entry.presetId} onClick={() => onPickPreset(entry.presetId)}
                  className={`${card} items-stretch gap-4`}>
                  <span className="flex-1">
                    <span className="flex items-center justify-between gap-2 text-xs text-muted">
                      {entry.grade}<span className="font-mono text-2xs tracking-wider tabular-nums">{entry.code}</span>
                    </span>
                    <span className="mt-2 flex items-center justify-between gap-2 text-lg font-bold leading-7 text-ink">
                      {entry.title}<ArrowRight className="size-4 shrink-0 text-muted group-hover:text-signal-ink motion-safe:transition-transform duration-200 motion-safe:group-hover:translate-x-1" strokeWidth={1.75} aria-hidden />
                    </span>
                    <span className="mt-1 block text-sm leading-5 text-muted">{entry.tagline}</span>
                  </span>
                  <span className="border-l-2 border-amber-400/70 pl-2 text-xs leading-4 text-muted dark:border-amber-400/70">最易踩坑：{entry.pitfall}</span>
                </button>
              </li>
            ))}
          </ol>
        </section>
      </div>
      <TelemetryBar />
    </>
  );
}
