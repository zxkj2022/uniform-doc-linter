import { useEffect, useRef, useState, useSyncExternalStore } from 'react';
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
/* Hero inspection card                                                */
/* ------------------------------------------------------------------ */

type InspectionPhase = 'before' | 'scanning' | 'after';
type InspectionMode = 'auto' | InspectionPhase;

const INSPECTION_PHASE_DURATION: Record<InspectionPhase, number> = {
  before: 1400,
  scanning: 800,
  after: 2600,
};

function HeroInspectionCard() {
  const initiallyReduced = typeof window !== 'undefined' && window.matchMedia('(prefers-reduced-motion: reduce)').matches;
  const [phase, setPhase] = useState<InspectionPhase>('before');
  const [mode, setMode] = useState<InspectionMode>(initiallyReduced ? 'before' : 'auto');
  const [isHovered, setIsHovered] = useState(false);
  const [reducedMotion, setReducedMotion] = useState(initiallyReduced);
  const elapsedRef = useRef(0);
  const startedAtRef = useRef<number | null>(null);

  useEffect(() => {
    const mediaQuery = window.matchMedia('(prefers-reduced-motion: reduce)');
    const updateMotionPreference = (): void => {
      setReducedMotion(mediaQuery.matches);
      if (mediaQuery.matches) {
        elapsedRef.current = 0;
        startedAtRef.current = null;
        setPhase('before');
        setMode('before');
      } else {
        setMode((current) => (current === 'before' ? 'auto' : current));
      }
    };
    updateMotionPreference();
    mediaQuery.addEventListener('change', updateMotionPreference);
    return () => mediaQuery.removeEventListener('change', updateMotionPreference);
  }, []);

  useEffect(() => {
    if (mode !== 'auto' || reducedMotion || isHovered) return;
    const duration = INSPECTION_PHASE_DURATION[phase];
    const remaining = Math.max(0, duration - elapsedRef.current);
    startedAtRef.current = Date.now();
    const timer = window.setTimeout(() => {
      elapsedRef.current = 0;
      startedAtRef.current = null;
      setPhase((current) => (current === 'before' ? 'scanning' : current === 'scanning' ? 'after' : 'before'));
    }, remaining);
    return () => {
      window.clearTimeout(timer);
      if (startedAtRef.current !== null) {
        elapsedRef.current += Date.now() - startedAtRef.current;
        startedAtRef.current = null;
      }
    };
  }, [isHovered, mode, phase, reducedMotion]);

  const selectPhase = (selectedPhase: 'before' | 'after'): void => {
    startedAtRef.current = null;
    elapsedRef.current = 0;
    if (mode === selectedPhase) {
      setPhase('before');
      setMode(reducedMotion ? 'before' : 'auto');
      return;
    }
    setPhase(selectedPhase);
    setMode(selectedPhase);
  };

  return (
    <figure
      aria-label="UniForm 表格体检过程预览，展示修复前后四项数据变化"
      onMouseEnter={() => setIsHovered(true)}
      onMouseLeave={() => setIsHovered(false)}
      className={`inspection-card inspection-phase inspection-phase-${phase} relative overflow-hidden rounded-xl border border-slate-200/90 bg-white shadow-[0_14px_40px_-14px_rgba(15,23,42,0.12)] dark:border-slate-700 dark:bg-slate-900`}
    >
      <div className="flex flex-wrap items-center justify-between gap-3 border-b border-slate-200 bg-slate-50 px-4 py-3 text-xs text-ink dark:border-slate-700 dark:bg-slate-800 sm:px-5">
        <span className="inline-flex items-center gap-2 font-semibold">
          <BrandLogo size={18} />
          UniForm 表格体检
        </span>
        <div role="group" aria-label="修复前后预览" className="inline-flex items-center rounded-lg border border-slate-200 bg-white p-0.5 dark:border-slate-600 dark:bg-slate-900">
          <button
            type="button"
            aria-label="手动锁定修复前 60 分；再次点击恢复自动演示"
            aria-pressed={mode === 'before'}
            onClick={() => selectPhase('before')}
            className="rounded-md px-2.5 py-1.5 font-mono text-xs tabular-nums text-muted transition-colors aria-pressed:bg-red-50 aria-pressed:text-error dark:aria-pressed:bg-red-950/40"
          >
            修复前 60
          </button>
          <button
            type="button"
            aria-label="手动锁定修复后 100 分；再次点击恢复自动演示"
            aria-pressed={mode === 'after'}
            onClick={() => selectPhase('after')}
            className="rounded-md px-2.5 py-1.5 font-mono text-xs tabular-nums text-muted transition-colors aria-pressed:bg-emerald-50 aria-pressed:text-pass dark:aria-pressed:bg-emerald-950/40"
          >
            修复后 100
          </button>
        </div>
      </div>

      <div className="flex items-center justify-between gap-3 px-4 py-3 sm:px-5">
        <p className="text-xs leading-5 text-muted">只改错格，保留原有字体、边框和页眉页脚</p>
        <p role="status" aria-live="polite" className="shrink-0 font-mono text-xs tabular-nums text-muted">
          {phase === 'before' ? '检出 3 处问题' : phase === 'scanning' ? '扫描并写回' : '体检完成 · 100 分'}
        </p>
      </div>

      <div className="relative mx-4 mb-4 overflow-hidden rounded-lg border border-slate-200 bg-white dark:border-slate-700 dark:bg-slate-900 sm:mx-5 sm:mb-5">
        <div
          aria-hidden
          className={`inspection-scanline pointer-events-none absolute inset-x-0 top-0 z-10 h-px bg-accent ${reducedMotion ? 'transition-none' : 'transition-opacity'} ${phase === 'scanning' ? 'opacity-100' : 'opacity-0'}`}
        />
        <ul aria-label="体检数据变化" className="divide-y divide-slate-200/80 text-xs dark:divide-slate-700">
          {DEMO_ROWS.map((row) => (
            <li key={row.label} className="inspection-row grid min-h-12 grid-cols-[4.25rem_minmax(0,1fr)_auto] items-center gap-2 px-3 py-2.5 sm:grid-cols-[5rem_minmax(0,1fr)_auto] sm:px-4">
              <span className="truncate text-muted">{row.label}</span>
              <span className="grid min-w-0">
                <span
                  className={`inspection-row-before col-start-1 row-start-1 min-w-0 truncate font-medium text-ink ${reducedMotion ? 'transition-none' : 'transition-[transform,opacity] duration-300'} dark:text-slate-100 ${phase === 'after' ? '-translate-y-1 opacity-0' : 'translate-y-0 opacity-100'}`}
                  title={row.before}
                >
                  {row.before}
                </span>
                <span
                  className={`inspection-row-after col-start-1 row-start-1 min-w-0 truncate font-medium text-ink ${reducedMotion ? 'transition-none' : 'transition-[transform,opacity] duration-300'} dark:text-slate-100 ${phase === 'after' ? 'translate-y-0 opacity-100' : 'translate-y-1 opacity-0'}`}
                  title={row.after}
                >
                  {row.after}
                </span>
              </span>
              <span className="relative grid grid-cols-[1rem_auto] items-center gap-1.5">
                <span className={`inspection-row-before col-start-1 row-start-1 ${reducedMotion ? 'transition-none' : 'transition-opacity duration-300'} ${phase === 'after' ? 'opacity-0' : 'opacity-100'}`}>
                  <CircleAlert className="h-4 w-4 text-error" aria-label={row.issue} />
                </span>
                <span className={`inspection-row-after col-start-1 row-start-1 ${reducedMotion ? 'transition-none' : 'transition-opacity duration-300'} ${phase === 'after' ? 'opacity-100' : 'opacity-0'}`}>
                  <Check className="h-4 w-4 text-pass" aria-label="已修复" />
                </span>
                <span className={`hidden max-w-32 truncate text-[11px] text-muted sm:block ${reducedMotion ? 'transition-none' : 'transition-opacity duration-300'}`}>
                  {phase === 'after' ? '已修复' : row.issue}
                </span>
              </span>
            </li>
          ))}
        </ul>
      </div>

      <figcaption className="border-t border-slate-200 bg-slate-50 px-4 py-2.5 text-xs leading-5 text-muted dark:border-slate-700 dark:bg-slate-800 sm:px-5">
        {mode === 'auto' && !reducedMotion ? '自动演示 · 悬停暂停' : mode === 'before' ? '已锁定修复前预览' : '已锁定修复后预览'}
      </figcaption>
    </figure>
  );
}

const SCENARIO_CARDS = SCENARIO_MATRIX.map((entry, index) => ({
  ...entry,
  group: scenarioGroupOfPreset(entry.presetId),
  code: `SC-${String(index + 1).padStart(2, '0')}`,
}));
const SCENARIO_FILTERS = [
  { id: 'all' as const, label: `全部 ${SCENARIO_CARDS.length} 类` },
  ...SCENARIO_GROUPS,
];
const VERIFIED_TEMPLATE_COUNT = 90;
const CAPABILITIES = [
  [FileCode2, 'OOXML', 'OOXML 原地无损写回', '只改错格，清理网页灰底，保留框线、字体与手签留白。', 'ooxml'],
  [ScanLine, 'ONNX SIMD', '端侧离线 ONNX OCR', 'Web Worker 独立推理，模型缓存后断网也能识别通知与花名册截图，零上传。', 'ocr'],
  [IdCard, '0B UPLOAD', '本地档案卡一键预填', `11 项基础信息仅存本机。${VERIFIED_TEMPLATE_COUNT} 份真表和自备空表，只填高置信度的空格。`, 'mapping'],
  [FileCheck2, 'DOCX DIFF', '原版空表基准校准', '对照原表查结构改动，校验算术与时间链，保留原有行高与字体。', 'baseline'],
  [FileSpreadsheet, 'ZIP / CSV', '批量代修 + 防乱码汇总', '全班口径校准与雷同预警，一键代修打包 ZIP。18 位身份证号按文本保护。', 'batch'],
  [SquareCheckBig, 'XML SCAN', '隐形暗雷与方框打勾', '全层盲审透视，查修订、批注与作者信息。在预览区点 □ 就能变成 ☑。', 'check'],
] as const;

type CapabilityVisual = typeof CAPABILITIES[number][4];

function CapabilityMicroVisual({
  type,
  checked,
  onToggle,
}: {
  type: CapabilityVisual;
  checked: boolean;
  onToggle: () => void;
}) {
  const baseClass = 'mt-4 flex min-h-8 min-w-0 items-center overflow-hidden whitespace-nowrap rounded-md bg-slate-100/80 px-2.5 font-mono text-[10px] tracking-tight text-slate-600 dark:bg-slate-900/70 dark:text-slate-300 sm:text-[11px]';

  if (type === 'ooxml') return (
    <div className={baseClass} aria-label="OOXML 日期格式修复示例">
      <span className="truncate text-red-600 dark:text-red-400">&lt;w:t&gt;2005/9/15&lt;/w:t&gt;</span>
      <span className="mx-1 shrink-0 text-muted">→</span>
      <span className="truncate text-emerald-700 dark:text-emerald-400">&lt;w:t&gt;2005年09月&lt;/w:t&gt;</span>
    </div>
  );
  if (type === 'ocr') return <div className={baseClass}>IMG → Worker (SIMD) → TEXT · 0B</div>;
  if (type === 'mapping') return <div className={baseClass}>11 项本机字段 → 68/90 真表高置信命中</div>;
  if (type === 'baseline') return <div className={baseClass}>字体 ✓　行高 ✓ ｜ 表结构 Diff 监控</div>;
  if (type === 'batch') return (
    <div className={baseClass}>
      <s className="text-red-600 dark:text-red-400">3.20E+17</s>
      <span className="mx-1 shrink-0 text-muted">→</span>
      <span className="text-emerald-700 dark:text-emerald-400">320102…201X ✓</span>
    </div>
  );
  return (
    <button
      type="button"
      aria-pressed={checked}
      aria-label={checked ? '取消同意推荐' : '同意推荐'}
      onClick={onToggle}
      className={`${baseClass} w-fit gap-1.5 border border-slate-200 text-ink hover:border-accent/40 dark:border-slate-700 dark:text-slate-100`}
    >
      {checked ? '☑' : '□'} 同意推荐
    </button>
  );
}

function TrustBadges() {
  const bytes = useSyncExternalStore(subscribeOutbound, getOutboundBytes);
  const ready = typeof DOMParser !== 'undefined' && typeof Worker !== 'undefined' && typeof WebAssembly !== 'undefined';
  return (
    <ul aria-label="本页隐私与引擎状态" aria-live="polite" className="flex w-full flex-wrap items-center gap-y-2 font-mono text-xs tabular-nums text-slate-600 dark:text-slate-300">
      <li className="border-r border-slate-300 pr-4 dark:border-slate-700" title="本页主动请求在线解析的通知内容字节数，学生表格始终在本机处理">文档外发 {bytes} B</li>
      <li className="inline-flex items-center gap-2 border-r border-slate-300 px-4 dark:border-slate-700" title="本地运行环境，OCR 模型在首次使用时按需加载">
        <span className={`telemetry-pulse h-1.5 w-1.5 rounded-full ${ready ? 'bg-pass' : 'bg-warning'}`} aria-hidden />
        端侧离线引擎{ready ? '就绪' : '环境不完整'}
      </li>
      <li className="pl-4">{VERIFIED_TEMPLATE_COUNT} 份真表 + 26 份通知验证</li>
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
  const [consentChecked, setConsentChecked] = useState(false);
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
            <p className="inline-flex items-center gap-2 rounded-lg border border-slate-200/80 bg-white px-3 py-1 text-xs text-slate-600">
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
                className="cta-sheen inline-flex h-11 items-center justify-center gap-1.5 rounded-lg bg-accent px-2 font-semibold text-white shadow-sm hover:bg-accent-hover motion-safe:transition-transform motion-safe:duration-200 motion-safe:active:scale-[0.98] sm:gap-2 sm:px-5"
              >
                <FileCheck2 className="h-4 w-4" strokeWidth={1.75} aria-hidden />
                上传表格立即体检
              </button>
              <button
                type="button"
                onClick={onWatchDemo}
                disabled={busy}
                className="inline-flex h-11 items-center justify-center gap-1.5 rounded-lg border border-slate-200/90 bg-white px-2 font-medium text-ink hover:border-slate-300 hover:bg-slate-50 disabled:cursor-not-allowed disabled:opacity-60 sm:gap-2 sm:px-5"
              >
                先用翻车样表试一把
                <ArrowRight className="h-4 w-4" strokeWidth={1.75} aria-hidden />
              </button>
            </div>
          </div>

          <div className="hero-card-glow relative min-w-0">
            <HeroInspectionCard />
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
                className="group relative flex h-full w-full flex-col justify-between overflow-hidden rounded-xl border border-slate-200 bg-white p-5 text-left hover:border-accent/40"
              >
                <span aria-hidden className="absolute inset-x-0 top-0 h-0.5 bg-accent opacity-0 transition-opacity group-hover:opacity-100" />
                <span className="flex items-center gap-3 text-base font-semibold text-ink">
                  <span className="rounded-md bg-blue-50 px-2 py-1 font-mono text-xs tracking-wider text-accent" aria-hidden>
                    {String(index + 1).padStart(2, '0')} / {role.key === 'affairs' ? 'COUNSELOR' : role.key.toUpperCase()}
                  </span>
                  {role.title}
                </span>
                <span className="mt-3 flex-1 text-pretty text-sm leading-6 text-muted">{role.body}</span>
                <span className="mt-4 flex items-center justify-between gap-2">
                  <span className="text-xs text-slate-500">{role.tag}</span>
                  <span className="inline-flex shrink-0 items-center gap-1.5 rounded-lg bg-blue-50 px-3 py-2 text-[13px] font-semibold text-accent-hover group-hover:bg-blue-100">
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
        <ol className="mt-4 grid gap-px border border-slate-300 bg-slate-300 dark:border-slate-700 dark:bg-slate-700 sm:mt-5 sm:grid-cols-2 lg:grid-cols-3">
          {CAPABILITIES.map(([Icon, spec, title, detail, visual]) => (
            <li key={spec} className="group min-w-0 bg-canvas p-5 transition-colors hover:bg-blue-50/60 dark:hover:bg-slate-800 sm:p-6">
              <div className="flex items-center justify-between">
                <Icon className="h-5 w-5 text-accent" strokeWidth={1.6} aria-hidden />
                <span className="font-mono text-2xs font-medium tracking-wider text-muted">{spec}</span>
              </div>
              <h3 className="mt-3 text-base font-semibold text-ink">{title}</h3>
              <p className="mt-1.5 text-pretty text-[13px] leading-5 text-muted">{detail}</p>
              <CapabilityMicroVisual type={visual} checked={consentChecked} onToggle={() => setConsentChecked((value) => !value)} />
            </li>
          ))}
        </ol>
      </section>
      <section aria-label="大一到大四表格索引" className="pb-10 sm:pb-12">
        <div className="flex flex-col items-start justify-between gap-4 md:flex-row">
          <div className="min-w-0">
            <h2 className="font-sans text-xl font-semibold tracking-tight text-ink sm:text-2xl">
              大一到大四 · 9 张最常翻车的表
            </h2>
            <p className="mt-2 text-sm leading-6 text-muted">
              选一张表，按对应标准自查。也可以直接上传，让系统自动认表。
            </p>
          </div>
          <button
            type="button"
            aria-haspopup="dialog"
            onClick={onOpenTemplateHub}
            className="group inline-flex max-w-full flex-none items-center gap-2 rounded-lg border border-slate-200/90 bg-white px-4 py-3 text-sm font-semibold text-ink shadow-sm hover:border-accent/40 motion-safe:transition-[all] motion-safe:duration-[180ms]"
          >
            <FileText className="h-4 w-4 shrink-0 text-accent" strokeWidth={1.75} aria-hidden />
            <span>标准空表与避坑指南</span>
            <span className="rounded-md bg-blue-50 px-1.5 py-0.5 font-mono text-xs tabular-nums text-accent" aria-hidden>
              {VERIFIED_TEMPLATE_COUNT}
            </span>
            <span className="sr-only">{SCENARIO_CARDS.length} 大场景 · {VERIFIED_TEMPLATE_COUNT} 份全国真实高校/省级标准空表</span>
            <ArrowRight
              className="h-4 w-4 shrink-0 text-slate-500 group-hover:text-accent motion-safe:transition-[color,transform] motion-safe:duration-[180ms] motion-safe:group-hover:translate-x-0.5"
              strokeWidth={1.75}
              aria-hidden
            />
          </button>
        </div>

        <div
          role="group"
          aria-label="按场景筛选"
          className="mt-5 flex w-fit max-w-full flex-wrap items-center gap-0.5 rounded-lg bg-slate-200/60 p-1 dark:bg-slate-800"
        >
          {SCENARIO_FILTERS.map((item) => (
            <button
              key={item.id}
              type="button"
              aria-pressed={group === item.id}
              onClick={() => setGroup(item.id)}
              className="rounded-md px-2 py-1.5 text-xs font-medium leading-5 text-slate-600 hover:text-ink aria-pressed:bg-white aria-pressed:text-ink aria-pressed:shadow-sm dark:text-slate-300 dark:hover:text-white dark:aria-pressed:bg-slate-700 dark:aria-pressed:text-white sm:px-3.5 sm:text-[13px]"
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
                className="group flex h-full w-full flex-col items-stretch justify-between gap-4 rounded-xl border border-slate-200/80 bg-white p-5 text-left hover:border-accent/40 motion-safe:transition-[all] motion-safe:duration-[180ms] motion-safe:hover:-translate-y-0.5"
              >
                <span>
                  <span className="flex items-center gap-2">
                    <span className="text-xs font-medium text-slate-500">
                      {entry.grade}
                    </span>
                    <span className="ml-auto font-mono text-xs tabular-nums tracking-wider text-muted">{entry.code}</span>
                    <ArrowRight
                      className="h-4 w-4 shrink-0 text-slate-400 group-hover:text-accent motion-safe:transition-[color,transform] motion-safe:duration-[180ms] motion-safe:group-hover:translate-x-0.5"
                      strokeWidth={1.75}
                      aria-hidden
                    />
                  </span>
                  <span className="mt-2 block text-lg font-semibold leading-7 text-ink">{entry.title}</span>
                  <span className="mt-1 block text-sm leading-5 text-muted">{entry.tagline}</span>
                </span>
                <span className="border-l-2 border-amber-400/70 pl-2 text-xs leading-4 text-muted">
                  最易踩坑：{entry.pitfall}
                </span>
              </button>
            </li>
          ))}
        </ol>
      </section>

      <footer className="relative left-1/2 w-screen -translate-x-1/2 border-t border-slate-200 bg-slate-100/80 px-4 py-5 dark:border-slate-800 dark:bg-slate-900/80 sm:px-6">
        <div className="mx-auto flex w-full max-w-[1248px] flex-col items-start justify-between gap-4 px-0 lg:flex-row lg:items-center">
          <div className="min-w-0 shrink-0">
            <p className="flex items-center gap-1.5 text-sm font-semibold tracking-tight text-ink">
              <BrandLogo size={20} />
              格度 <span className="font-mono text-xs font-medium tracking-normal text-muted">UniForm</span>
            </p>
            <p className="mt-1.5 text-xs leading-5 text-muted">
              学生表格只在本机浏览器中检查和修复，姓名、学号等个人信息不会上传。
            </p>
          </div>
          <TrustBadges />
        </div>
      </footer>
    </div>
  );
}
