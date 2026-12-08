import { useEffect, useMemo, useState } from 'react';
import {
  ArrowRight,
  Check,
  CircleAlert,
  ClipboardCheck,
  FileCheck2,
  FileText,
  Grid3x3,
  Play,
  ShieldCheck,
  Sparkles,
  Users,
  Wrench,
} from 'lucide-react';
import { SCENARIO_MATRIX, type MatrixTone } from '../rules/presets';
import {
  SCENARIO_GROUPS,
  scenarioGroupOfPreset,
  type ScenarioGroupId,
} from '../core/templateGenerator';

/* ------------------------------------------------------------------ */
/* 演示窗数据：4 处典型翻车，5 秒看懂价值                               */
/* ------------------------------------------------------------------ */

interface DemoRow {
  label: string;
  before: string;
  after: string;
  issue: string;
}

const DEMO_ROWS: DemoRow[] = [
  { label: '文件名', before: '新建 Word 文档.docx', after: '2024010102-陆知行-国家奖学金申请表.docx', issue: '没按学院要求命名' },
  { label: '民族', before: '汉', after: '汉族', issue: '少写了一个「族」字' },
  { label: '政治面貌', before: '团员', after: '共青团员', issue: '写的是简称' },
  { label: '出生年月', before: '2005年9月', after: '2005.09', issue: '写法和其他人不一样' },
];

const TONE: Record<
  MatrixTone,
  { bar: string; chip: string; soft: string; text: string; ring: string }
> = {
  blue: {
    bar: 'bg-[#2563EB]',
    chip: 'border-[#2563EB]/20 bg-[#2563EB]/10 text-[#1D4ED8]',
    soft: 'bg-[#2563EB]/[0.06]',
    text: 'text-[#1D4ED8]',
    ring: 'hover:border-[#2563EB]/40',
  },
  lemon: {
    bar: 'bg-[#FACC15]',
    chip: 'border-[#FACC15]/50 bg-[#FACC15]/20 text-[#854D0E]',
    soft: 'bg-[#FACC15]/[0.14]',
    text: 'text-[#854D0E]',
    ring: 'hover:border-[#FACC15]/70',
  },
  indigo: {
    bar: 'bg-[#4F46E5]',
    chip: 'border-[#4F46E5]/20 bg-[#4F46E5]/10 text-[#4338CA]',
    soft: 'bg-[#4F46E5]/[0.06]',
    text: 'text-[#4338CA]',
    ring: 'hover:border-[#4F46E5]/40',
  },
  orange: {
    bar: 'bg-[#EA580C]',
    chip: 'border-[#EA580C]/20 bg-[#EA580C]/10 text-[#C2410C]',
    soft: 'bg-[#EA580C]/[0.06]',
    text: 'text-[#C2410C]',
    ring: 'hover:border-[#EA580C]/40',
  },
  mint: {
    bar: 'bg-[#10B981]',
    chip: 'border-[#10B981]/25 bg-[#10B981]/10 text-[#047857]',
    soft: 'bg-[#10B981]/[0.07]',
    text: 'text-[#047857]',
    ring: 'hover:border-[#10B981]/45',
  },
  coral: {
    bar: 'bg-[#FF4D4F]',
    chip: 'border-[#FF4D4F]/25 bg-[#FF4D4F]/10 text-[#C62828]',
    soft: 'bg-[#FF4D4F]/[0.06]',
    text: 'text-[#C62828]',
    ring: 'hover:border-[#FF4D4F]/45',
  },
};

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

export function LandingView({
  onEnterStudent,
  onWatchDemo,
  onEnterMonitor,
  onEnterAffairs,
  onPickPreset,
  onOpenTemplateHub,
  busy,
}: LandingViewProps) {
  const [stage, setStage] = useState<'before' | 'after'>('before');
  const [autoPlay, setAutoPlay] = useState(true);
  const [group, setGroup] = useState<ScenarioGroupId | 'all'>('all');
  const matrix = useMemo(
    () =>
      group === 'all'
        ? SCENARIO_MATRIX
        : SCENARIO_MATRIX.filter((entry) => scenarioGroupOfPreset(entry.presetId) === group),
    [group],
  );

  // 自动轮播只是「先看翻车、再看秒修」的引导；用户一旦手动切换就停。
  useEffect(() => {
    if (!autoPlay) return;
    const timer = window.setInterval(() => {
      setStage((current) => (current === 'before' ? 'after' : 'before'));
    }, 3200);
    return () => window.clearInterval(timer);
  }, [autoPlay]);

  const manualStage = (next: 'before' | 'after'): void => {
    setAutoPlay(false);
    setStage(next);
  };

  const fixed = stage === 'after';

  return (
    <div className="mx-auto w-full max-w-[1200px] px-4 pb-16 sm:px-6">
      {/* ---------------- 第 1 屏：Hero + 动态修复演示窗 ---------------- */}
      <section aria-label="首屏" className="py-10 sm:py-14 lg:py-16">
        <div className="grid items-center gap-10 lg:grid-cols-12 lg:gap-12">
          <div className="lg:col-span-6">
            <span className="inline-flex items-center gap-1.5 rounded-full border border-line bg-surface px-3 py-1 text-2xs font-medium text-muted shadow-panel">
              <Sparkles className="h-3.5 w-3.5 text-accent" strokeWidth={1.75} aria-hidden />
              高校表格格式质检 · 纯浏览器本地运行
            </span>

            <h1 className="mt-5 text-3xl font-semibold leading-[1.2] tracking-tight text-ink sm:text-4xl lg:text-[2.75rem]">
              大学四年的 Word 表格，
              <span className="lemon-mark">一次填对，零返工</span>
            </h1>

            <p className="mt-4 max-w-xl text-sm leading-relaxed text-muted sm:text-base">
              交表前 3 秒体检：哪一格写错了、为什么错、怎么改，全部用大白话标出来，点一下自动修好，下载就能交。
            </p>

            <div className="mt-7 flex flex-wrap items-center gap-3">
              <button
                type="button"
                onClick={onEnterStudent}
                className="inline-flex items-center gap-2 rounded-2xl bg-accent px-5 py-3 text-sm font-semibold text-white shadow-card transition-transform duration-150 hover:-translate-y-0.5 focus-visible:outline-offset-2"
              >
                <FileCheck2 className="h-4 w-4" strokeWidth={1.75} aria-hidden />
                立即免费体检表格
                <ArrowRight className="h-4 w-4" strokeWidth={1.75} aria-hidden />
              </button>
              <button
                type="button"
                onClick={onWatchDemo}
                disabled={busy}
                className="inline-flex items-center gap-2 rounded-2xl border border-line bg-surface px-5 py-3 text-sm font-semibold text-ink shadow-panel transition-colors duration-150 hover:border-accent/40 hover:bg-accent/[0.04] disabled:cursor-not-allowed disabled:opacity-60"
              >
                <Play className="h-4 w-4 text-accent" strokeWidth={1.75} aria-hidden />
                3 秒看翻车表如何秒修
              </button>
            </div>

            <p className="mt-5 inline-flex items-center gap-2 rounded-full border border-pass/25 bg-pass/[0.08] px-3 py-1.5 text-xs font-medium text-[#047857]">
              <ShieldCheck className="h-4 w-4" strokeWidth={1.75} aria-hidden />
              纯本地运行 · 身份证等隐私绝不上传
            </p>

            {/* Hero 辅助入口：手里没带文件也能即刻受益 */}
            <button
              type="button"
              onClick={onOpenTemplateHub}
              className="mt-4 flex w-full max-w-xl items-center gap-3 rounded-2xl border border-line bg-surface px-4 py-3 text-left shadow-panel transition-colors duration-150 hover:border-accent/40 hover:bg-accent/[0.04]"
            >
              <FileText className="h-5 w-5 shrink-0 text-accent" strokeWidth={1.75} aria-hidden />
              <span className="min-w-0">
                <span className="block text-sm font-semibold text-ink">
                  标准空表与避坑指南
                </span>
                <span className="mt-0.5 block text-xs leading-relaxed text-muted">
                  手里暂时没带文件？直接带走 6 大场景的标准 .docx 空表 + 5 个高频退回坑 + 写作骨架。
                </span>
              </span>
              <ArrowRight
                className="ml-auto h-4 w-4 shrink-0 text-accent"
                strokeWidth={2}
                aria-hidden
              />
            </button>
          </div>

          {/* 微型可视化演示窗 */}
          <div className="lg:col-span-6">
            <div className="card-surface overflow-hidden">
              <div className="flex flex-wrap items-center gap-2 border-b border-line px-4 py-3 sm:px-5">
                <span className="inline-flex h-2.5 w-2.5 rounded-full bg-[#FF4D4F]/70" aria-hidden />
                <span className="inline-flex h-2.5 w-2.5 rounded-full bg-[#FACC15]" aria-hidden />
                <span className="inline-flex h-2.5 w-2.5 rounded-full bg-[#10B981]" aria-hidden />
                <span className="ml-2 truncate text-2xs text-muted">
                  {fixed ? '修复后 · Word 打开零乱版' : '修复前 · 4 处翻车'}
                </span>

                <div
                  role="group"
                  aria-label="切换修复前后对比"
                  className="ml-auto inline-flex rounded-full border border-line bg-canvas p-0.5"
                >
                  <button
                    type="button"
                    onClick={() => manualStage('before')}
                    aria-pressed={!fixed}
                    className={`rounded-full px-3 py-1 text-2xs font-medium transition-colors duration-150 ${
                      !fixed ? 'bg-[#FF4D4F] text-white' : 'text-muted hover:text-ink'
                    }`}
                  >
                    修复前
                  </button>
                  <button
                    type="button"
                    onClick={() => manualStage('after')}
                    aria-pressed={fixed}
                    className={`rounded-full px-3 py-1 text-2xs font-medium transition-colors duration-150 ${
                      fixed ? 'bg-pass text-white' : 'text-muted hover:text-ink'
                    }`}
                  >
                    修复后
                  </button>
                </div>
              </div>

              <div className="px-4 py-4 sm:px-5">
                <div className="flex items-baseline justify-between gap-3">
                  <div>
                    <span className="text-2xs uppercase tracking-wide text-muted">合规评分</span>
                    <p className="mt-0.5 flex items-baseline gap-2">
                      <span
                        className={`tabular text-3xl font-semibold leading-none ${
                          fixed ? 'text-pass' : 'text-[#FF4D4F]'
                        }`}
                      >
                        {fixed ? 100 : 52}
                      </span>
                      <span className="font-mono text-2xs text-muted">/ 100</span>
                    </p>
                  </div>
                  {fixed ? (
                    <span className="badge-pop inline-flex items-center gap-1.5 rounded-full bg-pass px-3 py-1 text-2xs font-semibold text-white">
                      <Check className="h-3.5 w-3.5" strokeWidth={2.25} aria-hidden />
                      合规通关
                    </span>
                  ) : (
                    <span className="inline-flex items-center gap-1.5 rounded-full bg-[#FF4D4F]/10 px-3 py-1 text-2xs font-semibold text-[#C62828]">
                      <CircleAlert className="h-3.5 w-3.5" strokeWidth={2} aria-hidden />
                      4 处需要改
                    </span>
                  )}
                </div>

                <div className="mt-3 h-2 w-full overflow-hidden rounded-full bg-canvas">
                  <div
                    className={`h-full rounded-full transition-all duration-500 ${
                      fixed ? 'w-full bg-pass' : 'w-[52%] bg-[#FF4D4F]'
                    }`}
                  />
                </div>

                <ul className="mt-4 space-y-2">
                  {DEMO_ROWS.map((row, index) => (
                    <li
                      key={row.label}
                      className={`rounded-2xl border px-3 py-2.5 transition-colors duration-200 ${
                        fixed
                          ? 'border-pass/25 bg-pass/[0.05]'
                          : 'border-[#FF4D4F]/30 bg-[#FF4D4F]/[0.04]'
                      }`}
                    >
                      <div className="flex flex-wrap items-center gap-x-2 gap-y-1">
                        <span className="text-2xs font-medium text-muted">{row.label}</span>
                        <span className="ml-auto inline-flex items-center gap-1">
                          {fixed ? (
                            <span className="inline-flex items-center gap-1 rounded-full bg-pass/15 px-2 py-0.5 text-2xs font-medium text-[#047857]">
                              <Check className="h-3 w-3" strokeWidth={2.25} aria-hidden />
                              已修好
                            </span>
                          ) : (
                            <span className="tabular inline-flex h-5 min-w-[20px] items-center justify-center rounded-full bg-[#FF4D4F] px-1 font-mono text-2xs font-medium text-white">
                              {index + 1}
                            </span>
                          )}
                        </span>
                      </div>
                      <p className="mt-1 break-all font-mono text-xs text-ink">
                        {fixed ? row.after : row.before}
                      </p>
                      {!fixed && (
                        <p className="mt-1 text-2xs text-[#C62828]">{row.issue}</p>
                      )}
                    </li>
                  ))}
                </ul>

                <p className="mt-4 flex items-center gap-1.5 text-2xs text-muted">
                  <Wrench className="h-3.5 w-3.5 text-accent" strokeWidth={1.75} aria-hidden />
                  {fixed
                    ? '只改写填错的那几格，字体、边框、页眉页脚一律不动。'
                    : '点右上角「修复后」，看同一份表怎么变成 100 分。'}
                </p>
              </div>
            </div>
          </div>
        </div>
      </section>

      {/* ---------------- 第 2 屏：三端角色直达卡片 ---------------- */}
      <section aria-label="三端角色" className="py-10 sm:py-14">
        <div className="flex flex-wrap items-end justify-between gap-3">
          <div>
            <h2 className="text-xl font-semibold tracking-tight text-ink sm:text-2xl">
              三端各干各的活，一条链路打通
            </h2>
            <p className="mt-2 max-w-2xl text-sm leading-relaxed text-muted">
              学生自查 → 班委批审 → 学工部定标准发全院，三方用的是同一把尺子。
            </p>
          </div>
        </div>

        <div className="mt-7 grid gap-4 lg:grid-cols-3">
          <button
            type="button"
            onClick={onEnterStudent}
            className="card-surface group flex flex-col gap-3 p-5 text-left transition-transform duration-150 hover:-translate-y-0.5 hover:border-[#2563EB]/40"
          >
            <span className="h-1.5 w-12 rounded-full bg-[#2563EB]" aria-hidden />
            <span className="flex items-center gap-2">
              <FileCheck2 className="h-5 w-5 text-[#2563EB]" strokeWidth={1.75} aria-hidden />
              <span className="text-base font-semibold text-ink">学生自查</span>
              <span className="ml-auto rounded-full border border-[#2563EB]/20 bg-[#2563EB]/10 px-2 py-0.5 text-2xs font-medium text-[#1D4ED8]">
                学生端
              </span>
            </span>
            <span className="text-sm leading-relaxed text-muted">
              交表前 3 秒体检，红字标出哪错了，点一下自动修好下载
            </span>
            <span className="mt-auto inline-flex items-center gap-1 text-xs font-semibold text-[#2563EB]">
              进入学生自查
              <ArrowRight
                className="h-3.5 w-3.5 transition-transform duration-150 group-hover:translate-x-0.5"
                strokeWidth={2}
                aria-hidden
              />
            </span>
          </button>

          <button
            type="button"
            onClick={onEnterMonitor}
            className="card-surface group flex flex-col gap-3 p-5 text-left transition-transform duration-150 hover:-translate-y-0.5 hover:border-[#4F46E5]/40"
          >
            <span className="h-1.5 w-12 rounded-full bg-[#4F46E5]" aria-hidden />
            <span className="flex items-center gap-2">
              <Users className="h-5 w-5 text-[#4F46E5]" strokeWidth={1.75} aria-hidden />
              <span className="text-base font-semibold text-ink">班委批审</span>
              <span className="ml-auto rounded-full border border-[#4F46E5]/20 bg-[#4F46E5]/10 px-2 py-0.5 text-2xs font-medium text-[#4338CA]">
                班委端
              </span>
            </span>
            <span className="text-sm leading-relaxed text-muted">
              拖进全班压缩包，秒揪假 .docx 与错学号，一键复制群催改清单
            </span>
            <span className="mt-auto inline-flex items-center gap-1 text-xs font-semibold text-[#4F46E5]">
              进入班委批审
              <ArrowRight
                className="h-3.5 w-3.5 transition-transform duration-150 group-hover:translate-x-0.5"
                strokeWidth={2}
                aria-hidden
              />
            </span>
          </button>

          <button
            type="button"
            onClick={onEnterAffairs}
            className="card-surface group flex flex-col gap-3 p-5 text-left transition-transform duration-150 hover:-translate-y-0.5 hover:border-[#EA580C]/40"
          >
            <span className="h-1.5 w-12 rounded-full bg-[#EA580C]" aria-hidden />
            <span className="flex items-center gap-2">
              <ClipboardCheck className="h-5 w-5 text-[#EA580C]" strokeWidth={1.75} aria-hidden />
              <span className="text-base font-semibold text-ink">学工部 / 辅导员</span>
              <span className="ml-auto rounded-full border border-[#EA580C]/20 bg-[#EA580C]/10 px-2 py-0.5 text-2xs font-medium text-[#C2410C]">
                学工部端
              </span>
            </span>
            <span className="text-sm leading-relaxed text-muted">
              粘贴群通知秒变学院标准，发个专属链接让全院统一尺子，顺手导出审核台账
            </span>
            <span className="mt-auto inline-flex items-center gap-1 text-xs font-semibold text-[#EA580C]">
              进入学工部工作台
              <ArrowRight
                className="h-3.5 w-3.5 transition-transform duration-150 group-hover:translate-x-0.5"
                strokeWidth={2}
                aria-hidden
              />
            </span>
          </button>
        </div>
      </section>

      {/* ---------------- 第 3 屏：大一到大四 9 大表格矩阵 ---------------- */}
      <section aria-label="大一到大四表格矩阵" className="py-10 sm:py-14">
        <div className="flex flex-wrap items-end justify-between gap-3">
          <div>
            <h2 className="text-xl font-semibold tracking-tight text-ink sm:text-2xl">
              大一到大四 · 9 张最常翻车的表
            </h2>
            <p className="mt-2 max-w-2xl text-sm leading-relaxed text-muted">
              点哪张就自动切换到对应的检查标准，直接进入体检，不用再找下拉菜单。
            </p>
          </div>
          <div className="flex flex-wrap items-center gap-2">
            <span className="inline-flex items-center gap-1.5 rounded-full border border-line bg-surface px-3 py-1 text-2xs text-muted">
              <Grid3x3 className="h-3.5 w-3.5 text-accent" strokeWidth={1.75} aria-hidden />
              9 套规则预设 · 实时切换
            </span>
            <button
              type="button"
              onClick={onOpenTemplateHub}
              className="inline-flex items-center gap-1.5 rounded-full border border-accent bg-accent px-3 py-1.5 text-2xs font-semibold text-white shadow-panel transition-colors duration-150 hover:bg-accent/90"
            >
              <FileText className="h-3.5 w-3.5" strokeWidth={1.75} aria-hidden />
              标准空表与避坑指南
            </button>
          </div>
        </div>

        <div className="mt-4 flex flex-wrap items-center gap-1.5">
          <button
            type="button"
            aria-pressed={group === 'all'}
            onClick={() => setGroup('all')}
            className={`rounded-full border px-2.5 py-1 text-2xs font-medium transition-colors duration-150 ${
              group === 'all'
                ? 'border-accent/50 bg-accent/[0.08] text-accent'
                : 'border-line bg-surface text-muted hover:text-ink'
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
              className={`rounded-full border px-2.5 py-1 text-2xs font-medium transition-colors duration-150 ${
                group === item.id
                  ? 'border-accent/50 bg-accent/[0.08] text-accent'
                  : 'border-line bg-surface text-muted hover:text-ink'
              }`}
            >
              {item.label}
            </button>
          ))}
        </div>

        <ul className="mt-7 grid gap-4 sm:grid-cols-2 lg:grid-cols-3">
          {matrix.map((entry) => {
            const tone = TONE[entry.tone];
            return (
              <li key={entry.presetId}>
                <button
                  type="button"
                  onClick={() => onPickPreset(entry.presetId)}
                  className={`card-surface flex h-full w-full flex-col gap-3 p-5 text-left transition-transform duration-150 hover:-translate-y-0.5 ${tone.ring}`}
                >
                  <span className="flex items-center gap-2">
                    <span className={`h-1.5 w-8 rounded-full ${tone.bar}`} aria-hidden />
                    <span className={`rounded-full border px-2 py-0.5 text-2xs font-medium ${tone.chip}`}>
                      {entry.grade}
                    </span>
                  </span>
                  <span className="text-base font-semibold text-ink">{entry.title}</span>
                  <span className="text-sm leading-relaxed text-muted">{entry.tagline}</span>
                  <span
                    className={`mt-auto rounded-xl px-3 py-2 text-2xs leading-relaxed ${tone.soft} ${tone.text}`}
                  >
                    最易踩坑：{entry.pitfall}
                  </span>
                </button>
              </li>
            );
          })}
        </ul>
      </section>

      <footer className="border-t border-line pt-6 text-2xs leading-relaxed text-muted">
        UniForm · 格度 — 全部解析、校验与修复都在你自己的浏览器内存里完成，文档不会上传到任何服务器。
      </footer>
    </div>
  );
}
