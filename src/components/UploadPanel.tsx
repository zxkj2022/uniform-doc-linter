import { useEffect, useMemo, useRef, useState } from 'react';
import { ChevronDown, FileText, FolderArchive, Loader2, Upload } from 'lucide-react';
import { SCENARIO_MATRIX } from '../rules/presets';
import { SCENE_MODE_AUTO, type WorkbenchMode } from './TopBar';
import { realDemos, type RealDemo } from '../core/realDemos';
import { Button, LibrarySummary, LocalOnlyNote } from './ui';

import { TemplateCalibration, type CalibrationProps } from './TemplateCalibration';
import { ProfileActions } from './StudentProfile';
import type { DateTargetFormat } from '../types';

interface UploadPanelProps {
  calibration: CalibrationProps;
  mode: WorkbenchMode;
  busy: boolean;
  error: string | null;
  activePresetId: string | null;
  dateFormat: DateTargetFormat;
  /** 场景模式：'auto'（自动识别）或具体预设 ID。 */
  sceneMode: string;
  onSceneModeChange: (mode: string) => void;
  onFiles: (files: File[]) => void;
  onLoadDemo: () => void;
  onLoadSample: (index: number) => void;
  onLoadPractice?: (demo: RealDemo) => void;
  /** 载入 v1.4 隐形雷区样表。 */
  onLoadV14Sample: (index: number) => void;
  /** 载入 v1.5.1 综合深度雷区 / 盲审泄密样表。 */
  onLoadV151Sample: (index: number) => void;
  onPickPreset: (presetId: string) => void;
  /** 打开「标准空表与避坑指南」。 */
  onOpenTemplateHub: () => void;
}

interface DemoSampleEntry {
  key: string;
  title: string;
  subtitle?: string;
  issueCount: number;
  fileName: string;
  load: () => void;
}

/** 右栏默认前置的 4 份最具代表性样表（其余收入「展开全部」折叠区）。 */
const FEATURED_SAMPLE_META: { key: string; title: string; subtitle: string }[] = [
  { key: 'naming-ethnic', title: '典型翻车', subtitle: '命名 / 民族 / 面貌 / 出生年月' },
  { key: 'v14-hidden-traps', title: '隐形雷区', subtitle: '占位废话 / 证件照 / 勾选框' },
  { key: 'v151-deep-traps', title: '净表综合', subtitle: '修订批注清理' },
  { key: 'v151-blind-leak', title: '盲审脱敏', subtitle: '论文盲审脱敏' },
];

function SampleCard({ sample, busy, onLoadDemo }: {
  sample: DemoSampleEntry;
  busy: boolean;
  onLoadDemo?: () => void;
}) {
  const compliant = sample.issueCount === 0;
  const demoLabel = onLoadDemo ? '载入 60→100 演示样表' : undefined;
  return (
    <li>
      <button
        type="button"
        onClick={onLoadDemo ?? sample.load}
        aria-label={demoLabel}
        aria-describedby={onLoadDemo ? 'demo-sample-details' : undefined}
        disabled={busy}
        className={`flex w-full items-start rounded-lg border border-line bg-surface px-3.5 py-3 text-left transition-transform duration-150 hover:border-muted/40 hover:bg-canvas active:scale-[0.98] disabled:cursor-not-allowed disabled:opacity-60 disabled:active:scale-100 ${
          demoLabel ? 'flex-wrap gap-x-3 gap-y-2' : 'gap-3'
        }`}
      >
        <FileText
          className={`mt-0.5 h-4 w-4 shrink-0 ${compliant ? 'text-pass' : 'text-warning'}`}
          strokeWidth={1.5}
          aria-hidden
        />
        <span
          id={onLoadDemo ? 'demo-sample-details' : undefined}
          className={demoLabel ? 'min-w-0 grow basis-44' : 'min-w-0 flex-1'}
        >
          <span className="flex flex-wrap items-center gap-2">
            <span className="text-sm font-medium text-ink">{sample.title}</span>
            <span
              className={`tabular-nums rounded-md border px-2 py-0.5 text-2xs ${
                compliant
                  ? 'border-pass/30 bg-pass/5 text-pass'
                  : 'border-warning/30 bg-warning/5 text-warning'
              }`}
            >
              {compliant ? '合规' : `${sample.issueCount} 类问题`}
            </span>
          </span>
          {sample.subtitle && (
            <span className="mt-0.5 block text-2xs text-muted">{sample.subtitle}</span>
          )}
          <span className="mt-1 block truncate font-mono text-2xs text-muted">
            {sample.fileName}
          </span>
        </span>
        {demoLabel && (
          <span className="ml-auto self-center rounded-md border border-accent/20 px-2 py-1.5 text-xs font-medium text-accent">
            {demoLabel}
          </span>
        )}
      </button>
    </li>
  );
}

export function UploadPanel({
  mode,
  busy,
  error,
  activePresetId,
  dateFormat,
  sceneMode,
  onSceneModeChange,
  onFiles,
  onLoadDemo,
  onLoadSample,
  onLoadPractice,
  onLoadV14Sample,
  onLoadV151Sample,
  onPickPreset,
  onOpenTemplateHub,
  calibration,
}: UploadPanelProps) {
  const inputRef = useRef<HTMLInputElement>(null);
  const [dragging, setDragging] = useState(false);
  const [scenarioListOpen, setScenarioListOpen] = useState(false);
  const [samplesExpanded, setSamplesExpanded] = useState(false);
  const [practiceOpen, setPracticeOpen] = useState(false);
  const isBatch = mode === 'batch';
  /**
   * 演示样表目录按需动态加载：演示工厂（OOXML 生成器）体积较大，
   * 绝不能为了渲染一个列表把它拖进首屏主包。
   */
  const [catalog, setCatalog] = useState<{
    samples: { id: string; label: string; fileName: string; issues: string[] }[];
    v14: { id: string; label: string; fileName: string; issues: string[] }[];
    v151: { id: string; label: string; fileName: string; issues: string[] }[];
  } | null>(null);

  useEffect(() => {
    if (isBatch) return;
    let cancelled = false;
    void import('../core/demoGenerator').then((module) => {
      if (cancelled) return;
      setCatalog({
        samples: module.DEMO_SAMPLES.map((sample) => ({
          id: sample.id,
          label: sample.label,
          fileName: sample.fileName,
          issues: [...sample.issues],
        })),
        v14: module.V14_DEMO_SAMPLES.map((sample) => ({
          id: sample.id,
          label: sample.label,
          fileName: sample.fileName,
          issues: [...sample.issues],
        })),
        v151: module.V151_DEMO_SAMPLES.map((sample) => ({
          id: sample.id,
          label: sample.label,
          fileName: sample.fileName,
          issues: [...sample.issues],
        })),
      });
    });
    return () => {
      cancelled = true;
    };
  }, [isBatch]);

  /** 统一演示样表目录：三组按需加载的样表合并成一份，供「前置 4 份 + 展开全部」渲染。 */
  const allSamples = useMemo<DemoSampleEntry[]>(() => {
    if (!catalog) return [];
    const list: DemoSampleEntry[] = [];
    catalog.samples.forEach((sample, index) => {
      list.push({
        key: sample.id,
        title: sample.label,
        issueCount: sample.issues.length,
        fileName: sample.fileName,
        load: () => onLoadSample(index),
      });
    });
    catalog.v14.forEach((sample, index) => {
      list.push({
        key: sample.id,
        title: sample.label,
        issueCount: sample.issues.length,
        fileName: sample.fileName,
        load: () => onLoadV14Sample(index),
      });
    });
    catalog.v151.forEach((sample, index) => {
      list.push({
        key: sample.id,
        title: sample.label,
        issueCount: sample.issues.length,
        fileName: sample.fileName,
        load: () => onLoadV151Sample(index),
      });
    });
    return list;
  }, [catalog, onLoadSample, onLoadV14Sample, onLoadV151Sample]);

  const featuredSamples = useMemo<DemoSampleEntry[]>(() => {
    const byKey = new Map(allSamples.map((sample) => [sample.key, sample]));
    const result: DemoSampleEntry[] = [];
    for (const meta of FEATURED_SAMPLE_META) {
      const base = byKey.get(meta.key);
      if (base) result.push({ ...base, title: meta.title, subtitle: meta.subtitle });
    }
    return result;
  }, [allSamples]);

  const restSamples = useMemo(() => {
    const featuredKeys = new Set(FEATURED_SAMPLE_META.map((meta) => meta.key));
    return allSamples.filter((sample) => !featuredKeys.has(sample.key));
  }, [allSamples]);

  const autoDetect = sceneMode === SCENE_MODE_AUTO;
  const scenario = SCENARIO_MATRIX.find((entry) => entry.presetId === sceneMode);
  const lockedStandard = scenario
    ? `${scenario.title}${activePresetId === null ? '（自定义标准）' : ''}`
    : '自定义标准';
  const scenarioPickLabel = autoDetect ? '自动识别（默认）' : `已锁定 · ${lockedStandard}`;
  const steps = [
    { n: '1', title: '选择或拖入文件', hint: '支持 .docx 申请表和 .pdf 终稿' },
    {
      n: '2',
      title: autoDetect ? '自动识别表格类型' : '检查标准已锁定',
      hint: autoDetect ? '默认根据标题和表头匹配，也可手动指定' : lockedStandard,
    },
    { n: '3', title: '核对检查结果', hint: 'Word 可修复并下载，PDF 仅做只读复核' },
  ];

  // `.doc` is accepted on purpose so the magic-byte guard can explain it
  // instead of the browser silently filtering the file out.
  // `.pdf` 终稿同样接纳：走只读复核，不做无损写回。
  const accept = isBatch ? '.docx,.doc,.pdf,.zip' : '.docx,.doc,.pdf';

  return (
    <div className="mx-auto w-full max-w-[1120px] px-4 py-8 sm:px-6 sm:py-10">
      {!isBatch && (
        <ol
          aria-label="三步完成自查"
          className="grid gap-2 sm:grid-cols-3"
        >
          {steps.map((step) => (
            <li
              key={step.n}
              className="card-surface flex items-start gap-3 px-4 py-3"
            >
              <span className="tabular mt-0.5 inline-flex h-6 w-6 shrink-0 items-center justify-center rounded-md border border-line bg-canvas font-mono text-xs font-semibold text-muted">
                {step.n}
              </span>
              <span className="min-w-0">
                <span className="block text-sm font-semibold text-ink">{step.title}</span>
                <span className="mt-0.5 block text-2xs leading-relaxed text-muted">
                  {step.hint}
                </span>
              </span>
            </li>
          ))}
        </ol>
      )}

      <div className={isBatch ? 'mx-auto max-w-3xl sm:mt-8' : 'mt-6 grid gap-6 lg:grid-cols-12'}>
        <section className="lg:col-span-7">
          <span
            className="mb-3 block h-1.5 w-10 rounded bg-signal-ink"
            aria-hidden
          />
          <h1 className="text-xl font-semibold tracking-tight text-ink sm:text-2xl">
            {isBatch ? '把全班材料拖进来，秒出催改清单' : '提交前，先检查你的表格'}
          </h1>
          <p className="mt-2 max-w-xl text-sm leading-relaxed text-muted">
            {isBatch
              ? '支持多份 .docx / .doc 或整个 .zip 压缩包；假 .docx 与错学号会被立刻揪出来。'
              : '检查文件命名、必填项和日期格式，定位需要修改的位置。'}
          </p>

          <div
            role="group"
            aria-label={isBatch ? '批量上传区' : '单表上传区'}
            onDragOver={(event) => {
              event.preventDefault();
              if (!busy) setDragging(true);
            }}
            onDragLeave={() => setDragging(false)}
            onDrop={(event) => {
              event.preventDefault();
              setDragging(false);
              if (busy) return;
              const files = Array.from(event.dataTransfer.files);
              if (files.length > 0) onFiles(files);
            }}
            className={`engineering-grid mt-5 rounded-lg border border-dashed transition-transform duration-150 ${
              dragging
                ? 'scale-[1.01] border-signal-ink bg-signal-soft'
                : 'border-muted/30 bg-surface hover:border-signal-ink/60'
            }`}
          >
            <div className="flex flex-col items-center gap-3 px-4 py-8 text-center sm:py-10">
                <Button
                  variant="primary"
                  className="min-h-11 max-sm:w-full max-sm:!rounded-xl"
                  onClick={() => inputRef.current?.click()}
                  disabled={busy}
                  icon={busy ? (
                    <Loader2 className="h-4 w-4 animate-spin" aria-hidden />
                  ) : (
                    <Upload className="h-4 w-4" aria-hidden />
                  )}
                >
                  {isBatch ? '选择多份材料 / .zip 压缩包' : '选择 .docx / .pdf 文件'}
                </Button>
                <p className="text-sm font-medium text-ink">或将文件拖到这里</p>
                <p className="text-xs leading-relaxed text-muted">{isBatch ? '旧版 .doc 将列入退回清单，.pdf 终稿仅做只读复核。' : '旧版 .doc 文件也可拖入，按提示转换为 .docx。'}</p>
                <LocalOnlyNote />
            </div>
            <input
              ref={inputRef}
              type="file"
              aria-label={isBatch ? '选择批审材料' : '选择自查文件'}
              accept={accept}
              multiple={isBatch}
              className="hidden"
              onChange={(event) => {
                const files = Array.from(event.target.files ?? []);
                if (files.length > 0) onFiles(files);
                event.target.value = '';
              }}
            />
          </div>

          {isBatch && (
            <div className="mt-4 grid items-center gap-3 sm:flex sm:justify-between max-sm:[&>div>button]:w-full">
              <button type="button" onClick={onLoadDemo} disabled={busy}
                className="inline-flex min-h-11 items-center justify-center gap-2 rounded-xl border border-line px-3 text-xs font-medium text-slate-700 hover:bg-surface disabled:opacity-60 max-sm:w-full">
                <FolderArchive className="h-4 w-4 shrink-0" aria-hidden />
                载入模拟全班样表包（7 份材料含花名册）
              </button>
              <TemplateCalibration {...calibration} alignEnd />
            </div>
          )}

          {error && (
            <p
              role="alert"
              className="mt-4 rounded-lg border border-error/30 bg-error/5 px-3 py-2 text-sm text-error"
            >
              {error}
            </p>
          )}

          {!isBatch && (
            <div className="mt-4">
              <button
                type="button"
                onClick={() => setScenarioListOpen((open) => !open)}
                aria-expanded={scenarioListOpen}
                aria-controls="scenario-pick-list"
                className="flex w-full items-center gap-2 rounded-md border border-line bg-surface px-3.5 py-2.5 text-left transition-transform duration-150 hover:border-muted/40 active:scale-[0.98]"
              >
                <span className="min-w-0 flex-1 text-xs leading-relaxed text-ink">
                  <span className="font-semibold">当前标准：</span>
                  {scenarioPickLabel}
                </span>
                <span className="shrink-0 text-xs text-muted">
                  {scenarioListOpen ? '收起' : autoDetect ? '手动指定' : '切换标准'}
                </span>
                <ChevronDown
                  className={`h-4 w-4 shrink-0 text-muted transition-transform duration-150 ${
                    scenarioListOpen ? 'rotate-180' : ''
                  }`}
                  strokeWidth={1.75}
                  aria-hidden
                />
              </button>
              {scenarioListOpen && (
                <ul
                  id="scenario-pick-list"
                  className="mt-2 divide-y divide-line overflow-hidden rounded-lg border border-line bg-surface p-1"
                >
                  <li>
                    <button
                      type="button"
                      onClick={() => onSceneModeChange(SCENE_MODE_AUTO)}
                      aria-pressed={autoDetect}
                      className={`flex w-full items-start gap-3 rounded-md px-3.5 py-3 text-left transition-transform duration-150 active:scale-[0.98] ${
                        autoDetect ? 'bg-signal-soft' : 'hover:bg-canvas'
                      }`}
                    >
                      <span
                        className={`mt-1 h-1.5 w-1.5 shrink-0 rounded-full ${
                          autoDetect ? 'bg-signal-ink' : 'bg-muted/30'
                        }`}
                        aria-hidden
                      />
                      <span className="min-w-0">
                        <span className="inline-flex rounded-md border border-signal/20 bg-signal-soft px-2 py-0.5 text-xs font-semibold text-signal-ink">
                          自动识别（推荐）
                        </span>
                        <span className="mt-0.5 block text-2xs leading-relaxed text-muted">
                          按标题与表头匹配 {SCENARIO_MATRIX.length} 类常见表格，未匹配时使用通用公文基础校验
                        </span>
                      </span>
                    </button>
                  </li>
                  {SCENARIO_MATRIX.map((entry) => {
                    const active = entry.presetId === sceneMode;
                    return (
                      <li key={entry.presetId}>
                        <button
                          type="button"
                          onClick={() => onPickPreset(entry.presetId)}
                          aria-pressed={active}
                          className={`flex w-full items-start gap-3 rounded-md px-3.5 py-3 text-left transition-transform duration-150 active:scale-[0.98] ${
                            active ? 'bg-signal-soft' : 'hover:bg-canvas'
                          }`}
                        >
                          <span
                            className={`mt-1 h-1.5 w-1.5 shrink-0 rounded-full ${
                              active ? 'bg-signal-ink' : 'bg-muted/30'
                            }`}
                            aria-hidden
                          />
                          <span className="min-w-0 flex-1">
                            <span className="flex items-center gap-2">
                              <span className="text-xs font-semibold text-ink">{entry.title}</span>
                              <span className="ml-auto shrink-0 text-2xs text-subtle">
                                {entry.grade}
                              </span>
                            </span>
                            <span className="mt-0.5 block text-2xs leading-relaxed text-muted">
                              最易踩坑：{entry.pitfall}
                            </span>
                          </span>
                        </button>
                      </li>
                    );
                  })}
                </ul>
              )}

              <button
                type="button"
                onClick={onOpenTemplateHub}
                className="mt-4 flex w-full items-center gap-3 rounded-lg border border-line bg-surface px-4 py-3.5 text-left transition-transform duration-150 hover:border-signal-ink/40 hover:bg-signal-soft active:scale-[0.98]"
              >
                <FileText className="h-5 w-5 shrink-0 text-signal-ink" strokeWidth={1.75} aria-hidden />
                <span className="min-w-0">
                  <span className="block text-sm font-semibold text-ink">
                    标准空表与避坑指南
                  </span>
                  <span className="mt-0.5 block text-2xs leading-relaxed text-muted">
                    <LibrarySummary />
                  </span>
                </span>
                <span className="ml-auto shrink-0 rounded-md border border-line bg-canvas px-3 py-1 text-2xs font-semibold text-muted">
                  打开
                </span>
              </button>

              <div
                role="group"
                aria-label="自查辅助工具"
                className="mt-4 grid grid-cols-2 items-start gap-2 border-t border-line pt-4 sm:gap-3 [&>div>button]:w-full"
              >
                <TemplateCalibration {...calibration} />
                <ProfileActions dateFormat={dateFormat} />
              </div>
            </div>
          )}
        </section>

        {!isBatch && <aside className="lg:col-span-5">
          <h2 className="text-sm font-semibold text-ink">
            没有现成文件？用内置演示样表试试
          </h2>

          {allSamples.length === 0 ? (
            <p className="mt-3 text-2xs text-muted">正在准备演示样表…</p>
          ) : (
            <>
              <ul aria-label="推荐演示样表" className="mt-3 space-y-2">
                {featuredSamples.map((sample) => (
                  <SampleCard
                    key={sample.key}
                    sample={sample}
                    busy={busy}
                    onLoadDemo={sample.key === 'naming-ethnic' ? onLoadDemo : undefined}
                  />
                ))}
              </ul>

              <button
                type="button"
                onClick={() => setSamplesExpanded((open) => !open)}
                aria-expanded={samplesExpanded}
                aria-controls="more-samples-list"
                className="mt-3 flex w-full items-center gap-2 rounded-md border border-line bg-surface px-3.5 py-2.5 text-left transition-transform duration-150 hover:border-muted/40 active:scale-[0.98]"
              >
                <span className="text-xs font-medium text-ink">
                  {samplesExpanded ? '收起其余样表' : `展开全部 ${allSamples.length} 份样表`}
                </span>
                <ChevronDown
                  className={`ml-auto h-4 w-4 shrink-0 text-muted transition-transform duration-150 ${
                    samplesExpanded ? 'rotate-180' : ''
                  }`}
                  strokeWidth={1.75}
                  aria-hidden
                />
              </button>

              {samplesExpanded && (
                <ul id="more-samples-list" className="mt-2 space-y-2">
                  {restSamples.map((sample) => (
                    <SampleCard key={sample.key} sample={sample} busy={busy} />
                  ))}
                </ul>
              )}
            </>
          )}

          {onLoadPractice && (
            <div className="mt-2 rounded-md border border-line bg-surface">
              <button
                type="button"
                aria-expanded={practiceOpen}
                aria-controls="practice-list"
                onClick={() => setPracticeOpen(!practiceOpen)}
                className="flex w-full items-center gap-2 rounded-md px-3.5 py-2.5 text-left text-xs font-medium text-ink hover:bg-canvas"
              >
                真实制式实战样表
                <span className="font-mono text-2xs tabular-nums text-muted">{realDemos.length} 份</span>
                <ChevronDown className={`ml-auto h-4 w-4 text-muted ${practiceOpen ? 'rotate-180' : ''}`} strokeWidth={1.75} aria-hidden />
              </button>
              <ul id="practice-list" hidden={!practiceOpen}>
                {realDemos.map((demo) => (
                  <li key={demo.id} className="border-t border-line">
                    <button
                      type="button"
                      disabled={busy}
                      onClick={() => onLoadPractice(demo)}
                      className="flex w-full flex-wrap items-center justify-between gap-2 px-3.5 py-3 text-left text-xs font-medium text-ink hover:bg-canvas disabled:opacity-60"
                    >
                      {demo.title}
                      <span className="rounded-md border border-line bg-canvas px-2 py-0.5 text-2xs text-muted">{demo.source}</span>
                    </button>
                  </li>
                ))}
              </ul>
            </div>
          )}
          <p className="mt-3 text-2xs leading-relaxed text-muted">
            内置样表由浏览器本地生成。{onLoadPractice && '实战样表沿用高校或省级原表，学生与导师信息均为虚构。'}
          </p>
        </aside>}
      </div>
    </div>
  );
}
