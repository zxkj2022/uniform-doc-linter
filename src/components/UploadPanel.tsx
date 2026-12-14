import { useEffect, useMemo, useRef, useState } from 'react';
import { ChevronDown, FileCheck2, FileText, FolderArchive, Loader2, ScanSearch, Upload } from 'lucide-react';
import { batchDemoButtonLabel } from '../core/demoCatalog';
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
  onLoadClassDemo?: () => void;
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

const STEPS = [
  { n: '1', title: '选你要交的表', hint: '点下方卡片，自动切到对应检查标准' },
  { n: '2', title: '拖进 Word 文件', hint: '支持 .docx，误传 .doc 会给出转换指引' },
  { n: '3', title: '点一下自动修好下载', hint: '改完直接下载就能交' },
];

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

function SampleCard({ sample, busy }: { sample: DemoSampleEntry; busy: boolean }) {
  const compliant = sample.issueCount === 0;
  return (
    <li>
      <button
        type="button"
        onClick={sample.load}
        disabled={busy}
        className="flex w-full items-start gap-3 rounded-lg border border-line bg-surface px-3.5 py-3 text-left transition-transform duration-150 hover:border-muted/40 hover:bg-canvas active:scale-[0.98] disabled:cursor-not-allowed disabled:opacity-60 disabled:active:scale-100"
      >
        <FileText
          className={`mt-0.5 h-4 w-4 shrink-0 ${compliant ? 'text-pass' : 'text-warning'}`}
          strokeWidth={1.5}
          aria-hidden
        />
        <span className="min-w-0 flex-1">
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
  onLoadClassDemo,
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
  }, []);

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

  const scenarioPickLabel =
    sceneMode === SCENE_MODE_AUTO
      ? `自动识别（覆盖 ${SCENARIO_MATRIX.length} 类高校高频表，点击手动指定）`
      : (SCENARIO_MATRIX.find((entry) => entry.presetId === activePresetId)?.title ?? '自定义标准');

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
          {STEPS.map((step) => (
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

      <div className="mt-6 grid gap-6 lg:grid-cols-12">
        <section className="lg:col-span-7">
          <span
            className="mb-3 block h-1.5 w-10 rounded bg-signal-ink"
            aria-hidden
          />
          <h1 className="text-xl font-semibold tracking-tight text-ink sm:text-2xl">
            {isBatch ? '把全班材料拖进来，秒出催改清单' : '把要交的 Word 表格拖进来体检'}
          </h1>
          <p className="mt-2 max-w-xl text-sm leading-relaxed text-muted">
            {isBatch
              ? '支持多份 .docx / .doc 或整个 .zip 压缩包；假 .docx 与错学号会被立刻揪出来。'
              : '拖入 .docx 或 .pdf，3 秒定位错格并支持一键无损修复。'}
          </p>

          <div
            onDragOver={(event) => {
              event.preventDefault();
              setDragging(true);
            }}
            onDragLeave={() => setDragging(false)}
            onDrop={(event) => {
              event.preventDefault();
              setDragging(false);
              const files = Array.from(event.dataTransfer.files);
              if (files.length > 0) onFiles(files);
            }}
            className={`engineering-grid mt-5 rounded-lg border border-dashed transition-transform duration-150 ${
              dragging
                ? 'scale-[1.01] border-signal-ink bg-signal-soft'
                : 'border-muted/30 bg-surface hover:border-signal-ink/60'
            }`}
          >
            <button
              type="button"
              onClick={() => inputRef.current?.click()}
              className="flex w-full flex-col items-center gap-2 rounded-md px-6 py-10 text-center"
            >
              {isBatch ? (
                <FolderArchive className="h-6 w-6 text-signal-ink" strokeWidth={1.5} aria-hidden />
              ) : (
                <Upload className="h-6 w-6 text-signal-ink" strokeWidth={1.5} aria-hidden />
              )}
              <span className="text-sm font-semibold text-ink">
                {isBatch
                  ? '拖入多份 .docx / .doc / .pdf，或包含材料的 .zip 压缩包'
                  : '拖入 .docx 申请表或 .pdf 终稿，或点击选择文件'}
              </span>
              <span className="text-2xs text-muted">
                {isBatch
                  ? '混入的旧版 .doc 会进入退回清单；.pdf 终稿只做只读复核'
                  : '文件只在你自己的浏览器里处理，不会上传'}
              </span>
            </button>
            <input
              ref={inputRef}
              type="file"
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

          {isBatch && onLoadClassDemo && (
            <button type="button" onClick={onLoadClassDemo} disabled={busy}
              className="mt-3 inline-flex max-w-full items-center gap-2 rounded-lg border border-line bg-surface px-3 py-2 text-left text-xs font-medium leading-5 text-accent hover:border-accent/40 hover:bg-canvas disabled:opacity-60">
              <FolderArchive className="h-4 w-4 shrink-0" aria-hidden />
              载入模拟全班样表包（含花名册与典型翻车表，零准备体验）
            </button>
          )}
          <div className="mt-3 flex flex-wrap items-center gap-2">
            <TemplateCalibration {...calibration} />
            {!isBatch && <ProfileActions dateFormat={dateFormat} />}
          </div>
          <LocalOnlyNote className="mt-2" />

          <div className="mt-4 flex flex-wrap items-center gap-3">
            <Button
              variant="primary"
              onClick={onLoadDemo}
              disabled={busy}
              icon={
                busy ? (
                  <Loader2 className="h-4 w-4 animate-spin" strokeWidth={1.5} aria-hidden />
                ) : isBatch ? (
                  <ScanSearch className="h-4 w-4" strokeWidth={1.5} aria-hidden />
                ) : (
                  <FileCheck2 className="h-4 w-4" strokeWidth={1.5} aria-hidden />
                )
              }
            >
              {isBatch ? batchDemoButtonLabel() : '一键载入典型翻车样表'}
            </Button>
            <span className="text-2xs text-muted">
              {isBatch ? '不用准备文件，直接体验催改清单与 ZIP 导出' : '不用准备文件，直接体验定位、修复与下载'}
            </span>
          </div>

          {error && (
            <p
              role="alert"
              className="mt-4 rounded-lg border border-error/30 bg-error/5 px-3 py-2 text-sm text-error"
            >
              {error}
            </p>
          )}

          {/* 空状态醒目入口：手里没带文件也能即刻受益 */}
          {!isBatch && (
            <button
              type="button"
              onClick={onOpenTemplateHub}
              className="mt-5 flex w-full items-center gap-3 rounded-lg border border-line bg-surface px-4 py-3.5 text-left transition-transform duration-150 hover:border-signal-ink/40 hover:bg-signal-soft active:scale-[0.98]"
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
          )}

          {!isBatch && (
            <div className="mt-7">
              <h2 className="text-sm font-semibold text-ink">选你要交的表</h2>
              <button
                type="button"
                onClick={() => setScenarioListOpen((open) => !open)}
                aria-expanded={scenarioListOpen}
                aria-controls="scenario-pick-list"
                className="mt-2 flex w-full items-center gap-2 rounded-md border border-line bg-surface px-3.5 py-2.5 text-left transition-transform duration-150 hover:border-muted/40 active:scale-[0.98]"
              >
                <span className="min-w-0 flex-1">
                  <span className="text-xs font-semibold text-ink">当前标准：</span>
                  <span className="text-xs text-muted">{scenarioPickLabel}</span>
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
                      aria-pressed={sceneMode === SCENE_MODE_AUTO}
                      className={`flex w-full items-start gap-3 rounded-md px-3.5 py-3 text-left transition-transform duration-150 active:scale-[0.98] ${
                        sceneMode === SCENE_MODE_AUTO
                          ? 'bg-signal-soft'
                          : 'hover:bg-canvas'
                      }`}
                    >
                      <span
                        className={`mt-1 h-1.5 w-1.5 shrink-0 rounded-full ${
                          sceneMode === SCENE_MODE_AUTO ? 'bg-signal-ink' : 'bg-muted/30'
                        }`}
                        aria-hidden
                      />
                      <span className="min-w-0">
                        <span className="inline-flex rounded-md border border-signal/20 bg-signal-soft px-2 py-0.5 text-xs font-semibold text-signal-ink">
                          自动识别（推荐）
                        </span>
                        <span className="mt-0.5 block text-2xs leading-relaxed text-muted">
                          拖入表格后按标题与表头特征自动判定；冷门表回退通用公文基础校验
                        </span>
                      </span>
                    </button>
                  </li>
                  {SCENARIO_MATRIX.map((entry) => {
                    const active =
                      sceneMode !== SCENE_MODE_AUTO && entry.presetId === activePresetId;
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
            </div>
          )}
        </section>

        <aside className="lg:col-span-5">
          <h2 className="text-sm font-semibold text-ink">
            没有现成文件？用内置演示样表试试
          </h2>

          {allSamples.length === 0 ? (
            <p className="mt-3 text-2xs text-muted">正在准备演示样表…</p>
          ) : (
            <>
              <ul className="mt-3 space-y-2">
                {featuredSamples.map((sample) => (
                  <SampleCard key={sample.key} sample={sample} busy={busy} />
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
        </aside>
      </div>
    </div>
  );
}
