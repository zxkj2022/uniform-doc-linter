import { useEffect, useRef, useState } from 'react';
import { FileCheck2, FileText, FolderArchive, Loader2, ScanSearch, Upload } from 'lucide-react';
import { batchDemoButtonLabel } from '../core/demoCatalog';
import { SCENARIO_MATRIX } from '../rules/presets';
import { SCENE_MODE_AUTO, type WorkbenchMode } from './TopBar';
import { Button, LocalOnlyNote } from './ui';

interface UploadPanelProps {
  mode: WorkbenchMode;
  busy: boolean;
  error: string | null;
  activePresetId: string | null;
  /** 场景模式：'auto'（自动识别）或具体预设 ID。 */
  sceneMode: string;
  onSceneModeChange: (mode: string) => void;
  onFiles: (files: File[]) => void;
  onLoadDemo: () => void;
  onLoadSample: (index: number) => void;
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

export function UploadPanel({
  mode,
  busy,
  error,
  activePresetId,
  sceneMode,
  onSceneModeChange,
  onFiles,
  onLoadDemo,
  onLoadSample,
  onLoadV14Sample,
  onLoadV151Sample,
  onPickPreset,
  onOpenTemplateHub,
}: UploadPanelProps) {
  const inputRef = useRef<HTMLInputElement>(null);
  const [dragging, setDragging] = useState(false);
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
              <span className="tabular mt-0.5 inline-flex h-6 w-6 shrink-0 items-center justify-center rounded-full bg-accent font-mono text-xs font-semibold text-white">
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
            className={`mb-3 block h-1.5 w-10 rounded-full ${isBatch ? 'bg-accent' : 'bg-accent'}`}
            aria-hidden
          />
          <h1 className="text-xl font-semibold tracking-tight text-ink sm:text-2xl">
            {isBatch ? '把全班材料拖进来，秒出催改清单' : '把要交的 Word 表格拖进来体检'}
          </h1>
          <p className="mt-2 max-w-xl text-sm leading-relaxed text-muted">
            {isBatch
              ? '支持多份 .docx / .doc 或整个 .zip 压缩包；假 .docx 与错学号会被立刻揪出来。'
              : '哪一格写错了、为什么错、怎么改，全部用大白话标出来；点一下自动修好，下载就能交。'}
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
            className={`mt-5 rounded-lg border border-dashed transition-transform transition-colors duration-150 ${
              dragging
                ? 'scale-[1.01] border-accent bg-accent/[0.05]'
                : 'border-line bg-surface hover:border-accent/40'
            }`}
          >
            <button
              type="button"
              onClick={() => inputRef.current?.click()}
              className="flex w-full flex-col items-center gap-2 px-6 py-10 text-center"
            >
              {isBatch ? (
                <FolderArchive className="h-6 w-6 text-accent" strokeWidth={1.5} aria-hidden />
              ) : (
                <Upload className="h-6 w-6 text-accent" strokeWidth={1.5} aria-hidden />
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

          <LocalOnlyNote className="mt-3" />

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
              className="mt-5 flex w-full items-center gap-3 rounded-lg border border-accent/30 bg-accent/[0.05] px-4 py-3.5 text-left transition-colors duration-150 hover:border-accent hover:bg-accent/[0.08]"
            >
              <FileText className="h-5 w-5 shrink-0 text-accent" strokeWidth={1.75} aria-hidden />
              <span className="min-w-0">
                <span className="block text-sm font-semibold text-ink">
                  标准空表与避坑指南
                </span>
                <span className="mt-0.5 block text-2xs leading-relaxed text-muted">
                  6 大场景标准 .docx 空表一键下载 · 5 个高频退回坑 · 2 套非套话写作骨架
                </span>
              </span>
              <span className="ml-auto shrink-0 rounded-full bg-accent px-3 py-1 text-2xs font-semibold text-white">
                打开
              </span>
            </button>
          )}

          {!isBatch && (
            <div className="mt-7">
              <h2 className="text-sm font-semibold text-ink">选你要交的表</h2>
              <p className="mt-1 text-2xs text-muted">
                默认自动识别；也可以在这里手动锁定某一套检查标准
              </p>
              <ul className="mt-3 divide-y divide-line rounded-lg border border-line">
                <li>
                  <button
                    type="button"
                    onClick={() => onSceneModeChange(SCENE_MODE_AUTO)}
                    aria-pressed={sceneMode === SCENE_MODE_AUTO}
                    className={`flex w-full items-start gap-3 px-3.5 py-3 text-left transition-colors duration-150 ${
                      sceneMode === SCENE_MODE_AUTO
                        ? 'bg-accent/[0.05]'
                        : 'hover:bg-canvas'
                    }`}
                  >
                    <span
                      className={`mt-1 h-1.5 w-1.5 shrink-0 rounded-full ${
                        sceneMode === SCENE_MODE_AUTO ? 'bg-accent' : 'bg-line'
                      }`}
                      aria-hidden
                    />
                    <span className="min-w-0">
                      <span className="block text-xs font-semibold text-ink">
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
                        className={`flex w-full items-start gap-3 px-3.5 py-3 text-left transition-colors duration-150 ${
                          active ? 'bg-accent/[0.05]' : 'hover:bg-canvas'
                        }`}
                      >
                        <span
                          className={`mt-1 h-1.5 w-1.5 shrink-0 rounded-full ${
                            active ? 'bg-accent' : 'bg-line'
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
            </div>
          )}
        </section>

        <aside className="lg:col-span-5">
          <h2 className="text-sm font-semibold text-ink">
            没有现成文件？用内置演示样表试试
          </h2>
          <ul className="mt-3 space-y-2">
            {(catalog?.samples ?? []).map((sample, index) => {
              const compliant = sample.issues.length === 0;
              return (
                <li key={sample.id}>
                  <button
                    type="button"
                    onClick={() => onLoadSample(index)}
                    disabled={busy}
                    className="flex w-full items-start gap-3 rounded-lg border border-line bg-surface px-3.5 py-3 text-left transition-colors duration-150 hover:border-accent/40 hover:bg-accent/[0.03] disabled:cursor-not-allowed disabled:opacity-60"
                  >
                    <FileText
                      className={`mt-0.5 h-4 w-4 shrink-0 ${compliant ? 'text-pass' : 'text-warning'}`}
                      strokeWidth={1.5}
                      aria-hidden
                    />
                    <span className="min-w-0 flex-1">
                      <span className="flex flex-wrap items-center gap-2">
                        <span className="text-sm font-medium text-ink">{sample.label}</span>
                        <span
                          className={`rounded-full border px-2 py-0.5 text-2xs ${
                            compliant
                              ? 'border-pass/30 bg-pass/5 text-pass'
                              : 'border-warning/30 bg-warning/5 text-warning'
                          }`}
                        >
                          {compliant ? '合规' : `${sample.issues.length} 类问题`}
                        </span>
                      </span>
                      <span className="mt-1 block truncate font-mono text-2xs text-muted">
                        {sample.fileName}
                      </span>
                    </span>
                  </button>
                </li>
              );
            })}
          </ul>
          <p className="mt-3 text-2xs leading-relaxed text-muted">
            样表由内置工厂在浏览器中实时生成，包含真实的合并单元格与被 Word 拆分的文本碎片。
          </p>

          {(catalog?.v14.length ?? 0) > 0 && !isBatch && (
            <div className="mt-6">
              <h2 className="text-sm font-semibold text-ink">
                校园隐形雷区样表（占位废话 / 证件照 / 勾选框）
              </h2>
              <ul className="mt-3 space-y-2">
                {(catalog?.v14 ?? []).map((sample, index) => (
                  <li key={sample.id}>
                    <button
                      type="button"
                      onClick={() => onLoadV14Sample(index)}
                      disabled={busy}
                      className="flex w-full items-start gap-3 rounded-lg border border-line bg-surface px-3.5 py-3 text-left transition-colors duration-150 hover:border-accent/40 hover:bg-accent/[0.03] disabled:cursor-not-allowed disabled:opacity-60"
                    >
                      <FileText
                        className="mt-0.5 h-4 w-4 shrink-0 text-warning"
                        strokeWidth={1.5}
                        aria-hidden
                      />
                      <span className="min-w-0 flex-1">
                        <span className="flex flex-wrap items-center gap-2">
                          <span className="text-sm font-medium text-ink">{sample.label}</span>
                          <span className="rounded-full border border-warning/30 bg-warning/5 px-2 py-0.5 text-2xs text-warning">
                            {sample.issues.length} 类问题
                          </span>
                        </span>
                        <span className="mt-1 block truncate font-mono text-2xs text-muted">
                          {sample.fileName}
                        </span>
                      </span>
                    </button>
                  </li>
                ))}
              </ul>
            </div>
          )}

          {(catalog?.v151.length ?? 0) > 0 && !isBatch && (
            <div className="mt-6">
              <h2 className="text-sm font-semibold text-ink">
                v1.5.1 深度样表（净表黑科技 / 盲审脱敏）
              </h2>
              <ul className="mt-3 space-y-2">
                {(catalog?.v151 ?? []).map((sample, index) => (
                  <li key={sample.id}>
                    <button
                      type="button"
                      onClick={() => onLoadV151Sample(index)}
                      disabled={busy}
                      className="flex w-full items-start gap-3 rounded-lg border border-line bg-surface px-3.5 py-3 text-left transition-colors duration-150 hover:border-accent/40 hover:bg-accent/[0.03] disabled:cursor-not-allowed disabled:opacity-60"
                    >
                      <FileText
                        className="mt-0.5 h-4 w-4 shrink-0 text-error"
                        strokeWidth={1.5}
                        aria-hidden
                      />
                      <span className="min-w-0 flex-1">
                        <span className="flex flex-wrap items-center gap-2">
                          <span className="text-sm font-medium text-ink">{sample.label}</span>
                          <span className="rounded-full border border-error/30 bg-error/5 px-2 py-0.5 text-2xs text-error">
                            {sample.issues.length} 类问题
                          </span>
                        </span>
                        <span className="mt-1 block truncate font-mono text-2xs text-muted">
                          {sample.fileName}
                        </span>
                      </span>
                    </button>
                  </li>
                ))}
              </ul>
            </div>
          )}
        </aside>
      </div>
    </div>
  );
}
