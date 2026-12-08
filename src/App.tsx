import { lazy, Suspense, useCallback, useEffect, useMemo, useRef, useState } from 'react';
import { EyeOff, ShieldCheck, SlidersHorizontal, TriangleAlert, X } from 'lucide-react';
import { AffairsWorkspace } from './components/AffairsWorkspace';
import { BatchWorkspace, type ReviewMember } from './components/BatchWorkspace';
import { LandingView } from './components/LandingView';
import { NoticeCompilerModal } from './components/NoticeCompilerModal';
import { PdfWorkspaceView } from './components/PdfWorkspaceView';
import { RuleDrawer } from './components/RuleDrawer';
import { SingleWorkspace } from './components/SingleWorkspace';
import { TopBar, type NavKey } from './components/TopBar';
import { UploadPanel } from './components/UploadPanel';
import { expandZip, type RawFile } from './core/batch';
import {
  DEMO_SAMPLES,
  generateAllDemoSamples,
  generateDemoSample,
  generateV14DemoSample,
  generateV151CrossFileDemoFiles,
  generateV151DemoSample,
} from './core/demoGenerator';
import { isPdfDocument } from './core/pdfInspector';
import { parseRuleShareHash } from './core/ruleShare';
import { PrivacyMaskProvider, usePrivacyMask } from './hooks/usePrivacyMask';
import { DEFAULT_PRESET_ID, getDefaultPreset, getPresetById } from './rules/presets';
import type { RulePack, SourceFile } from './types';

/** 标准空表与避坑指南只在用户点开时才加载，不占首屏体积。 */
const TemplateHubModal = lazy(() =>
  import('./components/TemplateHubModal').then((module) => ({ default: module.TemplateHubModal })),
);

const DOCX_PATTERN = /\.docx$/i;
const DOC_PATTERN = /\.doc$/i;
const PDF_PATTERN = /\.pdf$/i;
const ZIP_PATTERN = /\.zip$/i;

interface SharedNotice {
  label: string | null;
  presetId: string;
}

function clearRuleHash(): void {
  window.history.replaceState(null, '', `${window.location.pathname}${window.location.search}`);
}

export function App() {
  return (
    <PrivacyMaskProvider>
      <AppShell />
    </PrivacyMaskProvider>
  );
}

function AppShell() {
  const { masked, toggle } = usePrivacyMask();
  const [nav, setNav] = useState<NavKey>('home');
  const [pack, setPack] = useState<RulePack>(() => getDefaultPreset().pack);
  const [activePresetId, setActivePresetId] = useState<string | null>(DEFAULT_PRESET_ID);
  /** 差异所相对的预设——自定义编译或专属链接载入后仍要记住它。 */
  const [basePresetId, setBasePresetId] = useState<string>(DEFAULT_PRESET_ID);
  const [rulesOpen, setRulesOpen] = useState(false);
  const [compilerOpen, setCompilerOpen] = useState(false);
  const [templateHubOpen, setTemplateHubOpen] = useState(false);

  const [singleSource, setSingleSource] = useState<SourceFile | null>(null);
  const [batchFiles, setBatchFiles] = useState<RawFile[]>([]);
  /** 批审「逐份键盘快审流」上下文。 */
  const [review, setReview] = useState<{
    members: ReviewMember[];
    index: number;
    onlyFailed: boolean;
  } | null>(null);
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState<string | null>(null);

  const [sharedNotice, setSharedNotice] = useState<SharedNotice | null>(null);
  const [shareWarning, setShareWarning] = useState<string | null>(null);

  const mainRef = useRef<HTMLElement>(null);

  /** A compiled pack no longer matches a preset, so the switcher shows 自定义标准. */
  const applyPack = useCallback((next: RulePack, presetId: string | null): void => {
    setPack(next);
    setActivePresetId(presetId);
    if (presetId) setBasePresetId(presetId);
  }, []);

  const handlePresetChange = useCallback(
    (presetId: string): void => {
      const preset = getPresetById(presetId);
      if (!preset) return;
      applyPack(preset.pack, preset.id);
    },
    [applyPack],
  );

  const handleResetToPreset = useCallback((): void => {
    const preset = getPresetById(basePresetId) ?? getDefaultPreset();
    applyPack(preset.pack, preset.id);
  }, [basePresetId, applyPack]);

  /* ---------------------------------------------------------------- */
  /* #rule= 专属链接自动载入闭环                                       */
  /* ---------------------------------------------------------------- */

  useEffect(() => {
    const apply = (): void => {
      const parsed = parseRuleShareHash(window.location.hash);
      if (parsed.status === 'none') return;

      if (parsed.status === 'invalid') {
        setSharedNotice(null);
        setShareWarning(`链接里的检查标准无法识别（${parsed.error}），已改用默认标准`);
        clearRuleHash();
        return;
      }

      setPack(parsed.rule.pack);
      setBasePresetId(parsed.rule.presetId);
      // 与预设完全一致时仍可视为该预设；有任何定制则标记为自定义标准。
      setActivePresetId(Object.keys(parsed.rule.overrides).length === 0 ? parsed.rule.presetId : null);
      setSharedNotice({ label: parsed.rule.label, presetId: parsed.rule.presetId });
      setShareWarning(null);
      setNav('student');
    };

    apply();
    window.addEventListener('hashchange', apply);
    return () => window.removeEventListener('hashchange', apply);
  }, []);

  const handleRestoreDefault = useCallback((): void => {
    const preset = getPresetById(basePresetId) ?? getDefaultPreset();
    applyPack(preset.pack, preset.id);
    setSharedNotice(null);
    clearRuleHash();
  }, [basePresetId, applyPack]);

  /* ---------------------------------------------------------------- */
  /* 文档载入                                                          */
  /* ---------------------------------------------------------------- */

  const loadSingleSample = useCallback(async (index: number): Promise<void> => {
    setBusy(true);
    setError(null);
    try {
      const sample = await generateDemoSample(index);
      setSingleSource({
        fileName: sample.fileName,
        bytes: sample.bytes,
        origin: 'demo',
        label: sample.meta.label,
      });
    } catch (sampleError) {
      setError(sampleError instanceof Error ? sampleError.message : '演示样表生成失败');
    } finally {
      setBusy(false);
    }
  }, []);

  const loadV151Sample = useCallback(async (index: number): Promise<void> => {
    setBusy(true);
    setError(null);
    try {
      const sample = await generateV151DemoSample(index);
      setSingleSource({
        fileName: sample.fileName,
        bytes: sample.bytes,
        origin: 'demo',
        label: sample.label,
      });
      // 盲审样表自动切到盲审脱敏预设，其余沿用当前预设。
      if (index === 1) handlePresetChange('cn-uni-blind-review-v1');
    } catch (sampleError) {
      setError(sampleError instanceof Error ? sampleError.message : '演示样表生成失败');
    } finally {
      setBusy(false);
    }
  }, []);

  const loadV14Sample = useCallback(async (index: number): Promise<void> => {
    setBusy(true);
    setError(null);
    try {
      const sample = await generateV14DemoSample(index);
      setSingleSource({
        fileName: sample.fileName,
        bytes: sample.bytes,
        origin: 'demo',
        label: sample.meta.label,
      });
    } catch (sampleError) {
      setError(sampleError instanceof Error ? sampleError.message : '演示样表生成失败');
    } finally {
      setBusy(false);
    }
  }, []);

  const buildDemoRawFiles = useCallback(async (): Promise<RawFile[]> => {
    const [samples, crossFile] = await Promise.all([
      generateAllDemoSamples(),
      generateV151CrossFileDemoFiles(),
    ]);
    return [
      ...samples.map((sample) => ({ name: sample.fileName, bytes: sample.bytes })),
      // 跨文件风控演示：手机号撞号 + 申请理由雷同。
      ...crossFile.map((file) => ({ name: file.name, bytes: file.bytes })),
    ];
  }, []);

  const loadBatchSamples = useCallback(async (): Promise<void> => {
    setBusy(true);
    setError(null);
    try {
      setBatchFiles(await buildDemoRawFiles());
    } catch (sampleError) {
      setError(sampleError instanceof Error ? sampleError.message : '演示样表生成失败');
    } finally {
      setBusy(false);
    }
  }, [buildDemoRawFiles]);

  const handleFiles = useCallback(
    async (files: File[]): Promise<void> => {
      setBusy(true);
      setError(null);
      try {
        if (nav !== 'monitor') {
          // `.doc` is deliberately accepted so the magic-byte guard can guide
          // the student instead of the picker silently dropping the file.
          // `.pdf` 终稿走只读复核，同样不会被悄悄丢弃。
          const docx = files.find((file) => DOCX_PATTERN.test(file.name));
          const doc = files.find((file) => DOC_PATTERN.test(file.name));
          const pdf = files.find((file) => PDF_PATTERN.test(file.name));
          const picked = docx ?? doc ?? pdf;
          if (!picked) {
            setError('请选择 .docx 文件（Word 或 WPS 导出的申请表），或 .pdf 终稿做只读复核');
            return;
          }
          setSingleSource({
            fileName: picked.name,
            bytes: new Uint8Array(await picked.arrayBuffer()),
            origin: 'upload',
          });
          return;
        }

        const collected: RawFile[] = [];
        for (const file of files) {
          if (
            DOCX_PATTERN.test(file.name) ||
            DOC_PATTERN.test(file.name) ||
            PDF_PATTERN.test(file.name)
          ) {
            collected.push({ name: file.name, bytes: new Uint8Array(await file.arrayBuffer()) });
            continue;
          }
          if (ZIP_PATTERN.test(file.name)) {
            collected.push(...(await expandZip(new Uint8Array(await file.arrayBuffer()))));
          }
        }
        if (collected.length === 0) {
          setError('未找到材料，请拖入 .docx / .doc / .pdf 文件或包含材料的 .zip 压缩包');
          return;
        }
        setBatchFiles(collected);
      } catch (uploadError) {
        setError(uploadError instanceof Error ? uploadError.message : '文件读取失败');
      } finally {
        setBusy(false);
      }
    },
    [nav],
  );

  const handleLoadDemo = useCallback((): void => {
    if (nav === 'monitor') {
      void loadBatchSamples();
      return;
    }
    // 典型翻车样表：命名 + 民族 + 政治面貌 + 出生年月四类问题
    const index = DEMO_SAMPLES.findIndex((sample) => sample.id === 'naming-ethnic');
    void loadSingleSample(index === -1 ? 1 : index);
  }, [nav, loadBatchSamples, loadSingleSample]);

  const handleLoadSample = useCallback(
    (index: number): void => {
      if (nav === 'monitor') {
        void loadBatchSamples();
        return;
      }
      void loadSingleSample(index);
    },
    [nav, loadBatchSamples, loadSingleSample],
  );

  /** 进入连审流：保留整份名单，← / → 直接切下一份。 */
  const handleStartReview = useCallback((members: ReviewMember[], index: number): void => {
    const member = members[index];
    if (!member) return;
    setReview({ members, index, onlyFailed: false });
    setSingleSource({ fileName: member.fileName, bytes: member.bytes, origin: 'batch' });
    setNav('student');
    mainRef.current?.scrollTo({ top: 0 });
  }, []);

  const reviewList = useMemo(() => {
    if (!review) return [];
    return review.onlyFailed ? review.members.filter((member) => !member.passed) : review.members;
  }, [review]);

  const reviewPosition = useMemo(() => {
    if (!review) return 0;
    const current = review.members[review.index];
    const position = reviewList.findIndex((member) => member.fileName === current?.fileName);
    return position === -1 ? 0 : position;
  }, [review, reviewList]);

  const stepReview = useCallback(
    (delta: number): void => {
      if (!review || reviewList.length === 0) return;
      const next = Math.min(reviewList.length - 1, Math.max(0, reviewPosition + delta));
      const target = reviewList[next];
      if (!target) return;
      setReview({
        ...review,
        index: review.members.findIndex((member) => member.fileName === target.fileName),
      });
      setSingleSource({ fileName: target.fileName, bytes: target.bytes, origin: 'batch' });
      mainRef.current?.scrollTo({ top: 0 });
    },
    [review, reviewList, reviewPosition],
  );

  const handleNavChange = useCallback((next: NavKey): void => {
    setNav(next);
    setError(null);
    if (next !== 'student') setReview(null);
    mainRef.current?.scrollTo({ top: 0 });
  }, []);

  const handlePickPreset = useCallback(
    (presetId: string): void => {
      handlePresetChange(presetId);
      setNav('student');
      setError(null);
      mainRef.current?.scrollTo({ top: 0 });
    },
    [handlePresetChange],
  );

  /** 标准空表与避坑指南 → 用此场景开始质检。 */
  const handleStartWithScenario = useCallback(
    (presetId: string): void => {
      handlePickPreset(presetId);
    },
    [handlePickPreset],
  );

  const handleWatchDemo = useCallback((): void => {
    setNav('student');
    const index = DEMO_SAMPLES.findIndex((sample) => sample.id === 'naming-ethnic');
    void loadSingleSample(index === -1 ? 1 : index);
  }, [loadSingleSample]);

  const presetLabel = useMemo(
    () => getPresetById(activePresetId ?? '')?.shortLabel ?? '自定义标准',
    [activePresetId],
  );

  const sharedLabel = sharedNotice
    ? sharedNotice.label ?? getPresetById(sharedNotice.presetId)?.scenario ?? '本院'
    : null;

  return (
    <div className="canvas-grid flex h-dvh flex-col">
      <TopBar
        nav={nav}
        onNavChange={handleNavChange}
        onOpenRules={() => setRulesOpen(true)}
        rulePackName={pack.name}
        rulePackVersion={pack.version}
        activePresetId={activePresetId}
        onPresetChange={handlePresetChange}
        privacyMasked={masked}
        onTogglePrivacyMask={toggle}
      />

      {masked && (
        <div role="status" className="border-b border-accent/20 bg-accent/[0.06] px-4 py-1.5 sm:px-6">
          <div className="mx-auto flex max-w-[1440px] items-center gap-2">
            <EyeOff className="h-3.5 w-3.5 shrink-0 text-accent" strokeWidth={1.75} aria-hidden />
            <p className="min-w-0 flex-1 text-2xs text-ink">
              演示打码已开启（仅隐藏界面敏感信息，不影响实际导出修复）
            </p>
            <button
              type="button"
              onClick={toggle}
              className="shrink-0 rounded-full px-2 py-0.5 text-2xs font-medium text-accent underline-offset-2 hover:underline"
            >
              关闭打码
            </button>
          </div>
        </div>
      )}

      {sharedNotice && (
        <div className="border-b border-accent/20 bg-accent/[0.06] px-4 py-2 sm:px-6">
          <div className="mx-auto flex max-w-[1440px] flex-wrap items-center gap-x-3 gap-y-1">
            <p className="flex items-center gap-2 text-xs font-medium text-ink">
              <ShieldCheck className="h-4 w-4 shrink-0 text-accent" strokeWidth={1.75} aria-hidden />
              已自动应用「{sharedLabel}」发布的专属检查标准
            </p>
            <button
              type="button"
              onClick={() => setRulesOpen(true)}
              className="inline-flex items-center gap-1 rounded-full border border-line bg-surface px-2.5 py-1 text-2xs font-medium text-ink transition-colors duration-150 hover:border-accent/40"
            >
              <SlidersHorizontal className="h-3 w-3" strokeWidth={1.75} aria-hidden />
              看看改了哪些要求
            </button>
            <button
              type="button"
              onClick={handleRestoreDefault}
              className="rounded-full px-2 py-1 text-2xs font-medium text-accent underline-offset-2 hover:underline"
            >
              恢复默认
            </button>
          </div>
        </div>
      )}

      {shareWarning && (
        <div role="status" className="border-b border-warning/25 bg-warning/[0.06] px-4 py-2 sm:px-6">
          <div className="mx-auto flex max-w-[1440px] items-center gap-2">
            <TriangleAlert className="h-4 w-4 shrink-0 text-warning" strokeWidth={1.75} aria-hidden />
            <p className="min-w-0 flex-1 text-xs text-ink">{shareWarning}</p>
            <button
              type="button"
              onClick={() => setShareWarning(null)}
              aria-label="关闭提示"
              className="rounded-full p-1 text-muted transition-colors duration-150 hover:text-ink"
            >
              <X className="h-3.5 w-3.5" strokeWidth={1.75} aria-hidden />
            </button>
          </div>
        </div>
      )}

      <main ref={mainRef} className="min-h-0 flex-1 overflow-y-auto">
        {nav === 'home' ? (
          <LandingView
            busy={busy}
            onEnterStudent={() => handleNavChange('student')}
            onWatchDemo={handleWatchDemo}
            onEnterMonitor={() => handleNavChange('monitor')}
            onEnterAffairs={() => handleNavChange('affairs')}
            onPickPreset={handlePickPreset}
            onOpenTemplateHub={() => setTemplateHubOpen(true)}
          />
        ) : nav === 'affairs' ? (
          <AffairsWorkspace
            pack={pack}
            basePresetId={basePresetId}
            onApplyPack={(next) => applyPack(next, null)}
            onResetToPreset={handleResetToPreset}
            onPresetChange={handlePresetChange}
            onInspect={(source) => {
              setSingleSource(source);
              setReview(null);
              setNav('student');
            }}
            onStartReview={handleStartReview}
            onLoadDemoFiles={buildDemoRawFiles}
          />
        ) : nav === 'monitor' ? (
          batchFiles.length > 0 ? (
            <BatchWorkspace
              files={batchFiles}
              pack={pack}
              onFilesChange={setBatchFiles}
              onInspect={(source) => {
                setSingleSource(source);
                setReview(null);
                setNav('student');
              }}
              onStartReview={handleStartReview}
              onReset={() => {
                setBatchFiles([]);
                setReview(null);
                setError(null);
              }}
            />
          ) : (
            <UploadPanel
              mode="batch"
              busy={busy}
              error={error}
              activePresetId={activePresetId}
              onFiles={(files) => void handleFiles(files)}
              onLoadDemo={handleLoadDemo}
              onLoadSample={handleLoadSample}
              onLoadV14Sample={(index) => void loadV14Sample(index)}
              onLoadV151Sample={(index) => void loadV151Sample(index)}
              onPickPreset={handlePresetChange}
              onOpenTemplateHub={() => setTemplateHubOpen(true)}
            />
          )
        ) : singleSource ? (
          isPdfDocument(singleSource.bytes, singleSource.fileName) ? (
            <PdfWorkspaceView
              source={singleSource}
              pack={pack}
              onReselect={() => setSingleSource(null)}
            />
          ) : (
            <SingleWorkspace
              source={singleSource}
              pack={pack}
              onSourceChange={(next) => {
                setSingleSource(next);
                if (!next) setReview(null);
              }}
              review={
                review
                  ? {
                      position: reviewPosition,
                      total: reviewList.length,
                      onlyFailed: review.onlyFailed,
                      onToggleOnlyFailed: () =>
                        setReview((prev) =>
                          prev ? { ...prev, onlyFailed: !prev.onlyFailed } : prev,
                        ),
                      onPrev: () => stepReview(-1),
                      onNext: () => stepReview(1),
                      onExit: () => {
                        setReview(null);
                        setNav('monitor');
                      },
                    }
                  : undefined
              }
            />
          )
        ) : (
          <UploadPanel
            mode="single"
            busy={busy}
            error={error}
            activePresetId={activePresetId}
            onFiles={(files) => void handleFiles(files)}
            onLoadDemo={handleLoadDemo}
            onLoadSample={handleLoadSample}
            onLoadV14Sample={(index) => void loadV14Sample(index)}
            onLoadV151Sample={(index) => void loadV151Sample(index)}
            onPickPreset={handlePresetChange}
            onOpenTemplateHub={() => setTemplateHubOpen(true)}
          />
        )}
      </main>

      <RuleDrawer
        open={rulesOpen}
        onClose={() => setRulesOpen(false)}
        pack={pack}
        onPackChange={(next) => applyPack(next, null)}
        onReset={handleResetToPreset}
        onOpenCompiler={() => {
          setRulesOpen(false);
          setCompilerOpen(true);
        }}
      />

      <NoticeCompilerModal
        open={compilerOpen}
        onClose={() => setCompilerOpen(false)}
        basePack={pack}
        activePresetId={activePresetId}
        onApply={(next) => applyPack(next, null)}
        onResetToPreset={handleResetToPreset}
        onSwitchPreset={handlePresetChange}
      />

      {templateHubOpen && (
        <Suspense fallback={null}>
          <TemplateHubModal
            open={templateHubOpen}
            onClose={() => setTemplateHubOpen(false)}
            onStartWithScenario={handleStartWithScenario}
          />
        </Suspense>
      )}

      <span className="sr-only" aria-live="polite">
        当前场景预设：{presetLabel}
      </span>
    </div>
  );
}
