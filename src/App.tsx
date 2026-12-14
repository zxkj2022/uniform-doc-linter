import { lazy, Suspense, useCallback, useEffect, useMemo, useRef, useState } from 'react';
import { ShieldCheck, SlidersHorizontal, TriangleAlert, X } from 'lucide-react';
import type { AffairsDraft } from './components/AffairsWorkspace';
import type { ReviewMember } from './components/BatchWorkspace';
import { LandingView } from './components/LandingView';
import { SCENE_MODE_AUTO, sceneModeLabel, TopBar, type NavKey } from './components/TopBar';
import { ToastProvider, useToast } from './components/Toast';
import {
  type BatchMajorityResult,
  type DetectResult,
} from './core/autoDetectPreset';
import { GENERAL_FALLBACK_RULE_PACK } from './rules/generalFallbackRulePack';
import type { RealDemo } from './core/realDemos';
import { fetchTemplate } from './core/templateLibrary';
import type { RawFile } from './core/batch';
import { inspectBinaryFormat } from './core/docxEngine';
import { parseRuleShareHash } from './core/ruleShare';
import { CHECKLIST_GROUPS, type NoticeChecklist } from './core/noticeChecklist';
import { PrivacyMaskProvider } from './hooks/usePrivacyMask';
import { DEFAULT_PRESET_ID, getDefaultPreset, getPresetById } from './rules/presets';
import type { RulePack, SourceFile, TemplateBaseline } from './types';

/* ------------------------------------------------------------------ */
/* 路由级懒加载：非首屏必需的重型模块一律拆包                              */
/* ------------------------------------------------------------------ */

const SingleWorkspace = lazy(() =>
  import('./components/SingleWorkspace').then((module) => ({ default: module.SingleWorkspace })),
);
/** 标准空表与避坑指南只在用户点开时才加载，不占首屏体积。 */
const TemplateHubModal = lazy(() =>
  import('./components/TemplateHubModal').then((module) => ({ default: module.TemplateHubModal })),
);
const UploadPanel = lazy(() =>
  import('./components/UploadPanel').then((module) => ({ default: module.UploadPanel })),
);
const BatchWorkspace = lazy(() =>
  import('./components/BatchWorkspace').then((module) => ({ default: module.BatchWorkspace })),
);
const AffairsWorkspace = lazy(() =>
  import('./components/AffairsWorkspace').then((module) => ({ default: module.AffairsWorkspace })),
);
const NoticeCompilerModal = lazy(() =>
  import('./components/NoticeCompilerModal').then((module) => ({
    default: module.NoticeCompilerModal,
  })),
);
const RuleDrawer = lazy(() =>
  import('./components/RuleDrawer').then((module) => ({ default: module.RuleDrawer })),
);
const PdfWorkspaceView = lazy(() =>
  import('./components/PdfWorkspaceView').then((module) => ({
    default: module.PdfWorkspaceView,
  })),
);

/** 轻量骨架兜底：懒加载 chunk 到达前不闪白。 */
function RouteSkeleton() {
  return (
    <div className="mx-auto w-full max-w-[1200px] px-4 py-12 sm:px-6" aria-busy="true">
      <div className="h-4 w-40 rounded bg-line" aria-hidden />
      <div className="mt-4 h-3 w-72 rounded bg-line" aria-hidden />
    </div>
  );
}

const DOCX_PATTERN = /\.docx$/i;
const DOC_PATTERN = /\.doc$/i;
const PDF_PATTERN = /\.pdf$/i;

type SharedNotice = Pick<import('./core/ruleShare').SharedRule, 'label' | 'presetId' | 'checklist'>;

function SharedChecklist({ items }: { items: NoticeChecklist }) {
  const [open, setOpen] = useState(false);
  return (
    <>
      <button type="button" aria-expanded={open} aria-controls="notice-checklist" onClick={() => setOpen(!open)}
        className="ml-auto rounded-full border border-accent/20 bg-white px-3 py-1.5 text-xs font-medium text-accent hover:border-accent/50">
        {open ? '收起' : '查看'}本院通知要点与装袋清单
      </button>
      <section id="notice-checklist" aria-label="本院通知要点与装袋清单" hidden={!open} className="w-full py-2">
        <div className="grid gap-3 sm:grid-cols-2 xl:grid-cols-3">
          {CHECKLIST_GROUPS.map(({ key, label }) => items[key].length > 0 && (
            <fieldset key={key} className="min-w-0 rounded-xl border border-slate-200 bg-white p-3 text-xs">
              <legend className="sr-only">{label}</legend>
              <h3 className="mb-1 font-semibold text-ink">{label}</h3>
              {items[key].map((value) => (
                <label key={value} className="flex cursor-pointer items-start gap-2 py-1.5 leading-5 text-slate-700">
                  <input type="checkbox" className="peer mt-1 shrink-0 accent-blue-600" />
                  <span className="break-all peer-checked:text-slate-500 peer-checked:line-through">{value}</span>
                </label>
              ))}
            </fieldset>
          ))}
        </div>
      </section>
    </>
  );
}

function clearRuleHash(): void {
  window.history.replaceState(null, '', `${window.location.pathname}${window.location.search}`);
}

export function App() {
  return (
    <PrivacyMaskProvider>
      <ToastProvider>
        <AppShell />
      </ToastProvider>
    </PrivacyMaskProvider>
  );
}

function AppShell() {
  const { toast } = useToast();
  const [nav, setNav] = useState<NavKey>('home');
  const affairsDraft = useRef<AffairsDraft | null>(null);
  const [pack, setPack] = useState<RulePack>(() => getDefaultPreset().pack);
  const [activePresetId, setActivePresetId] = useState<string | null>(DEFAULT_PRESET_ID);
  /** 场景选择模式：默认「自动识别（推荐）」，也可手动锁定任意具体预设。 */
  const [sceneMode, setSceneMode] = useState<string>(SCENE_MODE_AUTO);
  /** 自动识别命中的预设（用于顶栏显示「自动 · 毕业登记」）。 */
  const [detectedPresetId, setDetectedPresetId] = useState<string | null>(null);
  /** 差异所相对的预设——自定义编译或专属链接载入后仍要记住它。 */
  const [basePresetId, setBasePresetId] = useState<string>(DEFAULT_PRESET_ID);
  const [rulesOpen, setRulesOpen] = useState(false);
  const [compilerOpen, setCompilerOpen] = useState(false);
  const [templateHubOpen, setTemplateHubOpen] = useState(false);
  const [choosingBaseline, setChoosingBaseline] = useState(false);
  const [baseline, setBaseline] = useState<TemplateBaseline>();
  const calibration = { baseline, onChange: setBaseline, onOpenLibrary: () => setChoosingBaseline(true) };

  const [singleSource, setSource] = useState<SourceFile | null>(null);
  const [batchFiles, setBatchFiles] = useState<RawFile[]>([]);
  const [batchRoster, setBatchRoster] = useState('');
  const [batchSkipped, setBatchSkipped] = useState<string[]>([]);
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

  /** 学生自查「自动识别」顶部状态条（流 1 / 流 2）。 */
  const [autoNotice, setAutoNotice] = useState<
    { kind: 'high'; presetId: string } | { kind: 'fallback' } | null
  >(null);
  /** 流 3：手动锁定时的高置信度切换建议（不打断操作，点击才切）。 */
  const [sceneSuggestion, setSceneSuggestion] = useState<string | null>(null);
  /** 流 4：批审 / 学工部按众数自动锁定的规范名。 */
  const [batchLockLabel, setBatchLockLabel] = useState<string | null>(null);

  const mainRef = useRef<HTMLElement>(null);

  // 新文档解析期间（含 PDF、损坏文件）不能沿用上一份的场景或切换建议。
  const setSingleSource = useCallback((source: SourceFile | null) => {
    setAutoNotice(null);
    setSceneSuggestion(null);
    setDetectedPresetId(null);
    setSource(source);
  }, []);

  /** A compiled pack no longer matches a preset, so the switcher shows 自定义标准. */
  const applyPack = useCallback((next: RulePack, presetId: string | null): void => {
    setAutoNotice(null);
    setSceneSuggestion(null);
    setDetectedPresetId(null);
    setPack(next);
    setActivePresetId(presetId);
    if (presetId) setBasePresetId(presetId);
  }, []);

  const handlePresetChange = useCallback(
    (presetId: string): void => {
      const preset = getPresetById(presetId);
      if (!preset) return;
      applyPack(preset.pack, preset.id);
      setSceneMode(presetId);
      toast(`已锁定场景：${preset.shortLabel}`, 'success');
    },
    [applyPack, toast],
  );

  /** 场景模式切换：'auto' 回到自动识别，具体预设 ID 则手动锁定。 */
  const handleSceneModeChange = useCallback(
    (mode: string): void => {
      if (mode === SCENE_MODE_AUTO) {
        setSceneMode(SCENE_MODE_AUTO);
        setDetectedPresetId(null);
        toast('已切回自动识别（推荐）');
        return;
      }
      handlePresetChange(mode);
    },
    [handlePresetChange, toast],
  );

  const handleResetToPreset = useCallback((): void => {
    const preset = getPresetById(basePresetId) ?? getDefaultPreset();
    applyPack(preset.pack, preset.id);
    setSceneMode(SCENE_MODE_AUTO);
  }, [basePresetId, applyPack]);

  /* ---------------------------------------------------------------- */
  /* 自动识别模式（默认）：4 种清晰交互流                                */
  /* ---------------------------------------------------------------- */

  /**
   * 学生自查的单表识别回调。
   *
   * - 流 1：自动 + 高置信度 → 自动套用对应场景规则并立即出结果；
   * - 流 2：自动 + 低置信度（冷门 / 未知表）→ 回退通用公文基础校验；
   * - 流 3：手动锁定 → 保持锁定，仅在顶部给出不打断的切换建议。
   *
   * `#rule=` 专属链接载入的学工部定制规范优先级最高，不参与自动识别。
   */
  const handleSingleAutoDetect = useCallback(
    (result: DetectResult): void => {
      if (sharedNotice) return;

      if (sceneMode !== SCENE_MODE_AUTO) {
        // 流 3：用户手动锁定具体预设 —— 绝不擅自覆盖。
        if (result.confidence === 'high' && result.presetId && result.presetId !== sceneMode) {
          setSceneSuggestion(result.presetId);
        } else {
          setSceneSuggestion(null);
        }
        return;
      }

      setSceneSuggestion(null);

      if (result.confidence === 'high' && result.presetId) {
        // 流 1
        const preset = getPresetById(result.presetId);
        if (!preset) return;
        setPack(preset.pack);
        setActivePresetId(preset.id);
        setBasePresetId(preset.id);
        setDetectedPresetId(preset.id);
        setAutoNotice({ kind: 'high', presetId: preset.id });
        return;
      }

      // 流 2：回退通用兜底
      setPack(GENERAL_FALLBACK_RULE_PACK);
      setActivePresetId(null);
      setDetectedPresetId(null);
      setAutoNotice({ kind: 'fallback' });
    },
    [sceneMode, sharedNotice],
  );

  /**
   * 流 4：班委批审 / 学工部按拖入文件的**众数命中场景**统一锁定本批尺子，
   * 保证全班评分口径一致；无众数共识时统一采用通用兜底规则包。
   */
  const handleBatchAutoDetect = useCallback(
    (result: BatchMajorityResult): void => {
      if (sharedNotice) return;
      if (sceneMode !== SCENE_MODE_AUTO) {
        setBatchLockLabel(null);
        return;
      }
      if (result.presetId) {
        const preset = getPresetById(result.presetId);
        if (!preset) return;
        setPack(preset.pack);
        setActivePresetId(preset.id);
        setBasePresetId(preset.id);
        setDetectedPresetId(preset.id);
        setBatchLockLabel(preset.scenario);
        return;
      }
      setPack(GENERAL_FALLBACK_RULE_PACK);
      setActivePresetId(null);
      setDetectedPresetId(null);
      setBatchLockLabel(GENERAL_FALLBACK_RULE_PACK.name);
    },
    [sceneMode, sharedNotice],
  );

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
      // 优先级红线：#rule= 专属链接载入的学工部定制规范最高，自动覆盖 'auto' 并锁定本院标准。
      setSceneMode(parsed.rule.presetId);
      setDetectedPresetId(null);
      // 与预设完全一致时仍可视为该预设；有任何定制则标记为自定义标准。
      setActivePresetId(Object.keys(parsed.rule.overrides).length === 0 ? parsed.rule.presetId : null);
      setSharedNotice({ label: parsed.rule.label, presetId: parsed.rule.presetId, checklist: parsed.rule.checklist });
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
    setSceneMode(SCENE_MODE_AUTO);
    setDetectedPresetId(null);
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
      const { generateDemoSample } = await import('./core/demoGenerator');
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

  const loadPractice = async (demo: RealDemo) => {
    setBusy(true);
    setError(null);
    try {
      const { practicePack, blindDemoTerms } = await import('./core/realDemos');
      const bytes = await fetchTemplate('real-demos', demo.fileName);
      setSingleSource({
        origin: 'demo', label: demo.source, fileName: demo.fileName, bytes,
        practice: { pack: practicePack(demo), blindTerms: demo.id === 'blind' ? [...blindDemoTerms] : [] },
      });
      window.scrollTo({ top: 0 });
    } catch (error) {
      setError(error instanceof Error ? error.message : '实战样表加载失败');
    } finally {
      setBusy(false);
    }
  };

  const loadV151Sample = useCallback(async (index: number): Promise<void> => {
    setBusy(true);
    setError(null);
    try {
      const { generateV151DemoSample } = await import('./core/demoGenerator');
      const sample = await generateV151DemoSample(index);
      setSingleSource({
        fileName: sample.fileName,
        bytes: sample.bytes,
        origin: 'demo',
        label: sample.label,
      });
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
      const { generateV14DemoSample } = await import('./core/demoGenerator');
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
    const { generateAllDemoSamples, generateV151CrossFileDemoFiles } = await import(
      './core/demoGenerator'
    );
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

  const loadBatchSamples = useCallback(async (withRoster = false): Promise<void> => {
    setBusy(true);
    setError(null);
    try {
      if (withRoster) {
        const { generateClassDemo } = await import('./core/demoGenerator');
        const { collectBatchFiles } = await import('./core/batch');
        const demo = await generateClassDemo('perspective');
        const { files, skipped } = await collectBatchFiles(demo.files);
        setBatchRoster(demo.roster);
        setBatchSkipped(skipped);
        setBatchFiles(files);
      } else {
        setBatchFiles(await buildDemoRawFiles());
      }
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

        const { collectBatchFiles } = await import('./core/batch');
        const { files: collected, skipped } = await collectBatchFiles(files);
        setBatchSkipped(skipped);
        if (!collected.length && !skipped.length) {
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
    // 典型翻车样表：命名 + 民族 + 政治面貌 + 出生年月四类问题（`DEMO_SAMPLES[1]`）。
    void loadSingleSample(1);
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
    // 学生自查可能已自动切到另一份表的预设，返回时沿用通知原先的编译基准。
    const draft = affairsDraft.current;
    if (next === 'affairs' && draft && draft.pack !== pack && !sharedNotice && sceneMode === SCENE_MODE_AUTO) {
      const preset = getPresetById(draft.basePresetId);
      applyPack(draft.pack, preset?.pack === draft.pack ? preset.id : null);
      setBasePresetId(draft.basePresetId);
      setDetectedPresetId(draft.basePresetId);
    }
    setNav(next);
    setError(null);
    if (next !== 'student') setReview(null);
    mainRef.current?.scrollTo({ top: 0 });
  }, [applyPack, pack, sceneMode, sharedNotice]);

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
    // 「先用翻车样表试一把」固定载入「命名 + 民族 + 政治面貌 + 出生年月」样表。
    void loadSingleSample(1);
  }, [loadSingleSample]);

  const sceneLabel = useMemo(() => {
    if (activePresetId === null) return '自定义标准';
    return sceneModeLabel(sceneMode, detectedPresetId);
  }, [activePresetId, sceneMode, detectedPresetId]);

  const practice = nav === 'student' ? singleSource?.practice : undefined;
  const sharedLabel = sharedNotice
    ? sharedNotice.label ?? getPresetById(sharedNotice.presetId)?.scenario ?? '本院'
    : null;

  return (
    <div className="canvas-grid flex min-h-dvh flex-col">
      <TopBar
        nav={nav}
        onNavChange={handleNavChange}
        onOpenRules={practice ? undefined : () => setRulesOpen(true)}
        sceneLabel={practice?.pack.name ?? sceneLabel}
        sceneAuto={sceneMode === SCENE_MODE_AUTO && activePresetId !== null}
      />

      {!practice && sharedNotice && (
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
            {sharedNotice.checklist && (nav === 'student' || nav === 'monitor') && (
              <SharedChecklist items={sharedNotice.checklist} />
            )}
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

      {/* 流 1 / 流 2：自动识别状态条 */}
      {nav === 'student' && sceneMode === SCENE_MODE_AUTO && autoNotice && !sharedNotice && (
        <div role="status" className="border-b border-line bg-surface px-4 py-2 sm:px-6">
          <div className="mx-auto flex max-w-[1440px] flex-wrap items-center gap-x-3 gap-y-1">
            <p className="flex items-center gap-2 text-xs text-ink">
              <span className="h-1.5 w-1.5 shrink-0 rounded-full bg-accent" aria-hidden />
              {autoNotice.kind === 'high'
                ? `已自动识别为《${getPresetById(autoNotice.presetId)?.scenario ?? autoNotice.presetId}》· 点击可改选`
                : '未归入常见 9 类表，已启用「通用公文基础校验」防误报 · 手动指定场景'}
            </p>
            <button
              type="button"
              onClick={() => setRulesOpen(true)}
              className="rounded-full px-2 py-0.5 text-2xs font-medium text-accent underline-offset-2 hover:underline"
            >
              改选场景
            </button>
          </div>
        </div>
      )}

      {/* 流 3：手动锁定时的非打断切换建议 */}
      {nav === 'student' && sceneMode !== SCENE_MODE_AUTO && sceneSuggestion && !sharedNotice && (
        <div role="status" className="border-b border-line bg-surface px-4 py-2 sm:px-6">
          <div className="mx-auto flex max-w-[1440px] flex-wrap items-center gap-x-3 gap-y-1">
            <p className="text-xs text-muted">
              这份表看起来更像《{getPresetById(sceneSuggestion)?.scenario ?? sceneSuggestion}》，当前已手动锁定其他场景。
            </p>
            <button
              type="button"
              onClick={() => {
                const target = sceneSuggestion;
                setSceneSuggestion(null);
                handlePresetChange(target);
              }}
              className="rounded-full px-2 py-0.5 text-2xs font-medium text-accent underline-offset-2 hover:underline"
            >
              切换到该场景
            </button>
            <button
              type="button"
              onClick={() => setSceneSuggestion(null)}
              className="rounded-full px-2 py-0.5 text-2xs text-subtle underline-offset-2 hover:text-ink"
            >
              保持当前
            </button>
          </div>
        </div>
      )}

      {/* 流 4：批审 / 学工部大盘顶栏标注本批自动锁定的规范名 */}
      {(nav === 'monitor' || nav === 'affairs') &&
        batchLockLabel &&
        sceneMode === SCENE_MODE_AUTO &&
        !sharedNotice && (
          <div role="status" className="border-b border-line bg-surface px-4 py-2 sm:px-6">
            <div className="mx-auto flex max-w-[1440px] flex-wrap items-center gap-x-3 gap-y-1">
              <p className="flex items-center gap-2 text-xs text-ink">
                <span className="h-1.5 w-1.5 shrink-0 rounded-full bg-accent" aria-hidden />
                本批已自动锁定规范：{batchLockLabel}
              </p>
              <button
                type="button"
                onClick={() => setRulesOpen(true)}
                className="rounded-full px-2 py-0.5 text-2xs font-medium text-accent underline-offset-2 hover:underline"
              >
                改选场景
              </button>
            </div>
          </div>
        )}

      {/* 整页自然纵向滚动：外层不再锁死视口高度，任何面板都不会被父容器裁切。 */}
      <main ref={mainRef} className="min-w-0 flex-1">
        <Suspense fallback={<RouteSkeleton />}>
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
              draftRef={affairsDraft}
              pack={pack}
              basePresetId={basePresetId}
              onApplyPack={(next) => applyPack(next, null)}
              onResetToPreset={handleResetToPreset}
              onPresetChange={handlePresetChange}
              onAutoDetect={handleBatchAutoDetect}
              onInspect={(source) => {
                setSingleSource(source);
                setReview(null);
                setNav('student');
              }}
              onStartReview={handleStartReview}
              onLoadDemoFiles={buildDemoRawFiles}
            />
          ) : nav === 'monitor' ? (
            batchFiles.length > 0 || batchSkipped.length > 0 ? (
              <BatchWorkspace
                calibration={calibration}
                files={batchFiles}
                skipped={batchSkipped}
                initialRoster={batchRoster}
                pack={pack}
                onFilesChange={setBatchFiles}
                onAutoDetect={handleBatchAutoDetect}
                onInspect={(source) => {
                  setSingleSource(source);
                  setReview(null);
                  setNav('student');
                }}
                onStartReview={handleStartReview}
                onReset={() => {
                  setBatchFiles([]);
                  setBatchRoster('');
                  setBatchSkipped([]);
                  setReview(null);
                  setError(null);
                }}
              />
            ) : (
              <UploadPanel calibration={calibration} dateFormat={pack.dates.targetFormat}
                mode="batch"
                onLoadClassDemo={() => void loadBatchSamples(true)}
                busy={busy}
                error={error}
                activePresetId={activePresetId}
                sceneMode={sceneMode}
                onSceneModeChange={handleSceneModeChange}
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
            PDF_PATTERN.test(singleSource.fileName) && inspectBinaryFormat(singleSource.bytes, singleSource.fileName).code === 'PDF_FORMAT' ? (
              <PdfWorkspaceView
                source={singleSource}
                pack={pack}
                onReselect={() => setSingleSource(null)}
              />
            ) : (
              <SingleWorkspace
                calibration={calibration}
                key={singleSource.practice?.pack.name}
                source={singleSource}
                pack={singleSource.practice?.pack ?? pack}
                onAutoDetect={singleSource.practice ? undefined : handleSingleAutoDetect}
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
            <UploadPanel calibration={calibration} dateFormat={pack.dates.targetFormat}
              mode="single"
              onLoadPractice={loadPractice}
              busy={busy}
              error={error}
              activePresetId={activePresetId}
              sceneMode={sceneMode}
              onSceneModeChange={handleSceneModeChange}
              onFiles={(files) => void handleFiles(files)}
              onLoadDemo={handleLoadDemo}
              onLoadSample={handleLoadSample}
              onLoadV14Sample={(index) => void loadV14Sample(index)}
              onLoadV151Sample={(index) => void loadV151Sample(index)}
              onPickPreset={handlePresetChange}
              onOpenTemplateHub={() => setTemplateHubOpen(true)}
            />
          )}
        </Suspense>
      </main>

      <Suspense fallback={null}>
        {rulesOpen && <RuleDrawer
          open
          onApplyNotice={nav === 'student' && !practice ? (next, label, checklist) => {
            applyPack(next, null);
            clearRuleHash();
            setShareWarning(null);
            setSharedNotice({ label, presetId: basePresetId, checklist });
            setRulesOpen(false);
          } : undefined}
          onClose={() => setRulesOpen(false)}
          pack={pack}
          onPackChange={(next) => applyPack(next, null)}
          onReset={handleResetToPreset}
          onOpenCompiler={() => {
            setRulesOpen(false);
            setCompilerOpen(true);
          }}
          sceneMode={sceneMode}
          detectedPresetId={detectedPresetId}
          onSceneModeChange={handleSceneModeChange}
        />}

        {compilerOpen && <NoticeCompilerModal
          open
          onClose={() => setCompilerOpen(false)}
          basePack={pack}
          activePresetId={activePresetId}
          onApply={(next) => applyPack(next, null)}
          onResetToPreset={handleResetToPreset}
          onSwitchPreset={handlePresetChange}
        />}
      </Suspense>

      {(templateHubOpen || choosingBaseline) && (
        <Suspense fallback={null}>
          <TemplateHubModal
            open
            initialLibrary={choosingBaseline}
            onLoad={choosingBaseline ? undefined : (fileName, bytes) => {
              setReview(null);
              setSingleSource({ fileName, bytes, origin: 'upload' });
              setNav('student');
              setTemplateHubOpen(false);
            }}
            onCalibrate={(next) => {
              setBaseline(next);
              if (nav === 'home') setNav('student');
            }}
            onClose={() => { setTemplateHubOpen(false); setChoosingBaseline(false); }}
            onStartWithScenario={handleStartWithScenario}
          />
        </Suspense>
      )}
    </div>
  );
}
