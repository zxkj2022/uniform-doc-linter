import { useEffect, useMemo, useRef, useState, type MutableRefObject } from 'react';
import {
  BarChart3,
  Check,
  Copy,
  Download,
  FileCode2,
  FileSpreadsheet,
  Link2,
  Loader2,
  QrCode,
  RotateCcw,
  ShieldCheck,
  SlidersHorizontal,
  Upload,
  Users,
} from 'lucide-react';
import {
  auditBatchCrossFiles,
  computeStats,
  crossRiskMemberIds,
  downloadBlob,
  expandZip,
  extractNameFromFileName,
  type BatchItem,
  type RawFile,
} from '../core/batch';
import { SENSITIVE_ID_LABEL } from '../core/crossFileAudit';
import { detectBatchMajorityPreset, type BatchMajorityResult } from '../core/autoDetectPreset';
import { BATCH_DEMO_FILE_COUNT } from '../core/demoCatalog';
import type { ReviewMember } from './BatchWorkspace';
import { downloadAuditCsv } from '../core/csvExport';
import { describeTemplate, resolveNaming } from '../core/fileNaming';
import { humanizeDiagnostic } from '../core/humanize';
import { exportNoticeCard } from '../core/noticeCardExport';
import { applyRuleChanges, compileNoticeLocally, detectNoticeScenario } from '../core/noticeCompiler';
import { cleanNotice } from '../core/noticeExtraction';
import { maskFileName, maskValidationResult } from '../core/privacyMask';
import { generateQrSvg } from '../core/qrCode';
import { buildRuleOverrides, buildRuleShareUrl, parseRuleShareHash } from '../core/ruleShare';
import { NoticeImport } from './NoticeImport';
import { NoticeSamples } from './NoticeSamples';
import { CHECKLIST_GROUPS, emptyChecklist } from '../core/noticeChecklist';
import { yearMonthExample } from '../core/ruleEngine';
import { useBatch } from '../hooks/useBatch';
import { usePrivacyMask } from '../hooks/usePrivacyMask';
import { DEMO_NOTICES } from '../rules/demoNotices';
import { getPresetById } from '../rules/presets';
import type { ParsedDocx, RuleChangeItem, RulePack, SourceFile } from '../types';
import { Button, Segmented } from './ui';
import { CircularProgress } from './CircularProgress';
import { PrivacyMaskToggle } from './PrivacyMaskToggle';
import { useToast } from './Toast';
import { RosterExportPanel } from './RosterExportPanel';

const DOCX_PATTERN = /\.docx$/i;
const DOC_PATTERN = /\.doc$/i;
const PDF_PATTERN = /\.pdf$/i;
const ZIP_PATTERN = /\.zip$/i;

export interface AffairsDraft {
  noticeText: string;
  sampleIndex: number | null;
  publisher: string | null;
  disabledKeys: string[];
  edits: Record<string, string>;
  omitted: string[];
  noticeView: 'trace' | 'edit';
  applyStatus: string | null;
  pack: RulePack;
  basePresetId: string;
  compiled: ReturnType<typeof compileNoticeLocally>;
}

interface AffairsWorkspaceProps {
  draftRef: MutableRefObject<AffairsDraft | null>;
  pack: RulePack;
  /** 差异所相对的预设 ID（自定义编译后仍保留）。 */
  basePresetId: string;
  onApplyPack: (pack: RulePack) => void;
  onResetToPreset: () => void;
  onPresetChange: (presetId: string) => void;
  /** 从终审列表点进单人自查。 */
  onInspect: (source: SourceFile) => void;
  /** 进入「逐份键盘快审流」。 */
  onStartReview?: (members: ReviewMember[], index: number) => void;
  /** 一键载入演示数据。 */
  onLoadDemoFiles: () => Promise<RawFile[]>;
  /** 流 4：按本批文件的众数命中场景统一锁定尺子。 */
  onAutoDetect?: (result: BatchMajorityResult) => void;
}

interface BarDatum {
  code: string;
  headline: string;
  count: number;
}

async function copyText(text: string): Promise<boolean> {
  try {
    await navigator.clipboard.writeText(text);
    return true;
  } catch {
    const area = document.createElement('textarea');
    area.value = text;
    area.setAttribute('readonly', 'true');
    area.style.position = 'fixed';
    area.style.opacity = '0';
    document.body.appendChild(area);
    area.select();
    const ok = document.execCommand('copy');
    area.remove();
    return ok;
  }
}

function standardSummary(pack: RulePack): { label: string; value: string }[] {
  const naming = resolveNaming(pack);
  const longText = pack.fields
    .filter((field) => field.kind === 'longText')
    .map((field) => `「${field.label}」不少于 ${field.minLength ?? 0} 字`)
    .join('、');
  return [
    { label: '文件命名', value: describeTemplate(naming.tokens, naming.separator) },
    {
      label: '日期写法',
      value: `${pack.dates.targetFormat}（如 ${yearMonthExample(pack.dates.targetFormat)}）`,
    },
    { label: '字数要求', value: longText || '本表未设字数下限' },
    {
      label: '跨页',
      value: pack.layout.pageBreakSeverity === 'error' ? '严禁跨页（串页即报错）' : '跨页只提醒',
    },
    { label: '学号位数', value: pack.studentId.patternDescription },
    { label: '字体', value: `允许 ${pack.fonts.whitelist.length} 种公文字体` },
  ];
}

export function AffairsWorkspace({
  draftRef,
  pack,
  basePresetId,
  onApplyPack,
  onResetToPreset,
  onPresetChange,
  onInspect,
  onStartReview,
  onLoadDemoFiles,
  onAutoDetect,
}: AffairsWorkspaceProps) {
  const { masked } = usePrivacyMask();
  const detectedRef = useRef<BatchItem[] | null>(null);
  /* ---------------- 模块 A：发布标准 & 专属链接 ---------------- */
  const [saved] = useState(() => draftRef.current);
  const [noticeText, setNoticeText] = useState(saved?.noticeText ?? '');
  const [sampleIndex, setSampleIndex] = useState(saved?.sampleIndex ?? null);
  /** 被取消勾选的规则（按 patch 内容记忆，通知或规则包变化后依然准确）。 */
  const [disabledKeys, setDisabledKeys] = useState<string[]>(saved?.disabledKeys ?? []);
  const [publisher, setPublisher] = useState<string | null>(saved?.publisher ?? null);
  const [edits, setEdits] = useState<Record<string, string>>(saved?.edits ?? {});
  const [omitted, setOmitted] = useState<string[]>(saved?.omitted ?? []);
  const [shareUrl, setShareUrl] = useState<string | null>(null);
  const [shareStatus, setShareStatus] = useState<string | null>(null);
  const [applyStatus, setApplyStatus] = useState<string | null>(saved?.applyStatus ?? null);
  const projection = useRef<HTMLDialogElement>(null);
  const [inputMode, setInputMode] = useState<'file' | 'ocr' | 'samples'>(saved?.sampleIndex != null ? 'samples' : 'file');
  const [qrSvg, setQrSvg] = useState<string | null>(null);
  const [qrError, setQrError] = useState<string | null>(null);
  const [cardBusy, setCardBusy] = useState(false);
  const [cardStatus, setCardStatus] = useState<string | null>(null);
  /** 通知区视图：原文溯源高亮（默认）↔ 编辑通知原文。 */
  const [noticeView, setNoticeView] = useState<'trace' | 'edit'>(saved?.noticeView ?? 'trace');
  /** 双向高亮：当前悬停的规则 ID（原文片段 ↔ 规则卡片）。 */
  const [hoveredChangeId, setHoveredChangeId] = useState<string | null>(null);
  const snippetRefs = useRef(new Map<string, HTMLElement>());
  const cardRefs = useRef(new Map<string, HTMLLIElement>());
  const { toast } = useToast();
  /** 拖拽进入上传区时的柔和吸附反馈。 */
  const [dragging, setDragging] = useState(false);
  /** 第二步卡片：写入成功后平滑滚动 + 轻量高亮边框。 */
  const secondStepRef = useRef<HTMLDivElement>(null);
  const [secondStepHighlight, setSecondStepHighlight] = useState(false);

  const compiled = useMemo(() => saved?.pack === pack && saved.noticeText === noticeText
    ? saved.compiled : compileNoticeLocally(noticeText, pack), [saved, noticeText, pack]);

  // 仅在当前页面会话中保留草稿，不把通知、学生文件或截图写入浏览器存储。
  useEffect(() => {
    draftRef.current = noticeText || publisher ? {
      noticeText, sampleIndex, publisher, disabledKeys, edits, omitted, noticeView, applyStatus,
      pack, basePresetId, compiled,
    } : null;
  }, [draftRef, noticeText, sampleIndex, publisher, disabledKeys, edits, omitted, noticeView, applyStatus, pack, basePresetId, compiled]);

  const patches: RuleChangeItem[] = useMemo(
    () =>
      compiled.changes.map((change) => ({
        ...change,
        enabled: !disabledKeys.includes(JSON.stringify(change.patch)),
      })),
    [compiled, disabledKeys],
  );

  // 明确指定当前日期格式仍需锁定推断，但不属于可见的格式变更。
  const changes = useMemo(() => patches.filter(change => change.beforeValue !== change.afterValue), [patches]);
  const collegeLabel = publisher ?? compiled.publisher;
  const handleNotice = (value: string, label?: string, index: number | null = null): void => {
    setSampleIndex(index);
    setPublisher(label ?? null);
    setEdits({});
    setOmitted([]);
    setDisabledKeys([]);
    setNoticeText(value);
    setApplyStatus(null);
    // 粘贴 / 编辑原文时直接进入编辑视图，方便继续改。
    setNoticeView('edit');
  };

  const handleSample = (text: string, label: string, index?: number): void => {
    const scenario = detectNoticeScenario(cleanNotice(text));
    if (scenario && scenario.presetId !== basePresetId) onPresetChange(scenario.presetId);
    handleNotice(text, label, index);
  };

  /** 载入演示通知：直接进入「原文溯源高亮视图」，一眼看到命中片段。 */
  const handleDemoNotice = (value: string): void => {
    handleNotice(value);
    setNoticeView('trace');
  };

  /**
   * 原文溯源高亮视图：把每条命中规则的 `matchedSnippet` 在通知原文里
   * 渲染成可交互高亮片段（重叠时取先出现的那一条）。
   */
  const traceSegments = useMemo(() => {
    const marks: { start: number; end: number; id: string }[] = [];
    for (const change of changes) {
      const snippet = change.matchedSnippet;
      if (!snippet) continue;
      let from = 0;
      for (;;) {
        const index = noticeText.indexOf(snippet, from);
        if (index === -1) break;
        marks.push({ start: index, end: index + snippet.length, id: change.id });
        from = index + snippet.length;
      }
    }
    marks.sort((a, b) => a.start - b.start || b.end - a.end);

    const segments: { text: string; id: string | null }[] = [];
    let cursor = 0;
    for (const mark of marks) {
      if (mark.start < cursor) continue;
      if (mark.start > cursor) {
        segments.push({ text: noticeText.slice(cursor, mark.start), id: null });
      }
      segments.push({ text: noticeText.slice(mark.start, mark.end), id: mark.id });
      cursor = mark.end;
    }
    if (cursor < noticeText.length) {
      segments.push({ text: noticeText.slice(cursor), id: null });
    }
    return segments;
  }, [noticeText, changes]);

  // 悬停右侧规则卡 → 左侧命中原文片段轻滚入视口；反向悬停片段 → 右侧规则卡同步入视口。
  useEffect(() => {
    if (!hoveredChangeId) return;
    snippetRefs.current.get(hoveredChangeId)?.scrollIntoView({
      behavior: 'smooth',
      block: 'nearest',
    });
    cardRefs.current.get(hoveredChangeId)?.scrollIntoView({
      behavior: 'smooth',
      block: 'nearest',
    });
  }, [hoveredChangeId]);

  const handleToggle = (id: string): void => {
    const target = changes.find((change) => change.id === id);
    if (!target) return;
    const key = JSON.stringify(target.patch);
    setApplyStatus(null);
    setDisabledKeys((prev) => (prev.includes(key) ? prev.filter((item) => item !== key) : [...prev, key]));
  };

  const enabledCount = changes.filter((change) => change.enabled).length;

  const compiledPack = useMemo(() => {
    if (!patches.some(change => change.enabled)) return { pack: null, error: null };
    try {
      return { pack: applyRuleChanges(pack, patches), error: null };
    } catch (error) {
      return {
        pack: null,
        error: error instanceof Error ? error.message : '编译结果不是合法规则包',
      };
    }
  }, [patches, pack]);

  const handleApply = (): void => {
    if (compiledPack.pack) onApplyPack(compiledPack.pack);
    setApplyStatus(`已确认 ${enabledCount} 条格式规则和 ${itemCount} 条核对提醒`);
    toast('已确认本院标准，可生成专属链接', 'success');

    // 步骤衔接：写入成功后平滑滚动到第二步，并给卡片约 1.2s 轻量高亮边框反馈。
    const reduce = window.matchMedia?.('(prefers-reduced-motion: reduce)').matches ?? false;
    secondStepRef.current?.scrollIntoView({ behavior: reduce ? 'auto' : 'smooth', block: 'start' });
    setSecondStepHighlight(true);
    window.setTimeout(() => setSecondStepHighlight(false), 1200);
  };

  const checklist = useMemo(() => {
    const result = emptyChecklist();
    for (const { key } of CHECKLIST_GROUPS) {
      compiled.checklist[key].forEach((item, index) => {
        const id = `${key}-${index}`;
        const value = (edits[id] ?? item).trim();
        if (!omitted.includes(id) && value) result[key].push(value);
      });
    }
    return result;
  }, [compiled, edits, omitted]);
  const itemCount = Object.values(checklist).flat().length;
  useEffect(() => {
    setShareStatus(null);
    setShareUrl(null);
    setCardStatus(null);
  }, [pack, collegeLabel, checklist, changes]);

  const handleGenerateLink = (): void => {
    try {
      const url = buildRuleShareUrl(
        { pack: compiledPack.pack ?? pack, presetId: basePresetId, label: collegeLabel, checklist },
        window.location.href,
      );
      const decoded = parseRuleShareHash(new URL(url).hash);
      if (decoded.status !== 'ok') throw new Error('链接校验失败，请检查格式要求');
      const saved = Object.values(decoded.rule.checklist ?? {}).flat().length;
      setShareUrl(url);
      setShareStatus(saved < itemCount
        ? `已生成链接，去重并精简至 ${saved} / ${itemCount} 项。请核对下方清单，必要时缩短内容后重新生成。`
        : '专属自查链接已生成，发到班级群即可全院统一尺子');
    } catch (error) {
      setShareUrl(null);
      setShareStatus(error instanceof Error ? error.message : '链接生成失败');
    }
  };

  const handleCopyLink = async (): Promise<void> => {
    if (!shareUrl) return;
    const ok = await copyText(shareUrl);
    setShareStatus(ok ? '专属链接已复制到剪贴板' : '复制失败，请手动选中复制');
  };

  /* ---------------- 真实可扫二维码（按需生成，零外链） ---------------- */

  useEffect(() => {
    if (!shareUrl) {
      setQrSvg(null);
      setQrError(null);
      return;
    }
    let cancelled = false;
    generateQrSvg(shareUrl, { margin: 2 })
      .then((svg) => {
        if (!cancelled) {
          setQrSvg(svg);
          setQrError(null);
        }
      })
      .catch((error: unknown) => {
        if (!cancelled) {
          setQrSvg(null);
          setQrError(error instanceof Error ? error.message : '二维码生成失败');
        }
      });
    return () => {
      cancelled = true;
    };
  }, [shareUrl]);

  const qrDataUrl = useMemo(
    () => (qrSvg ? `data:image/svg+xml;charset=utf-8,${encodeURIComponent(qrSvg)}` : null),
    [qrSvg],
  );

  const basePreset = getPresetById(basePresetId);
  const overrides = useMemo(
    () => (basePreset ? buildRuleOverrides(basePreset.pack, pack) : {}),
    [basePreset, pack],
  );
  const overrideCount = Object.keys(overrides).length;
  const summary = useMemo(() => standardSummary(pack), [pack]);

  const handleDownloadCard = async (): Promise<void> => {
    if (!shareUrl) return;
    setCardBusy(true);
    setCardStatus(null);
    try {
      const rules = summary.slice(0, 4).map((row) => `${row.label}：${row.value}`);
      const scenario = basePreset?.scenario ?? pack.name;
      const card = await exportNoticeCard({
        title: `${collegeLabel.trim() || '本院学工办'} · 提交前自查规范`,
        scenario,
        rules,
        url: shareUrl,
      });
      downloadBlob(card.blob, card.fileName);
      setCardStatus(`已保存 ${card.fileName}（${card.width}×${card.height} · 2x 高清）`);
    } catch (error) {
      setCardStatus(error instanceof Error ? error.message : '通知卡片生成失败');
    } finally {
      setCardBusy(false);
    }
  };

  /* ---------------- 模块 B：院级批量终审 & 导出台账 ---------------- */
  const [files, setFiles] = useState<RawFile[]>([]);
  const [uploadError, setUploadError] = useState<string | null>(null);
  const [loadingDemo, setLoadingDemo] = useState(false);
  const [exportStatus, setExportStatus] = useState<string | null>(null);
  const [rosterOpen, setRosterOpen] = useState(false);
  const inputRef = useRef<HTMLInputElement>(null);

  const { items, busy } = useBatch(files, pack);
  const stats = useMemo(() => computeStats(items), [items]);

  /** 流 4：整批文件解析完成后做一次众数场景识别，统一锁定本批尺子。 */
  useEffect(() => {
    if (!onAutoDetect || items.length === 0) return;
    if (detectedRef.current === items) return;
    detectedRef.current = items;
    const docs = items
      .map((item) => item.parsed)
      .filter((doc): doc is ParsedDocx => doc !== null);
    onAutoDetect(detectBatchMajorityPreset(docs));
  }, [items, onAutoDetect]);

  /** 跨文件撞号 + 理由雷同风控（纯前端本地比对）。 */
  const crossAudit = useMemo(() => auditBatchCrossFiles(items), [items]);
  const crossRisk = useMemo(() => crossRiskMemberIds(crossAudit), [crossAudit]);
  const reviewMembers = useMemo<ReviewMember[]>(
    () =>
      items.map((item) => ({
        fileName: item.fileName,
        bytes: item.bytes,
        passed: item.result?.passed ?? false,
      })),
    [items],
  );

  /** 展示层脱敏副本：仅用于终审明细列表；导出与修复始终走真实 `items`。 */
  const displayItems = useMemo<BatchItem[]>(() => {
    if (!masked) return items;
    return items.map((item) => {
      const realName =
        item.result?.fields.name?.value?.trim() || extractNameFromFileName(item.fileName);
      return {
        ...item,
        fileName: maskFileName(item.fileName, realName),
        result: item.result ? maskValidationResult(item.result) : null,
      };
    });
  }, [items, masked]);

  const bars: BarDatum[] = useMemo(() => {
    const counts = new Map<string, { count: number; headline: string }>();
    for (const item of items) {
      for (const diagnostic of item.result?.diagnostics ?? []) {
        if (diagnostic.severity !== 'error') continue;
        const existing = counts.get(diagnostic.code);
        if (existing) {
          existing.count += 1;
          continue;
        }
        counts.set(diagnostic.code, {
          count: 1,
          headline: humanizeDiagnostic(diagnostic, pack).headline,
        });
      }
    }
    return [...counts.entries()]
      .map(([code, value]) => ({ code, headline: value.headline, count: value.count }))
      .sort((a, b) => b.count - a.count)
      .slice(0, 6);
  }, [items, pack]);

  const maxBar = bars.length > 0 ? bars[0].count : 1;

  const handleFiles = async (picked: File[]): Promise<void> => {
    setUploadError(null);
    setExportStatus(null);
    try {
      const collected: RawFile[] = [];
      for (const file of picked) {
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
        setUploadError('未找到材料，请拖入 .docx / .doc / .pdf 文件或包含材料的 .zip 压缩包');
        return;
      }
      setFiles(collected);
    } catch (error) {
      setUploadError(error instanceof Error ? error.message : '文件读取失败');
    }
  };

  const handleLoadDemo = async (): Promise<void> => {
    setLoadingDemo(true);
    setUploadError(null);
    setExportStatus(null);
    try {
      setFiles(await onLoadDemoFiles());
    } catch (error) {
      setUploadError(error instanceof Error ? error.message : '演示数据生成失败');
    } finally {
      setLoadingDemo(false);
    }
  };

  const handleExportCsv = (): void => {
    if (items.length === 0) return;
    const name = downloadAuditCsv(items, pack);
    setExportStatus(`已导出 ${name}（${items.length} 条记录）`);
    toast(`已导出审核台账 · ${items.length} 条记录`, 'success');
  };

  return (
    <div className="mx-auto w-full max-w-[1200px] px-4 py-6 sm:px-6 sm:py-8">
      <header className="flex flex-wrap items-start gap-3">
        <span className="mt-1 h-1.5 w-10 rounded-full bg-accent" aria-hidden />
        <div className="min-w-0">
          <h1 className="text-xl font-semibold tracking-tight text-ink sm:text-2xl">
            学工部 / 辅导员工作台
          </h1>
          <p className="mt-1.5 max-w-2xl text-sm leading-relaxed text-muted">
            定规矩 → 发全院 → 终审归档，一站式走完。粘贴群通知就能生成本院标准，发一个链接让全院学生用同一把尺子自查。
          </p>
        </div>
        <span className="ml-auto inline-flex items-center gap-1.5 rounded-full border border-pass/25 bg-pass/[0.08] px-3 py-1.5 text-2xs font-medium text-pass">
          <ShieldCheck className="h-3.5 w-3.5" strokeWidth={1.75} aria-hidden />
          学生文档不出本机
        </span>
      </header>

      {/* ================= 模块 A ================= */}
      <section aria-label="发布本院检查标准" className="mt-6 grid gap-4 lg:grid-cols-12">
        {/* ---------------- 左：通知原文（溯源高亮视图 ↔ 编辑原文） ---------------- */}
        <div className="card-surface min-w-0 p-4 sm:p-5 lg:col-span-6">
          <div className="flex flex-wrap items-center gap-2">
            <FileCode2 className="h-4 w-4 text-accent" strokeWidth={1.75} aria-hidden />
            <h2 className="text-sm font-semibold text-ink">第一步 · 导入通知，生成本院标准</h2>
          </div>
          <div className="my-4 [&>div]:!w-full [&_button]:min-h-9 [&_button]:!flex-1 [&_button]:!px-1 max-sm:[&_button]:text-[11px] max-[370px]:[&_button]:whitespace-normal">
            <Segmented ariaLabel="通知输入方式" size="sm" value={inputMode} onChange={setInputMode} options={[
              { value: 'file', label: '粘贴 / 上传通知' },
              { value: 'ocr', label: '截图离线 OCR' },
              { value: 'samples', label: '26 份官方样例库' },
            ]} />
          </div>
          <NoticeImport mode={inputMode} onModeChange={setInputMode} onText={handleNotice} noticeText={noticeText} />
          <div hidden={inputMode !== 'samples'}>
            <NoticeSamples noticeText={noticeText} sampleIndex={sampleIndex} onLoad={handleSample} onClear={() => handleNotice('')} />
            <div className="mt-3 flex flex-wrap gap-1.5">
              {DEMO_NOTICES.map((notice) => (
                <Button key={notice.id} size="sm" onClick={() => handleDemoNotice(notice.text)}>
                  {notice.buttonLabel}
                </Button>
              ))}
            </div>
          </div>
          {(inputMode === 'file' || noticeText) && <>
          <div className="mt-3 flex flex-wrap items-center gap-2 border-t border-line pt-3">
            <span className="text-xs font-medium text-ink">通知原文</span>
            <button
              type="button"
              onClick={() => setNoticeView((view) => (view === 'trace' ? 'edit' : 'trace'))}
              className="ml-auto rounded-full border border-line bg-surface px-2.5 py-1 text-2xs font-medium text-ink transition-transform transition-colors duration-150 hover:border-accent/40 active:scale-[0.98]"
            >
              {noticeView === 'trace' ? '编辑通知原文' : '查看原文溯源'}
            </button>
          </div>

          {noticeView === 'edit' || noticeText.trim() === '' ? (
            <>
              <label htmlFor="affairs-notice" className="mt-2 block text-2xs text-muted">
                粘贴通知或校对识别结果，修改后自动更新格式、日期、资格和材料要求。
              </label>
              <textarea
                id="affairs-notice"
                value={noticeText}
                onChange={(event) => handleNotice(event.target.value)}
                placeholder="例如：电子版统一命名为 班级-学号-姓名-表名；出生年月统一用 2005年04月；申请理由不少于 200 字；表格严禁跨页。"
                spellCheck={false}
                className="thin-scroll mt-2 min-h-[150px] w-full resize-y rounded-lg border border-line bg-canvas p-3 text-xs leading-relaxed text-ink placeholder:text-muted focus:border-accent focus:bg-surface"
              />
            </>
          ) : (
            <div className="thin-scroll mt-2 min-h-[150px] max-h-[260px] overflow-y-auto rounded-lg border border-line bg-canvas p-3 text-xs leading-relaxed text-ink">
              {traceSegments.map((segment, index) =>
                segment.id === null ? (
                  <span key={`plain-${index}`}>{segment.text}</span>
                ) : (
                  <mark
                    key={`hit-${segment.id}-${index}`}
                    ref={(node) => {
                      if (node) snippetRefs.current.set(segment.id as string, node);
                      else snippetRefs.current.delete(segment.id as string);
                    }}
                    onMouseEnter={() => setHoveredChangeId(segment.id)}
                    onMouseLeave={() => setHoveredChangeId(null)}
                    className={`cursor-pointer rounded-sm px-0.5 transition-colors duration-150 ${
                      hoveredChangeId === segment.id
                        ? 'bg-accent/20 text-ink'
                        : 'bg-accent/[0.08] text-ink'
                    }`}
                  >
                    {segment.text}
                  </mark>
                ),
              )}
            </div>
          )}

          {noticeText && <p className="mt-2 text-2xs leading-relaxed text-subtle">
            悬停右侧任意规则，左侧命中的原文片段会实时亮起；反向悬停原文片段，右侧对应规则同步高亮。
          </p>}
          </>}
        </div>

        {/* ---------------- 右：解析出的规则卡片 ---------------- */}
        <div className="card-surface min-w-0 p-4 sm:p-5 lg:col-span-6">
          <div className="flex items-center gap-2">
            <SlidersHorizontal className="h-4 w-4 text-accent" strokeWidth={1.75} aria-hidden />
            <h2 className="text-sm font-semibold text-ink">识别出的检查要求</h2>
            <span className="tabular ml-auto font-mono text-xs text-muted">
              已选 {enabledCount + itemCount} 条
            </span>
          </div>

          {compiled.suggestedPresetId && (
            <p className="mt-3 flex flex-wrap items-center gap-2 rounded-lg bg-canvas px-3 py-2 text-xs text-muted">
              识别场景 · {getPresetById(compiled.suggestedPresetId)?.scenario}
              {compiled.suggestedPresetId !== basePresetId && (
                <button type="button" onClick={() => onPresetChange(compiled.suggestedPresetId!)} className="font-medium text-accent hover:underline">切换到此预设</button>
              )}
            </p>
          )}
          {!noticeText.trim() ? (
            <section className="mt-4 rounded-xl border border-dashed border-muted/40 bg-canvas/60 p-3 text-xs text-muted sm:p-4" aria-label="四维编译示例">
              <h3 className="inline-flex rounded-md bg-instrument px-2 py-1 text-2xs font-medium text-ink">示例预览 · 导入通知后自动替换</h3>
              <p className="mt-3 leading-6">“请专业排名前 10% 的同学于 10 月 19 日 17:00 前提交申请表和成绩单，出生年月统一写成 YYYY.MM。”</p>
              <dl className="mt-2 divide-y divide-line">
                {[
                  ['格式规范', '出生年月统一为 YYYY.MM'],
                  ['时间节点', '10 月 19 日 17:00 前提交'],
                  ['资格条件', '专业排名前 10%'],
                  ['材料清单', '申请表、成绩单'],
                ].map(([label, example]) => (
                  <div key={label} className="flex items-baseline gap-5 py-3">
                    <dt className="shrink-0 font-medium">{label}</dt><dd>{example}</dd>
                  </div>
                ))}
              </dl>
              <p className="mt-3 text-muted">导入通知后，可逐项核对并选择分享给学生的要求。</p>
            </section>
          ) : <h3 className="mt-4 text-xs font-semibold text-ink">格式规范</h3>}
          {changes.length === 0 ? (
            noticeText.trim() && <p className="mt-3 text-2xs leading-relaxed text-muted">没有需要改写的格式规则，沿用当前预设。</p>
          ) : (
            <ul aria-label="格式变更" className="mt-3 space-y-2">
              {changes.map((change) => {
                const active = hoveredChangeId === change.id;
                return (
                  <li
                    key={change.id}
                    ref={(node) => {
                      if (node) cardRefs.current.set(change.id, node);
                      else cardRefs.current.delete(change.id);
                    }}
                    onMouseEnter={() => setHoveredChangeId(change.id)}
                    onMouseLeave={() => setHoveredChangeId(null)}
                    className={`rounded-lg border px-3 py-2.5 transition-colors duration-150 ${
                      active ? 'border-accent bg-accent/[0.05]' : 'border-line bg-canvas'
                    }`}
                  >
                    <label className="flex cursor-pointer items-start gap-2.5">
                      <input
                        type="checkbox"
                        checked={change.enabled}
                        onChange={() => handleToggle(change.id)}
                        className="mt-0.5 h-4 w-4 shrink-0 accent-accent"
                      />
                      <span className="min-w-0 flex-1">
                        <span className="flex flex-wrap items-center gap-2">
                          <span className="text-sm font-medium text-ink">{change.label}</span>
                        </span>
                        <span className="mt-1 flex flex-wrap items-center gap-1.5 font-mono text-2xs">
                          <span className="break-all text-muted line-through">
                            {change.beforeValue}
                          </span>
                          <span className="text-muted" aria-hidden>
                            →
                          </span>
                          <span className="break-all font-medium text-accent">
                            {change.afterValue}
                          </span>
                        </span>
                        <span className="mt-1 block border-l-2 border-line pl-2 text-2xs leading-relaxed text-muted">
                          命中原文：{change.matchedSnippet}
                        </span>
                      </span>
                    </label>
                  </li>
                );
              })}
            </ul>
          )}

          {noticeText.trim() && (
            <div className="mt-4 space-y-2" aria-label="通知要点确认">
              <p className="text-xs leading-5 text-muted">勾选要分享的提醒，点击文字可微调。以下要点只供核对，不参与评分。</p>
              {CHECKLIST_GROUPS.map(({ key, label }) => {
                const values = compiled.checklist[key];
                if (key === 'other' && !values.length) return null;
                return (
                  <section key={key} aria-label={label} className="rounded-xl border border-line bg-surface p-3">
                    <h3 className="flex items-center justify-between gap-2 text-xs font-semibold text-ink">
                      {label}
                      <span className="font-mono font-normal tabular-nums text-muted">{checklist[key].length} / {values.length}</span>
                    </h3>
                    {key === 'dates' && values.some((item) => /申请时间|签名|签字/.test(item)) && (
                      <p className="mt-2 rounded-md bg-accent/5 px-2 py-1 text-xs text-accent">校对提醒 · 请核对表中申请和签字日期</p>
                    )}
                    {!values.length && <p className="mt-2 text-xs text-muted">未识别到明确要求</p>}
                    {values.map((value, index) => {
                      const id = `${key}-${index}`;
                      const name = `${label}第 ${index + 1} 项`;
                      const text = edits[id] ?? value;
                      return (
                        <div key={id} className="mt-1.5 flex min-w-0 items-start gap-2">
                          <input type="checkbox" className="mt-2 shrink-0 accent-accent" aria-label={`分享${name}`} checked={!omitted.includes(id)}
                            onChange={(event) => {
                              setApplyStatus(null);
                              setOmitted(event.target.checked ? omitted.filter((item) => item !== id) : [...omitted, id]);
                            }} />
                          <textarea value={text} rows={Math.ceil(text.length / 25) || 1} maxLength={80} aria-label={name}
                            onChange={(event) => { setApplyStatus(null); setEdits({ ...edits, [id]: event.target.value }); }}
                            className="min-w-0 flex-1 resize-none [field-sizing:content] rounded-md border border-transparent bg-canvas px-2 py-1 text-xs leading-5 text-ink hover:border-line focus:border-accent focus:bg-surface" />
                        </div>
                      );
                    })}
                  </section>
                );
              })}
            </div>
          )}
          <div className="mt-4 flex flex-wrap items-center gap-2">
            <Button
              variant="primary"
              onClick={handleApply}
              disabled={enabledCount + itemCount === 0 || !!compiledPack.error}
              icon={<Check className="h-4 w-4" strokeWidth={1.75} aria-hidden />}
            >
              写入本院标准（已选 {enabledCount + itemCount} 条）
            </Button>
            <Button
              onClick={() => { setApplyStatus(null); onResetToPreset(); }}
              icon={<RotateCcw className="h-4 w-4" strokeWidth={1.75} aria-hidden />}
            >
              恢复预设默认
            </Button>
            {applyStatus && <span className="text-2xs text-pass">{applyStatus}</span>}
            {compiledPack.error && (
              <span role="alert" className="text-2xs text-error">
                {compiledPack.error}
              </span>
            )}
          </div>
          {compiled.notes.length > 0 && (
            <p className="mt-3 text-2xs leading-relaxed text-muted">
              未映射片段：{compiled.notes.join('；')}
            </p>
          )}
        </div>

        <div
          ref={secondStepRef}
          className={`card-surface flex flex-col p-5 transition-shadow duration-150 lg:col-span-12 ${
            secondStepHighlight ? 'ring-2 ring-accent' : ''
          }`}
        >
          <div className="flex items-center gap-2">
            <Link2 className="h-4 w-4 text-accent" strokeWidth={1.75} aria-hidden />
            <h2 className="text-sm font-semibold text-ink">第二步 · 生成本院专属自查链接</h2>
          </div>

          <p className="mt-2 text-2xs leading-relaxed text-muted">
            链接把「本院标准」直接编码在网址里，不需要服务器。学生打开就自动切到学生自查，并套用你的标准。
          </p>

          <dl className="mt-3 grid grid-cols-[76px_1fr] gap-x-3 gap-y-1.5 rounded-lg border border-line bg-canvas px-3 py-3 text-2xs">
            {summary.map((row) => (
              <div key={row.label} className="contents">
                <dt className="text-muted">{row.label}</dt>
                <dd className="break-words text-ink">{row.value}</dd>
              </div>
            ))}
          </dl>

          <p className="mt-2 text-2xs text-muted">
            相对「{basePreset?.scenario ?? basePresetId}」预设已定制 {overrideCount} 项
            {basePreset && (
              <button
                type="button"
                onClick={() => onPresetChange(basePreset.id)}
                className="ml-1 font-medium text-accent underline-offset-2 hover:underline"
              >
                换一套预设打底
              </button>
            )}
          </p>

          <label htmlFor="affairs-college" className="mt-3 block text-2xs text-muted">
            学院 / 学工办名称（可选，会显示在学生端顶部提示条）
          </label>
          <input
            id="affairs-college"
            type="text"
            value={collegeLabel}
            maxLength={40}
            onChange={(event) => setPublisher(event.target.value)}
            placeholder="例如：机电学院学工办"
            className="mt-1 w-full rounded-lg border border-line bg-canvas px-3 py-2 text-xs text-ink placeholder:text-muted focus:border-accent focus:bg-surface"
          />

          <div role="group" aria-label="分享专属链接" className="mt-3 grid items-center gap-2 max-sm:[&>button]:min-h-[42px] sm:flex sm:flex-wrap">
            <Button
              variant={shareUrl ? 'ghost' : 'primary'}
              disabled={!!compiledPack.error}
              onClick={handleGenerateLink}
              icon={<Link2 className="h-4 w-4" strokeWidth={1.75} aria-hidden />}
            >
              {shareUrl ? '重新生成' : '生成本院专属自查链接'}
            </Button>
            {shareUrl && (
              <Button variant="primary" className="order-first"
                onClick={() => void handleCopyLink()}
                icon={<Copy className="h-4 w-4" strokeWidth={1.75} aria-hidden />}
              >
                复制专属链接
              </Button>
            )}
            {shareUrl && (
              <Button
                onClick={() => void handleDownloadCard()}
                disabled={cardBusy}
                icon={
                  cardBusy ? (
                    <Loader2 className="h-4 w-4 animate-spin" strokeWidth={1.75} aria-hidden />
                  ) : (
                    <Download className="h-4 w-4" strokeWidth={1.75} aria-hidden />
                  )
                }
              >
                下载通知卡片 (.png)
              </Button>
            )}
          </div>

          {shareUrl && (
            <div className="mt-3">
              <label htmlFor="affairs-share-url" className="block text-2xs text-muted">
                专属链接（可发到班级群 / 公众号）
              </label>
              <input
                id="affairs-share-url"
                type="text"
                readOnly
                value={shareUrl}
                onFocus={(event) => event.currentTarget.select()}
                className="mt-1 w-full rounded-lg border border-line bg-canvas px-3 py-2 font-mono text-2xs text-ink"
              />
              <a
                href={shareUrl}
                target="_blank"
                rel="noreferrer"
                className="mt-2 inline-block text-2xs font-medium text-accent underline-offset-2 hover:underline"
              >
                在新标签页验证学生端效果
              </a>
            </div>
          )}

          {/* 真实可扫二维码实时预览：可直接投影到班会 PPT */}
          {shareUrl && (
            <div className="mt-3 rounded-lg border border-line bg-canvas p-3">
              <p className="flex items-center gap-1.5 text-2xs font-medium text-ink">
                <QrCode className="h-3.5 w-3.5 text-accent" strokeWidth={1.75} aria-hidden />
                真实可扫二维码（可直接投影到班会 PPT）
              </p>
              {qrDataUrl ? (
                <>
                  <img src={qrDataUrl} alt="本院专属自查链接二维码" width={168} height={168}
                    className="mx-auto mt-2 block h-[168px] w-[168px] rounded-md bg-white p-1" />
                  <button type="button" className="mx-auto mt-1 block rounded-lg px-3 py-2 text-xs font-medium text-accent hover:bg-accent/5"
                    onClick={() => projection.current?.showModal()}>放大投影</button>
                  <dialog ref={projection} aria-label="二维码投影" className="m-auto max-h-[96dvh] max-w-[96vw] rounded-xl bg-surface p-4 shadow-drawer backdrop:bg-scrim/60"
                    onClick={event => { if (event.target === event.currentTarget) projection.current?.close(); }}>
                    <div className="flex items-center justify-between gap-4 text-sm text-ink">
                      <strong>{collegeLabel || '本院'} · 扫码进入学生自查</strong>
                      <button type="button" className="shrink-0 rounded-md px-3 py-2 text-xs hover:bg-instrument" onClick={() => projection.current?.close()}>关闭投影</button>
                    </div>
                    <img src={qrDataUrl} alt="放大的学生自查二维码" className="mx-auto size-[min(84vw,78dvh)]" />
                  </dialog>
                </>
              ) : (
                <p className="mt-2 text-2xs text-muted">
                  {qrError ?? '正在本地生成二维码…'}
                </p>
              )}
              <p className="mt-2 text-center text-2xs leading-relaxed text-muted">
                手机扫码即进入学生自查 · 纯浏览器本地运行，文件不出本机
              </p>
            </div>
          )}

          {shareStatus && <p className="mt-3 text-2xs text-muted">{shareStatus}</p>}
          {cardStatus && <p className="mt-2 text-2xs text-pass">{cardStatus}</p>}
        </div>
      </section>

      {/* ================= 模块 B ================= */}
      <section aria-label="院级批量终审" className="card-surface mt-6 p-5">
        <div className="flex flex-wrap items-center gap-2">
          <Users className="h-4 w-4 text-accent" strokeWidth={1.75} aria-hidden />
          <h2 className="text-sm font-semibold text-ink">第三步 · 院级批量终审与导出审核台账</h2>
          <div className="ml-auto grid w-full grid-cols-1 items-center gap-2 max-sm:[&>button]:min-h-[42px] sm:flex sm:w-auto sm:flex-wrap">
            <Button
              size="sm"
              onClick={() => inputRef.current?.click()}
              icon={<Upload className="h-3.5 w-3.5" strokeWidth={1.75} aria-hidden />}
            >
              选择材料 / .zip
            </Button>
            <Button
              size="sm"
              onClick={() => void handleLoadDemo()}
              disabled={loadingDemo || busy}
              icon={
                loadingDemo ? (
                  <Loader2 className="h-3.5 w-3.5 animate-spin" strokeWidth={1.75} aria-hidden />
                ) : undefined
              }
            >
              一键载入演示数据（{BATCH_DEMO_FILE_COUNT} 份）
            </Button>
            <Button
              size="sm"
              variant="primary"
              onClick={handleExportCsv}
              disabled={busy || items.length === 0}
              icon={<FileSpreadsheet className="h-3.5 w-3.5" strokeWidth={1.75} aria-hidden />}
            >
              导出审核台账 .csv
            </Button>
            <Button
              size="sm"
              variant="primary"
              onClick={() => setRosterOpen(true)}
              disabled={busy || items.length === 0}
              icon={<FileSpreadsheet className="h-3.5 w-3.5" strokeWidth={1.75} aria-hidden />}
            >
              一键汇总成花名册 (.xlsx / .csv)
            </Button>
            {files.length > 0 && (
              <Button
                size="sm"
                variant="ghost"
                onClick={() => {
                  setFiles([]);
                  setExportStatus(null);
                }}
              >
                清空
              </Button>
            )}
            {items.length > 0 && <PrivacyMaskToggle className="ml-auto" />}
          </div>
          <input
            ref={inputRef}
            type="file"
            accept=".docx,.doc,.pdf,.zip"
            multiple
            className="hidden"
            onChange={(event) => {
              const picked = Array.from(event.target.files ?? []);
              if (picked.length > 0) void handleFiles(picked);
              event.target.value = '';
            }}
          />
        </div>

        <div
          onDragOver={(event) => {
            event.preventDefault();
            setDragging(true);
          }}
          onDragLeave={() => setDragging(false)}
          onDrop={(event) => {
            event.preventDefault();
            setDragging(false);
            const dropped = Array.from(event.dataTransfer.files);
            if (dropped.length > 0) void handleFiles(dropped);
          }}
          className={`mt-3 rounded-lg border border-dashed px-4 py-6 text-center transition-transform transition-colors duration-150 ${
            dragging
              ? 'scale-[1.01] border-accent bg-accent/[0.05]'
              : 'border-line bg-canvas'
          }`}
        >
          <p className="text-sm font-medium text-ink">
            把全院材料或整个年级的 .zip 压缩包拖到这里
          </p>
          <p className="mt-1 text-2xs text-muted">
            支持 .docx / .doc / .pdf / .zip；混入的老版 .doc 会进入退回清单，.pdf 终稿只做只读复核
          </p>
        </div>

        {uploadError && (
          <p role="alert" className="mt-3 rounded-lg border border-error/30 bg-error/5 px-3 py-2 text-xs text-error">
            {uploadError}
          </p>
        )}
        {exportStatus && <p className="mt-3 text-2xs text-pass">{exportStatus}</p>}

        {items.length > 0 && (
          <>
            <div className="mt-5 grid grid-cols-2 gap-3 sm:grid-cols-4">
              <div className="border-l border-line pl-3">
                <span className="text-2xs text-subtle">终审份数</span>
                <p className="tabular mt-1 text-2xl font-semibold text-ink">{stats.total}</p>
              </div>
              <div className="border-l border-line pl-3">
                <span className="text-2xs text-subtle">一次通过</span>
                <p className="tabular mt-1 text-2xl font-semibold text-pass">{stats.passed}</p>
              </div>
              <div className="border-l border-line pl-3">
                <span className="text-2xs text-subtle">需退回修改</span>
                <p className="tabular mt-1 text-2xl font-semibold text-error">{stats.rejected}</p>
              </div>
              <div className="flex items-center gap-3 border-l border-line pl-3">
                <CircularProgress
                  value={stats.complianceRate}
                  size={52}
                  strokeWidth={3}
                  tone={stats.complianceRate >= 100 ? 'pass' : 'accent'}
                  ariaLabel={`全院合规通过率 ${stats.complianceRate}%`}
                />
                <div>
                  <span className="text-2xs text-subtle">合规通过率</span>
                  <p className="mt-0.5 text-2xs text-subtle">全院合格占比</p>
                </div>
              </div>
            </div>

            <div className="mt-5">
              <div className="flex items-center gap-2">
                <BarChart3 className="h-4 w-4 text-accent" strokeWidth={1.75} aria-hidden />
                <h3 className="text-xs font-semibold text-ink">高频卡点分布</h3>
                <span className="text-2xs text-muted">按出现次数排序</span>
              </div>
              {bars.length === 0 ? (
                <p className="mt-2 text-2xs text-muted">本批材料没有报错项。</p>
              ) : (
                <ul className="mt-3 space-y-2">
                  {bars.map((bar) => (
                    <li key={bar.code} className="grid grid-cols-[minmax(0,1fr)_auto] items-center gap-3">
                      <div className="min-w-0">
                        <p className="truncate text-xs text-ink">{bar.headline}</p>
                        <div className="mt-1 h-2 w-full overflow-hidden rounded-full bg-canvas">
                          <div
                            className="h-full rounded-full bg-accent"
                            style={{ width: `${Math.max(8, Math.round((bar.count / maxBar) * 100))}%` }}
                          />
                        </div>
                      </div>
                      <span className="tabular font-mono text-2xs text-muted">×{bar.count}</span>
                    </li>
                  ))}
                </ul>
              )}
            </div>

            <div className="mt-5">
              <h3 className="text-xs font-semibold text-ink">终审明细</h3>
              {(crossAudit.collisions.length > 0 || crossAudit.plagiarism.length > 0) && (
                <div className="mt-2 space-y-1.5 rounded-lg border border-error/30 bg-error/5 px-3 py-2 text-2xs">
                  <p className="font-medium text-error">跨文件风险警示（纯本地比对）</p>
                  {crossAudit.collisions.map((collision) => (
                    <p key={`${collision.kind}-${collision.value}`} className="break-all text-muted">
                      撞号 · {SENSITIVE_ID_LABEL[collision.kind]} {collision.value}：
                      {collision.members.map((member) => member.name || member.fileName).join(' / ')}
                    </p>
                  ))}
                  {crossAudit.plagiarism.map((pair) => (
                    <p key={`${pair.a.id}-${pair.b.id}`} className="break-all text-muted">
                      雷同 · {pair.a.name || pair.a.fileName} ↔ {pair.b.name || pair.b.fileName}{' '}
                      相似度 {Math.round(pair.similarity * 100)}%
                    </p>
                  ))}
                </div>
              )}
              <ul className="mt-2 divide-y divide-line rounded-lg border border-line">
                {displayItems.map((item) => {
                  const result = item.result;
                  const name =
                    result?.fields.name?.value.trim() ||
                    extractNameFromFileName(item.fileName) ||
                    '（未填姓名）';
                  return (
                    <li
                      key={item.id}
                      className="flex flex-wrap items-center gap-x-3 gap-y-1 px-4 py-2.5"
                    >
                      <span className="text-sm font-medium text-ink">{name}</span>
                      <span className="truncate font-mono text-2xs text-muted">{item.fileName}</span>
                      {crossRisk.collisions.has(item.id) && (
                        <span className="rounded-full bg-error/10 px-2 py-0.5 text-2xs text-error">
                          撞号
                        </span>
                      )}
                      {crossRisk.plagiarism.has(item.id) && (
                        <span className="rounded-full bg-warning/10 px-2 py-0.5 text-2xs text-warning">
                          雷同
                        </span>
                      )}
                      <span className="tabular ml-auto font-mono text-2xs text-ink">
                        {result ? `${result.score} 分` : '—'}
                      </span>
                      <span
                        className={`rounded-full px-2 py-0.5 text-2xs font-medium ${
                          result?.passed
                            ? 'bg-pass/10 text-pass'
                            : 'bg-error/10 text-error'
                        }`}
                      >
                        {result ? (result.passed ? '通过' : '需退回修改') : '无法解析'}
                      </span>
                      <button
                        type="button"
                        onClick={() => {
                          if (!onStartReview) {
                            onInspect({
                              fileName: item.fileName,
                              bytes: item.bytes,
                              origin: 'batch',
                            });
                            return;
                          }
                          const index = reviewMembers.findIndex(
                            (member) => member.fileName === item.fileName,
                          );
                          onStartReview(reviewMembers, index === -1 ? 0 : index);
                        }}
                        className="rounded-full border border-line px-2.5 py-1 text-2xs font-medium text-ink transition-colors duration-150 hover:border-accent/40 hover:bg-accent/[0.04]"
                      >
                        {onStartReview ? '连审' : '查看'}
                      </button>
                    </li>
                  );
                })}
              </ul>
            </div>
          </>
        )}

        {busy && (
          <div className="mt-4 text-2xs text-muted" role="status">
            正在本地终审 {files.length} 份材料…
            <div role="progressbar" aria-label="批量终审" className="task-progress mt-2" />
          </div>
        )}

        <p className="mt-4 text-2xs leading-relaxed text-muted">
          导出的 .csv 带 UTF-8 BOM，微软 Excel / WPS 双击打开中文不乱码；列包含文件名、姓名、学号、班级、合规评分、审核结论、需修改项数与核心问题摘要。
        </p>
      </section>

      <div className="mt-4 flex flex-wrap items-center gap-2">
        <Button
          size="sm"
          onClick={() => {
            const json = JSON.stringify(pack, null, 2);
            downloadBlob(new Blob([json], { type: 'application/json' }), `${pack.id}.rulepack.json`);
          }}
        >
          导出本院标准 .json
        </Button>
        <span className="text-2xs text-muted">需要技术核验时，可在右上角「规则包」里展开原始 JSON。</span>
      </div>

      {rosterOpen && (
        <RosterExportPanel items={items} pack={pack} onClose={() => setRosterOpen(false)} />
      )}
    </div>
  );
}
