import { useCallback, useEffect, useLayoutEffect, useMemo, useRef, useState } from 'react';
import {
  Archive,
  Check,
  ChevronDown,
  Columns2,
  ScanLine,
  X,
  Copy,
  FileSpreadsheet,
  Info,
  Loader2,
  RotateCcw,
  ShieldAlert,
  UserSearch,
  Users,
} from 'lucide-react';
import {
  batchMember,
  classPerspective,
  buildRejectMessage,
  computeStats,
  crossRiskMemberIds,
  downloadBlob,
  extractNameFromFileName,
  STUDENT_ID_OUTLIER_CODE,
  type BatchItem,
  type RawFile,
} from '../core/batch';
import { buildClassArchive, buildClassSummaryCsv, buildPendingReminder, SUMMARY_FILE, summaryRows } from '../core/classSummary';
import { parseRosterFromOcrText } from '../core/rosterOcr';
import { SENSITIVE_ID_LABEL, sharedTextRanges, type PlagiarismPair } from '../core/crossFileAudit';
import {
  formatTableSignature,
  reviewReminder,
  type StudentIdOutlierGroup,
  type TableStructureOutlierGroup,
} from '../core/classPerspective';
import { detectBatchMajorityPreset, type BatchMajorityResult } from '../core/autoDetectPreset';
import { CLASS_DEMO_ROSTER, DEMO_SAMPLES } from '../core/demoGenerator';
import {
  maskFileName,
  maskFreeText,
  maskName,
  maskStudentId,
  maskValidationResult,
} from '../core/privacyMask';
import {
  buildMissingReminder,
  buildRosterDiff,
  DEMO_ROSTER_TEXT,
  parseRosterText,
} from '../core/rosterDiff';
import { useBatch } from '../hooks/useBatch';
import { usePrivacyMask } from '../hooks/usePrivacyMask';
import type { BinaryFormatCode, ParsedDocx, RulePack, SourceFile } from '../types';
import { RosterExportPanel } from './RosterExportPanel';
import { Button, Segmented, SeverityChip } from './ui';
import { CircularProgress } from './CircularProgress';
import { PrivacyMaskToggle } from './PrivacyMaskToggle';
import { useToast } from './Toast';
import { TemplateCalibration, type CalibrationProps } from './TemplateCalibration';

interface BatchWorkspaceProps {
  calibration: CalibrationProps;
  files: RawFile[];
  initialRoster?: string;
  skipped: string[];
  pack: RulePack;
  onFilesChange: (files: RawFile[]) => void;
  onInspect: (source: SourceFile) => void;
  /** 进入「逐份键盘快审流」：带上整份名单与当前序号。 */
  onStartReview?: (members: ReviewMember[], index: number) => void;
  onReset: () => void;
  /** 流 4：按本批文件的众数命中场景统一锁定尺子。 */
  onAutoDetect?: (result: BatchMajorityResult) => void;
}

/** 连审流成员：文件 + 是否一次通过（用于「仅看未通过」过滤）。 */
export interface ReviewMember {
  fileName: string;
  bytes: Uint8Array;
  passed: boolean;
}

const memberColumns = 'md:grid-cols-[minmax(0,1fr)_minmax(0,1.25fr)_8%_8%_11%_172px]';

export type Filter = 'all' | 'failed';
type BatchTab = 'risk' | 'roster' | 'reject';

export function studentIdEvidenceLabel(group: StudentIdOutlierGroup): string {
  if (group.kind !== 'length') return `学号前缀异常 · ${group.students.length} 项离群待核对`;
  const majorityShare = `${((group.majorityCount / group.sampleCount) * 100).toFixed(1)}%`;
  return `学号长度异常 · ${group.majorityLength} 位为主流（${group.majorityCount}/${group.sampleCount}，${majorityShare}）vs ${group.students.length} 项离群待核对`;
}

export function structureEvidenceLabel(group: TableStructureOutlierGroup): { summary: string; clues: string[] } {
  const deviations = group.outliers.map(outlier =>
    `${formatTableSignature(outlier.signature)}（${outlier.students.length} 份离群）`,
  );
  return {
    summary: `「${group.title}」结构异常 · 主流 ${formatTableSignature(group.majoritySignature)}（${group.majorityCount} 份） vs ${deviations.join('；')}`,
    clues: [...new Set(group.outliers.flatMap(outlier => outlier.clues))],
  };
}

export function visibleBatchItems(items: BatchItem[], focusedIds: string[] | undefined, filter: Filter): BatchItem[] {
  return items.filter(item => focusedIds ? focusedIds.includes(item.id) : filter === 'all' || !item.result?.passed);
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
    try {
      return document.execCommand('copy');
    } catch {
      return false;
    } finally {
      area.remove();
    }
  }
}

const formatLabels: Record<BinaryFormatCode, string> = {
  OK: '格式正常',
  LEGACY_DOC_FORMAT: '旧版 Word 文档',
  ENCRYPTED_DOCX: '文档已加密',
  FAKE_DOCX_FORMAT: '扩展名与格式不符',
  INVALID_OOXML_ARCHIVE: '文件格式损坏',
  PDF_FORMAT: 'PDF 文档',
};

function CopyListButton({ text, label, disabled }: { text: string; label: string; disabled?: boolean }) {
  const [copied, setCopied] = useState(false);
  const { toast } = useToast();
  useEffect(() => {
    if (!copied) return;
    const timer = window.setTimeout(() => setCopied(false), 2000);
    return () => window.clearTimeout(timer);
  }, [copied]);
  const Icon = copied ? Check : Copy;
  return (
    <Button size="sm" variant="primary" className="ml-auto min-w-28" disabled={disabled || copied}
      onClick={async () => {
        if (await copyText(text)) setCopied(true);
        else toast('复制失败，请检查浏览器剪贴板权限', 'warning');
      }}
      icon={<Icon className="h-3.5 w-3.5" strokeWidth={1.5} aria-hidden />}>
      <span aria-live="polite">{copied ? '已复制' : label}</span>
    </Button>
  );
}

function SkippedFiles({ paths, masked }: { paths: string[]; masked: boolean }) {
  const [state, setState] = useState<'closed' | 'preview' | 'pinned'>('closed');
  const root = useRef<HTMLDivElement>(null);
  const open = state !== 'closed';
  useEffect(() => {
    if (!open) return;
    const dismiss = (e: PointerEvent) => {
      if (!root.current?.contains(e.target as Node)) setState('closed');
    };
    const escape = (e: KeyboardEvent) => {
      if (e.key === 'Escape') setState('closed');
    };
    document.addEventListener('pointerdown', dismiss);
    document.addEventListener('keydown', escape);
    return () => {
      document.removeEventListener('pointerdown', dismiss);
      document.removeEventListener('keydown', escape);
    };
  }, [open]);
  const preview = () => setState(s => s === 'closed' ? 'preview' : s);
  return (
    <div ref={root} className="relative col-span-full justify-self-end self-start xl:col-span-1"
      onMouseEnter={preview} onMouseLeave={() => setState(s => s === 'preview' ? 'closed' : s)}
      onBlur={e => { if (!e.currentTarget.contains(e.relatedTarget)) setState('closed'); }}>
      <button type="button" aria-expanded={open} aria-controls="skipped-list" aria-describedby={open ? 'skipped-list' : undefined}
        className="inline-flex items-center gap-1.5 rounded-full bg-canvas px-2.5 py-1.5 text-2xs text-muted hover:text-accent focus-visible:ring-2 focus-visible:ring-accent"
        onFocus={preview} onClick={() => setState(state === 'pinned' ? 'closed' : 'pinned')}>
        <Info className="h-3.5 w-3.5" aria-hidden />已静默过滤 {paths.length} 个临时/系统文件
      </button>
      <div id="skipped-list" hidden={!open} role="tooltip" className="absolute right-0 z-20 w-64 max-w-[76vw] pt-1.5">
        <ul tabIndex={0} className="thin-scroll max-h-48 overflow-auto rounded-lg border border-line bg-surface p-3 text-xs leading-relaxed text-ink shadow-lg">
          {paths.map((path, index) => <li className="break-all" key={index}>{masked ? `临时/系统文件 ${index + 1}` : path}</li>)}
        </ul>
      </div>
    </div>
  );
}

export function BatchWorkspace({
  calibration,
  files,
  initialRoster = '',
  skipped,
  pack,
  onFilesChange,
  onInspect,
  onStartReview,
  onReset,
  onAutoDetect,
}: BatchWorkspaceProps) {
  const { items: inspected, busy } = useBatch(files, pack, calibration.baseline);
  const [report, setReport] = useState<{ input: BatchItem[]; items: BatchItem[]; csv: string; count: number }>();
  const archive = report?.input === inspected ? report : undefined;
  const items = archive?.items ?? inspected;
  const { masked } = usePrivacyMask();
  const detectedRef = useRef<BatchItem[] | null>(null);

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
  const [filter, setFilter] = useState<Filter>('all');
  const [focusKey, setFocusKey] = useState('');
  const [compareIndex, setCompareIndex] = useState<number>();
  const [includeCaliber, setIncludeCaliber] = useState(false);
  const [includeStudentId, setIncludeStudentId] = useState(false);
  const [includeSimilar, setIncludeSimilar] = useState(false);
  const [includeStructure, setIncludeStructure] = useState(false);
  const [batchTab, setBatchTab] = useState<BatchTab>(initialRoster ? 'roster' : 'risk');
  const [status, setStatus] = useState<string | null>(null);
  const [working, setWorking] = useState(false);
  const [rosterText, setRosterText] = useState(initialRoster);
  const [rosterStatus, setRosterStatus] = useState<string | null>(null);
  const [exportOpen, setExportOpen] = useState(false);
  const { toast } = useToast();

  const stats = useMemo(() => computeStats(items), [items]);

  /**
   * 展示层脱敏副本：仅用于预览与大盘；复制、修复、导出全部走真实 `items`，
   * 所以一键无损写回与归档 ZIP 一份都不会被星号污染。
   */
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

  /** 跨文件撞号 + 理由雷同风控（纯前端本地比对）。 */
  const crossAudit = useMemo(() => classPerspective(items), [items]);
  const crossRisk = useMemo(() => crossRiskMemberIds(crossAudit), [crossAudit]);
  const displayCrossAudit = useMemo(() => {
    if (!masked) return crossAudit;
    const hide = <T extends { name: string; fileName: string }>(student: T) => ({
      ...student, name: maskName(student.name), fileName: maskFileName(student.fileName, student.name),
    });
    const hideText = (source: PlagiarismPair['a']) => ({
      ...hide(source), text: maskFileName(source.text, source.name),
    });
    return {
      collisions: crossAudit.collisions.map(c => ({ ...c, value: maskFreeText(c.value), members: c.members.map(hide) })),
      plagiarism: crossAudit.plagiarism.map(p => ({ ...p, a: hideText(p.a), b: hideText(p.b), matchedSnippet: maskFreeText(p.matchedSnippet) })),
      calibers: crossAudit.calibers.map(group => ({ ...group,
        majorityValue: maskFreeText(group.majorityValue),
        outliers: group.outliers.map(o => ({ ...o, value: maskFreeText(o.value), students: o.students.map(hide) })),
      })),
      studentIds: crossAudit.studentIds.map(group => ({ ...group, students: group.students.map(hide) })),
      structures: crossAudit.structures.map(group => ({ ...group,
        title: maskFreeText(group.title),
        outliers: group.outliers.map(o => ({ ...o, students: o.students.map(hide) })),
      })),
    };
  }, [crossAudit, masked]);
  const reviewMembers = useMemo<ReviewMember[]>(
    () =>
      items.map((item) => ({
        fileName: item.fileName,
        bytes: item.bytes,
        passed: item.result?.passed ?? false,
      })),
    [items],
  );


  const roster = useMemo(() => parseRosterText(rosterText), [rosterText]);
  const rosterDiff = useMemo(() => buildRosterDiff(items, roster), [items, roster]);
  const displayRosterDiff = useMemo(() => masked ? {
    ...rosterDiff,
    missing: rosterDiff.missing.map(e => ({ ...e, name: maskName(e.name), studentId: maskStudentId(e.studentId) })),
    duplicates: rosterDiff.duplicates.map(g => ({
      ...g, name: maskName(g.name), studentId: maskStudentId(g.studentId),
      fileNames: g.ids.map(id => displayItems.find(item => item.id === id)!.fileName),
    })),
  } : rosterDiff, [masked, rosterDiff, displayItems]);
  const pending = archive && buildPendingReminder(items, rosterDiff.missing);
  const pendingCount = pending?.count ?? stats.rejected;
  function withReview(message: string, audit: typeof crossAudit) {
    const extra = reviewReminder(
      includeCaliber ? audit.calibers : [],
      includeSimilar ? audit.plagiarism : [],
      includeStudentId ? audit.studentIds : [],
      includeStructure ? audit.structures : [],
    );
    return extra ? `${message}\n\n${extra}` : message;
  }
  const rejectMessage = withReview(pending?.message ?? buildRejectMessage(items, { ...crossAudit, plagiarism: [] }, rosterDiff.missing), crossAudit);
  const displayRejectMessage = !masked ? rejectMessage : withReview(archive
    ? buildPendingReminder(displayItems, displayRosterDiff.missing).message
    : buildRejectMessage(displayItems, { ...displayCrossAudit, plagiarism: [] }, displayRosterDiff.missing), displayCrossAudit);
  /** 花名册已提交率（折叠条右侧 32px 微圆环）。 */
  const rosterSubmittedRate = useMemo(() => {
    const total = displayRosterDiff.rosterSize;
    if (total === 0) return 0;
    const submitted = total - displayRosterDiff.missing.length;
    return Math.round((submitted / total) * 100);
  }, [displayRosterDiff]);
  const reminder = useMemo(
    () =>
      buildMissingReminder(rosterDiff.missing, {
        formName: pack.fileName.defaultFormName,
      }, items),
    [rosterDiff, pack, items],
  );
  const displayReminder = useMemo(
    () =>
      buildMissingReminder(displayRosterDiff.missing, {
        formName: pack.fileName.defaultFormName,
      }, displayItems),
    [displayRosterDiff, pack, displayItems],
  );
  const { calibers, plagiarism, studentIds, structures } = displayCrossAudit;
  const { duplicates } = displayRosterDiff;
  const activeCaliber = calibers.find(group => group.key === focusKey);
  const activeStudentId = studentIds.find(group => `studentId:${group.kind}` === focusKey);
  const activeStructure = structures.find(group => `structure:${group.title}:${group.majoritySignature}` === focusKey);
  const activeDuplicate = duplicates.find(group => group.ids[0] === focusKey);
  const focusedIds = activeCaliber?.outliers.flatMap(o => o.students.map(s => s.id))
    ?? activeStudentId?.students.map(s => s.id)
    ?? activeStructure?.outliers.flatMap(o => o.students.map(s => s.id))
    ?? activeDuplicate?.ids;
  const visible = visibleBatchItems(displayItems, focusedIds, filter);
  const toggleFocus = (key: string) => {
    setFilter('all');
    setFocusKey(focusKey === key ? '' : key);
  };
  const hasPerspective = calibers.length + plagiarism.length + studentIds.length + structures.length + duplicates.length > 0;
  const fixableCount = useMemo(
    () => items.filter((item) => (item.result?.autoFixableCount ?? 0) > 0).length,
    [items],
  );
  /** 需退回本人补填的份数 = 需退回修改份数 - 可自动修复份数。 */
  const needManualCount = Math.max(0, stats.rejected - fixableCount);
  /** 三 Tab 的计数徽章：跨文件风控 / 花名册对账 / 群催改清单。 */
  const riskCount = displayCrossAudit.collisions.length + displayCrossAudit.plagiarism.length
    + displayCrossAudit.studentIds.length + displayCrossAudit.structures.length;
  const rosterIssueCount = displayRosterDiff.missing.length + displayRosterDiff.duplicates.length;

  /**
   * 演示闭环：填入全班名单，并在内置演示材料上补一份重复提交，
   * 让评委一眼看到「缺交 + 重交」两类预警。真实材料不会被改动。
   */
  const handleFillDemoRoster = (): void => {
    setRosterText(initialRoster || DEMO_ROSTER_TEXT);
    const allDemo =
      files.length > 0 && files.every((file) => DEMO_SAMPLES.some((s) => s.fileName === file.name));
    const hasDuplicate = rosterDiff.duplicates.length > 0;
    if (allDemo && !hasDuplicate) {
      const source = files[0];
      const duplicateName = source.name.replace(/\.docx$/i, '-重复提交.docx');
      onFilesChange([...files, { name: duplicateName, bytes: source.bytes }]);
      setRosterStatus(`已填入演示全班名单，并注入 1 份重复提交样例（${duplicateName}）`);
      return;
    }
    setRosterStatus('已填入演示全班名单');
  };

  const screenshot = useRef<HTMLInputElement>(null);
  const [recognizing, setRecognizing] = useState(false);
  const activeOcr = useRef<AbortController | null>(null);
  const recognize = useCallback(async (image: File | 'demo') => {
    if (activeOcr.current || (image !== 'demo' && !image.type.startsWith('image/'))) return;
    const controller = new AbortController();
    activeOcr.current = controller;
    setRecognizing(true);
    setRosterStatus('正在准备本地识别…');
    try {
      const { drawDemoScreenshot, recognizeLocalScreenshot } = await import('../lib/localOcr');
      const file = image === 'demo' ? await drawDemoScreenshot(CLASS_DEMO_ROSTER) : image;
      if (controller.signal.aborted) return;
      const result = await recognizeLocalScreenshot(file, (_, detail) => setRosterStatus(detail), controller.signal, 'roster');
      if (controller.signal.aborted) return;
      const text = parseRosterFromOcrText(result.text);
      if (text) setRosterText(text);
      setRosterStatus(text ? '已本地识别并比对，请核对学号和姓名' : '未识别到名单，请裁剪表格后重试');
    } catch (error) {
      if (!controller.signal.aborted) setRosterStatus(error instanceof Error ? error.message : '截图识别失败');
    } finally {
      if (activeOcr.current === controller) {
        activeOcr.current = null;
        setRecognizing(false);
      }
    }
  }, []);
  useEffect(() => {
    if (batchTab !== 'roster') return;
    const input = screenshot.current!;
    const paste = (event: ClipboardEvent) => {
      const image = Array.from(event.clipboardData?.files ?? []).find(file => file.type.startsWith('image/'));
      if (!image || input.disabled || document.querySelector('[aria-modal="true"]')) return;
      event.preventDefault();
      void recognize(image);
    };
    window.addEventListener('paste', paste);
    return () => {
      window.removeEventListener('paste', paste);
      if (activeOcr.current) {
        activeOcr.current.abort();
        activeOcr.current = null;
        setRecognizing(false);
        setRosterStatus(null);
      }
    };
  }, [batchTab, recognize]);

  const handleBatchFix = async (): Promise<void> => {
    setWorking(true);
    try {
      const { zipBytes, ...result } = await buildClassArchive(inspected, pack, calibration.baseline);
      downloadBlob(new Blob([zipBytes as BlobPart], { type: 'application/zip' }), '规范归档.zip');
      setReport({ input: inspected, ...result });
      setBatchTab('reject');
      setStatus(result.count < inspected.length ? `已跳过 ${inspected.length - result.count} 份只读或不可归档文件，详见汇总表` : null);
      toast(`已导出规范归档 · ${result.count} 份`, 'success');
    } catch (error) {
      setStatus(error instanceof Error ? error.message : '批量修复失败');
      toast('批量修复失败', 'warning');
    } finally {
      setWorking(false);
    }
  };

  const inspectItem = (item: BatchItem): void => {
    onInspect({
      fileName: item.fileName,
      bytes: item.bytes,
      origin: 'batch',
    });
  };

  /** 进入连审流：保留当前过滤后的序号，键盘 ← / → 可直接切下一份。 */
  const startReview = (item: BatchItem): void => {
    if (!onStartReview) {
      inspectItem(item);
      return;
    }
    const index = items.findIndex(member => member.id === item.id);
    onStartReview(reviewMembers, index === -1 ? 0 : index);
  };

  return (
    <div className="mx-auto w-full max-w-[1440px] px-4 py-4 sm:px-6">
      <header className="mb-3 flex shrink-0 flex-wrap items-center justify-between gap-2">
        <div>
          <h1 className="text-lg font-semibold tracking-tight text-ink sm:text-xl">班委批审</h1>
          <p className="mt-1 text-xs text-muted">核验材料、对账花名册并生成催改清单</p>
        </div>
        <div className="ml-auto flex items-center gap-2">
          {skipped.length > 0 && <SkippedFiles paths={skipped} masked={masked} />}
          <TemplateCalibration {...calibration} compact alignEnd />
        </div>
      </header>

      <section aria-label="全班质检大盘" className="card-surface shrink-0">
        <div aria-busy={busy} className="grid grid-cols-2 gap-y-3 py-4 text-xs text-muted md:grid-cols-3 md:divide-x md:divide-line [&>div]:min-w-0 [&>div]:px-4 lg:[&>div]:px-6">
          {busy ? [0, 1, 2].map(key => <div key={key} aria-hidden className="space-y-4 motion-safe:animate-pulse last:max-md:col-span-2">
            <div className="h-3 w-24 rounded bg-instrument" /><div className="h-8 w-1/2 rounded bg-instrument" /><div className="h-3 rounded bg-instrument" />
          </div>) : <>
          <div className="flex flex-wrap items-center justify-between gap-2 max-md:border-r max-md:border-line">
            <div>
              <span>总份数</span>
              <p className="tabular my-1 text-2xl font-semibold leading-tight text-ink">{stats.total}</p>
              <p className="text-2xs">一次通过 <b className="text-pass">{stats.passed}</b> · 需退回修改 <b className="text-error">{stats.rejected}</b></p>
            </div>
            <div className="flex items-center gap-2 text-2xs md:flex-col">
              <CircularProgress value={stats.complianceRate} size={52} strokeWidth={3}
                tone={stats.complianceRate >= 100 ? 'pass' : 'accent'} ariaLabel={`全班合规通过率 ${stats.complianceRate}%`} />
              合规通过率
            </div>
          </div>
          <div className="flex flex-col justify-center gap-2">
            <span>花名册对账率</span>
            <p className="tabular text-2xl font-semibold leading-tight text-ink">{rosterDiff.rosterSize ? `${rosterSubmittedRate}%` : '—'}</p>
            {rosterDiff.rosterSize ? <>
              <div className="h-1 rounded-full bg-instrument"><div className="h-1 rounded-full bg-signal-ink" style={{ width: `${rosterSubmittedRate}%` }} /></div>
              <p className="text-2xs">已交 {rosterDiff.rosterSize - rosterDiff.missing.length} / {rosterDiff.rosterSize} 人 · 缺交 {rosterDiff.missing.length} 人</p>
            </> : <button type="button" className="self-start text-accent hover:underline" onClick={() => setBatchTab('roster')}>导入名单进行对账</button>}
          </div>
          <div className="max-md:col-span-2 max-md:border-t max-md:border-line max-md:pt-3">
            <span className="text-2xs uppercase tracking-wide text-subtle">高频错误 Top 3</span>
            {stats.topErrors.length === 0 ? (
              <p className="mt-1 text-2xs text-muted">暂无错误</p>
            ) : (
              <ol className="mt-2 space-y-2">
                {stats.topErrors.map((entry) => {
                  const max = stats.topErrors[0]?.count ?? 1;
                  const width = Math.max(6, Math.round((entry.count / max) * 100));
                  return (
                    <li key={entry.code} className="text-2xs">
                      <div className="flex items-baseline gap-2">
                        <span className="min-w-0 truncate text-ink">{entry.title}</span>
                        <span className="tabular ml-auto shrink-0 font-mono text-muted">
                          {entry.count}
                        </span>
                      </div>
                      <div className="mt-1 h-1 w-full rounded-full bg-instrument">
                        <div
                          className="h-1 rounded-full bg-signal-ink/70"
                          style={{ width: `${width}%` }}
                        />
                      </div>
                    </li>
                  );
                })}
              </ol>
            )}
          </div>
          </>}
        </div>

        {busy && <div role="progressbar" aria-label="全班批量质检" className="task-progress" />}
        <div className="flex flex-wrap items-center gap-3 border-t border-line px-4 py-3">
          <div role="group" aria-label="导出材料" className="grid grid-cols-2 gap-2 max-sm:w-full max-sm:[&>button]:!rounded-xl max-sm:[&>button]:!px-2 max-sm:[&>button]:text-xs sm:flex">
          <Button
            onClick={() => void handleBatchFix()}
            variant="primary"
            disabled={busy || working || !items.some(item => item.parsed && /\.docx$/i.test(item.fileName))}
            icon={
              working ? (
                <Loader2 className="h-4 w-4 animate-spin" strokeWidth={1.5} aria-hidden />
              ) : (
                <Archive className="h-4 w-4" strokeWidth={1.5} aria-hidden />
              )
            }
          >
            一键代修打包 .zip
          </Button>
          <Button disabled={busy || working || !items.length} onClick={() => downloadBlob(
            new Blob([archive?.csv ?? buildClassSummaryCsv(summaryRows(items))], { type: 'text/csv;charset=utf-8' }), SUMMARY_FILE,
          )}>导出汇总 .csv</Button>
          <Button variant="ghost" className="col-span-2" onClick={() => setExportOpen(true)} disabled={busy || items.length === 0}
            icon={<FileSpreadsheet className="h-4 w-4" aria-hidden />}>自选字段导出花名册</Button>
          </div>
          <div className="ml-auto grid grid-cols-2 items-center gap-2 max-sm:w-full max-sm:border-t max-sm:border-line max-sm:pt-2 sm:flex sm:border-l sm:border-line sm:pl-4">
            <PrivacyMaskToggle className="min-h-9 justify-center" />
            <Button variant="ghost" onClick={onReset} disabled={working} className="hover:!bg-error/5 hover:!text-error max-sm:!px-1"
              icon={<RotateCcw className="h-4 w-4" strokeWidth={1.5} aria-hidden />}>重新选择材料</Button>
          </div>
        </div>
        {archive ? <div role="status" className="border-t border-pass/20 bg-pass/5 px-4 py-2 text-xs leading-5 text-pass">
          已无损代修并归档 {archive.count} 份，仅剩 {pendingCount} 人需本人补填或补交
          {status && <span className="ml-2">{status}</span>}
        </div> : status || needManualCount > 0 ? (
          <p className="border-t border-line px-4 py-2 text-2xs leading-relaxed text-warning">
            {status || `${needManualCount} 份含占位废话 / 缺关键信息，需退回本人补填`}
          </p>
        ) : null}
      </section>

      {hasPerspective && !busy && (
        <details open className="card-surface group mt-4" aria-label="班级横向透视">
          <summary className="flex cursor-pointer list-none flex-wrap items-center gap-2 rounded-2xl px-4 py-3 text-xs text-muted [&::-webkit-details-marker]:hidden">
            <ScanLine className="h-4 w-4 text-accent" aria-hidden />
            <span className="font-semibold text-ink">班级横向透视</span>
            <span className="text-2xs">{[
              calibers.length && `${calibers.length} 项口径偏离`,
              studentIds.length && `${studentIds.length} 项学号异常`,
              structures.length && `${structures.length} 项表格结构异常`,
              plagiarism.length && `${plagiarism.length} 对长文雷同`,
              duplicates.length && `${duplicates.length} 组多版本`,
            ].filter(Boolean).join(' · ')}</span>
            <ChevronDown className="ml-auto h-4 w-4 -rotate-90 motion-safe:transition-transform group-open:rotate-0" aria-hidden />
          </summary>
          <div className="thin-scroll flex max-h-52 flex-wrap gap-2 overflow-auto px-4 pb-3 pt-1 text-xs">
            {calibers.map(group => (
              <div key={group.key} className="flex min-w-0 items-stretch rounded-lg border border-line bg-canvas text-muted has-[[aria-pressed=true]]:border-accent/40 has-[[aria-pressed=true]]:bg-accent/5 has-[[aria-pressed=true]]:text-accent">
                <button type="button" aria-pressed={activeCaliber === group} onClick={() => toggleFocus(group.key)}
                  title={`${group.sampleCount} 份中 ${group.majorityCount} 份一致，点击筛选偏离文件`}
                  className="min-w-0 break-words rounded-l-lg px-3 py-2 text-left hover:text-accent">
                  {group.fieldName} · {group.sampleCount - group.majorityCount} 份偏离主流「{group.majorityValue}」
                </button>
                <button type="button" aria-label={`复制${group.fieldName}纠偏提醒`} title="复制口径纠偏提醒"
                  onClick={async () => {
                    const ok = await copyText(reviewReminder(displayCrossAudit.calibers.filter(g => g.key === group.key), []));
                    toast(ok ? '已复制口径纠偏提醒' : '复制失败，请检查剪贴板权限', ok ? 'success' : 'warning');
                  }} className="shrink-0 rounded-r-lg border-l border-line px-2.5 hover:text-accent">
                  <Copy aria-hidden className="h-3.5 w-3.5" />
                </button>
              </div>
            ))}
            {studentIds.map(group => {
              const key = `studentId:${group.kind}`;
              return <button key={key} type="button" aria-pressed={activeStudentId === group} onClick={() => toggleFocus(key)}
                title="点击筛选学号格式异常文件"
                className="min-w-0 rounded-lg border border-warning/20 bg-warning/5 px-3 py-2 text-left text-warning hover:border-warning/50 aria-pressed:border-accent/40 aria-pressed:bg-accent/5 aria-pressed:text-accent">
                {studentIdEvidenceLabel(group)}
              </button>;
            })}
            {structures.map(group => {
              const key = `structure:${group.title}:${group.majoritySignature}`;
              const evidence = structureEvidenceLabel(group);
              return <button key={key} type="button" aria-pressed={activeStructure === group} onClick={() => toggleFocus(key)}
                title={`${group.sampleCount} 份同标题材料中 ${group.majorityCount} 份结构一致，点击筛选偏离文件`}
                className="min-w-0 rounded-lg border border-warning/20 bg-warning/5 px-3 py-2 text-left text-warning hover:border-warning/50 aria-pressed:border-accent/40 aria-pressed:bg-accent/5 aria-pressed:text-accent">
                <span className="block">{evidence.summary}</span>
                {evidence.clues.length > 0 && <span className="mt-1 block text-2xs leading-relaxed text-muted">异常证据：{evidence.clues.join('；')}</span>}
              </button>;
            })}
            {plagiarism.map((pair, index) => (
              <button key={`${pair.a.id}-${pair.b.id}`} type="button" aria-haspopup="dialog" onClick={() => setCompareIndex(index)}
                className="inline-flex min-w-0 items-center gap-2 rounded-lg border border-warning/20 bg-warning/5 px-3 py-2 text-left text-warning hover:border-warning/50">
                <Columns2 className="h-3.5 w-3.5 shrink-0" aria-hidden />
                <span className="break-all">{pair.a.name || pair.a.fileName} ↔ {pair.b.name || pair.b.fileName} · 相似度 {Math.round(pair.similarity * 100)}%</span>
              </button>
            ))}
            {duplicates.map(group => (
              <button key={group.ids[0]} type="button" aria-pressed={group === activeDuplicate} onClick={() => toggleFocus(group.ids[0])}
                className="break-all rounded-lg border border-line bg-canvas px-3 py-2 text-left text-muted hover:text-accent aria-pressed:border-accent/40 aria-pressed:text-accent">
                {group.name || group.studentId} · 疑似一人重复提交多版本（{group.ids.length} 份）
              </button>
            ))}
          </div>
        </details>
      )}

      {/* ---------------- 批审工具箱：跨文件风控 / 花名册对账 / 群催改清单 3 Tab ---------------- */}
      <section aria-label="批审工具箱" className="card-surface mt-4 shrink-0 overflow-hidden">
        <div className="border-b border-line px-4 py-2.5">
          <Segmented<BatchTab>
            size="sm"
            ariaLabel="批审工具箱切换"
            value={batchTab}
            onChange={setBatchTab}
            options={[
              { value: 'risk', label: '跨文件风控', count: riskCount },
              { value: 'roster', label: '花名册对账', count: rosterIssueCount },
              { value: 'reject', label: '群催改清单', count: pendingCount },
            ]}
          />
        </div>

        {batchTab === 'risk' && (
          <div className="px-4 py-3">
            <p className="flex items-center gap-1.5 text-2xs text-muted">
              <ShieldAlert className="h-3.5 w-3.5 text-error" strokeWidth={1.5} aria-hidden />
              撞号查重 · 理由雷同 · 纯本地比对，不上传任何学生信息
            </p>
            {riskCount === 0 ? (
              <p className="mt-2 text-2xs text-muted">未发现跨文件撞号或申请理由雷同。</p>
            ) : (
              <div className="thin-scroll mt-2 max-h-[220px] space-y-2 overflow-y-auto">
                {displayCrossAudit.collisions.map((collision) => (
                  <div
                    key={`${collision.kind}-${collision.value}`}
                    className="rounded-lg border border-line border-l-2 border-l-error bg-surface px-3 py-2 text-2xs"
                  >
                    <p className="font-medium text-error">
                      撞号预警 · {SENSITIVE_ID_LABEL[collision.kind]}完全相同（{collision.value}）
                    </p>
                    <ul className="mt-1 space-y-0.5">
                      {collision.members.map((member) => (
                        <li key={member.id} className="break-all font-mono text-muted">
                          {member.name || '（未识别姓名）'} · {member.fileName}
                        </li>
                      ))}
                    </ul>
                  </div>
                ))}
                {displayCrossAudit.plagiarism.map((pair) => (
                  <div
                    key={`${pair.a.id}-${pair.b.id}`}
                    className="rounded-lg border border-line border-l-2 border-l-warning bg-surface px-3 py-2 text-2xs"
                  >
                    <p className="font-medium text-warning">
                      雷同预警 · 去噪后相似度 {Math.round(pair.similarity * 100)}%
                    </p>
                    <p className="mt-1 break-all font-mono text-muted">
                      {pair.a.name || pair.a.fileName} ↔ {pair.b.name || pair.b.fileName}
                    </p>
                    {pair.matchedSnippet && (
                      <p className="mt-1 border-l-2 border-line pl-2 leading-relaxed text-muted">
                        重合片段：{pair.matchedSnippet.slice(0, 60)}
                        {pair.matchedSnippet.length > 60 ? '…' : ''}
                      </p>
                    )}
                  </div>
                ))}
              </div>
            )}
          </div>
        )}

        {batchTab === 'roster' && (
          <div className="px-4 py-3">
            <div className="flex flex-wrap items-center gap-2">
              {busy ? <span className="h-8 w-8 rounded-full bg-instrument motion-safe:animate-pulse" /> : <CircularProgress
                value={rosterSubmittedRate}
                size={32}
                strokeWidth={2.5}
                tone={rosterSubmittedRate >= 100 ? 'pass' : 'accent'}
                ariaLabel={`花名册已提交率 ${rosterSubmittedRate}%`}
              />}
              <span className="text-2xs text-muted">花名册已提交率（查缺交 / 重交）</span>
              <Button
                size="sm"
                className="ml-auto"
                onClick={handleFillDemoRoster}
                disabled={busy || recognizing}
                icon={<Users className="h-3.5 w-3.5" strokeWidth={1.5} aria-hidden />}
              >
                一键填入演示全班名单
              </Button>
            </div>

            <div className="mt-3 flex flex-wrap items-center gap-2 text-xs text-muted">
              <input ref={screenshot} type="file" hidden accept="image/*" disabled={recognizing} aria-label="花名册截图"
                onChange={({ target }) => {
                  if (target.files?.[0]) void recognize(target.files[0]);
                  target.value = '';
                }} />
              <Button size="sm" disabled={recognizing} onClick={() => screenshot.current?.click()}>截图导入</Button>
              <Button size="sm" disabled={recognizing} onClick={() => void recognize('demo')}>用内置脱敏截图试用离线 OCR</Button>
              也可按 Ctrl+V 粘贴截图 · 本地离线识别
            </div>
            {recognizing && <div role="progressbar" aria-label="花名册离线 OCR" className="task-progress mt-3" />}
            <label htmlFor="roster-paste" className="mt-3 block text-2xs text-muted">
              把班级名单整段粘进来（每行「学号 姓名」「姓名 学号」「学号,姓名」或纯姓名都行，表头和序号会自动跳过）
            </label>
            <textarea
              id="roster-paste"
              disabled={recognizing}
              value={rosterText}
              onChange={(event) => setRosterText(event.target.value)}
              spellCheck={false}
              placeholder={'2024010101 林清扬\n2024010102 陆知行'}
              className="thin-scroll mt-2 min-h-[120px] w-full resize-y rounded-lg border border-line bg-canvas p-3 font-mono text-xs leading-relaxed text-ink placeholder:text-muted focus:border-accent focus:bg-surface"
            />

            <div className="mt-3 grid grid-cols-2 gap-3 sm:grid-cols-4">
              <div className="rounded-lg border border-line bg-canvas px-3 py-2.5">
                <span className="text-2xs text-muted">已交且通过</span>
                <p className="tabular mt-0.5 text-xl font-semibold text-pass">
                  {displayRosterDiff.submittedPassed.length}
                </p>
              </div>
              <div className="rounded-lg border border-line bg-canvas px-3 py-2.5">
                <span className="text-2xs text-muted">已交需修改</span>
                <p className="tabular mt-0.5 text-xl font-semibold text-warning">
                  {displayRosterDiff.submittedNeedsFix.length}
                </p>
              </div>
              <div className="rounded-lg border border-line bg-canvas px-3 py-2.5">
                <span className="text-2xs text-muted">未提交（缺交）</span>
                <p className="tabular mt-0.5 text-xl font-semibold text-error">
                  {displayRosterDiff.missing.length}
                </p>
              </div>
              <div className="rounded-lg border border-line bg-canvas px-3 py-2.5">
                <span className="text-2xs text-muted">疑似重复提交</span>
                <p className="tabular mt-0.5 text-xl font-semibold text-error">
                  {displayRosterDiff.duplicates.length}
                </p>
              </div>
            </div>

            {displayRosterDiff.missing.length > 0 && (
              <div className="mt-3">
                <div className="flex flex-wrap items-center gap-2">
                  <h3 className="text-xs font-semibold text-ink">缺交名单</h3>
                  <CopyListButton text={reminder} label="一键复制催交文案" />
                </div>
                <ul className="mt-2 flex flex-wrap gap-1.5">
                  {displayRosterDiff.missing.map((entry) => (
                    <li
                      key={entry.studentId || entry.name}
                      className="rounded-full border border-error/30 bg-error/5 px-2.5 py-1 text-2xs text-error"
                    >
                      {entry.name || '（未识别姓名）'}
                      {entry.studentId && (
                        <span className="ml-1 font-mono text-ink">{entry.studentId}</span>
                      )}
                    </li>
                  ))}
                </ul>
                <pre className="thin-scroll mt-2 max-h-[160px] overflow-auto whitespace-pre-wrap break-words rounded-lg border border-line bg-canvas px-3 py-2 font-sans text-xs leading-relaxed text-ink">
                  {displayReminder}
                </pre>
              </div>
            )}

            {displayRosterDiff.duplicates.length > 0 && (
              <div className="mt-3">
                <h3 className="text-xs font-semibold text-ink">疑似重复提交</h3>
                <ul className="mt-2 space-y-1.5">
                  {displayRosterDiff.duplicates.map((group) => (
                    <li
                      key={`${group.studentId}-${group.name}`}
                      className="rounded-lg border border-warning/30 bg-warning/5 px-3 py-2 text-2xs"
                    >
                      <span className="font-medium text-ink">
                        {group.name || '（未识别姓名）'}
                      </span>
                      {group.studentId && (
                        <span className="ml-1 font-mono text-muted">{group.studentId}</span>
                      )}
                      <span className="ml-2 text-warning">提交了 {group.fileNames.length} 份</span>
                      <ul className="mt-1 space-y-0.5">
                        {group.fileNames.map((fileName) => (
                          <li key={fileName} className="break-all font-mono text-muted">
                            {fileName}
                          </li>
                        ))}
                      </ul>
                    </li>
                  ))}
                </ul>
              </div>
            )}

            {rosterStatus && <p className="mt-3 font-mono text-2xs text-muted">{rosterStatus}</p>}
          </div>
        )}

        {batchTab === 'reject' && (
          <div className="px-4 py-3">
            <div className="flex flex-wrap items-center gap-2">
              <span className="text-2xs text-muted">可直接复制发到班级群，逐人列出需修改项</span>
              {calibers.length > 0 && <label className="flex items-center gap-1.5 text-xs text-muted">
                <input type="checkbox" checked={includeCaliber} onChange={e => setIncludeCaliber(e.target.checked)} />附上口径校准提醒
              </label>}
              {studentIds.length > 0 && <label className="flex items-center gap-1.5 text-xs text-muted">
                <input type="checkbox" checked={includeStudentId} onChange={e => setIncludeStudentId(e.target.checked)} />附上学号核对提醒
              </label>}
              {structures.length > 0 && <label className="flex items-center gap-1.5 text-xs text-muted">
                <input type="checkbox" checked={includeStructure} onChange={e => setIncludeStructure(e.target.checked)} />附上表格结构核对提醒
              </label>}
              {plagiarism.length > 0 && <label className="flex items-center gap-1.5 text-xs text-muted">
                <input type="checkbox" checked={includeSimilar} onChange={e => setIncludeSimilar(e.target.checked)} />附上长文雷同提醒
              </label>}
              <CopyListButton text={displayRejectMessage} label={archive ? '一键复制催改清单' : '一键复制清单'}
                disabled={busy || items.length === 0} />
            </div>
            <pre tabIndex={0} className="thin-scroll mt-3 max-h-[min(52dvh,32rem)] overflow-y-auto overscroll-contain whitespace-pre-wrap break-words rounded-lg border border-line bg-canvas p-3 font-sans text-xs leading-6 text-ink motion-safe:scroll-smooth">
              {displayRejectMessage}
            </pre>
          </div>
        )}
      </section>

      <section
        aria-label="全班成员核验明细"
        className="card-surface mt-4 shrink-0 overflow-hidden"
      >
        <div className="flex flex-wrap items-center gap-3 border-b border-line px-4 py-3">
          <h2 className="text-xs font-semibold uppercase tracking-wide text-muted">
            全班成员核验明细
          </h2>
          <div className="ml-auto">
            {focusedIds ? (
              <div className="inline-flex flex-wrap items-center gap-2 rounded-lg border border-accent/20 bg-accent/5 px-3 py-1 text-xs text-accent">
                当前筛选：{activeCaliber ? `${activeCaliber.fieldName}偏离` : activeStudentId ? '学号异常' : activeStructure ? '表格结构异常' : '疑似多版本'} · {visible.length} 份
                <button type="button" className="flex items-center gap-1 rounded-md px-1 py-1 font-medium hover:bg-accent/10" onClick={() => setFocusKey('')}>
                  <X className="h-3.5 w-3.5" aria-hidden />清除筛选
                </button>
              </div>
            ) : <Segmented<Filter>
              size="sm"
              ariaLabel="成员筛选"
              value={filter}
              onChange={setFilter}
              options={[
                { value: 'all', label: '全部', count: items.length },
                { value: 'failed', label: '仅看未通过', count: stats.rejected },
              ]}
            />}
          </div>
        </div>

        <div className={`hidden gap-2 border-b border-line bg-canvas px-4 py-2 text-2xs tracking-wide text-muted md:grid ${memberColumns}`}>
          <span>成员 / 文件</span>
          <span>核心问题</span>
          <span>必须改</span>
          <span>建议改</span>
          <span>可自动修复</span>
          <span className="text-right">状态与操作</span>
        </div>

        {busy ? (
          <div className="flex items-center justify-center py-12 text-sm text-muted">
            <Loader2 className="mr-2 h-4 w-4 animate-spin" strokeWidth={1.5} aria-hidden />
            正在本地批量质检 {files.length} 份材料…
          </div>
        ) : (
          <ul className="divide-y divide-line">
            {visible.map((item) => {
              const result = item.result;
              const { name, studentId } = batchMember(item);
              const outlier = result?.diagnostics.find(d => d.code === STUDENT_ID_OUTLIER_CODE);
              const mismatches = calibers.flatMap(group => group.outliers
                .filter(o => o.students.some(student => student.id === item.id))
                .map(() => `${group.fieldName}待核对`));
              if (studentIds.some(group => group.students.some(student => student.id === item.id))) mismatches.push('学号格式待核对');
              if (structures.some(group => group.outliers.some(outlier => outlier.students.some(student => student.id === item.id)))) mismatches.push('表格结构待核对');
              const needsReview = crossRisk.plagiarism.has(item.id) || mismatches.length > 0;
              const issue = outlier ?? result?.diagnostics.find(d => d.severity === 'error')
                ?? result?.diagnostics.find(d => d.severity === 'warning');

              return (
                <li
                  key={item.id}
                  className={`grid gap-2 px-4 py-3 hover:bg-canvas md:items-center ${memberColumns}`}
                >
                  <div className="min-w-0">
                    <p className="flex items-center gap-2">
                      <span className="truncate text-sm font-medium text-ink">{name || '（未填姓名）'}</span>
                      <span className="font-mono text-2xs text-muted">{studentId || '—'}</span>
                    </p>
                    <p className="truncate font-mono text-2xs text-muted">{item.fileName}</p>
                  </div>
                  <div className="min-w-0 break-words text-xs leading-5 text-muted">
                    {issue ? <p title={issue.message} className={outlier ? 'text-warning' : 'line-clamp-2'}>{issue.message}</p>
                      : !item.formatIssue && !item.readOnly && !needsReview && !crossRisk.collisions.has(item.id) && !item.error && <span className="text-muted">—</span>}
                    {crossRisk.collisions.has(item.id) && (
                      <p className="mt-1 text-2xs text-error">跨文件撞号：与他人号码完全相同</p>
                    )}
                    {mismatches.map(message => <p key={message} className="mt-1 text-2xs text-warning">{message}</p>)}
                    {crossRisk.plagiarism.has(item.id) && (
                      <p className="mt-1 text-2xs text-warning">长文与其他同学有重合，请核对</p>
                    )}
                    {item.formatIssue && (
                      <p className="mt-1 flex flex-wrap items-center gap-1.5 text-2xs text-error">
                        <span className="rounded-sm border border-error/30 bg-error/5 px-1 py-0.5 font-mono">
                          {formatLabels[item.formatIssue.code]}
                        </span>
                        <span className="min-w-0 break-words">{item.formatIssue.title}</span>
                      </p>
                    )}
                    {item.readOnly && (
                      <p className="mt-1 flex flex-wrap items-center gap-1.5 text-2xs text-accent">
                        <span className="rounded-sm border border-accent/30 bg-accent/5 px-1 py-0.5 font-mono">
                          PDF 只读复核
                        </span>
                        {item.pdf && (
                          <span className="font-mono text-muted">
                            真实 {item.pdf.pageCount} 页
                          </span>
                        )}
                      </p>
                    )}
                  </div>

                  {item.error ? (
                    <p className="col-span-full text-2xs text-error md:col-span-4">{item.error}</p>
                  ) : (
                    <>
                      <div className="flex flex-wrap items-center gap-3 md:contents">
                        {[
                          { label: '必须改', count: result?.errorCount, color: 'font-semibold text-error' },
                          { label: '建议改', count: result?.warningCount, color: 'text-muted' },
                          { label: '可自动修复', count: result?.autoFixableCount, color: 'font-medium text-accent' },
                        ].map(({ label, count, color }) => (
                          <span key={label} className={`tabular font-mono text-2xs md:text-sm ${count ? color : 'font-normal text-muted'}`}>
                            <span className="text-muted md:hidden">{label} </span>{count ?? 0}
                          </span>
                        ))}
                      </div>

                      <div className="flex items-center gap-2 md:justify-end">
                        {result?.passed && needsReview ? (
                          <span className="rounded-md bg-warning/5 px-2 py-1 text-2xs font-medium text-warning">已通过 · 需复核</span>
                        ) : result?.passed ? (
                          <SeverityChip severity="pass" />
                        ) : (
                          <SeverityChip severity="error" />
                        )}
                        <button
                          type="button"
                          onClick={() => startReview(item)}
                          className="inline-flex items-center gap-1 rounded border border-line px-2 py-1 text-2xs font-medium text-ink transition-colors duration-150 hover:border-ink/30 hover:bg-surface"
                        >
                          <UserSearch className="h-3.5 w-3.5" strokeWidth={1.5} aria-hidden />
                          {onStartReview ? '连审' : '查看'}
                        </button>
                      </div>
                    </>
                  )}
                </li>
              );
            })}
            {visible.length === 0 && (
              <li className="flex items-center justify-center gap-2 px-4 py-10 text-sm text-muted">
                <Check className="h-4 w-4 text-pass" strokeWidth={1.5} aria-hidden />
                没有需要退回修改的材料
              </li>
            )}
          </ul>
        )}
      </section>

      {compareIndex !== undefined && plagiarism[compareIndex] && <SimilarityDrawer pair={plagiarism[compareIndex]}
        members={displayItems} onClose={() => setCompareIndex(undefined)}
        onCopy={async () => {
          const ok = await copyText(reviewReminder([], [crossAudit.plagiarism[compareIndex]]));
          toast(ok ? '已复制雷同核实提醒' : '复制失败，请检查剪贴板权限', ok ? 'success' : 'warning');
        }} />}
      {exportOpen && (
        <RosterExportPanel items={items} pack={pack} onClose={() => setExportOpen(false)} />
      )}
    </div>
  );
}

function SimilarityDrawer({ pair, members, onClose, onCopy }: {
  pair: PlagiarismPair; members: BatchItem[]; onClose: () => void; onCopy: () => void;
}) {
  const dialog = useRef<HTMLDialogElement>(null);
  // 在卸载 DOM 前关闭原生对话框，让焦点回到打开对比的按钮。
  useLayoutEffect(() => {
    const node = dialog.current!;
    node.showModal();
    const overflow = document.body.style.overflow;
    document.body.style.overflow = 'hidden';
    if (!window.matchMedia('(prefers-reduced-motion: reduce)').matches) {
      node.animate([{ transform: 'translateX(12%)', opacity: 0 }, { transform: 'none', opacity: 1 }], { duration: 190, easing: 'ease-out' });
    }
    return () => {
      node.close();
      document.body.style.overflow = overflow;
    };
  }, []);
  return (
    <dialog ref={dialog} aria-modal="true" aria-labelledby="similarity-title" onCancel={onClose}
      onClick={e => { if (e.target === e.currentTarget && e.clientX < e.currentTarget.getBoundingClientRect().left) onClose(); }}
      className="fixed inset-y-0 left-auto right-0 m-0 h-dvh max-h-none w-full max-w-4xl bg-surface p-0 text-ink shadow-2xl backdrop:bg-scrim/25">
      <div className="flex h-full flex-col">
        <header className="border-b border-line p-4 sm:px-7 sm:py-5">
          <div className="flex items-center gap-3">
            <h2 id="similarity-title" className="text-base font-semibold">长文雷同对比</h2>
            <span className="rounded-md bg-warning/5 px-2 py-1 text-xs font-medium text-warning">相似度 {Math.round(pair.similarity * 100)}%</span>
            <kbd className="ml-auto text-2xs text-muted">Esc</kbd>
            <button type="button" className="grid h-8 w-8 shrink-0 place-items-center rounded-lg text-muted hover:bg-instrument" onClick={onClose} aria-label="关闭对比" title="关闭对比（Esc）"><X className="h-4 w-4" aria-hidden /></button>
          </div>
          <div className="mt-2 grid gap-2 sm:grid-cols-2">
            {[pair.a, pair.b].map(source => {
              const member = members.find(item => item.id === source.id);
              const number = member && batchMember(member).studentId;
              return <div key={source.id} className="min-w-0 text-xs">
                {source.name || '未填姓名'} · 学号尾号 {number?.slice(-4) || '未填写'}
                <p className="truncate text-2xs text-muted" title={source.fileName}>{source.fileName}</p>
              </div>;
            })}
          </div>
          <div className="mt-2 flex flex-wrap items-center justify-between gap-2">
            <p className="text-xs leading-relaxed text-muted">浅琥珀色标出连续重合的原文。已排除常见套话，请结合统一模板和个人经历核对。</p>
            <Button size="sm" onClick={onCopy} icon={<Copy aria-hidden className="h-3.5 w-3.5" />}>复制雷同核实提醒</Button>
          </div>
        </header>
        <div className="thin-scroll grid min-h-0 flex-1 grid-cols-1 content-start divide-y divide-line overflow-y-auto sm:grid-cols-2 sm:content-stretch sm:divide-x sm:divide-y-0">
          {[pair.a, pair.b].map((source, i) => {
            const ranges = sharedTextRanges(source.text, i ? pair.a.text : pair.b.text);
            return <article key={source.id} className="min-w-0">
              <div className="sticky top-0 border-b border-line bg-canvas px-3 py-3 sm:px-7">
                <h3 className="break-all text-sm font-semibold">{source.name || source.fileName}</h3>
                <p className="mt-1 break-words text-xs text-muted">{source.label}</p>
              </div>
              <p className="whitespace-pre-wrap break-words p-4 text-sm leading-7 sm:p-7 sm:leading-8">
                {ranges.map(({ start, end }, index) => <span key={start}>
                  {source.text.slice(ranges[index - 1]?.end ?? 0, start)}
                  <mark className="box-decoration-clone rounded-[3px] bg-warning/15 px-0.5 py-0.5 text-inherit">{source.text.slice(start, end)}</mark>
                </span>)}
                {source.text.slice(ranges.at(-1)?.end ?? 0)}
              </p>
            </article>;
          })}
        </div>
      </div>
    </dialog>
  );
}
