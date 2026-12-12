import { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import {
  ArrowLeft,
  ArrowRight,
  Check,
  ChevronDown,
  Download,
  FilePlus2,
  Loader2,
  Redo2,
  ShieldCheck,
  Trash2,
  Undo2,
  Wrench,
} from 'lucide-react';
import { downloadBlob } from '../core/batch';
import { numberIssues } from '../core/diagnostics';
import { applyCellEditsLosslessDetailed, applyDocxOperations, toDocxBlob } from '../core/docxEngine';
import {
  formatDraftTime,
  getDraftStore,
  type DraftSnapshot,
} from '../core/draftStorage';
import { DocumentHistory } from '../core/history';
import { buildCellFixPreview, fixableCellKeys } from '../core/fixPreview';
import { detectRecommendedPreset, type DetectResult } from '../core/autoDetectPreset';
import { humanizeCoordinate } from '../core/humanize';
import { embedPhotoLossless, renderIdPhotoPng } from '../core/photoEmbedder';
import { fixDocument } from '../core/pipeline';
import { maskFreeText, maskName, maskValidationResult } from '../core/privacyMask';
import { useInspection } from '../hooks/useInspection';
import { usePrivacyMask } from '../hooks/usePrivacyMask';
import type {
  AppliedFix,
  ParsedDocx,
  CellEditPatch,
  Diagnostic,
  DocxOperation,
  EditDiffEntry,
  RulePack,
  SourceFile,
} from '../types';
import { DiagnosticsPanel } from './DiagnosticsPanel';
import { FormatGuardCard } from './FormatGuardCard';
import { PrivacyMaskToggle } from './PrivacyMaskToggle';
import { useToast } from './Toast';
import { TablePreview } from './TablePreview';
import { Button, Segmented } from './ui';

/** 批审「逐份键盘快审流」上下文。 */
export interface ReviewProps {
  /** 当前序号（0 起）。 */
  position: number;
  total: number;
  onlyFailed: boolean;
  onToggleOnlyFailed: () => void;
  onPrev: () => void;
  onNext: () => void;
  onExit: () => void;
}

interface SingleWorkspaceProps {
  source: SourceFile;
  pack: RulePack;
  onSourceChange: (source: SourceFile | null) => void;
  review?: ReviewProps;
  /** 自动识别回调：由外层决定自动套用 / 回退通用兜底 / 仅给切换建议。 */
  onAutoDetect?: (result: DetectResult) => void;
}

type MobileTab = 'preview' | 'diagnostics';

function toArrayBuffer(bytes: Uint8Array): ArrayBuffer {
  const copy = new Uint8Array(bytes.byteLength);
  copy.set(bytes);
  return copy.buffer;
}

/** 焦点在文本输入里时不劫持原生撤销 / 方向键；复选框、单选、按钮不算。 */
function isTextEntry(target: EventTarget | null): boolean {
  if (!(target instanceof HTMLElement)) return false;
  if (target.isContentEditable) return true;
  const tag = target.tagName.toLowerCase();
  if (tag === 'textarea') return true;
  if (tag !== 'input') return false;
  const type = (target as HTMLInputElement).type?.toLowerCase() ?? 'text';
  return !['checkbox', 'radio', 'button', 'submit', 'file', 'range'].includes(type);
}

/** 自动修复的 `AppliedFix` 与原地修改的 `EditDiffEntry` 统一成一份对照历史。 */
function diffsOf(applied: AppliedFix[]): EditDiffEntry[] {
  return applied.map((item) => ({
    field: item.title,
    coordinate: item.coordinate,
    before: item.before,
    after: item.after,
    source: '自动修复' as const,
  }));
}

export function SingleWorkspace({ source, pack, onSourceChange, review, onAutoDetect }: SingleWorkspaceProps) {
  const { toast } = useToast();
  const [blindTerms, setBlindTerms] = useState<string[]>([]);
  const { parsed, result, busy, error, formatIssue } = useInspection(source, pack, blindTerms);
  const detectedRef = useRef<ParsedDocx | null>(null);
  const scannedRef = useRef<ParsedDocx | null>(null);
  const internalBytesRef = useRef<Uint8Array | null>(null);
  const [scanVersion, setScanVersion] = useState(0);

  useEffect(() => {
    if (!parsed || scannedRef.current === parsed) return;
    scannedRef.current = parsed;
    if (internalBytesRef.current !== source.bytes) setScanVersion((value) => value + 1);
    internalBytesRef.current = null;
  }, [parsed, source.bytes]);

  /** 文档解析完成后做一次确定性场景识别，由外层决定是否套用 / 回退。 */
  useEffect(() => {
    if (!parsed || !onAutoDetect) return;
    if (detectedRef.current === parsed) return;
    detectedRef.current = parsed;
    onAutoDetect(detectRecommendedPreset(parsed));
  }, [parsed, onAutoDetect]);
  const { masked } = usePrivacyMask();
  const [activeId, setActiveId] = useState<string | null>(null);
  const [flashNonce, setFlashNonce] = useState(0);
  const [fixing, setFixing] = useState(false);
  const [editing, setEditing] = useState(false);
  const [applied, setApplied] = useState<AppliedFix[]>([]);
  const [diffs, setDiffs] = useState<EditDiffEntry[]>([]);
  const [diffOpen, setDiffOpen] = useState(false);
  const [scoreBefore, setScoreBefore] = useState<number | null>(null);
  const [status, setStatus] = useState<string | null>(null);
  const [mobileTab, setMobileTab] = useState<MobileTab>('preview');
  const [draft, setDraft] = useState<DraftSnapshot | null>(null);
  const [historyVersion, setHistoryVersion] = useState(0);
  /** 悬停「修复」按钮时的预览诊断（null = 恢复原文）。 */
  const [previewDiagnostics, setPreviewDiagnostics] = useState<Diagnostic[] | null>(null);
  /** 一键修复完成信号：驱动报错卡淡出 + 左侧单元格确认高光。 */
  const [fadeNonce, setFadeNonce] = useState(0);
  const [confirm, setConfirm] = useState<{ nonce: number; keys: string[] } | null>(null);

  const history = useRef(new DocumentHistory());
  const draftStore = useMemo(() => getDraftStore(), []);
  const sourceRef = useRef(source);
  sourceRef.current = source;

  const numbers = useMemo(
    () => (result ? numberIssues(result.diagnostics) : new Map<string, number>()),
    [result],
  );

  /**
   * 展示层脱敏副本：`result` 本身（诊断定位、修复补丁、导出文件名）保持原样，
   * 只有渲染用的 `displayResult` 被打了码，所以无损写回与下载不受影响。
   */
  const displayResult = useMemo(
    () => (masked && result ? maskValidationResult(result) : result),
    [masked, result],
  );

  const realName = result?.fields.name?.value ?? '';
  const displayText = (value: string): string => {
    if (!masked) return value;
    let out = maskFreeText(value);
    if (realName !== '') out = out.split(realName).join(maskName(realName));
    return out;
  };

  const fixableCount = result?.autoFixableCount ?? 0;
  /** Discovery → fix → export is closed: hand the primary CTA to the download. */
  const fixCompleted = applied.length > 0 && fixableCount === 0;

  /** 悬停预演：把命中的诊断换成「修复后文本」映射交给左侧表格。 */
  const previewMap = useMemo(() => {
    if (!result || !previewDiagnostics || previewDiagnostics.length === 0) return null;
    return buildCellFixPreview(result, previewDiagnostics);
  }, [result, previewDiagnostics]);

  const handleSelect = (diagnostic: Diagnostic): void => {
    setActiveId(diagnostic.id);
    setFlashNonce((value) => value + 1);
    if (diagnostic.location) setMobileTab('preview');
  };

  /** 记录撤销帧 + 本地暂存 + 通知外部（连审流 / 列表同步）。 */
  const publish = useCallback(
    (next: SourceFile, label: string): void => {
      internalBytesRef.current = next.bytes;
      history.current.record({ fileName: sourceRef.current.fileName, bytes: sourceRef.current.bytes });
      setHistoryVersion((value) => value + 1);
      onSourceChange(next);
      void draftStore
        .save({
          fileName: next.fileName,
          bytes: next.bytes,
          savedAt: Date.now(),
          label,
        })
        .catch(() => undefined);
    },
    [draftStore, onSourceChange],
  );

  const runFix = async (): Promise<{ blob: Blob; fileName: string } | null> => {
    if (!parsed || !result) return null;
    setFixing(true);
    try {
      const confirmKeys = fixableCellKeys(result);
      const outcome = await fixDocument(parsed, result);
      setScoreBefore(result.score);
      setApplied(outcome.applied);
      setDiffs(diffsOf(outcome.applied));
      setPreviewDiagnostics(null);
      setConfirm({ nonce: Date.now(), keys: confirmKeys });
      setFadeNonce((value) => value + 1);
      publish(
        {
          fileName: outcome.fileName,
          bytes: outcome.bytes,
          origin: source.origin,
          label: source.label,
        },
        '一键无损修复',
      );
      setStatus(`已无损修复 ${outcome.applied.length} 项 · 输出 ${outcome.fileName}`);
      toast(`一键无损修复完成 · ${outcome.applied.length} 项`, 'success');
      return { blob: outcome.blob, fileName: outcome.fileName };
    } catch (fixError) {
      setStatus(fixError instanceof Error ? fixError.message : '修复失败');
      return null;
    } finally {
      setFixing(false);
    }
  };

  /** 原地无损写回：只改目标单元格的 <w:t>，写完立即重新体检。 */
  const applyEdits = async (edits: CellEditPatch[]): Promise<void> => {
    if (edits.length === 0) return;
    setEditing(true);
    try {
      const outcome = await applyCellEditsLosslessDetailed(toArrayBuffer(source.bytes), edits);
      if (outcome.diffs.length === 0) {
        setStatus('这一格已经是目标内容，无需改写');
        return;
      }
      setScoreBefore(result?.score ?? null);
      setDiffs((prev) => [...prev, ...outcome.diffs]);
      setDiffOpen(true);
      publish(
        {
          fileName: source.fileName,
          bytes: new Uint8Array(outcome.buffer),
          origin: source.origin,
          label: source.label,
        },
        '原地补填',
      );
      setStatus(`已原地写回 ${outcome.diffs.length} 处 · 包结构校验通过`);
    } catch (editError) {
      setStatus(editError instanceof Error ? editError.message : '原地写回失败');
    } finally {
      setEditing(false);
    }
  };

  /** 包级无损操作：净表 / 盲审脱敏 / 抬头补填。 */
  const applyOperations = async (ops: DocxOperation[]): Promise<void> => {
    if (ops.length === 0) return;
    setEditing(true);
    try {
      const outcome = await applyDocxOperations(toArrayBuffer(source.bytes), ops);
      if (outcome.applied.length === 0) {
        setStatus('文档里没有需要处理的内容');
        return;
      }
      setScoreBefore(result?.score ?? null);
      setDiffs((prev) => [
        ...prev,
        ...outcome.applied.map((item) => ({
          field: item.title,
          coordinate: item.coordinate,
          before: item.before,
          after: item.after,
          source: (ops[0].kind === 'blindDesensitize' ? '盲审脱敏' : '净表清理') as EditDiffEntry['source'],
        })),
      ]);
      setDiffOpen(true);
      publish(
        {
          fileName: source.fileName,
          bytes: new Uint8Array(outcome.buffer),
          origin: source.origin,
          label: source.label,
        },
        '净表清理',
      );
      setStatus(`已执行 ${outcome.applied.length} 项无损操作 · 包结构校验通过`);
    } catch (operationError) {
      setStatus(operationError instanceof Error ? operationError.message : '操作失败');
    } finally {
      setEditing(false);
    }
  };

  /** 选择照片 → 本地 5:7 裁剪 → 无损嵌表。 */
  const handleEmbedPhoto = async (
    location: NonNullable<Diagnostic['location']>,
    file: File,
  ): Promise<void> => {
    setEditing(true);
    try {
      const photo = await renderIdPhotoPng(file);
      const outcome = await embedPhotoLossless(toArrayBuffer(source.bytes), {
        tableIndex: location.tableIndex,
        row: location.row,
        col: location.col,
        png: photo.bytes,
        pixelWidth: photo.width,
        pixelHeight: photo.height,
      });
      setScoreBefore(result?.score ?? null);
      setDiffs((prev) => [
        ...prev,
        ...outcome.applied.map((item) => ({
          field: item.title,
          coordinate: item.coordinate,
          before: item.before,
          after: item.after,
          source: '照片贴入' as const,
        })),
      ]);
      setDiffOpen(true);
      publish(
        {
          fileName: source.fileName,
          bytes: new Uint8Array(outcome.buffer),
          origin: source.origin,
          label: source.label,
        },
        '照片贴入',
      );
      setStatus('已按 5:7 裁剪贴入证件照 · 包结构校验通过');
    } catch (photoError) {
      setStatus(photoError instanceof Error ? photoError.message : '照片贴入失败');
    } finally {
      setEditing(false);
    }
  };

  /** 撤销 / 重做：纯内存版本栈，最多 20 步。 */
  const stepHistory = useCallback(
    (direction: 'undo' | 'redo'): void => {
      const current = { fileName: sourceRef.current.fileName, bytes: sourceRef.current.bytes };
      const snapshot =
        direction === 'undo' ? history.current.undo(current) : history.current.redo(current);
      if (!snapshot) return;
      setHistoryVersion((value) => value + 1);
      onSourceChange({
        fileName: snapshot.fileName,
        bytes: snapshot.bytes,
        origin: sourceRef.current.origin,
        label: sourceRef.current.label,
      });
      setStatus(direction === 'undo' ? '已撤销上一步' : '已重做上一步');
      toast(direction === 'undo' ? '已撤销上一步' : '已重做上一步');
    },
    [onSourceChange, toast],
  );

  const canUndo = historyVersion >= 0 && history.current.canUndo;
  const canRedo = historyVersion >= 0 && history.current.canRedo;

  /* 快捷键：Ctrl/Cmd+Z 撤销、Ctrl/Cmd+Y 重做；聚焦输入框时不劫持原生撤销。 */
  useEffect(() => {
    const onKeyDown = (event: KeyboardEvent): void => {
      if (isTextEntry(event.target)) return;

      const meta = event.metaKey || event.ctrlKey;
      if (!meta) return;
      const key = event.key.toLowerCase();
      if (key === 'z' && !event.shiftKey) {
        event.preventDefault();
        stepHistory('undo');
        return;
      }
      if (key === 'y' || (key === 'z' && event.shiftKey)) {
        event.preventDefault();
        stepHistory('redo');
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [stepHistory]);

  /* 连审流键盘快审：← / → 切上一份 / 下一份。 */
  useEffect(() => {
    if (!review) return;
    const onKeyDown = (event: KeyboardEvent): void => {
      if (isTextEntry(event.target)) return;
      if (event.metaKey || event.ctrlKey || event.altKey) return;
      if (event.key === 'ArrowLeft') {
        event.preventDefault();
        review.onPrev();
        return;
      }
      if (event.key === 'ArrowRight') {
        event.preventDefault();
        review.onNext();
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [review]);

  /* 本地暂存恢复提示：只在本机 IndexedDB，绝不出本机。 */
  useEffect(() => {
    let cancelled = false;
    void draftStore
      .load()
      .then((snapshot) => {
        if (!cancelled && snapshot && snapshot.fileName !== sourceRef.current.fileName) {
          setDraft(snapshot);
        }
      })
      .catch(() => undefined);
    return () => {
      cancelled = true;
    };
  }, [draftStore]);

  const handleRestoreDraft = (): void => {
    if (!draft) return;
    onSourceChange({
      fileName: draft.fileName,
      bytes: draft.bytes,
      origin: 'upload',
    });
    setDraft(null);
    setStatus('已恢复上次的本地表格进度');
  };

  const handleDiscardDraft = (): void => {
    setDraft(null);
    void draftStore.clear().catch(() => undefined);
  };

  const handleDownload = async (): Promise<void> => {
    if (!result || !parsed) return;
    if (result.autoFixableCount > 0) {
      const outcome = await runFix();
      if (outcome) {
        downloadBlob(outcome.blob, outcome.fileName);
        toast(`已导出 ${outcome.fileName}`, 'success');
      }
      return;
    }
    downloadBlob(toDocxBlob(source.bytes), result.suggestedFileName);
    void draftStore.clear().catch(() => undefined);
    setStatus(`已导出 ${result.suggestedFileName}`);
    toast(`已导出 ${result.suggestedFileName}`, 'success');
  };

  if (formatIssue) {
    return (
      <FormatGuardCard
        fileName={source.fileName}
        inspection={formatIssue}
        onReselect={() => onSourceChange(null)}
      />
    );
  }

  if (error) {
    return (
      <div className="mx-auto max-w-[720px] px-4 py-12 sm:px-6">
        <p
          role="alert"
          className="rounded-lg border border-error/30 bg-error/5 px-4 py-3 text-sm text-error"
        >
          {error}
        </p>
        <Button className="mt-4" onClick={() => onSourceChange(null)}>
          重新选择文件
        </Button>
      </div>
    );
  }

  return (
    <div className="flex flex-col">
      {/* 载入 / 修复时的克制轻扫描光效 */}
      <div className="h-0.5 w-full overflow-hidden bg-transparent" aria-hidden>
        {scanning && (
          <div className="scan-sweep h-full w-1/3 rounded-full bg-gradient-to-r from-transparent via-accent to-transparent" />
        )}
      </div>

      <div className="flex flex-wrap items-center gap-x-3 gap-y-2 border-b border-line bg-surface/70 px-4 py-2.5 sm:px-6">
        <div className="min-w-0">
          <p className="truncate font-mono text-sm text-ink">{displayText(source.fileName)}</p>
          <p className="truncate text-2xs text-muted">
            {source.origin === 'demo'
              ? `演示样表 · ${source.label ?? ''}`
              : source.origin === 'batch'
                ? '来自批量终审列表'
                : '本地上传'}
          </p>
        </div>

        <div className="ml-auto flex flex-wrap items-center gap-2">
          <PrivacyMaskToggle />
          <button
            type="button"
            onClick={() => stepHistory('undo')}
            disabled={!canUndo || busy || fixing || editing}
            aria-label="撤销上一步（Ctrl+Z）"
            title="撤销上一步（Ctrl+Z）"
            className="inline-flex h-8 w-8 items-center justify-center rounded-full border border-line bg-surface text-ink transition-colors duration-150 hover:border-accent/40 disabled:cursor-not-allowed disabled:text-muted/50"
          >
            <Undo2 className="h-4 w-4" strokeWidth={1.75} aria-hidden />
          </button>
          <button
            type="button"
            onClick={() => stepHistory('redo')}
            disabled={!canRedo || busy || fixing || editing}
            aria-label="重做上一步（Ctrl+Y）"
            title="重做上一步（Ctrl+Y）"
            className="inline-flex h-8 w-8 items-center justify-center rounded-full border border-line bg-surface text-ink transition-colors duration-150 hover:border-accent/40 disabled:cursor-not-allowed disabled:text-muted/50"
          >
            <Redo2 className="h-4 w-4" strokeWidth={1.75} aria-hidden />
          </button>
          <button
            type="button"
            onClick={handleDiscardDraft}
            aria-label="清空本地暂存"
            title="清空本地暂存（IndexedDB，只在本机）"
            className="inline-flex h-8 w-8 items-center justify-center rounded-full border border-line bg-surface text-muted transition-colors duration-150 hover:border-accent/40 hover:text-ink"
          >
            <Trash2 className="h-4 w-4" strokeWidth={1.75} aria-hidden />
          </button>
          <Button
            variant={fixCompleted ? 'ghost' : 'primary'}
            onClick={() => void runFix()}
            onHoverChange={(hovering) =>
              setPreviewDiagnostics(
                hovering && result
                  ? result.diagnostics.filter((item) => item.autoFixable)
                  : null,
              )
            }
            disabled={fixing || busy || !result || fixableCount === 0}
            icon={
              fixing ? (
                <Loader2 className="h-4 w-4 animate-spin" strokeWidth={1.75} aria-hidden />
              ) : fixCompleted ? (
                <Check className="h-4 w-4 text-pass" strokeWidth={1.75} aria-hidden />
              ) : (
                <Wrench className="h-4 w-4" strokeWidth={1.75} aria-hidden />
              )
            }
          >
            <span className="hidden sm:inline">
              {fixCompleted ? '已全部修复' : '一键无损修复'}
            </span>
            <span className="sm:hidden">{fixCompleted ? '已修复' : `一键修复 (${fixableCount})`}</span>
            <span className="tabular hidden font-mono text-2xs opacity-80 sm:inline">
              （{fixableCount} 项可自动修复）
            </span>
          </Button>
          <Button
            variant={fixCompleted ? 'primary' : 'secondary'}
            onClick={() => void handleDownload()}
            disabled={fixing || busy || !result}
            icon={<Download className="h-4 w-4" strokeWidth={1.75} aria-hidden />}
          >
            下载规范 .docx
          </Button>
          <Button
            variant="ghost"
            onClick={() => onSourceChange(null)}
            icon={<FilePlus2 className="h-4 w-4" strokeWidth={1.75} aria-hidden />}
          >
            更换文件
          </Button>
        </div>
      </div>

      {review && (
        <div
          role="status"
          className="flex flex-wrap items-center gap-2 border-b border-accent/25 bg-accent/[0.05] px-4 py-2 sm:px-6"
        >
          <span className="tabular font-mono text-xs font-medium text-ink">
            第 {review.position + 1} / {review.total} 份
          </span>
          <label className="inline-flex items-center gap-1.5 text-2xs text-muted">
            <input
              type="checkbox"
              checked={review.onlyFailed}
              onChange={review.onToggleOnlyFailed}
              className="h-3.5 w-3.5 accent-accent"
            />
            仅看未通过
          </label>
          <div className="ml-auto flex items-center gap-1.5">
            <button
              type="button"
              onClick={review.onPrev}
              disabled={review.position <= 0}
              className="inline-flex items-center gap-1 rounded-full border border-line bg-surface px-2.5 py-1 text-2xs font-medium text-ink transition-colors duration-150 hover:border-accent/40 disabled:cursor-not-allowed disabled:text-muted/60"
            >
              <ArrowLeft className="h-3.5 w-3.5" strokeWidth={1.75} aria-hidden />
              上一份（←）
            </button>
            <button
              type="button"
              onClick={review.onNext}
              disabled={review.position >= review.total - 1}
              className="inline-flex items-center gap-1 rounded-full border border-line bg-surface px-2.5 py-1 text-2xs font-medium text-ink transition-colors duration-150 hover:border-accent/40 disabled:cursor-not-allowed disabled:text-muted/60"
            >
              下一份（→）
              <ArrowRight className="h-3.5 w-3.5" strokeWidth={1.75} aria-hidden />
            </button>
            <button
              type="button"
              onClick={review.onExit}
              className="rounded-full px-2 py-1 text-2xs text-muted underline-offset-2 hover:text-ink hover:underline"
            >
              退出连审
            </button>
          </div>
        </div>
      )}

      {draft && (
        <div
          role="status"
          className="flex flex-wrap items-center gap-2 border-b border-warning/25 bg-warning/[0.06] px-4 py-2 sm:px-6"
        >
          <p className="min-w-0 flex-1 text-2xs text-ink">
            检测到上次未下载的本地表格进度（{draft.fileName} · {formatDraftTime(draft.savedAt)}），只保存在本机浏览器
          </p>
          <button
            type="button"
            onClick={handleRestoreDraft}
            className="rounded-full border border-accent bg-accent px-2.5 py-1 text-2xs font-medium text-white"
          >
            恢复
          </button>
          <button
            type="button"
            onClick={handleDiscardDraft}
            className="rounded-full px-2 py-1 text-2xs text-muted underline-offset-2 hover:text-ink hover:underline"
          >
            忽略并清空
          </button>
        </div>
      )}

      {diffs.length > 0 && (
        <div className="border-b border-pass/30 bg-pass/[0.06] px-4 py-3 sm:px-6">
          <div className="flex flex-wrap items-center gap-3">
            <p className="score-pop text-sm font-semibold text-pass sm:text-base">
              合规评分{' '}
              <span className="font-mono tabular">
                {scoreBefore ?? result?.score ?? 0} → {result?.score ?? 0} 分
              </span>
              <span className="text-ink"> · 已无损修改 {diffs.length} 处</span>
            </p>
            {result?.passed && (
              <span className="badge-pop inline-flex items-center gap-1.5 rounded-full bg-pass px-3 py-1 text-2xs font-semibold text-white">
                <ShieldCheck className="h-3.5 w-3.5" strokeWidth={2} aria-hidden />
                合规通关 · Word 打开零乱版
              </span>
            )}
            <span className="text-2xs text-muted">双击左侧表格任意单元格可继续原地改字</span>
          </div>

          <button
            type="button"
            onClick={() => setDiffOpen((open) => !open)}
            aria-expanded={diffOpen}
            aria-controls="edit-diff-body"
            className="mt-2 inline-flex items-center gap-1.5 rounded-md border border-line bg-surface px-3 py-1 text-2xs font-medium text-ink hover:border-accent/40"
          >
            <ChevronDown
              className={`h-3.5 w-3.5 text-muted transition-transform duration-150 ${
                diffOpen ? '' : '-rotate-90'
              }`}
              strokeWidth={1.75}
              aria-hidden
            />
            本次修改明细对照（共 {diffs.length} 处）
          </button>

          {diffOpen && (
            <ul id="edit-diff-body" className="graphite mt-2 space-y-1.5 p-3">
              {diffs.map((item, index) => (
                <li
                  key={`${item.coordinate}-${index}`}
                  className="flex min-w-0 flex-wrap items-center gap-x-2 gap-y-1 break-all rounded-md border border-white/10 px-2.5 py-1.5 text-xs"
                >
                  <span className="rounded-md border border-white/10 px-2 py-0.5 text-2xs text-slate-300">
                    {item.source}
                  </span>
                  <span className="font-medium text-slate-100">{item.field}</span>
                  {item.coordinate && (
                    <span className="font-mono text-2xs text-slate-300">
                      {humanizeCoordinate(item.coordinate, item.field)}
                    </span>
                  )}
                  <span className="font-mono text-slate-100">{displayText(item.before) || '（空）'}</span>
                  <span className="text-slate-300" aria-hidden>
                    →
                  </span>
                  <span className="break-all font-mono font-medium text-cyan-300">
                    {displayText(item.after) || '（空）'}
                  </span>
                </li>
              ))}
            </ul>
          )}

          {status && <p className="mt-2 font-mono text-2xs text-muted">{status}</p>}
        </div>
      )}

      {diffs.length === 0 && result?.passed && !busy && (
        <div className="border-b border-pass/25 bg-pass/[0.05] px-4 py-2.5 sm:px-6">
          <p className="flex items-center gap-2 text-xs font-medium text-pass">
            <Check className="h-4 w-4" strokeWidth={2} aria-hidden />
            这份表已经合规，可以直接下载提交。
          </p>
        </div>
      )}

      {diffs.length === 0 && status && (
        <div className="border-b border-line bg-canvas px-4 py-2 sm:px-6">
          <p className="font-mono text-2xs text-ink">{status}</p>
        </div>
      )}

      <div className="border-b border-line px-4 py-2 lg:hidden">
        <Segmented<MobileTab>
          size="sm"
          ariaLabel="视图切换"
          value={mobileTab}
          onChange={setMobileTab}
          options={[
            { value: 'preview', label: '表格预览' },
            {
              value: 'diagnostics',
              label: '问题清单',
              count: result ? result.errorCount + result.warningCount : undefined,
            },
          ]}
        />
      </div>

      {/*
        桌面端双栏各自内部滚动（视口高度减去顶栏）；移动端单栏随整页自然滚动，
        外层不锁死高度，因此任何内容都不会被父容器裁切。
      */}
      <div className="grid lg:h-[calc(100dvh-3.5rem)] lg:min-h-0 lg:grid-cols-[minmax(0,1fr)_400px] xl:grid-cols-[minmax(0,1fr)_440px]">
        <section
          aria-label="文档表格预览"
          className={`relative min-w-0 overflow-hidden lg:min-h-0 ${
            mobileTab === 'preview' ? 'block' : 'hidden'
          } lg:block`}
        >
          {parsed && displayResult && scanVersion > 0 && (
            <div key={scanVersion} className="scan-sweep" aria-hidden />
          )}
          {parsed && displayResult ? (
            <TablePreview
              parsed={parsed}
              pack={pack}
              diagnostics={displayResult.diagnostics}
              numbers={numbers}
              activeId={activeId}
              flashNonce={flashNonce}
              onSelect={handleSelect}
              onCommitCellEdit={(patch) => applyEdits([patch])}
              preview={previewMap}
              confirm={confirm}
            />
          ) : (
            <div className="flex h-full items-center justify-center text-sm text-muted">
              <Loader2 className="mr-2 h-4 w-4 animate-spin" strokeWidth={1.75} aria-hidden />
              正在本地解析文档…
            </div>
          )}
        </section>

        <aside
          aria-label="问题清单"
          className={`min-w-0 border-line bg-surface/60 lg:min-h-0 lg:border-l ${
            mobileTab === 'diagnostics' ? 'block' : 'hidden'
          } lg:block`}
        >
          {displayResult ? (
            <DiagnosticsPanel
              result={displayResult}
              pack={pack}
              numbers={numbers}
              activeId={activeId}
              onSelect={handleSelect}
              onApplyEdits={applyEdits}
              onApplyOperations={applyOperations}
              onEmbedPhoto={handleEmbedPhoto}
              blindTerms={blindTerms}
              onBlindTermsChange={setBlindTerms}
              editing={editing}
              onPreviewChange={setPreviewDiagnostics}
              fadeNonce={fadeNonce}
            />
          ) : (
            <div className="flex h-full items-center justify-center text-sm text-muted">
              正在运行规则引擎…
            </div>
          )}
        </aside>
      </div>
    </div>
  );
}
