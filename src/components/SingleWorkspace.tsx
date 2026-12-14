import { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import {
  ArrowLeft,
  ArrowRight,
  Check,
  ChevronDown,
  Download,
  Ellipsis,
  FilePlus2,
  Loader2,
  Redo2,
  ShieldCheck,
  Trash2,
  Undo2,
  Wrench,
} from 'lucide-react';
import { downloadBlob } from '../core/batch';
import { cellKey, numberIssues } from '../core/diagnostics';
import { ProfileActions } from './StudentProfile';
import {
  applyCellEditsLosslessDetailed,
  applyDocxOperations,
  coordinateLabel,
  toDocxBlob,
  type UnicodeCheckboxEdit,
} from '../core/docxEngine';
import {
  formatDraftTime,
  getDraftStore,
  type DraftSnapshot,
} from '../core/draftStorage';
import { diffsOf, DocumentHistory, type DocumentSnapshot } from '../core/history';
import { buildCellFixPreview, fixableCellKeys } from '../core/fixPreview';
import { detectRecommendedPreset, type DetectResult } from '../core/autoDetectPreset';
import { humanizeCoordinate } from '../core/humanize';
import { embedPhotoLossless, renderIdPhotoPng } from '../core/photoEmbedder';
import { fixDocument } from '../core/pipeline';
import { maskFreeText, maskName, maskValidationResult } from '../core/privacyMask';
import { useInspection } from '../hooks/useInspection';
import { usePrivacyMask } from '../hooks/usePrivacyMask';
import type {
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
import { TemplateCalibration, type CalibrationProps } from './TemplateCalibration';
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
  calibration: CalibrationProps;
  scene: string;
  sceneHint: string;
  onOpenRules: () => void;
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

export function SingleWorkspace({ source, pack, calibration, scene, sceneHint, onOpenRules, onSourceChange, review, onAutoDetect }: SingleWorkspaceProps) {
  const { toast } = useToast();
  const [prefillTarget, setPrefillTarget] = useState<HTMLDivElement | null>(null);
  const [toolsOpen, setToolsOpen] = useState(false);
  const tools = useRef<HTMLDivElement>(null);
  useEffect(() => {
    if (!toolsOpen) return;
    const dismiss = (event: PointerEvent) => {
      if (!tools.current?.contains(event.target as Node)) setToolsOpen(false);
    };
    document.addEventListener('pointerdown', dismiss);
    return () => document.removeEventListener('pointerdown', dismiss);
  }, [toolsOpen]);
  const [blindTerms, setBlindTerms] = useState<string[]>(() => source.practice?.blindTerms ?? []);
  const { parsed, result, busy, error, formatIssue } = useInspection(source, pack, blindTerms, calibration.baseline);
  useEffect(() => {
    if (parsed && onAutoDetect) onAutoDetect(detectRecommendedPreset(parsed));
  }, [parsed, onAutoDetect]);
  const { masked } = usePrivacyMask();
  const [activeId, setActiveId] = useState<string | null>(null);
  const [flashNonce, setFlashNonce] = useState(0);
  const [fixing, setFixing] = useState(false);
  const [editing, setEditing] = useState(false);
  const [change, setChange] = useState<DocumentSnapshot['change']>();
  const { diffs = [], scoreBefore } = change ?? {};
  const [diffOpen, setDiffOpen] = useState(false);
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
  const fixCompleted = diffs.some(item => item.source === '自动修复') && fixableCount === 0;
  const [scanNonce, setScanNonce] = useState(0);
  useEffect(() => setScanNonce((value) => value + 1), [source]);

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
    (next: SourceFile, label: string, entries: EditDiffEntry[], expand = false): void => {
      const { fileName, bytes, profileKeys } = sourceRef.current;
      history.current.record({ fileName, bytes, profileKeys, change });
      setChange({ diffs: entries, scoreBefore: result?.score });
      setDiffOpen(expand);
      setHistoryVersion((value) => value + 1);
      onSourceChange(next);
      if (next.practice || next.profileKeys) return;
      void draftStore
        .save({
          fileName: next.fileName,
          bytes: next.bytes,
          savedAt: Date.now(),
          label,
        })
        .catch(() => undefined);
    },
    [change, draftStore, onSourceChange, result?.score],
  );

  const runFix = async (): Promise<{ blob: Blob; fileName: string } | null> => {
    if (!parsed || !result) return null;
    setFixing(true);
    try {
      const confirmKeys = fixableCellKeys(result);
      const outcome = source.practice
        ? await (await import('../core/realDemos')).fixPractice(parsed, result)
        : await fixDocument(parsed, result);
      if (sourceRef.current.bytes !== source.bytes) return null;
      setPreviewDiagnostics(null);
      setConfirm({ nonce: Date.now(), keys: confirmKeys });
      setFadeNonce((value) => value + 1);
      publish(
        {
          ...source,
          fileName: outcome.fileName,
          bytes: outcome.bytes,
        },
        '一键无损修复', diffsOf(outcome.applied),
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

  /** 单元格改字与预览勾选共用历史、暂存和重新体检。 */
  const applyEdits = async (edits: (CellEditPatch | UnicodeCheckboxEdit)[]): Promise<void> => {
    if (edits.length === 0) return;
    const toggle = 'kind' in edits[0];
    const prefill = !('kind' in edits[0]) && edits[0].source === '档案预填';
    setEditing(true);
    try {
      const outcome = await applyCellEditsLosslessDetailed(toArrayBuffer(source.bytes), edits);
      if (sourceRef.current.bytes !== source.bytes) return;
      if (outcome.diffs.length === 0) {
        setStatus(toggle ? '方框已变化，请在当前预览中重新点选' : '这一格已经是目标内容，无需改写');
        return;
      }
      const changed = new Set(outcome.diffs.map(diff => diff.coordinate));
      const keys = edits.flatMap(edit => 'tableIndex' in edit && changed.has(coordinateLabel(edit.tableIndex, edit.row, edit.col))
        ? [cellKey(edit.tableIndex, edit.row, edit.col)] : []);
      const profileKeys = prefill
        ? [...new Set([...(source.profileKeys ?? []), ...keys])]
        : source.profileKeys?.filter(key => !keys.includes(key));
      publish(
        { ...source, profileKeys, bytes: new Uint8Array(outcome.buffer) },
        prefill ? '档案预填' : toggle ? '勾选点选' : '原地补填', outcome.diffs, !prefill,
      );
      if (prefill) setMobileTab('preview');
      setStatus(prefill ? `已预填 ${outcome.diffs.length} 处，请核对浅青色单元格 · 本次文档仅留在内存，记得下载` : `已原地写回 ${outcome.diffs.length} 处 · 包结构校验通过`);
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
      const label = ops[0].kind === 'blindDesensitize' || ops[0].kind === 'cleanBlindLayer' ? '盲审脱敏' : '净表清理';
      publish({ ...source, bytes: new Uint8Array(outcome.buffer) }, label, diffsOf(outcome.applied, label), true);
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
      publish({ ...source, bytes: new Uint8Array(outcome.buffer) }, '照片贴入', diffsOf(outcome.applied, '照片贴入'), true);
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
      const { fileName, bytes, profileKeys } = sourceRef.current;
      const current = { fileName, bytes, profileKeys, change };
      const snapshot =
        direction === 'undo' ? history.current.undo(current) : history.current.redo(current);
      if (!snapshot) return;
      setHistoryVersion((value) => value + 1);
      const { change: restored, ...document } = snapshot;
      setChange(restored);
      setDiffOpen(false);
      onSourceChange({ ...sourceRef.current, ...document });
      setStatus(direction === 'undo' ? '已撤销上一步' : '已重做上一步');
      toast(direction === 'undo' ? '已撤销上一步' : '已重做上一步');
    },
    [change, onSourceChange, toast],
  );

  const canUndo = historyVersion >= 0 && history.current.canUndo;
  const canRedo = historyVersion >= 0 && history.current.canRedo;

  /* 快捷键：Ctrl/Cmd+Z 撤销、Ctrl/Cmd+Y 重做；聚焦输入框时不劫持原生撤销。 */
  useEffect(() => {
    const onKeyDown = (event: KeyboardEvent): void => {
      if (isTextEntry(event.target) || editing || fixing || busy) return;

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
  }, [stepHistory, editing, fixing, busy]);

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
    if (sourceRef.current.practice) return;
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
    if (!source.practice) void draftStore.clear().catch(() => undefined);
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
      <div role="group" aria-label="文档工具栏" className="grid grid-cols-[auto_minmax(0,1fr)] items-center gap-x-2 gap-y-1 border-b border-line bg-surface px-3 py-1.5 text-xs sm:h-12 sm:grid-cols-[minmax(0,1fr)_auto_auto] lg:gap-x-5 lg:px-6">
        <div className="col-span-2 flex min-w-0 items-center gap-1.5 sm:col-span-1">
          <p className="truncate font-medium text-ink lg:text-sm" title={displayText(source.fileName)}>{displayText(source.fileName)}</p>
          <button type="button" aria-label="更换文件" title="更换文件" onClick={() => onSourceChange(null)}
            className="grid h-8 w-8 shrink-0 place-items-center rounded-lg text-muted hover:bg-slate-100 hover:text-ink">
            <FilePlus2 className="h-4 w-4" aria-hidden />
          </button>
          {!source.practice && <button type="button" onClick={onOpenRules} aria-label={`改选场景 · ${sceneHint}`} title={`${sceneHint} · 改选场景`}
            className="inline-flex max-w-[55%] shrink-0 items-center gap-1 rounded-full bg-blue-50 px-2.5 py-1 text-accent hover:bg-blue-100 max-sm:ml-auto">
            <span className="truncate">{scene}</span><ChevronDown className="h-3 w-3 shrink-0" aria-hidden />
          </button>}
        </div>
        <div ref={tools} className="relative" onKeyDown={event => {
          if (event.key === 'Escape' && toolsOpen && !event.currentTarget.querySelector('dialog[open]')) {
            setToolsOpen(false);
            tools.current?.querySelector('button')?.focus();
          }
        }}>
          <button type="button" aria-expanded={toolsOpen} aria-controls="document-tools" onClick={() => setToolsOpen(!toolsOpen)}
            className="flex min-h-9 items-center gap-1 rounded-lg px-1 font-medium text-slate-700 hover:bg-slate-100 sm:hidden">
            更多工具 <Ellipsis className="h-4 w-4" aria-hidden />
          </button>
          <div id="document-tools" className={`${toolsOpen ? 'grid' : 'hidden'} items-center text-slate-700 max-sm:absolute max-sm:left-0 max-sm:top-full max-sm:z-20 max-sm:mt-1 max-sm:w-64 max-sm:grid-cols-2 max-sm:gap-2 max-sm:rounded-xl max-sm:border max-sm:border-line max-sm:bg-white max-sm:p-3 max-sm:shadow-lg sm:flex sm:border-x sm:border-line sm:px-1 lg:px-3`}>
            {(['undo', 'redo'] as const).map(direction => {
              const undo = direction === 'undo';
              const label = undo ? '撤销上一步（Ctrl+Z）' : '重做上一步（Ctrl+Y）';
              const Icon = undo ? Undo2 : Redo2;
              return <button key={direction} type="button" aria-label={label} title={label} onClick={() => stepHistory(direction)}
                disabled={!(undo ? canUndo : canRedo) || busy || fixing || editing}
                className="inline-flex min-h-8 items-center justify-center gap-1.5 rounded-lg px-2 hover:bg-slate-100 disabled:text-slate-300">
                <Icon className="h-4 w-4" aria-hidden /><span className="sm:max-xl:sr-only">{undo ? '撤销' : '重做'}</span>
              </button>;
            })}
            <PrivacyMaskToggle className="min-h-8 justify-center sm:max-xl:[&>span]:sr-only" />
            {!review && source.origin !== 'batch' && !source.practice && (
              <ProfileActions dateFormat={pack.dates.targetFormat} parsed={parsed} disabled={busy || fixing || editing} onFill={applyEdits} prefillTarget={prefillTarget} />
            )}
            <TemplateCalibration {...calibration} compact />
            {!source.practice && <button type="button" onClick={handleDiscardDraft} aria-label="清空本地暂存" title="清空本地暂存（IndexedDB，只在本机）"
              className="inline-flex min-h-8 items-center justify-center gap-1.5 rounded-lg px-2 text-muted hover:bg-slate-100 hover:text-error">
              <Trash2 className="h-4 w-4" aria-hidden /><span className="sm:hidden">清空暂存</span>
            </button>}
          </div>
        </div>
        <div className="flex items-center justify-end gap-1 whitespace-nowrap sm:gap-2">
          <Button size="sm" className="min-h-8 max-sm:min-h-9 max-sm:!px-2 max-[360px]:[&>svg]:hidden" title={`${fixableCount} 项可自动修复`}
            variant={result?.score === 100 ? 'ghost' : 'primary'}
            onClick={() => void runFix()}
            onHoverChange={(hovering) =>
              setPreviewDiagnostics(
                hovering && result
                  ? result.diagnostics.filter((item) => item.autoFixable)
                  : null,
              )
            }
            disabled={fixing || busy || editing || !result || fixableCount === 0}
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
            <span>{fixCompleted ? '已全部修复' : '一键无损修复'}</span>
          </Button>
          <Button size="sm" className="min-h-8 max-sm:min-h-9 max-sm:!px-2 max-[360px]:[&>svg]:hidden"
            variant={result?.score === 100 ? 'primary' : 'secondary'}
            onClick={() => void handleDownload()}
            disabled={fixing || busy || editing || !result}
            icon={<Download className="h-4 w-4" strokeWidth={1.75} aria-hidden />}
          >
            导出 .docx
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
            <p className="score-pop font-mono text-sm font-semibold tabular-nums text-pass sm:text-base">
              合规评分{' '}
              <span className="tabular">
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
            className="mt-2 inline-flex items-center gap-1.5 rounded-full border border-line bg-surface px-3 py-1 text-2xs font-medium text-ink transition-colors duration-150 hover:border-accent/40"
          >
            <ChevronDown
              className={`h-3.5 w-3.5 text-muted transition-transform duration-150 ${
                diffOpen ? '' : '-rotate-90'
              }`}
              strokeWidth={1.75}
              aria-hidden
            />
            查看本次逐格改动明细（{diffs.length} 处）
          </button>

          {diffOpen && (
            <ul id="edit-diff-body" aria-label="XML 原地写回差异" tabIndex={0} className="technical-card mt-2 max-h-64 space-y-2 overflow-y-auto p-3">
              {diffs.map((item, index) => (
                <li
                  key={`${item.coordinate}-${index}`}
                  className="flex min-w-0 flex-wrap items-center gap-x-2 gap-y-1.5 rounded-md border border-white/10 px-2.5 py-2 text-xs"
                >
                  <span className="rounded-md border border-white/10 px-2 py-0.5 text-2xs text-slate-300">
                    {item.source}
                  </span>
                  <span className="break-all font-medium text-technical-ink">{item.field}</span>
                  {item.coordinate && (
                    <span className="break-all font-mono text-2xs text-slate-300" title={item.coordinate}>
                      {humanizeCoordinate(item.coordinate, item.field)}：
                    </span>
                  )}
                  <span className="break-all font-mono text-slate-300"><span className="sr-only">原文：</span>{displayText(item.before) || '（空）'}</span>
                  <span className="text-slate-300" aria-hidden>
                    →
                  </span>
                  <span className="break-all font-mono font-medium text-technical-signal">
                    <span className="sr-only">写回：</span>{displayText(item.after) || '（空）'}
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
      <div className="grid lg:h-[calc(100dvh-6.5rem)] lg:min-h-0 lg:grid-cols-[minmax(0,1fr)_400px] xl:grid-cols-[minmax(0,1fr)_440px]">
        <section
          aria-label="文档表格预览"
          className={`relative min-w-0 flex-col lg:min-h-0 ${
            mobileTab === 'preview' ? 'flex' : 'hidden'
          } lg:flex`}
        >
          <div key={scanNonce} className="inspection-scan" aria-hidden="true" />
          <div ref={setPrefillTarget} className="shrink-0 empty:hidden" />
          {parsed && displayResult ? (
            <TablePreview
              parsed={parsed}
              pack={pack}
              diagnostics={displayResult.diagnostics}
              numbers={numbers}
              activeId={activeId}
              flashNonce={flashNonce}
              onSelect={diagnostic => {
                handleSelect(diagnostic);
                if (diagnostic.evidence?.type === 'layer') setMobileTab('diagnostics');
              }}
              onCommitCellEdit={(patch) => applyEdits([patch])}
              onToggleCheckbox={(edit) => applyEdits([edit])}
              checkboxDisabled={busy || editing || fixing}
              profileKeys={source.profileKeys}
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
              selectionNonce={flashNonce}
              onSelect={handleSelect}
              onApplyEdits={applyEdits}
              onApplyOperations={applyOperations}
              onEmbedPhoto={handleEmbedPhoto}
              blindTerms={blindTerms}
              onBlindTermsChange={setBlindTerms}
              editing={editing}
              onPreviewChange={setPreviewDiagnostics}
              fadeNonce={fadeNonce}
              displayText={displayText}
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
