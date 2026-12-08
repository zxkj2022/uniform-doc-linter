import { useMemo, useState } from 'react';
import {
  Check,
  ChevronDown,
  Download,
  FilePlus2,
  Loader2,
  ShieldCheck,
  Wrench,
} from 'lucide-react';
import { downloadBlob } from '../core/batch';
import { numberIssues } from '../core/diagnostics';
import { applyCellEditsLosslessDetailed, toDocxBlob } from '../core/docxEngine';
import { humanizeCoordinate } from '../core/humanize';
import { fixDocument } from '../core/pipeline';
import { maskFreeText, maskName, maskValidationResult } from '../core/privacyMask';
import { useInspection } from '../hooks/useInspection';
import { usePrivacyMask } from '../hooks/usePrivacyMask';
import type {
  AppliedFix,
  CellEditPatch,
  Diagnostic,
  EditDiffEntry,
  RulePack,
  SourceFile,
} from '../types';
import { DiagnosticsPanel } from './DiagnosticsPanel';
import { FormatGuardCard } from './FormatGuardCard';
import { TablePreview } from './TablePreview';
import { Button, Segmented } from './ui';

interface SingleWorkspaceProps {
  source: SourceFile;
  pack: RulePack;
  onSourceChange: (source: SourceFile | null) => void;
}

type MobileTab = 'preview' | 'diagnostics';

function toArrayBuffer(bytes: Uint8Array): ArrayBuffer {
  const copy = new Uint8Array(bytes.byteLength);
  copy.set(bytes);
  return copy.buffer;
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

export function SingleWorkspace({ source, pack, onSourceChange }: SingleWorkspaceProps) {
  const { parsed, result, busy, error, formatIssue } = useInspection(source, pack);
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
  const scanning = busy || fixing || editing;

  const handleSelect = (diagnostic: Diagnostic): void => {
    setActiveId(diagnostic.id);
    setFlashNonce((value) => value + 1);
    if (diagnostic.location) setMobileTab('preview');
  };

  const runFix = async (): Promise<{ blob: Blob; fileName: string } | null> => {
    if (!parsed || !result) return null;
    setFixing(true);
    try {
      const outcome = await fixDocument(parsed, result);
      setScoreBefore(result.score);
      setApplied(outcome.applied);
      setDiffs(diffsOf(outcome.applied));
      onSourceChange({
        fileName: outcome.fileName,
        bytes: outcome.bytes,
        origin: source.origin,
        label: source.label,
      });
      setStatus(`已无损修复 ${outcome.applied.length} 项 · 输出 ${outcome.fileName}`);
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
      onSourceChange({
        fileName: source.fileName,
        bytes: new Uint8Array(outcome.buffer),
        origin: source.origin,
        label: source.label,
      });
      setStatus(`已原地写回 ${outcome.diffs.length} 处 · 包结构校验通过`);
    } catch (editError) {
      setStatus(editError instanceof Error ? editError.message : '原地写回失败');
    } finally {
      setEditing(false);
    }
  };

  const handleDownload = async (): Promise<void> => {
    if (!result || !parsed) return;
    if (result.autoFixableCount > 0) {
      const outcome = await runFix();
      if (outcome) downloadBlob(outcome.blob, outcome.fileName);
      return;
    }
    downloadBlob(toDocxBlob(source.bytes), result.suggestedFileName);
    setStatus(`已导出 ${result.suggestedFileName}`);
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
          className="rounded-2xl border border-error/30 bg-error/5 px-4 py-3 text-sm text-error"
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
    <div className="flex h-full min-h-0 flex-col">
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
          <Button
            variant={fixCompleted ? 'ghost' : 'primary'}
            onClick={() => void runFix()}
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

      {diffs.length > 0 && (
        <div className="border-b border-pass/30 bg-pass/[0.06] px-4 py-3 sm:px-6">
          <div className="flex flex-wrap items-center gap-3">
            <p className="score-pop text-sm font-semibold text-[#047857] sm:text-base">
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
            本次修改明细对照（共 {diffs.length} 处）
          </button>

          {diffOpen && (
            <ul id="edit-diff-body" className="mt-2 space-y-1.5">
              {diffs.map((item, index) => (
                <li
                  key={`${item.coordinate}-${index}`}
                  className="flex flex-wrap items-center gap-x-2 gap-y-1 rounded-xl border border-line bg-surface px-2.5 py-1.5 text-xs"
                >
                  <span className="rounded-full border border-line bg-canvas px-2 py-0.5 text-2xs text-muted">
                    {item.source}
                  </span>
                  <span className="font-medium text-ink">{item.field}</span>
                  {item.coordinate && (
                    <span className="text-2xs text-muted">
                      {humanizeCoordinate(item.coordinate, item.field)}
                    </span>
                  )}
                  <span className="font-mono text-ink">{displayText(item.before) || '（空）'}</span>
                  <span className="text-muted" aria-hidden>
                    →
                  </span>
                  <span className="break-all font-mono font-medium text-pass">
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
          <p className="flex items-center gap-2 text-xs font-medium text-[#047857]">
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

      <div className="grid min-h-0 flex-1 lg:grid-cols-[minmax(0,1fr)_400px] xl:grid-cols-[minmax(0,1fr)_440px]">
        <section
          aria-label="文档表格预览"
          className={`min-h-0 ${mobileTab === 'preview' ? 'block' : 'hidden'} lg:block`}
        >
          {parsed && displayResult ? (
            <TablePreview
              parsed={parsed}
              pack={pack}
              diagnostics={displayResult.diagnostics}
              numbers={numbers}
              activeId={activeId}
              flashNonce={flashNonce}
              onSelect={handleSelect}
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
          className={`min-h-0 border-line bg-surface/60 lg:border-l ${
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
              editing={editing}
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
