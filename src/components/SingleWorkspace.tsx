import { useMemo, useState } from 'react';
import { Check, Download, FilePlus2, Loader2, Wrench } from 'lucide-react';
import { downloadBlob } from '../core/batch';
import { numberIssues } from '../core/diagnostics';
import { toDocxBlob } from '../core/docxEngine';
import { fixDocument } from '../core/pipeline';
import { useInspection } from '../hooks/useInspection';
import type { AppliedFix, Diagnostic, RulePack, SourceFile } from '../types';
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

export function SingleWorkspace({ source, pack, onSourceChange }: SingleWorkspaceProps) {
  const { parsed, result, busy, error, formatIssue } = useInspection(source, pack);
  const [activeId, setActiveId] = useState<string | null>(null);
  const [flashNonce, setFlashNonce] = useState(0);
  const [fixing, setFixing] = useState(false);
  const [applied, setApplied] = useState<AppliedFix[]>([]);
  const [scoreBefore, setScoreBefore] = useState<number | null>(null);
  const [status, setStatus] = useState<string | null>(null);
  const [mobileTab, setMobileTab] = useState<MobileTab>('preview');

  const numbers = useMemo(
    () => (result ? numberIssues(result.diagnostics) : new Map<string, number>()),
    [result],
  );

  const fixableCount = result?.autoFixableCount ?? 0;
  /** Discovery → fix → export is closed: hand the primary CTA to the download. */
  const fixCompleted = applied.length > 0 && fixableCount === 0;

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
        <p role="alert" className="rounded border border-error/30 bg-error/5 px-4 py-3 text-sm text-error">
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
      <div className="flex flex-wrap items-center gap-x-3 gap-y-2 border-b border-line px-4 py-2.5 sm:px-6">
        <div className="min-w-0">
          <p className="truncate font-mono text-sm text-ink">{source.fileName}</p>
          <p className="truncate text-2xs text-muted">
            {source.origin === 'demo'
              ? `演示样表 · ${source.label ?? ''}`
              : source.origin === 'batch'
                ? '来自班委批审列表'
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
                <Loader2 className="h-4 w-4 animate-spin" strokeWidth={1.5} aria-hidden />
              ) : fixCompleted ? (
                <Check className="h-4 w-4 text-pass" strokeWidth={1.5} aria-hidden />
              ) : (
                <Wrench className="h-4 w-4" strokeWidth={1.5} aria-hidden />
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
            icon={<Download className="h-4 w-4" strokeWidth={1.5} aria-hidden />}
          >
            下载规范 .docx
          </Button>
          <Button
            variant="ghost"
            onClick={() => onSourceChange(null)}
            icon={<FilePlus2 className="h-4 w-4" strokeWidth={1.5} aria-hidden />}
          >
            更换文件
          </Button>
        </div>
      </div>

      {applied.length > 0 && (
        <div className="border-b border-pass/30 bg-pass/5 px-4 py-3 sm:px-6">
          <p className="text-sm font-semibold text-pass sm:text-base">
            合规评分{' '}
            <span className="tabular">
              {scoreBefore ?? result?.score ?? 0} → {result?.score ?? 0} 分
            </span>
            <span className="text-ink"> · 已无损修复 {applied.length} 项</span>
          </p>
          <ul className="mt-2 flex flex-wrap gap-1.5">
            {applied.map((item, index) => (
              <li
                key={`${item.code}-${index}`}
                className="inline-flex items-center gap-1.5 rounded-sm border border-line bg-canvas px-2 py-1 text-xs"
              >
                <span className="text-muted">{item.title}</span>
                {item.coordinate && (
                  <span className="font-mono text-2xs text-muted">{item.coordinate}</span>
                )}
                <span className="font-mono text-ink">{item.before || '（空）'}</span>
                <span className="text-muted">→</span>
                <span className="font-mono font-medium text-pass">{item.after}</span>
              </li>
            ))}
          </ul>
          {status && <p className="mt-2 font-mono text-2xs text-muted">{status}</p>}
        </div>
      )}

      {applied.length === 0 && status && (
        <div className="border-b border-line bg-surface px-4 py-2 sm:px-6">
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
              label: '诊断列表',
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
          {parsed && result ? (
            <TablePreview
              parsed={parsed}
              pack={pack}
              diagnostics={result.diagnostics}
              numbers={numbers}
              activeId={activeId}
              flashNonce={flashNonce}
              onSelect={handleSelect}
            />
          ) : (
            <div className="flex h-full items-center justify-center text-sm text-muted">
              <Loader2 className="mr-2 h-4 w-4 animate-spin" strokeWidth={1.5} aria-hidden />
              正在本地解析文档…
            </div>
          )}
        </section>

        <aside
          aria-label="诊断列表"
          className={`min-h-0 border-line lg:border-l ${
            mobileTab === 'diagnostics' ? 'block' : 'hidden'
          } lg:block`}
        >
          {result ? (
            <DiagnosticsPanel
              result={result}
              pack={pack}
              numbers={numbers}
              activeId={activeId}
              onSelect={handleSelect}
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
