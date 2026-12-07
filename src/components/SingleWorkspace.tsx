import { useMemo, useState } from 'react';
import { Download, FilePlus2, Loader2, Wrench } from 'lucide-react';
import { downloadBlob } from '../core/batch';
import { numberIssues } from '../core/diagnostics';
import { toDocxBlob } from '../core/docxEngine';
import { fixDocument } from '../core/pipeline';
import { useInspection } from '../hooks/useInspection';
import type { AppliedFix, Diagnostic, RulePack, SourceFile } from '../types';
import { DiagnosticsPanel } from './DiagnosticsPanel';
import { TablePreview } from './TablePreview';
import { Button, Segmented } from './ui';

interface SingleWorkspaceProps {
  source: SourceFile;
  pack: RulePack;
  onSourceChange: (source: SourceFile | null) => void;
}

type MobileTab = 'preview' | 'diagnostics';

export function SingleWorkspace({ source, pack, onSourceChange }: SingleWorkspaceProps) {
  const { parsed, result, busy, error } = useInspection(source, pack);
  const [activeId, setActiveId] = useState<string | null>(null);
  const [flashNonce, setFlashNonce] = useState(0);
  const [fixing, setFixing] = useState(false);
  const [applied, setApplied] = useState<AppliedFix[]>([]);
  const [status, setStatus] = useState<string | null>(null);
  const [mobileTab, setMobileTab] = useState<MobileTab>('preview');

  const numbers = useMemo(
    () => (result ? numberIssues(result.diagnostics) : new Map<string, number>()),
    [result],
  );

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
      setApplied(outcome.applied);
      onSourceChange({
        fileName: outcome.fileName,
        bytes: outcome.bytes,
        origin: source.origin,
        label: source.label,
      });
      setStatus(
        `已无损修复 ${outcome.applied.length} 项 · 输出 ${outcome.fileName}`,
      );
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
            variant="primary"
            onClick={() => void runFix()}
            disabled={fixing || busy || !result || result.autoFixableCount === 0}
            icon={
              fixing ? (
                <Loader2 className="h-4 w-4 animate-spin" strokeWidth={1.5} aria-hidden />
              ) : (
                <Wrench className="h-4 w-4" strokeWidth={1.5} aria-hidden />
              )
            }
          >
            一键无损修复
            <span className="tabular font-mono text-2xs opacity-80">
              （{result?.autoFixableCount ?? 0} 项可自动修复）
            </span>
          </Button>
          <Button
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

      {(status || applied.length > 0) && (
        <div className="border-b border-line bg-surface px-4 py-2 sm:px-6">
          {status && <p className="font-mono text-2xs text-ink">{status}</p>}
          {applied.length > 0 && (
            <ul className="mt-1 flex flex-wrap gap-x-4 gap-y-1">
              {applied.map((item, index) => (
                <li key={`${item.code}-${index}`} className="font-mono text-2xs text-muted">
                  {item.title}
                  {item.coordinate ? ` ${item.coordinate}` : ''}：{item.before || '（空）'} →{' '}
                  <span className="text-pass">{item.after}</span>
                </li>
              ))}
            </ul>
          )}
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
