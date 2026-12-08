import { useMemo, useState } from 'react';
import {
  Archive,
  Check,
  ChevronDown,
  Copy,
  Loader2,
  RotateCcw,
  UserSearch,
} from 'lucide-react';
import {
  batchFixToZip,
  buildRejectMessage,
  computeStats,
  downloadBlob,
  extractNameFromFileName,
  STUDENT_ID_OUTLIER_CODE,
  type BatchItem,
  type RawFile,
} from '../core/batch';
import { useBatch } from '../hooks/useBatch';
import type { RulePack, SourceFile } from '../types';
import { Button, Segmented, SeverityChip } from './ui';

interface BatchWorkspaceProps {
  files: RawFile[];
  pack: RulePack;
  onFilesChange: (files: RawFile[]) => void;
  onInspect: (source: SourceFile) => void;
  onReset: () => void;
}

type Filter = 'all' | 'failed';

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

export function BatchWorkspace({
  files,
  pack,
  onFilesChange,
  onInspect,
  onReset,
}: BatchWorkspaceProps) {
  const { items, busy } = useBatch(files, pack);
  const [filter, setFilter] = useState<Filter>('all');
  const [status, setStatus] = useState<string | null>(null);
  const [working, setWorking] = useState(false);
  const [previewOpen, setPreviewOpen] = useState(true);

  const stats = useMemo(() => computeStats(items), [items]);
  const rejectMessage = useMemo(() => buildRejectMessage(items), [items]);
  const visible = useMemo(
    () =>
      filter === 'all'
        ? items
        : items.filter((item) => !item.result || !item.result.passed),
    [items, filter],
  );
  const fixableCount = useMemo(
    () => items.filter((item) => (item.result?.autoFixableCount ?? 0) > 0).length,
    [items],
  );

  const handleCopy = async (): Promise<void> => {
    const ok = await copyText(rejectMessage);
    setStatus(
      ok
        ? `已复制退回修改清单 · ${stats.rejected} 人 · ${rejectMessage.length} 字`
        : '复制失败，请检查浏览器剪贴板权限',
    );
  };

  const handleBatchFix = async (): Promise<void> => {
    setWorking(true);
    try {
      const { zipBytes, fixedItems, skipped } = await batchFixToZip(items);
      const stamp = new Date().toISOString().slice(0, 10).replace(/-/g, '');
      const zipName = `UniForm-班级材料-规范版-${stamp}.zip`;
      downloadBlob(new Blob([zipBytes as unknown as BlobPart], { type: 'application/zip' }), zipName);

      const byName = new Map(fixedItems.map((item) => [item.fileName, item.fixed]));
      onFilesChange(
        files.map((file) => {
          const fixed = byName.get(file.name);
          return fixed ? { name: fixed.fileName, bytes: fixed.bytes } : file;
        }),
      );
      const skipNote =
        skipped.length > 0
          ? ` · 已跳过 ${skipped.length} 份不可写回文件（${skipped
              .map((entry) => entry.fileName)
              .join('、')}）`
          : '';
      setStatus(`已修复 ${fixedItems.length} 份并导出 ${zipName}${skipNote}`);
    } catch (error) {
      setStatus(error instanceof Error ? error.message : '批量修复失败');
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

  return (
    <div className="mx-auto flex h-full min-h-0 w-full max-w-[1440px] flex-col px-4 py-4 sm:px-6">
      <header className="mb-3 flex flex-wrap items-center gap-3">
        <span className="h-1.5 w-10 rounded-full bg-[#4F46E5]" aria-hidden />
        <h1 className="text-lg font-semibold tracking-tight text-ink sm:text-xl">班委批审</h1>
        <span className="text-2xs text-muted">
          拖进全班材料，秒揪假 .docx 与错学号，一键复制群催改清单
        </span>
      </header>

      <section aria-label="全班质检大盘" className="card-surface overflow-hidden">
        <div className="grid grid-cols-2 gap-4 px-4 py-3 sm:grid-cols-4 lg:grid-cols-5">
          <div>
            <span className="text-2xs uppercase tracking-wide text-muted">总份数</span>
            <p className="tabular text-2xl font-semibold leading-tight text-ink">{stats.total}</p>
          </div>
          <div>
            <span className="text-2xs uppercase tracking-wide text-muted">一次通过</span>
            <p className="tabular text-2xl font-semibold leading-tight text-pass">{stats.passed}</p>
          </div>
          <div>
            <span className="text-2xs uppercase tracking-wide text-muted">需退回修改</span>
            <p className="tabular text-2xl font-semibold leading-tight text-error">
              {stats.rejected}
            </p>
          </div>
          <div>
            <span className="text-2xs uppercase tracking-wide text-muted">整体合规率</span>
            <p className="tabular text-2xl font-semibold leading-tight text-ink">
              {stats.complianceRate}%
            </p>
          </div>
          <div className="col-span-2 sm:col-span-4 lg:col-span-1">
            <span className="text-2xs uppercase tracking-wide text-muted">高频错误 Top 3</span>
            {stats.topErrors.length === 0 ? (
              <p className="mt-1 text-2xs text-muted">暂无错误</p>
            ) : (
              <ol className="mt-1 space-y-0.5">
                {stats.topErrors.map((entry) => (
                  <li key={entry.code} className="flex items-center gap-2 text-2xs">
                    <span className="truncate text-ink">{entry.title}</span>
                    <span className="tabular ml-auto font-mono text-muted">×{entry.count}</span>
                  </li>
                ))}
              </ol>
            )}
          </div>
        </div>

        <div className="flex flex-wrap items-center gap-2 border-t border-line px-4 py-2.5">
          <Button
            onClick={() => void handleBatchFix()}
            disabled={busy || working || fixableCount === 0}
            icon={
              working ? (
                <Loader2 className="h-4 w-4 animate-spin" strokeWidth={1.5} aria-hidden />
              ) : (
                <Archive className="h-4 w-4" strokeWidth={1.5} aria-hidden />
              )
            }
          >
            一键批量修复并导出全班 ZIP
            <span className="tabular font-mono text-2xs text-muted">（{fixableCount} 份可修）</span>
          </Button>
          <Button
            variant="ghost"
            onClick={onReset}
            icon={<RotateCcw className="h-4 w-4" strokeWidth={1.5} aria-hidden />}
          >
            重新选择材料
          </Button>
          {status && <span className="font-mono text-2xs text-muted">{status}</span>}
        </div>
      </section>

      <section aria-label="班级群退回修改清单预览" className="card-surface mt-4 overflow-hidden">
        <div className="flex flex-wrap items-center gap-2 border-b border-line px-4 py-2">
          <button
            type="button"
            onClick={() => setPreviewOpen((open) => !open)}
            aria-expanded={previewOpen}
            aria-controls="reject-preview-body"
            className="inline-flex items-center gap-1.5 rounded border border-transparent px-1 py-0.5 text-left transition-colors duration-150 hover:text-ink"
          >
            <ChevronDown
              className={`h-4 w-4 text-muted transition-transform duration-150 ${
                previewOpen ? '' : '-rotate-90'
              }`}
              strokeWidth={1.5}
              aria-hidden
            />
            <h2 className="text-xs font-semibold uppercase tracking-wide text-muted">
              班级群退回修改清单预览
            </h2>
          </button>
          <Button
            size="sm"
            variant="primary"
            className="ml-auto"
            onClick={() => void handleCopy()}
            disabled={busy || items.length === 0}
            icon={<Copy className="h-3.5 w-3.5" strokeWidth={1.5} aria-hidden />}
          >
            一键复制清单
          </Button>
        </div>
        {previewOpen && (
          <div id="reject-preview-body" className="bg-canvas/70 px-4 py-3">
            <pre className="thin-scroll max-h-[320px] overflow-auto whitespace-pre-wrap break-words font-sans text-xs leading-relaxed text-ink">
              {rejectMessage}
            </pre>
          </div>
        )}
      </section>

      <section
        aria-label="全班成员核验明细"
        className="card-surface mt-4 flex min-h-0 flex-1 flex-col overflow-hidden"
      >
        <div className="flex flex-wrap items-center gap-3 border-b border-line px-4 py-2">
          <h2 className="text-xs font-semibold uppercase tracking-wide text-muted">
            全班成员核验明细
          </h2>
          <div className="ml-auto">
            <Segmented<Filter>
              size="sm"
              ariaLabel="成员筛选"
              value={filter}
              onChange={setFilter}
              options={[
                { value: 'all', label: '全部', count: items.length },
                { value: 'failed', label: '仅看未通过', count: stats.rejected },
              ]}
            />
          </div>
        </div>

        <div className="hidden grid-cols-[minmax(0,1.6fr)_96px_96px_120px_140px] gap-2 border-b border-line bg-canvas px-4 py-2 text-2xs uppercase tracking-wide text-muted sm:grid">
          <span>成员 / 文件</span>
          <span>Error</span>
          <span>Warning</span>
          <span>可自动修复</span>
          <span className="text-right">状态与操作</span>
        </div>

        {busy ? (
          <div className="flex flex-1 items-center justify-center py-12 text-sm text-muted">
            <Loader2 className="mr-2 h-4 w-4 animate-spin" strokeWidth={1.5} aria-hidden />
            正在本地批量质检 {files.length} 份材料…
          </div>
        ) : (
          <ul className="thin-scroll min-h-0 flex-1 divide-y divide-line overflow-y-auto">
            {visible.map((item) => {
              const result = item.result;
              const name =
                result?.fields.name?.value.trim() ||
                extractNameFromFileName(item.fileName) ||
                '（未填姓名）';
              const studentId = result?.fields.studentId?.value.trim() || '—';
              const outlier = result?.diagnostics.find(
                (d) => d.code === STUDENT_ID_OUTLIER_CODE,
              );

              return (
                <li
                  key={item.id}
                  className="grid gap-2 px-4 py-3 sm:grid-cols-[minmax(0,1.6fr)_96px_96px_120px_140px] sm:items-center"
                >
                  <div className="min-w-0">
                    <p className="flex items-center gap-2">
                      <span className="truncate text-sm font-medium text-ink">{name}</span>
                      <span className="font-mono text-2xs text-muted">{studentId}</span>
                    </p>
                    <p className="truncate font-mono text-2xs text-muted">{item.fileName}</p>
                    {outlier && (
                      <p className="mt-1 text-2xs text-warning">{outlier.message}</p>
                    )}
                    {item.formatIssue && (
                      <p className="mt-1 flex flex-wrap items-center gap-1.5 text-2xs text-error">
                        <span className="rounded-sm border border-error/30 bg-error/5 px-1 py-0.5 font-mono">
                          {item.formatIssue.code}
                        </span>
                        <span className="min-w-0 break-words">{item.formatIssue.title}</span>
                      </p>
                    )}
                  </div>

                  {item.error ? (
                    <p className="col-span-full text-2xs text-error sm:col-span-4">{item.error}</p>
                  ) : (
                    <>
                      <div className="flex flex-wrap items-center gap-3 sm:contents">
                        <span className="tabular font-mono text-2xs text-ink sm:text-sm">
                          <span className="text-muted sm:hidden">Error </span>
                          {result?.errorCount ?? 0}
                        </span>
                        <span className="tabular font-mono text-2xs text-ink sm:text-sm">
                          <span className="text-muted sm:hidden">Warning </span>
                          {result?.warningCount ?? 0}
                        </span>
                        <span className="tabular font-mono text-2xs text-ink sm:text-sm">
                          <span className="text-muted sm:hidden">可自动修复 </span>
                          {result?.autoFixableCount ?? 0}
                        </span>
                      </div>

                      <div className="flex items-center gap-2 sm:justify-end">
                        {result?.passed ? (
                          <SeverityChip severity="pass" />
                        ) : (
                          <SeverityChip severity="error" />
                        )}
                        <button
                          type="button"
                          onClick={() => inspectItem(item)}
                          className="inline-flex items-center gap-1 rounded border border-line px-2 py-1 text-2xs font-medium text-ink transition-colors duration-150 hover:border-ink/30 hover:bg-surface"
                        >
                          <UserSearch className="h-3.5 w-3.5" strokeWidth={1.5} aria-hidden />
                          查看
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
    </div>
  );
}
