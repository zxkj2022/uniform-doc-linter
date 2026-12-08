import { useEffect, useMemo, useRef, useState } from 'react';
import {
  FileText,
  FileWarning,
  Loader2,
  Lock,
  RotateCcw,
  ScanLine,
} from 'lucide-react';
import { humanizeDiagnostic } from '../core/humanize';
import { inspectPdf, openPdfDocument, PDF_PAGE_LIMIT, type PdfInspection } from '../core/pdfInspector';
import { maskFileName } from '../core/privacyMask';
import { usePrivacyMask } from '../hooks/usePrivacyMask';
import type { RulePack, SourceFile } from '../types';
import { Button, SeverityChip } from './ui';

interface PdfWorkspaceViewProps {
  source: SourceFile;
  pack: RulePack;
  onReselect: () => void;
}

/** 最多渲染的缩略页数，超出部分用文字说明。 */
const MAX_THUMBS = 4;
const THUMB_WIDTH = 280;

export function PdfWorkspaceView({ source, pack, onReselect }: PdfWorkspaceViewProps) {
  const { masked } = usePrivacyMask();
  const [inspection, setInspection] = useState<PdfInspection | null>(null);
  const [busy, setBusy] = useState(true);
  const [error, setError] = useState<string | null>(null);
  const [renderError, setRenderError] = useState<string | null>(null);
  const canvasRefs = useRef<(HTMLCanvasElement | null)[]>([]);

  useEffect(() => {
    let cancelled = false;
    setBusy(true);
    setError(null);
    setRenderError(null);

    inspectPdf(source.bytes, source.fileName, pack)
      .then((result) => {
        if (cancelled) return;
        setInspection(result);
        setBusy(false);
      })
      .catch((inspectError: unknown) => {
        if (cancelled) return;
        setInspection(null);
        setError(inspectError instanceof Error ? inspectError.message : 'PDF 解析失败');
        setBusy(false);
      });

    return () => {
      cancelled = true;
    };
  }, [source, pack]);

  // 缩略图：只有解析成功后才真正打开 pdf.js 句柄渲染。
  useEffect(() => {
    if (!inspection) return;
    let cancelled = false;
    const pages = Math.min(inspection.pageCount, MAX_THUMBS);

    (async (): Promise<void> => {
      try {
        const handle = await openPdfDocument(source.bytes);
        if (cancelled) {
          await handle.destroy();
          return;
        }
        for (let page = 1; page <= pages; page += 1) {
          const canvas = canvasRefs.current[page - 1];
          if (!canvas) continue;
          await handle.renderPage(canvas, page, THUMB_WIDTH);
        }
        await handle.destroy();
      } catch (renderFailure) {
        if (!cancelled) {
          setRenderError(
            renderFailure instanceof Error ? renderFailure.message : 'PDF 页面预览渲染失败',
          );
        }
      }
    })();

    return () => {
      cancelled = true;
    };
  }, [inspection, source.bytes]);

  const result = inspection?.result ?? null;
  const diagnostics = useMemo(() => {
    if (!result) return [];
    const list = [...result.diagnostics];
    return list.sort((a, b) => {
      const rank = { error: 0, warning: 1, pass: 2 } as const;
      return rank[a.severity] - rank[b.severity];
    });
  }, [result]);

  const displayFileName = useMemo(() => {
    if (!masked) return source.fileName;
    return maskFileName(source.fileName, inspection?.name ?? null);
  }, [masked, source.fileName, inspection?.name]);

  return (
    <div className="flex h-full min-h-0 flex-col">
      {/* 只读边界提示条 */}
      <div className="border-b border-accent/20 bg-accent/[0.06] px-4 py-2.5 sm:px-6">
        <p className="flex flex-wrap items-center gap-2 text-xs font-medium text-ink">
          <Lock className="h-4 w-4 shrink-0 text-accent" strokeWidth={1.75} aria-hidden />
          PDF 终稿只读复核 · 如需一键无损修复请上传源 .docx 文件
        </p>
      </div>

      <div className="flex flex-wrap items-center gap-x-3 gap-y-2 border-b border-line bg-surface/70 px-4 py-2.5 sm:px-6">
        <div className="min-w-0">
          <p className="truncate font-mono text-sm text-ink">{displayFileName}</p>
          <p className="truncate text-2xs text-muted">PDF 终稿 · 本地只读复核</p>
        </div>
        <Button
          variant="ghost"
          className="ml-auto"
          onClick={onReselect}
          icon={<RotateCcw className="h-4 w-4" strokeWidth={1.75} aria-hidden />}
        >
          更换文件
        </Button>
      </div>

      {busy && (
        <div className="flex flex-1 items-center justify-center px-4 py-16 text-sm text-muted">
          <Loader2 className="mr-2 h-4 w-4 animate-spin" strokeWidth={1.75} aria-hidden />
          正在本地加载 PDF 解析模块并复核…
        </div>
      )}

      {error && (
        <div className="mx-auto w-full max-w-[720px] px-4 py-12 sm:px-6">
          <p
            role="alert"
            className="rounded-2xl border border-error/30 bg-error/5 px-4 py-3 text-sm text-error"
          >
            {error}
          </p>
          <Button className="mt-4" onClick={onReselect}>
            重新选择文件
          </Button>
        </div>
      )}

      {!busy && !error && inspection && result && (
        <div className="grid min-h-0 flex-1 lg:grid-cols-[minmax(0,1fr)_400px] xl:grid-cols-[minmax(0,1fr)_440px]">
          <section
            aria-label="PDF 页面预览"
            className="thin-scroll min-h-0 overflow-y-auto px-4 py-5 sm:px-6"
          >
            <div className="mx-auto w-full max-w-[900px]">
              {/* 真实页数大徽章 */}
              <div className="card-surface flex flex-wrap items-center gap-4 p-5">
                <div>
                  <span className="text-2xs uppercase tracking-wide text-muted">真实页数</span>
                  <p className="mt-0.5 flex items-baseline gap-2">
                    <span
                      className={`tabular text-4xl font-semibold leading-none ${
                        inspection.pageCount > PDF_PAGE_LIMIT ? 'text-error' : 'text-pass'
                      }`}
                    >
                      {inspection.pageCount}
                    </span>
                    <span className="font-mono text-2xs text-muted">页</span>
                  </p>
                </div>
                <p className="min-w-0 flex-1 text-xs leading-relaxed text-muted">
                  页数取自 PDF 内部结构（`pdf.numPages`），100% 精准，不做任何估算。
                  {inspection.pageCount > PDF_PAGE_LIMIT
                    ? `当前超出 ${PDF_PAGE_LIMIT} 页限制，打印会串页。`
                    : `未超出 ${PDF_PAGE_LIMIT} 页限制。`}
                </p>
              </div>

              <h2 className="mt-5 flex items-center gap-1.5 text-xs font-semibold uppercase tracking-wide text-muted">
                <ScanLine className="h-3.5 w-3.5 text-accent" strokeWidth={1.75} aria-hidden />
                页面缩略预览
              </h2>

              {renderError && (
                <p className="mt-2 flex items-center gap-1.5 text-2xs text-warning">
                  <FileWarning className="h-3.5 w-3.5" strokeWidth={1.75} aria-hidden />
                  {renderError}
                </p>
              )}

              <div className="mt-3 grid gap-4 sm:grid-cols-2">
                {Array.from({ length: Math.min(inspection.pageCount, MAX_THUMBS) }).map(
                  (_unused, index) => (
                    <figure
                      key={`page-${index + 1}`}
                      className="card-surface overflow-hidden p-3"
                    >
                      <canvas
                        ref={(node) => {
                          canvasRefs.current[index] = node;
                        }}
                        className="mx-auto block w-full max-w-[280px] rounded-lg border border-line bg-surface"
                      />
                      <figcaption className="mt-2 flex items-center gap-1.5 text-2xs text-muted">
                        <FileText className="h-3.5 w-3.5" strokeWidth={1.75} aria-hidden />
                        第 {index + 1} 页
                      </figcaption>
                    </figure>
                  ),
                )}
              </div>

              {inspection.pageCount > MAX_THUMBS && (
                <p className="mt-3 text-2xs text-muted">
                  仅预览前 {MAX_THUMBS} 页，其余 {inspection.pageCount - MAX_THUMBS} 页已计入真实页数核验。
                </p>
              )}
            </div>
          </section>

          <aside
            aria-label="PDF 诊断"
            className="min-h-0 border-line bg-surface/60 lg:border-l"
          >
            <div className="border-b border-line px-4 py-3">
              <div className="flex flex-wrap items-end justify-between gap-x-4 gap-y-2">
                <div>
                  <span className="text-2xs uppercase tracking-wide text-muted">合规评分</span>
                  <div className="flex items-baseline gap-1.5">
                    <span
                      className={`tabular text-3xl font-semibold leading-none ${
                        result.passed ? 'text-pass' : 'text-ink'
                      }`}
                    >
                      {result.score}
                    </span>
                    <span className="font-mono text-2xs text-muted">/ {pack.scoring.base}</span>
                  </div>
                </div>
                <div className="flex flex-wrap items-center gap-2">
                  <SeverityChip severity="error" count={result.errorCount} />
                  <SeverityChip severity="warning" count={result.warningCount} />
                  <SeverityChip severity="pass" count={result.passCount} />
                </div>
              </div>
              <p className="mt-2 text-2xs text-muted">
                只读复核：不提供自动修复，修改请回到源 .docx 后重新导出 PDF。
              </p>
            </div>

            <ul className="thin-scroll max-h-full divide-y divide-line overflow-y-auto">
              {diagnostics.map((diagnostic) => {
                const human = humanizeDiagnostic(diagnostic, pack);
                const isError = diagnostic.severity === 'error';
                return (
                  <li
                    key={diagnostic.id}
                    className={`border-l-2 px-4 py-3 ${
                      diagnostic.severity === 'pass'
                        ? 'border-pass/40'
                        : isError
                          ? 'border-error/60'
                          : 'border-warning/60'
                    }`}
                  >
                    <div className="flex items-start gap-2">
                      <SeverityChip severity={diagnostic.severity} />
                      <span className="min-w-0 text-sm font-semibold text-ink">
                        {human.headline}
                      </span>
                    </div>
                    {diagnostic.severity !== 'pass' && (
                      <>
                        <p className="mt-2 text-xs leading-relaxed text-muted">
                          {human.explanation}
                        </p>
                        <p className="mt-2 rounded-xl bg-canvas px-2.5 py-2 text-xs leading-relaxed text-ink">
                          {human.howToFix}
                        </p>
                      </>
                    )}
                    <p className="mt-2 break-all font-mono text-2xs text-muted">
                      {diagnostic.code}
                      {diagnostic.originalValue ? ` · ${diagnostic.originalValue}` : ''}
                    </p>
                  </li>
                );
              })}
            </ul>
          </aside>
        </div>
      )}
    </div>
  );
}
