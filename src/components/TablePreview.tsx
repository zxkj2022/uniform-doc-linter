import { useEffect, useMemo, useRef, useState } from 'react';
import { MoveHorizontal } from 'lucide-react';
import { cellKey } from '../core/diagnostics';
import { extractFields, findLabelCells, probeCellImages } from '../core/docxEngine';
import { readImagePartUrl } from '../core/photoEmbedder';
import { collectSensitiveNames, maskDisplayText, maskFieldValue } from '../core/privacyMask';
import { usePrivacyMask } from '../hooks/usePrivacyMask';
import type {
  CellEditPatch,
  CellModel,
  Diagnostic,
  ParsedDocx,
  RulePack,
  Severity,
} from '../types';

interface TablePreviewProps {
  parsed: ParsedDocx;
  pack: RulePack;
  diagnostics: Diagnostic[];
  numbers: Map<string, number>;
  activeId: string | null;
  flashNonce: number;
  onSelect: (diagnostic: Diagnostic) => void;
  /** 双击单元格原地编辑后无损写回 .docx。 */
  onCommitCellEdit?: (patch: CellEditPatch) => Promise<void>;
  /** 悬停「修复」时的淡色预览态：`cellKey → 修复后文本`。 */
  preview?: Map<string, string> | null;
  /** 一键修复后在目标坐标显示确认微弹。 */
  confirm?: { nonce: number; keys: string[] } | null;
  sensitiveNames?: readonly string[];
}

interface CellIssue {
  severity: Severity;
  items: { diagnostic: Diagnostic; number: number }[];
}

const SEVERITY_RANK: Record<Severity, number> = { error: 0, warning: 1, pass: 2 };

export function TablePreview({
  parsed,
  pack,
  diagnostics,
  numbers,
  activeId,
  flashNonce,
  onSelect,
  onCommitCellEdit,
  preview = null,
  confirm = null,
  sensitiveNames = [],
}: TablePreviewProps) {
  const cellRefs = useRef(new Map<string, HTMLTableCellElement>());
  const [flashCell, setFlashCell] = useState<string | null>(null);
  /** 一键修复后按序闪过确认高光的单元格集合。 */
  const [confirmCells, setConfirmCells] = useState<Set<string>>(() => new Set());
  const { masked } = usePrivacyMask();
  /** 正在原地编辑的单元格。 */
  const [editing, setEditing] = useState<{ key: string; draft: string } | null>(null);
  const [imageUrls, setImageUrls] = useState<Record<string, string>>({});

  /** 单元格里的图片（证件照）→ Blob URL，用于实时渲染缩略图。 */
  const cellImages = useMemo(() => probeCellImages(parsed), [parsed]);

  useEffect(() => {
    let cancelled = false;
    const created: string[] = [];
    void (async () => {
      const entries: Record<string, string> = {};
      for (const image of cellImages) {
        const url = await readImagePartUrl(parsed.zip, image.partPath);
        if (!url) continue;
        created.push(url);
        entries[cellKey(image.tableIndex, image.row, image.col)] = url;
      }
      if (!cancelled) setImageUrls(entries);
    })();
    return () => {
      cancelled = true;
      created.forEach((url) => URL.revokeObjectURL(url));
    };
  }, [cellImages, parsed.zip]);

  const labelCells = useMemo(() => {
    const set = new Set<Element>();
    for (const hit of findLabelCells(parsed.tables, pack.fields)) set.add(hit.cell.tc);
    return set;
  }, [parsed, pack]);

  /**
   * 展示层脱敏：只把渲染出来的字符串换成星号，`parsed` 里的原始单元格文本
   * 一字不改，因此无损写回与导出不受任何影响。
   */
  const fieldByCell = useMemo(() => {
    const map = new Map<string, string>();
    if (!masked) return map;
    for (const field of Object.values(extractFields(parsed, pack.fields))) {
      if (!field.tc) continue;
      map.set(cellKey(field.tableIndex, field.row, field.col), field.key);
    }
    return map;
  }, [parsed, pack, masked]);

  const names = useMemo(
    () => collectSensitiveNames(...sensitiveNames, extractFields(parsed, pack.fields).name?.value),
    [parsed, pack.fields, sensitiveNames],
  );
  const display = (value: string): string => masked ? maskDisplayText(value, names) : value;

  useEffect(() => {
    if (masked) setEditing(null);
  }, [masked]);

  const issuesByCell = useMemo(() => {
    const map = new Map<string, CellIssue>();
    for (const diagnostic of diagnostics) {
      if (diagnostic.severity === 'pass' || !diagnostic.location) continue;
      const key = cellKey(
        diagnostic.location.tableIndex,
        diagnostic.location.row,
        diagnostic.location.col,
      );
      const existing = map.get(key);
      const item = { diagnostic, number: numbers.get(diagnostic.id) ?? 0 };
      if (!existing) {
        map.set(key, { severity: diagnostic.severity, items: [item] });
        continue;
      }
      existing.items.push(item);
      if (SEVERITY_RANK[diagnostic.severity] < SEVERITY_RANK[existing.severity]) {
        existing.severity = diagnostic.severity;
      }
    }
    return map;
  }, [diagnostics, numbers]);

  const activeDiagnostic = useMemo(
    () => diagnostics.find((item) => item.id === activeId) ?? null,
    [diagnostics, activeId],
  );

  useEffect(() => {
    if (!activeDiagnostic?.location) return;
    const key = cellKey(
      activeDiagnostic.location.tableIndex,
      activeDiagnostic.location.row,
      activeDiagnostic.location.col,
    );
    const element = cellRefs.current.get(key);
    setFlashCell(null);
    const frame = window.requestAnimationFrame(() => {
      element?.scrollIntoView({
        behavior: window.matchMedia('(prefers-reduced-motion: reduce)').matches ? 'instant' : 'smooth',
        block: 'nearest',
        inline: 'nearest',
      });
      setFlashCell(key);
    });
    return () => window.cancelAnimationFrame(frame);
  }, [activeDiagnostic, flashNonce, parsed]);

  useEffect(() => {
    if (!confirm || confirm.keys.length === 0) return;
    setConfirmCells(new Set(confirm.keys));
    const timer = window.setTimeout(() => setConfirmCells(new Set()), 240);
    return () => window.clearTimeout(timer);
  }, [confirm]);

  const renderCell = (tableIndex: number, cell: CellModel) => {
    const key = cellKey(tableIndex, cell.row, cell.col);
    const issue = issuesByCell.get(key);
    const isLabel = labelCells.has(cell.tc);
    const isActive =
      !!activeDiagnostic?.location &&
      cellKey(
        activeDiagnostic.location.tableIndex,
        activeDiagnostic.location.row,
        activeDiagnostic.location.col,
      ) === key;
    const center = isLabel || cell.text.length <= 12;

    const tone = issue?.severity === 'error' ? 'error' : issue?.severity === 'warning' ? 'warning' : null;
    const imageUrl = imageUrls[key];
    const isEditing = !masked && editing?.key === key;
    const previewText = preview?.get(key);
    const isPreviewing = previewText !== undefined && !isEditing;
    const rawShownText = isPreviewing ? previewText : cell.text;
    const shownText = masked
      ? display(maskFieldValue(fieldByCell.get(key), rawShownText))
      : rawShownText;
    const editable = !!onCommitCellEdit && !masked && !isLabel && !cell.continuation;

    const commit = (value: string): void => {
      setEditing(null);
      if (masked || !onCommitCellEdit) return;
      if (value === cell.text) return;
      void onCommitCellEdit({
        tableIndex,
        row: cell.row,
        col: cell.col,
        newValue: value,
        label: '表格改字',
        source: '表格改字',
      });
    };

    return (
      <td
        key={key}
        ref={(node) => {
          if (node) cellRefs.current.set(key, node);
          else cellRefs.current.delete(key);
        }}
        colSpan={cell.colSpan > 1 ? cell.colSpan : undefined}
        rowSpan={cell.rowSpan > 1 ? cell.rowSpan : undefined}
        onClick={issue && !isEditing ? () => onSelect(issue.items[0].diagnostic) : undefined}
        onDoubleClick={
          editable
            ? () => {
                setEditing({ key, draft: cell.text });
              }
            : undefined
        }
        tabIndex={editable || issue ? 0 : undefined}
        data-cell={`${tableIndex}:${cell.row}:${cell.col}`}
        aria-label={editable ? `Table ${tableIndex} · R${cell.row}C${cell.col}，${shownText || '空白'}，按 Enter 编辑` : undefined}
        onKeyDown={(event) => {
          if (event.target !== event.currentTarget) return;
          if (editable && (event.key === 'Enter' || event.key === 'F2')) {
            event.preventDefault();
            setEditing({ key, draft: cell.text });
          } else if (issue && (event.key === ' ' || event.key === 'Enter')) {
            event.preventDefault();
            onSelect(issue.items[0].diagnostic);
          }
        }}
        title={editable ? '双击或按 Enter 可原地改字' : undefined}
        className={[
          'relative h-8 border border-slate-300 px-2 py-1.5 align-middle text-[13px] leading-[1.45] whitespace-pre-wrap break-words',
          editable ? 'transition-colors duration-150 hover:bg-accent/[0.04] focus-visible:outline focus-visible:outline-2 focus-visible:outline-accent' : '',
          issue ? 'pr-5' : '',
          center ? 'text-center' : 'text-left',
          isLabel ? 'bg-canvas font-medium text-ink' : 'bg-surface text-ink',
          tone === 'error' ? 'bg-error/[0.04] ring-1 ring-inset ring-error' : '',
          tone === 'warning' ? 'bg-warning/[0.04] ring-1 ring-inset ring-warning' : '',
          isActive ? 'outline outline-2 outline-offset-[-2px] outline-accent' : '',
          flashCell === key ? 'cell-flash' : '',
          isPreviewing ? 'cell-preview' : '',
          confirmCells.has(key) ? 'cell-confirm' : '',
          issue ? 'cursor-pointer' : '',
        ]
          .filter(Boolean)
          .join(' ')}
      >
        {isEditing ? (
          <textarea
            autoFocus
            value={editing.draft}
            rows={Math.min(6, Math.max(1, editing.draft.split('\n').length))}
            aria-label={`编辑 Table ${tableIndex} · R${cell.row}C${cell.col}`}
            onChange={(event) => setEditing({ key, draft: event.target.value })}
            onBlur={() => commit(editing.draft)}
            onKeyDown={(event) => {
              if (event.key === 'Escape') {
                event.preventDefault();
                setEditing(null);
                window.requestAnimationFrame(() => cellRefs.current.get(key)?.focus());
                return;
              }
              if (event.key === 'Enter' && !event.shiftKey) {
                event.preventDefault();
                commit(editing.draft);
              }
            }}
            className="thin-scroll w-full resize-y rounded border border-accent bg-surface p-1 text-[13px] leading-[1.45] text-ink focus:outline-none"
          />
        ) : (
          <>
            {imageUrl && (
              <img
                src={imageUrl}
                alt="已贴入的证件照"
                className="mx-auto mb-1 max-h-[120px] w-auto rounded-sm border border-line object-contain"
              />
            )}
            <span className="block min-h-[1.45em]">{shownText}</span>
          </>
        )}
        {issue && (
          <span
            className={`absolute right-0 top-0 rounded-bl px-1 font-mono text-[10px] font-medium leading-4 text-white ${
              issue.severity === 'error' ? 'bg-error' : 'bg-warning'
            }`}
          >
            {issue.items
              .map((item) => item.number)
              .filter((n) => n > 0)
              .join('·')}
          </span>
        )}
      </td>
    );
  };

  return (
    <div className="flex min-w-0 flex-col">
      <div className="flex min-w-0 flex-wrap items-center gap-x-4 gap-y-1 border-b border-line pb-2 text-2xs text-muted" data-testid="preview-metadata">
        <span className="tabular font-mono">{parsed.tables.length} 个表格</span>
        <span className="tabular font-mono">{parsed.fonts.length} 种字体</span>
        <span className="tabular font-mono">{parsed.pageBreaks.length} 处分页标记</span>
        <span className="inline-flex max-w-full flex-wrap items-center gap-2 sm:ml-auto">
          {onCommitCellEdit && (
            <span className="rounded-md border border-line bg-canvas px-2 py-0.5 text-2xs font-medium text-muted">
              {masked ? '隐私打码中，关闭后可改字' : '双击单元格可原地改字'}
            </span>
          )}
          <span className="inline-flex flex-wrap items-center gap-3">
            <span className="inline-flex items-center gap-1">
              <span className="h-2 w-2 rounded-sm bg-error" aria-hidden /> 必须改
            </span>
            <span className="inline-flex items-center gap-1">
              <span className="h-2 w-2 rounded-sm bg-warning" aria-hidden /> 建议改
            </span>
            <span className="font-mono">角标 = 诊断序号</span>
          </span>
        </span>
      </div>

      <div className="min-w-0 py-4">
        <div className="card-surface mx-auto w-full min-w-0 max-w-[900px] p-4 sm:p-6">
          {parsed.blocks.map((block, index) => {
            if (block.kind === 'paragraph') {
              const isTitle = index === 0;
              return (
                <p
                  key={`p-${index}`}
                  className={
                    isTitle
                      ? 'mb-3 text-center text-base font-semibold tracking-tight text-ink'
                      : 'mb-2 text-xs leading-relaxed text-muted'
                  }
                >
                  {display(block.text)}
                </p>
              );
            }

            const table = parsed.tables.find((item) => item.index === block.tableIndex);
            if (!table) return null;
            const total = table.colWidths.reduce((sum, width) => sum + width, 0);

            return (
              <div key={`t-${table.index}`} className="mb-4">
                <p className="mb-1 flex items-center gap-1.5 text-2xs text-muted sm:hidden">
                  <MoveHorizontal className="h-3.5 w-3.5" strokeWidth={1.5} aria-hidden />
                  表格可左右滑动查看
                </p>
                <div className="relative">
                  <div className="overflow-x-auto">
                    <table className="w-full min-w-[520px] table-fixed border-collapse border border-ink">
                      {total > 0 && (
                        <colgroup>
                          {table.colWidths.map((width, colIndex) => (
                            <col key={colIndex} style={{ width: `${(width / total) * 100}%` }} />
                          ))}
                        </colgroup>
                      )}
                      <tbody>
                        {table.rows.map((row, rowIndex) => (
                          <tr key={`${table.index}-${rowIndex}`}>
                            {row
                              .filter((cell) => !cell.continuation)
                              .map((cell) => renderCell(table.index, cell))}
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                  <div
                    aria-hidden
                    className="pointer-events-none absolute inset-y-0 right-0 w-10 bg-gradient-to-l from-canvas to-transparent sm:hidden"
                  />
                </div>
                <div className="mt-2 flex justify-end">
                  <span className="tabular rounded-full border border-slate-200/70 bg-slate-50 px-2 py-0.5 font-mono text-[10px] text-muted" data-testid="table-ruler">
                    表 {table.index} · {table.rows.length}×{table.columnCount}
                  </span>
                </div>
              </div>
            );
          })}
        </div>
      </div>
    </div>
  );
}
