import { useEffect, useMemo, useRef, useState, type ReactNode } from 'react';
import { Layers, MoveHorizontal } from 'lucide-react';
import { tablePageInfo } from '../core/pageChecks';
import { cellKey } from '../core/diagnostics';
import {
  coordinateLabel,
  extractFields,
  findLabelCells,
  previewUnicodeCheckboxes,
  probeCellImages,
  type CheckboxTarget,
  type UnicodeCheckboxEdit,
} from '../core/docxEngine';
import { parseCheckboxOptions } from '../core/ruleEngine';
import { readImagePartUrl } from '../core/photoEmbedder';
import { maskFieldValue } from '../core/privacyMask';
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
  structureOnly?: boolean;
  profileKeys?: string[];
  numbers: Map<string, number>;
  activeId: string | null;
  flashNonce: number;
  onSelect: (diagnostic: Diagnostic) => void;
  /** 双击单元格原地编辑后无损写回 .docx。 */
  onCommitCellEdit?: (patch: CellEditPatch) => Promise<void>;
  onToggleCheckbox?: (edit: UnicodeCheckboxEdit) => Promise<void>;
  checkboxDisabled?: boolean;
  inspectionScan?: boolean;
  /** 悬停「修复」时的淡色预览态：`cellKey → 修复后文本`。 */
  preview?: Map<string, string> | null;
  /** 一键修复后在目标坐标显示确认微弹。 */
  confirm?: { nonce: number; keys: string[] } | null;
}

interface CellIssue {
  severity: Severity;
  items: { diagnostic: Diagnostic; number: number }[];
}

const SEVERITY_RANK: Record<Severity, number> = { error: 0, warning: 1, pass: 2 };
const DATE_VALUE = /^\d{4}(?:年\d{1,2}月(?:\d{1,2}日)?|[./-]\d{1,2}(?:[./-]\d{1,2})?)$/;

function TableViewport({ children, width }: { children: ReactNode; width: number }) {
  const viewport = useRef<HTMLDivElement>(null);
  const [actual, setActual] = useState(false);
  const [available, setAvailable] = useState(0);
  const [overflow, setOverflow] = useState(false);
  const [more, setMore] = useState(false);

  useEffect(() => {
    const node = viewport.current!;
    const measure = () => {
      setAvailable(node.clientWidth);
      setOverflow(node.scrollWidth > node.clientWidth);
      setMore(node.scrollWidth - node.clientWidth - node.scrollLeft > 1);
    };
    const observer = new ResizeObserver(measure);
    observer.observe(node);
    observer.observe(node.querySelector('table')!);
    node.addEventListener('scroll', measure);
    return () => {
      observer.disconnect();
      node.removeEventListener('scroll', measure);
    };
  }, []);

  return (
    <div className="relative">
      {available > 0 && (width > available || overflow || actual) && (
        <div className="mb-1 flex flex-wrap items-center justify-end gap-1 text-2xs text-muted">
          {overflow && <span className="mr-auto inline-flex items-center gap-1">
            <MoveHorizontal className="size-3.5" aria-hidden />表格可左右滑动查看
          </span>}
          {['适合宽度', '100%'].map((label, i) => (
            <button key={label} type="button" aria-pressed={actual === !!i} onClick={() => setActual(!!i)}
              className="rounded px-2 py-1 hover:text-ink aria-pressed:bg-signal-soft aria-pressed:text-accent">{label}</button>
          ))}
        </div>
      )}
      <div className="relative">
        <div ref={viewport} className="thin-scroll overflow-x-auto" style={{ '--table-width': actual ? `${width}px` : '100%' } as React.CSSProperties}>
          {children}
        </div>
        {more && <span aria-hidden className="pointer-events-none absolute inset-y-0 right-0 w-5 bg-gradient-to-l from-scrim/20 dark:from-ink/15" />}
      </div>
    </div>
  );
}

export function TablePreview({
  parsed,
  pack,
  diagnostics,
  structureOnly = false,
  profileKeys,
  numbers,
  activeId,
  flashNonce,
  onSelect,
  onCommitCellEdit,
  onToggleCheckbox,
  checkboxDisabled = false,
  inspectionScan = false,
  preview = null,
  confirm = null,
}: TablePreviewProps) {
  const cellRefs = useRef(new Map<string, HTMLTableCellElement>());
  const [flashCell, setFlashCell] = useState<string | null>(null);
  /** 一键修复后按序闪过确认高光的单元格集合。 */
  const [confirmCells, setConfirmCells] = useState<Set<string>>(() => new Set());
  const { masked } = usePrivacyMask();
  /** 正在原地编辑的单元格。 */
  const [editing, setEditing] = useState<{ key: string; draft: string } | null>(null);
  const [imageUrls, setImageUrls] = useState<Record<string, string>>({});
  const scanUsed = useRef(false);
  const [scanVisible, setScanVisible] = useState(false);

  useEffect(() => {
    if (!inspectionScan || scanUsed.current) return;
    scanUsed.current = true;
    setScanVisible(true);
    const timer = window.setTimeout(() => setScanVisible(false), 300);
    return () => window.clearTimeout(timer);
  }, [inspectionScan]);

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

  const hiddenLayers = useMemo(() => {
    const layers = { header: '页眉', footer: '页脚', textbox: '文本框', app: 'app.xml', core: 'core.xml', custom: 'custom.xml' };
    return Object.entries(layers).flatMap(([layer, label]) => {
      const hits = diagnostics.filter(d => d.severity !== 'pass' && d.evidence?.type === 'layer' && d.evidence.layer === layer);
      const count = hits.reduce((n, { evidence }) => n + (evidence?.type === 'layer' ? evidence.count ?? 1 : 1), 0);
      return hits.length ? [{ label, hits, count }] : [];
    });
  }, [diagnostics]);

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

  const renderCheckboxText = (text: string, root: Element, target: CheckboxTarget): ReactNode => {
    if (structureOnly || !onToggleCheckbox) return text;
    const boxes = previewUnicodeCheckboxes(root, text);
    if (!boxes.length) return text;

    const paragraph = 'paragraphIndex' in target;
    const coordinate = paragraph
      ? `正文第 ${target.paragraphIndex + 1} 段`
      : coordinateLabel(target.tableIndex, target.row, target.col);
    // 从展示文本取标签，避免在可访问名称中暴露脱敏前的内容。
    const labels = parseCheckboxOptions(text);
    const parts: ReactNode[] = [];
    let start = 0;
    for (const { position, index, char, checked } of boxes) {
      parts.push(text.slice(start, position));
      parts.push(
        <button
          key={index}
          type="button"
          role="checkbox"
          aria-checked={checked}
          aria-label={`${coordinate} · ${labels[index] || `选项 ${index + 1}`}`}
          aria-disabled={checkboxDisabled || !!editing}
          data-checkbox-scope={paragraph ? 'paragraph' : 'cell'}
          data-checkbox-index={index}
          title={checked ? '取消勾选' : '勾选此项'}
          onClick={(event) => {
            event.stopPropagation();
            if (checkboxDisabled || editing) return;
            void onToggleCheckbox({ ...target, kind: 'toggleUnicodeCheckbox', index, char });
          }}
          onDoubleClick={(event) => event.stopPropagation()}
          className="inline-flex h-5 w-5 items-center justify-center rounded-sm align-middle text-base leading-none text-accent hover:bg-accent/10 focus-visible:outline focus-visible:outline-2 focus-visible:outline-accent aria-disabled:cursor-wait"
        >
          {char}
        </button>,
      );
      start = position + 1;
    }
    parts.push(text.slice(start));
    return parts;
  };

  const renderCell = (tableIndex: number, cell: CellModel) => {
    const key = cellKey(tableIndex, cell.row, cell.col);
    const issue = issuesByCell.get(key);
    const shaded = issue?.items.some(item => item.diagnostic.code === 'PASTE_SHADING');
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
    const isEditing = editing?.key === key;
    const previewText = preview?.get(key);
    const isPreviewing = previewText !== undefined && !isEditing;
    const displayText = masked
      ? maskFieldValue(fieldByCell.get(key), cell.text)
      : cell.text;
    const shownText = isPreviewing ? previewText : displayText;
    const date = DATE_VALUE.test(shownText.trim());
    const photo = !!imageUrl || (cell.text.length <= 24 && /照片|近照|证件照/.test(cell.text));
    /** 非表头内容单元格才允许双击原地改字。 */
    const editable = !!onCommitCellEdit && !isLabel && !cell.continuation;

    const commit = (value: string): void => {
      setEditing(null);
      if (!onCommitCellEdit) return;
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
        data-prefilled={profileKeys?.includes(key) || undefined}
        style={profileKeys?.includes(key) ? { backgroundColor: 'var(--signal-soft)' } : undefined}
        data-paste-shading={shaded || undefined}
        title={shaded ? '含网页/AI 复制底纹，打印发灰' : profileKeys?.includes(key) ? '档案预填，请核对' : editable ? '双击或按 Enter 可原地改字' : undefined}
        className={[
          'relative border border-line-strong px-2 py-2 align-middle text-[13px] leading-[1.55]',
          'whitespace-pre-wrap [overflow-wrap:anywhere]',
          (date || photo || isLabel) ? 'text-balance' : '',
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
            {shownText
              ? isPreviewing
                ? shownText
                : renderCheckboxText(shownText, cell.tc, { tableIndex, row: cell.row, col: cell.col })
              : !structureOnly && <span className="text-muted">—</span>}
          </>
        )}
        {issue && (
          <span
            className={`absolute right-0 ${shaded ? 'bottom-0 rounded-tl' : 'top-0 rounded-bl'} px-1 font-mono text-[10px] font-medium leading-4 ${
              issue.severity === 'error' ? 'bg-error text-white' : 'bg-warning text-ink dark:text-surface'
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

  const pages = useMemo(() => new Map(parsed.tables.map(table => [table.index, tablePageInfo(table)])), [parsed]);
  const pageInfo = Array.from(pages.values());
  const overflowCount = pageInfo.filter(page => page.overflow).length;
  const pageLabels = new Set(pageInfo.map(page => overflowCount ? page.paper : page.label));

  // blocks 中还穿插表格，正文锚点只按非空段落计数。
  let nextParagraph = 0;
  return (
    <div className="flex h-full min-h-0 flex-col">
      <div className="flex flex-wrap items-center gap-x-4 gap-y-1 border-b border-line px-4 py-2 text-2xs text-muted">
        <span className="tabular font-mono">{parsed.tables.length} 个表格</span>
        <span className="tabular font-mono">{parsed.fonts.length} 种字体</span>
        <span className="tabular font-mono">{parsed.pageBreaks.length} 处分页标记</span>
        <span className="ml-auto inline-flex items-center gap-2">
          {onCommitCellEdit && (
            <span className="rounded-md border border-line bg-canvas px-2 py-0.5 text-2xs font-medium text-muted">
              双击单元格可原地改字
            </span>
          )}
          {structureOnly ? '只读结构预览' : <span className="hidden items-center gap-3 sm:inline-flex">
            <span className="inline-flex items-center gap-1">
              <span className="h-2 w-2 rounded-sm bg-error" aria-hidden /> 错误
            </span>
            <span className="inline-flex items-center gap-1">
              <span className="h-2 w-2 rounded-sm bg-warning" aria-hidden /> 警告
            </span>
            <span className="font-mono">角标 = 诊断序号</span>
          </span>}
        </span>
      </div>

      {hiddenLayers.length > 0 && (
        <div role="group" aria-label="文档透视" className="thin-scroll flex shrink-0 items-center gap-1.5 overflow-x-auto whitespace-nowrap border-b border-line bg-surface/80 px-4 py-1.5 text-2xs text-muted">
          <Layers aria-hidden className="h-3.5 w-3.5 shrink-0" strokeWidth={1.6} />
          <span className="mr-1">文档透视</span>
          {hiddenLayers.map(({ label, count, hits }) => {
            const current = hits.findIndex(hit => hit.id === activeId);
            return (
              <button key={label} type="button" aria-pressed={current >= 0}
                onClick={() => onSelect(hits[(current + 1) % hits.length])}
                className="inline-flex items-center gap-1.5 rounded-full border border-line bg-surface px-2 py-1 font-medium text-ink transition-colors hover:border-accent/50 aria-pressed:border-accent/40 aria-pressed:bg-accent/[0.06] aria-pressed:text-accent">
                {label}<span className="font-mono tabular-nums text-warning">{count}</span>
              </button>
            );
          })}
        </div>
      )}
      <div className="thin-scroll flex-1 overflow-auto bg-canvas px-3 py-4 sm:px-6 sm:py-6">
        <div className="relative mx-auto w-full max-w-[900px]">
          <article className="w-full border border-line bg-surface px-4 pb-5 pt-8 shadow-sm sm:px-[6%] sm:pb-7 sm:pt-14">
            {parsed.blocks.map((block, index) => {
            if (block.kind === 'paragraph') {
              const isTitle = index === 0;
              const paragraphIndex = nextParagraph++;
              const text = masked ? maskFieldValue(undefined, block.text) : block.text;
              return (
                <p
                  key={`p-${index}`}
                  className={
                    isTitle
                      ? 'mb-5 text-center text-lg font-semibold tracking-wide text-ink'
                      : 'mb-2 text-xs leading-relaxed text-muted'
                  }
                >
                  {renderCheckboxText(text, parsed.paragraphNodes[paragraphIndex], { paragraphIndex })}
                </p>
              );
            }

            const table = parsed.tables.find((item) => item.index === block.tableIndex);
            if (!table) return null;
            const page = pages.get(table.index);
            const total = page?.grid ?? 0;

            return (
              <div key={`t-${table.index}`} className={parsed.blocks[index + 1]?.kind === 'table' ? 'mb-1' : 'mb-4'}>
                {page?.overflow && (
                  <p className="mb-2 ml-auto w-fit rounded-full border border-warning/30 bg-warning/5 px-2.5 py-1 text-xs font-medium text-warning shadow-sm">
                    表 {table.index} · {page.label}
                  </p>
                )}
                {/* Word 网格宽度为 twip，96 CSS px 对应 1440 twip。 */}
                <TableViewport width={total ? total / 15 : table.columnCount * 80}>
                  <table aria-label={`表 ${table.index} · ${table.rows.length} 行 × ${table.columnCount} 列`}
                    className="w-[var(--table-width)] table-auto border-collapse border border-line-strong tabular-nums">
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
                </TableViewport>
              </div>
            );
          })}
            {pages.size > 0 && (
              <footer aria-label="纸张状态" className="mt-8 flex flex-wrap items-center justify-between gap-2 border-t border-line pt-3 font-mono text-xs tabular-nums text-muted">
                <span>{[...pageLabels].join(' / ')}</span>
                {overflowCount > 0 && <span>{overflowCount} 个表格超出版心</span>}
              </footer>
            )}
          </article>
          <div aria-hidden className={`inspection-scan pointer-events-none absolute inset-0 overflow-hidden ${inspectionScan ? 'inspection-scan-active' : 'inspection-scan-idle'} ${scanVisible ? '' : 'inspection-scan-done'}`} />
        </div>
      </div>
    </div>
  );
}
