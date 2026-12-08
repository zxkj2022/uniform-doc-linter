import { useMemo, useState } from 'react';
import { Download, EyeOff, FileSpreadsheet, Loader2, X } from 'lucide-react';
import type { BatchItem } from '../core/batch';
import { maskFreeText, maskName } from '../core/privacyMask';
import {
  buildRosterHeader,
  buildRosterRows,
  DEFAULT_ROSTER_COLUMNS,
  downloadRosterCsv,
  downloadRosterXlsx,
  ROSTER_COLUMNS,
  type RosterColumnKey,
} from '../core/rosterExport';
import { usePrivacyMask } from '../hooks/usePrivacyMask';
import type { RulePack } from '../types';
import { Button } from './ui';

interface RosterExportPanelProps {
  items: BatchItem[];
  pack: RulePack;
  onClose: () => void;
}

const PREVIEW_ROWS = 5;

export function RosterExportPanel({ items, pack, onClose }: RosterExportPanelProps) {
  const [columns, setColumns] = useState<RosterColumnKey[]>([...DEFAULT_ROSTER_COLUMNS]);
  const [mask, setMask] = useState(false);
  const [status, setStatus] = useState<string | null>(null);
  const [working, setWorking] = useState(false);
  const { masked: privacyMasked } = usePrivacyMask();

  const header = useMemo(() => buildRosterHeader(columns), [columns]);
  const rows = useMemo(
    () => buildRosterRows(items, { columns, mask }),
    [items, columns, mask],
  );
  const preview = rows.slice(0, PREVIEW_ROWS);

  /** 全站隐私打码开启时，只对预览做脱敏；导出仍走真实数据。 */
  const realNames = useMemo(() => {
    const set = new Set<string>();
    for (const item of items) {
      const name = item.result?.fields.name?.value?.trim();
      if (name) set.add(name);
    }
    return [...set];
  }, [items]);

  const previewRows = useMemo(() => {
    if (!privacyMasked) return preview;
    return preview.map((row) =>
      row.map((cell) => {
        let out = maskFreeText(cell);
        for (const name of realNames) out = out.split(name).join(maskName(name));
        return out;
      }),
    );
  }, [preview, privacyMasked, realNames]);

  const toggle = (key: RosterColumnKey): void => {
    setColumns((prev) =>
      prev.includes(key) ? prev.filter((item) => item !== key) : [...prev, key],
    );
  };

  const handleXlsx = async (): Promise<void> => {
    setWorking(true);
    try {
      const name = await downloadRosterXlsx(items, pack, { columns, mask });
      setStatus(`已导出 ${name}（${items.length} 条记录）`);
    } catch (error) {
      setStatus(error instanceof Error ? error.message : '导出失败');
    } finally {
      setWorking(false);
    }
  };

  const handleCsv = (): void => {
    const name = downloadRosterCsv(items, pack, { columns, mask });
    setStatus(`已导出 ${name}（${items.length} 条记录）`);
  };

  return (
    <div
      role="dialog"
      aria-modal="true"
      aria-label="一键汇总成学工花名册"
      className="fixed inset-0 z-50 flex items-end justify-center bg-ink/40 p-0 sm:items-center sm:p-4"
    >
      <div className="card-surface flex max-h-[92dvh] w-full max-w-[980px] flex-col overflow-hidden">
        <div className="flex items-center gap-2 border-b border-line px-4 py-3">
          <FileSpreadsheet className="h-4 w-4 text-accent" strokeWidth={1.75} aria-hidden />
          <h2 className="text-sm font-semibold text-ink">
            一键汇总成《学工汇总花名册》
            <span className="tabular ml-1 font-mono text-2xs text-muted">
              {items.length} 条记录
            </span>
          </h2>
          <button
            type="button"
            onClick={onClose}
            aria-label="关闭汇总面板"
            className="ml-auto rounded-full p-1 text-muted transition-colors duration-150 hover:text-ink"
          >
            <X className="h-4 w-4" strokeWidth={1.75} aria-hidden />
          </button>
        </div>

        <div className="thin-scroll min-h-0 flex-1 overflow-y-auto px-4 py-3">
          <fieldset>
            <legend className="text-2xs uppercase tracking-wide text-muted">勾选导出字段</legend>
            <div className="mt-2 flex flex-wrap gap-1.5">
              {ROSTER_COLUMNS.map((column) => {
                const checked = columns.includes(column.key);
                return (
                  <label
                    key={column.key}
                    className={`inline-flex cursor-pointer items-center gap-1.5 rounded-full border px-2.5 py-1 text-xs transition-colors duration-150 ${
                      checked
                        ? 'border-accent/40 bg-accent/[0.06] text-ink'
                        : 'border-line bg-surface text-muted'
                    }`}
                  >
                    <input
                      type="checkbox"
                      checked={checked}
                      onChange={() => toggle(column.key)}
                      className="h-3.5 w-3.5 accent-[#2563EB]"
                    />
                    {column.label}
                  </label>
                );
              })}
            </div>
          </fieldset>

          <label className="mt-4 flex cursor-pointer items-start gap-2.5 rounded-2xl border border-line bg-canvas px-3 py-2.5">
            <input
              type="checkbox"
              checked={mask}
              onChange={(event) => setMask(event.target.checked)}
              className="mt-0.5 h-4 w-4 shrink-0 accent-[#2563EB]"
            />
            <span className="min-w-0">
              <span className="flex items-center gap-1.5 text-xs font-medium text-ink">
                <EyeOff className="h-3.5 w-3.5 text-accent" strokeWidth={1.75} aria-hidden />
                公示脱敏模式
              </span>
              <span className="mt-0.5 block text-2xs leading-relaxed text-muted">
                开启后身份证号（360102********1234）与手机号（138****5678）自动打星号，可直接张贴公示；关闭则导出明文用于内部归档上报。
              </span>
            </span>
          </label>

          <div className="mt-4">
            <p className="text-2xs uppercase tracking-wide text-muted">
              实时预览（前 {Math.min(PREVIEW_ROWS, rows.length)} 行）
            </p>
            <div className="mt-2 overflow-x-auto rounded-2xl border border-line">
              <table className="w-full min-w-[640px] border-collapse text-left text-2xs">
                <thead>
                  <tr className="bg-canvas">
                    {header.map((label) => (
                      <th
                        key={label}
                        scope="col"
                        className="whitespace-nowrap border-b border-line px-2 py-1.5 font-semibold text-ink"
                      >
                        {label}
                      </th>
                    ))}
                  </tr>
                </thead>
                <tbody>
                  {previewRows.map((row, rowIndex) => (
                    <tr key={rowIndex} className="border-b border-line last:border-b-0">
                      {row.map((cell, cellIndex) => (
                        <td
                          key={cellIndex}
                          className="max-w-[220px] truncate px-2 py-1.5 font-mono text-ink"
                          title={cell}
                        >
                          {cell || '—'}
                        </td>
                      ))}
                    </tr>
                  ))}
                  {previewRows.length === 0 && (
                    <tr>
                      <td className="px-2 py-4 text-center text-muted" colSpan={header.length || 1}>
                        没有可导出的记录
                      </td>
                    </tr>
                  )}
                </tbody>
              </table>
            </div>
          </div>
        </div>

        <div className="flex flex-wrap items-center gap-2 border-t border-line px-4 py-3">
          <Button
            variant="primary"
            onClick={() => void handleXlsx()}
            disabled={working || columns.length === 0 || items.length === 0}
            icon={
              working ? (
                <Loader2 className="h-4 w-4 animate-spin" strokeWidth={1.75} aria-hidden />
              ) : (
                <Download className="h-4 w-4" strokeWidth={1.75} aria-hidden />
              )
            }
          >
            下载 .xlsx
          </Button>
          <Button
            onClick={handleCsv}
            disabled={columns.length === 0 || items.length === 0}
            icon={<Download className="h-4 w-4" strokeWidth={1.75} aria-hidden />}
          >
            下载 .csv
          </Button>
          <Button variant="ghost" onClick={onClose}>
            关闭
          </Button>
          {status && <span className="font-mono text-2xs text-muted">{status}</span>}
        </div>
      </div>
    </div>
  );
}
