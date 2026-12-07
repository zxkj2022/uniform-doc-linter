import { useMemo, useState } from 'react';
import { Wrench } from 'lucide-react';
import { LAYER_LABEL, sortDiagnostics } from '../core/diagnostics';
import type { Diagnostic, RulePack, Severity, ValidationResult } from '../types';
import { Segmented, SeverityChip } from './ui';

type Filter = 'all' | Severity;

interface DiagnosticsPanelProps {
  result: ValidationResult;
  pack: RulePack;
  numbers: Map<string, number>;
  activeId: string | null;
  onSelect: (diagnostic: Diagnostic) => void;
}

export function DiagnosticsPanel({
  result,
  pack,
  numbers,
  activeId,
  onSelect,
}: DiagnosticsPanelProps) {
  const [filter, setFilter] = useState<Filter>('all');

  const sorted = useMemo(() => sortDiagnostics(result.diagnostics), [result.diagnostics]);
  const visible = useMemo(
    () => (filter === 'all' ? sorted : sorted.filter((item) => item.severity === filter)),
    [sorted, filter],
  );

  return (
    <div className="flex h-full flex-col">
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
          <div className="flex items-center gap-2">
            <SeverityChip severity="error" count={result.errorCount} />
            <SeverityChip severity="warning" count={result.warningCount} />
            <SeverityChip severity="pass" count={result.passCount} />
          </div>
        </div>
        <p className="mt-2 font-mono text-2xs text-muted">
          耗时 {result.durationMs} ms · 规则包 {pack.id}@{pack.version}
        </p>
      </div>

      <div className="border-b border-line px-4 py-2">
        <Segmented<Filter>
          size="sm"
          ariaLabel="按严重级别筛选"
          value={filter}
          onChange={setFilter}
          options={[
            { value: 'all', label: '全部', count: result.diagnostics.length },
            { value: 'error', label: 'Error', count: result.errorCount },
            { value: 'warning', label: 'Warning', count: result.warningCount },
            { value: 'pass', label: 'Pass', count: result.passCount },
          ]}
        />
      </div>

      <ul className="thin-scroll flex-1 divide-y divide-line overflow-y-auto">
        {visible.length === 0 && (
          <li className="px-4 py-8 text-center text-sm text-muted">该级别下没有诊断条目</li>
        )}
        {visible.map((diagnostic) => {
          const active = diagnostic.id === activeId;
          const number = numbers.get(diagnostic.id);
          const isPass = diagnostic.severity === 'pass';

          if (isPass) {
            return (
              <li key={diagnostic.id}>
                <button
                  type="button"
                  onClick={() => onSelect(diagnostic)}
                  className={`flex w-full items-center gap-2 px-4 py-2 text-left transition-colors duration-150 hover:bg-surface ${
                    active ? 'bg-surface' : ''
                  }`}
                >
                  <SeverityChip severity="pass" />
                  <span className="truncate text-xs font-medium text-ink">{diagnostic.title}</span>
                  {diagnostic.coordinate && (
                    <span className="ml-auto shrink-0 font-mono text-2xs text-muted">
                      {diagnostic.coordinate}
                    </span>
                  )}
                </button>
              </li>
            );
          }

          return (
            <li key={diagnostic.id}>
              <button
                type="button"
                onClick={() => onSelect(diagnostic)}
                aria-current={active}
                className={`w-full border-l-2 px-4 py-3 text-left transition-colors duration-150 hover:bg-surface ${
                  active ? 'border-accent bg-surface' : 'border-transparent'
                }`}
              >
                <div className="flex items-center gap-2">
                  <span
                    className={`tabular inline-flex h-5 min-w-[20px] items-center justify-center rounded-sm px-1 font-mono text-2xs font-medium text-white ${
                      diagnostic.severity === 'error' ? 'bg-error' : 'bg-warning'
                    }`}
                  >
                    {number}
                  </span>
                  <span className="truncate text-sm font-medium text-ink">{diagnostic.title}</span>
                  <span className="ml-auto shrink-0 font-mono text-2xs text-muted">
                    {diagnostic.coordinate || LAYER_LABEL[diagnostic.layer]}
                  </span>
                </div>

                <dl className="mt-2 grid grid-cols-[64px_1fr] gap-x-2 gap-y-1 text-2xs">
                  <dt className="text-muted">原文值</dt>
                  <dd className="font-mono text-ink">
                    {diagnostic.originalValue ? `“${diagnostic.originalValue}”` : '（空）'}
                  </dd>
                  <dt className="text-muted">规范要求</dt>
                  <dd className="text-ink">{diagnostic.expected}</dd>
                </dl>

                <p className="mt-2 text-xs leading-relaxed text-muted">{diagnostic.message}</p>

                {diagnostic.autoFixable && (
                  <span className="mt-2 inline-flex items-center gap-1 rounded-sm border border-accent/30 bg-accent/5 px-1.5 py-0.5 text-2xs text-accent">
                    <Wrench className="h-3 w-3" strokeWidth={1.5} aria-hidden />
                    支持自动修复
                  </span>
                )}
              </button>
            </li>
          );
        })}
      </ul>
    </div>
  );
}
