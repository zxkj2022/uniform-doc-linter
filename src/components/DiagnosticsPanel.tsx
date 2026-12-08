import { useMemo, useState } from 'react';
import { ChevronDown, Code2, MapPin, Wrench } from 'lucide-react';
import { sortDiagnostics } from '../core/diagnostics';
import { humanizeDiagnostic } from '../core/humanize';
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
  const [openTech, setOpenTech] = useState<string[]>([]);

  const sorted = useMemo(() => sortDiagnostics(result.diagnostics), [result.diagnostics]);
  const visible = useMemo(
    () => (filter === 'all' ? sorted : sorted.filter((item) => item.severity === filter)),
    [sorted, filter],
  );

  const toggleTech = (id: string): void => {
    setOpenTech((prev) => (prev.includes(id) ? prev.filter((item) => item !== id) : [...prev, id]));
  };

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
          <div className="flex flex-wrap items-center gap-2">
            <SeverityChip severity="error" count={result.errorCount} />
            <SeverityChip severity="warning" count={result.warningCount} />
            <SeverityChip severity="pass" count={result.passCount} />
          </div>
        </div>
        <p className="mt-2 text-2xs text-muted">
          {result.passed
            ? '没有必须改的问题，可以直接交。'
            : `还有 ${result.errorCount} 处必须改，改完就能交。`}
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
            { value: 'error', label: '必须改', count: result.errorCount },
            { value: 'warning', label: '建议改', count: result.warningCount },
            { value: 'pass', label: '已通过', count: result.passCount },
          ]}
        />
      </div>

      <ul className="thin-scroll flex-1 divide-y divide-line overflow-y-auto">
        {visible.length === 0 && (
          <li className="px-4 py-8 text-center text-sm text-muted">这一类下面没有问题</li>
        )}
        {visible.map((diagnostic) => {
          const active = diagnostic.id === activeId;
          const number = numbers.get(diagnostic.id);
          const human = humanizeDiagnostic(diagnostic, pack);

          if (diagnostic.severity === 'pass') {
            return (
              <li key={diagnostic.id}>
                <button
                  type="button"
                  onClick={() => onSelect(diagnostic)}
                  className={`flex w-full items-center gap-2 px-4 py-2.5 text-left transition-colors duration-150 hover:bg-canvas ${
                    active ? 'bg-canvas' : ''
                  }`}
                >
                  <SeverityChip severity="pass" />
                  <span className="truncate text-xs font-medium text-ink">{human.headline}</span>
                  <span className="ml-auto shrink-0 text-2xs text-muted">{human.location}</span>
                </button>
              </li>
            );
          }

          const isError = diagnostic.severity === 'error';
          const expanded = openTech.includes(diagnostic.id);

          return (
            <li key={diagnostic.id}>
              <div
                className={`w-full border-l-2 px-4 py-3 transition-colors duration-150 ${
                  active
                    ? 'border-accent bg-accent/[0.04]'
                    : isError
                      ? 'border-error/60'
                      : 'border-warning/60'
                }`}
              >
                <button
                  type="button"
                  onClick={() => onSelect(diagnostic)}
                  aria-current={active}
                  className="w-full text-left"
                >
                  <div className="flex items-start gap-2">
                    <span
                      className={`tabular mt-0.5 inline-flex h-5 min-w-[20px] shrink-0 items-center justify-center rounded-full px-1 font-mono text-2xs font-medium text-white ${
                        isError ? 'bg-error' : 'bg-warning'
                      }`}
                    >
                      {number}
                    </span>
                    <span className="min-w-0">
                      <span className="block text-sm font-semibold text-ink">{human.headline}</span>
                      <span className="mt-1 inline-flex items-center gap-1 rounded-full bg-canvas px-2 py-0.5 text-2xs font-medium text-ink">
                        <MapPin className="h-3 w-3 text-accent" strokeWidth={1.75} aria-hidden />
                        {human.location}
                      </span>
                    </span>
                  </div>

                  <p className="mt-2 text-xs leading-relaxed text-muted">{human.explanation}</p>

                  <p className="mt-2 flex items-start gap-1.5 rounded-xl bg-canvas px-2.5 py-2 text-xs leading-relaxed text-ink">
                    <Wrench
                      className="mt-0.5 h-3.5 w-3.5 shrink-0 text-accent"
                      strokeWidth={1.75}
                      aria-hidden
                    />
                    <span>{human.howToFix}</span>
                  </p>
                </button>

                <div className="mt-2 flex flex-wrap items-center gap-2">
                  {diagnostic.autoFixable && (
                    <span className="inline-flex items-center gap-1 rounded-full border border-accent/30 bg-accent/[0.06] px-2 py-0.5 text-2xs font-medium text-accent">
                      <Wrench className="h-3 w-3" strokeWidth={1.75} aria-hidden />
                      点「一键修复」可自动改好
                    </span>
                  )}
                  <button
                    type="button"
                    onClick={() => toggleTech(diagnostic.id)}
                    aria-expanded={expanded}
                    className="ml-auto inline-flex items-center gap-1 rounded-full px-2 py-0.5 text-2xs text-muted transition-colors duration-150 hover:bg-canvas hover:text-ink"
                  >
                    <Code2 className="h-3 w-3" strokeWidth={1.75} aria-hidden />
                    技术详情
                    <ChevronDown
                      className={`h-3 w-3 transition-transform duration-150 ${
                        expanded ? 'rotate-180' : ''
                      }`}
                      strokeWidth={1.75}
                      aria-hidden
                    />
                  </button>
                </div>

                {expanded && (
                  <dl className="mt-2 grid grid-cols-[64px_1fr] gap-x-2 gap-y-1 rounded-xl border border-line bg-canvas px-2.5 py-2 text-2xs">
                    <dt className="text-muted">错误码</dt>
                    <dd className="break-all font-mono text-ink">{diagnostic.code}</dd>
                    <dt className="text-muted">原始坐标</dt>
                    <dd className="break-all font-mono text-ink">
                      {diagnostic.coordinate || '（文件级）'}
                    </dd>
                    <dt className="text-muted">原文值</dt>
                    <dd className="break-all font-mono text-ink">
                      {diagnostic.originalValue ? `“${diagnostic.originalValue}”` : '（空）'}
                    </dd>
                    <dt className="text-muted">规范要求</dt>
                    <dd className="break-words text-ink">{diagnostic.expected}</dd>
                    <dt className="text-muted">引擎原文</dt>
                    <dd className="break-words text-muted">{diagnostic.message}</dd>
                  </dl>
                )}
              </div>
            </li>
          );
        })}
      </ul>
    </div>
  );
}
