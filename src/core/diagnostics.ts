/**
 * diagnostics.ts — ordering and numbering shared by the preview and the list,
 * so a cell's corner badge always matches the number in the panel.
 */
import type { Diagnostic, DiagnosticLayer, Severity, TextChange } from '../types';

/** Changes refer to the same original text, even when several rules hit one cell. */
export function changedText(text: string, changes: TextChange[]): string {
  for (const { start, before, after } of [...changes].sort((a, b) => b.start - a.start)) {
    text = text.slice(0, start) + after + text.slice(start + before.length);
  }
  return text;
}

export const LAYER_LABEL: Record<DiagnosticLayer, string> = {
  file: '文件层',
  layout: '排版层',
  field: '字段层',
  cross: '交叉核验',
};

/** 前台一律用学生看得懂的说法，不暴露 Error / Warning 这类技术词。 */
export const SEVERITY_LABEL: Record<Severity, string> = {
  error: '必须改',
  warning: '建议改',
  pass: '已通过',
};

export const categories = ['格式排版', '逻辑算术', '隐形暗雷'] as const;
export type IssueCategory = typeof categories[number];

export function categoryOf(issue: Diagnostic): IssueCategory {
  if ((issue.evidence?.type === 'layer' && issue.evidence.layer !== 'table') || /^(PASTE_|BLIND_|AUTHOR_METADATA_|TRACK_CHANGES_|COMMENTS_|PLACEHOLDER_|RED_TEMPLATE_)/.test(issue.code)) return '隐形暗雷';
  if (issue.layer === 'cross' || issue.evidence?.type === 'timeline' || (issue.layer !== 'layout' && issue.evidence?.type === 'formula') || /^(POLITICAL_INVALID|BUDGET_|THESIS_DATE_|INTERNSHIP_RANGE_)/.test(issue.code)) return '逻辑算术';
  return '格式排版';
}

const SEVERITY_RANK: Record<Severity, number> = { error: 0, warning: 1, pass: 2 };
const LAYER_RANK: Record<DiagnosticLayer, number> = { file: 0, layout: 1, field: 2, cross: 3 };

function parseCoordinate(coordinate: string): { table: number; row: number; col: number } {
  const match = coordinate.match(/Table\s*(\d+)\s*·\s*R(\d+)C(\d+)/);
  if (!match) return { table: 99, row: 99, col: 99 };
  return {
    table: Number.parseInt(match[1], 10),
    row: Number.parseInt(match[2], 10),
    col: Number.parseInt(match[3], 10),
  };
}

export function sortDiagnostics(list: Diagnostic[]): Diagnostic[] {
  return [...list].sort((a, b) => {
    if (SEVERITY_RANK[a.severity] !== SEVERITY_RANK[b.severity]) {
      return SEVERITY_RANK[a.severity] - SEVERITY_RANK[b.severity];
    }
    if (LAYER_RANK[a.layer] !== LAYER_RANK[b.layer]) {
      return LAYER_RANK[a.layer] - LAYER_RANK[b.layer];
    }
    const pa = parseCoordinate(a.coordinate);
    const pb = parseCoordinate(b.coordinate);
    if (pa.table !== pb.table) return pa.table - pb.table;
    if (pa.row !== pb.row) return pa.row - pb.row;
    if (pa.col !== pb.col) return pa.col - pb.col;
    return a.code.localeCompare(b.code);
  });
}

/** Stable 1-based numbers for every non-pass finding. */
export function numberIssues(list: Diagnostic[]): Map<string, number> {
  const map = new Map<string, number>();
  let counter = 0;
  for (const diagnostic of sortDiagnostics(list)) {
    if (diagnostic.severity === 'pass') continue;
    counter += 1;
    map.set(diagnostic.id, counter);
  }
  return map;
}

export function cellKey(tableIndex: number, row: number, col: number): string {
  return `${tableIndex}:${row}:${col}`;
}
