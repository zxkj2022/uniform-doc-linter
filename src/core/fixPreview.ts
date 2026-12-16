/**
 * fixPreview.ts — 「悬停预演」与「行内 Diff」所需的单元格级修复映射.
 *
 * 只在渲染层计算「如果点了修复，这一格会变成什么」，绝不触碰任何 OOXML 数据。
 */
import { cellKey, changedText } from './diagnostics';
import type { Diagnostic, TextChange, ValidationResult } from '../types';

/** 一条可自动修复诊断的「改前 → 改后」文本对（用于行内 Diff）。 */
export interface InlineDiff {
  before: string;
  after: string;
}

/** 取出一条诊断的「改前 → 改后」，没有可读文本对时返回 null。 */
export function inlineDiffOf(diagnostic: Diagnostic): InlineDiff | null {
  const fix = diagnostic.fix;
  if (!fix) return null;
  if (fix.type === 'textRanges') {
    const { originalValue, expected } = diagnostic;
    if (originalValue.length < 60) return { before: originalValue, after: expected };
    const { start, before, after } = fix.changes[0];
    const left = Math.max(0, start - 8);
    return { before: originalValue.slice(left, start + before.length + 8), after: expected.slice(left, start + after.length + 8) };
  }
  if (fix.type === 'cellText' || fix.type === 'cellTextAt') {
    const before = diagnostic.originalValue.trim();
    const after = fix.newValue.trim();
    if (after === '' || before === after) return null;
    return { before, after };
  }
  if (fix.type === 'rename') {
    return { before: diagnostic.originalValue.trim(), after: fix.newFileName };
  }
  return null;
}

/**
 * 把一组诊断的「修复后文本」映射到 `cellKey(tableIndex,row,col)`。
 *
 * 悬停「修复」按钮时左侧对应单元格据此以淡色预览态显示修复后的文本，
 * 鼠标移开即恢复原文。
 */
export function buildCellFixPreview(
  result: ValidationResult,
  diagnostics: Diagnostic[],
): Map<string, string> {
  const map = new Map<string, string>();
  const ranges = new Map<string, TextChange[]>();
  for (const diagnostic of diagnostics) {
    const fix = diagnostic.fix;
    if (!fix) continue;

    if (fix.type === 'textRanges' && diagnostic.location) {
      const { tableIndex, row, col } = diagnostic.location;
      const key = cellKey(tableIndex, row, col);
      const changes = [...(ranges.get(key) ?? []), ...fix.changes];
      ranges.set(key, changes);
      map.set(key, changedText(diagnostic.originalValue, changes));
      continue;
    }
    if (fix.type === 'cellTextAt') {
      map.set(cellKey(fix.tableIndex, fix.row, fix.col), fix.newValue);
      continue;
    }
    if (fix.type !== 'cellText') continue;

    const field = result.fields[fix.fieldKey];
    if (!field) continue;
    map.set(cellKey(field.tableIndex, field.row, field.col), fix.newValue);
  }
  return map;
}

/** 全部可自动修复诊断（含 `cellText` / `cellTextAt`）对应的单元格 key 列表。 */
export function fixableCellKeys(result: ValidationResult): string[] {
  const keys = new Set<string>();
  for (const diagnostic of result.diagnostics) {
    if (!diagnostic.autoFixable || !diagnostic.fix) continue;
    const fix = diagnostic.fix;
    if (fix.type === 'textRanges' && diagnostic.location) {
      const { tableIndex, row, col } = diagnostic.location;
      keys.add(cellKey(tableIndex, row, col));
      continue;
    }
    if (fix.type === 'cellTextAt') {
      keys.add(cellKey(fix.tableIndex, fix.row, fix.col));
      continue;
    }
    if (fix.type !== 'cellText') continue;
    const field = result.fields[fix.fieldKey];
    if (field) keys.add(cellKey(field.tableIndex, field.row, field.col));
  }
  return [...keys];
}
