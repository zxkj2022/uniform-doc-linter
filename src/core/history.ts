/**
 * history.ts — 纯内存文档版本历史栈（撤销 / 重做）.
 *
 * 文档、标记和本次改动随同一帧撤销，绝不写盘、绝不联网。
 * 每次自动修复、卡片补填、照片贴入、表格双击改字、盲审脱敏之前都会先记一帧，
 * 上限 20 步，超出后丢弃最旧的一帧。
 */

import type { AppliedFix, EditDiffEntry } from '../types';

export function diffsOf(applied: AppliedFix[], source: EditDiffEntry['source'] = '自动修复'): EditDiffEntry[] {
  return applied.map(({ title, coordinate, before, after }) => ({
    field: title, coordinate, before, after, source,
  }));
}

export interface DocumentSnapshot {
  fileName: string;
  bytes: Uint8Array;
  profileKeys?: string[];
  change?: { diffs: EditDiffEntry[]; scoreBefore?: number };
}

export const HISTORY_LIMIT = 20;

export class DocumentHistory {
  private past: DocumentSnapshot[] = [];
  private future: DocumentSnapshot[] = [];

  constructor(private readonly limit: number = HISTORY_LIMIT) {}

  get canUndo(): boolean {
    return this.past.length > 0;
  }

  get canRedo(): boolean {
    return this.future.length > 0;
  }

  get undoDepth(): number {
    return this.past.length;
  }

  get redoDepth(): number {
    return this.future.length;
  }

  /** 记录一次修改「之前」的状态；任何新操作都会清空重做栈。 */
  record(before: DocumentSnapshot): void {
    this.past.push({ ...before, bytes: before.bytes.slice() });
    if (this.past.length > this.limit) this.past.shift();
    this.future = [];
  }

  /** 撤销：返回要恢复到的快照；没有历史时返回 null。 */
  undo(current: DocumentSnapshot): DocumentSnapshot | null {
    const previous = this.past.pop();
    if (!previous) return null;
    this.future.push({ ...current, bytes: current.bytes.slice() });
    return previous;
  }

  /** 重做：返回要恢复到的快照；没有未来帧时返回 null。 */
  redo(current: DocumentSnapshot): DocumentSnapshot | null {
    const next = this.future.pop();
    if (!next) return null;
    this.past.push({ ...current, bytes: current.bytes.slice() });
    return next;
  }

  clear(): void {
    this.past = [];
    this.future = [];
  }
}
