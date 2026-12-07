/**
 * batch.ts — class-monitor review mode: multi-file ingestion, statistics,
 * the paste-ready reject list, and batch fix + ZIP export.
 */
import JSZip from 'jszip';
import { fixDocument, inspectBytes } from './pipeline';
import type { AppliedFix, Diagnostic, ParsedDocx, RulePack, ValidationResult } from '../types';

export interface BatchItem {
  id: string;
  fileName: string;
  bytes: Uint8Array;
  parsed: ParsedDocx | null;
  result: ValidationResult | null;
  /** Present when the file could not be parsed at all. */
  error: string | null;
  fixed: { bytes: Uint8Array; fileName: string; applied: AppliedFix[] } | null;
}

export interface BatchStats {
  total: number;
  passed: number;
  rejected: number;
  complianceRate: number;
  topErrors: { code: string; title: string; count: number }[];
}

export interface RawFile {
  name: string;
  bytes: Uint8Array;
}

function createId(name: string, index: number): string {
  return `${index}-${name}`;
}

export async function inspectBatch(files: RawFile[], pack: RulePack): Promise<BatchItem[]> {
  const items: BatchItem[] = [];
  for (let i = 0; i < files.length; i += 1) {
    const file = files[i];
    const base: BatchItem = {
      id: createId(file.name, i),
      fileName: file.name,
      bytes: file.bytes,
      parsed: null,
      result: null,
      error: null,
      fixed: null,
    };
    try {
      const { parsed, result } = await inspectBytes(file.bytes, file.name, pack);
      items.push({ ...base, parsed, result });
    } catch (error) {
      items.push({ ...base, error: (error as Error).message });
    }
  }
  return items;
}

/** Extract every `.docx` entry from an uploaded archive. */
export async function expandZip(bytes: Uint8Array): Promise<RawFile[]> {
  const zip = await JSZip.loadAsync(bytes);
  const out: RawFile[] = [];
  const names = Object.keys(zip.files).sort((a, b) => a.localeCompare(b, 'zh-Hans-CN'));
  for (const name of names) {
    const entry = zip.files[name];
    if (entry.dir) continue;
    if (!name.toLowerCase().endsWith('.docx')) continue;
    if (name.includes('__MACOSX') || name.split('/').pop()?.startsWith('~$')) continue;
    out.push({ name: name.split('/').pop() ?? name, bytes: await entry.async('uint8array') });
  }
  return out;
}

export function computeStats(items: BatchItem[]): BatchStats {
  const inspected = items.filter((item) => item.result);
  const passed = inspected.filter((item) => item.result?.passed).length;
  const total = inspected.length;
  const counts = new Map<string, { code: string; title: string; count: number }>();

  for (const item of inspected) {
    for (const diagnostic of item.result?.diagnostics ?? []) {
      if (diagnostic.severity !== 'error') continue;
      const key = diagnostic.code;
      const existing = counts.get(key);
      if (existing) existing.count += 1;
      else counts.set(key, { code: key, title: diagnostic.title, count: 1 });
    }
  }

  return {
    total,
    passed,
    rejected: total - passed,
    complianceRate: total === 0 ? 0 : Math.round((passed / total) * 100),
    topErrors: [...counts.values()].sort((a, b) => b.count - a.count).slice(0, 3),
  };
}

/** One line of the reject list, phrased for a class chat. */
export function describeIssue(diagnostic: Diagnostic): string {
  const where = diagnostic.coordinate ? `${diagnostic.coordinate}，` : '';
  switch (diagnostic.code) {
    case 'FILE_NAME_INVALID':
      return diagnostic.autoFixable && diagnostic.fix?.type === 'rename'
        ? `文件命名不符合「${diagnostic.expected}」规范（当前为“${diagnostic.originalValue}”，应改为“${diagnostic.fix.newFileName}”）`
        : `文件命名不符合「${diagnostic.expected}」规范`;
    case 'ETHNIC_MISSING_SUFFIX':
      return `民族缺少“族”字（${where}当前为“${diagnostic.originalValue}”，应为“${diagnostic.expected}”）`;
    case 'BIRTH_FORMAT':
      return `出生年月格式不规范（${where}当前为“${diagnostic.originalValue}”，应为“${diagnostic.expected}”）`;
    case 'POLITICAL_ALIAS':
      return `政治面貌应使用标准全称（${where}当前为“${diagnostic.originalValue}”，应为“${diagnostic.expected}”）`;
    case 'CROSS_GENDER_MISMATCH':
      return `性别与身份证号矛盾（${where}当前为“${diagnostic.originalValue}”，身份证推算为“${diagnostic.expected}”）`;
    case 'CROSS_BIRTH_MISMATCH':
      return `出生年月与身份证号矛盾（${where}当前为“${diagnostic.originalValue}”，身份证推算为“${diagnostic.expected}”）`;
    case 'PHONE_INVALID':
      return `联系电话格式不正确（${where}当前为“${diagnostic.originalValue}”，应为${diagnostic.expected}）`;
    case 'FIELD_REQUIRED':
      return `「${diagnostic.title}」未填写（${diagnostic.coordinate}）`;
    case 'PAGE_BREAK_IN_TABLE':
      return `表格疑似跨页串页（${diagnostic.coordinate}）`;
    case 'MANUAL_BREAK_IN_TABLE':
      return `表格内存在手动分页符（${diagnostic.coordinate}）`;
    case 'FONT_NOT_ALLOWED':
      return `使用了白名单以外的字体“${diagnostic.originalValue}”`;
    default:
      return `${diagnostic.title}：${diagnostic.message}`;
  }
}

/** Plain-text reject list, ready to paste into a QQ / WeChat group. */
export function buildRejectMessage(items: BatchItem[]): string {
  const failed = items.filter((item) => item.result && !item.result.passed);
  if (failed.length === 0) return '本次提交的材料全部通过格式质检，无需退回修改。';

  const lines: string[] = [
    `【UniForm · 格度】退回修改清单（共 ${failed.length} 人）`,
    '请按下列问题修改后重新提交：',
    '',
  ];

  for (const item of failed) {
    const result = item.result!;
    const name = result.fields.name?.value.trim() || '未填姓名';
    const issues = result.diagnostics
      .filter((d) => d.severity === 'error')
      .map((d, index) => `${index + 1}. ${describeIssue(d)}`);
    lines.push(`@${name}：${issues.join('；')}`);
  }

  lines.push('', '—— 由 UniForm · 格度 本地离线引擎生成，文件未上传任何服务器');
  return lines.join('\n');
}

/** Fix every file that has auto-fixable findings and pack the results. */
export async function batchFixToZip(items: BatchItem[]): Promise<{
  zipBytes: Uint8Array;
  fixedItems: BatchItem[];
}> {
  const zip = new JSZip();
  const used = new Map<string, number>();
  const fixedItems: BatchItem[] = [];

  for (const item of items) {
    if (!item.parsed || !item.result) continue;
    if (item.result.autoFixableCount === 0) continue;

    const outcome = await fixDocument(item.parsed, item.result);
    let name = outcome.fileName;
    const seen = used.get(name);
    if (seen) {
      used.set(name, seen + 1);
      name = name.replace(/\.docx$/i, `(${seen + 1}).docx`);
    } else {
      used.set(name, 1);
    }

    zip.file(name, outcome.bytes);
    fixedItems.push({
      ...item,
      fixed: { bytes: outcome.bytes, fileName: name, applied: outcome.applied },
    });
  }

  const zipBytes = await zip.generateAsync({
    type: 'uint8array',
    compression: 'DEFLATE',
    compressionOptions: { level: 6 },
  });
  return { zipBytes, fixedItems };
}

export function downloadBlob(blob: Blob, fileName: string): void {
  const url = URL.createObjectURL(blob);
  const anchor = document.createElement('a');
  anchor.href = url;
  anchor.download = fileName;
  anchor.rel = 'noopener';
  document.body.appendChild(anchor);
  anchor.click();
  anchor.remove();
  window.setTimeout(() => URL.revokeObjectURL(url), 2000);
}
