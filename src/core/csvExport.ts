/**
 * csvExport.ts — 学工部「一键导出审核台账」.
 *
 * 纯前端生成 CSV：带 UTF-8 BOM 头，保证微软 Excel / WPS 双击打开中文不乱码；
 * 单元格按 RFC 4180 转义（逗号、引号、换行都会被正确包裹）。
 */
import { collectRejectIssues, describeIssue, downloadBlob, extractNameFromFileName } from './batch';
import type { BatchItem } from './batch';
import type { RulePack } from '../types';

/** 台账表头——辅导员归档上报直接可用。 */
export const AUDIT_CSV_HEADERS: readonly string[] = [
  '文件名',
  '姓名',
  '学号',
  '班级',
  '合规评分',
  '审核结论',
  '需修改项数',
  '核心问题摘要',
];

/** UTF-8 BOM：没有它，Excel 会把中文按 GBK 解读成乱码。 */
export const UTF8_BOM = '\uFEFF';

/** 摘要里最多列出的问题条数，超出部分折叠成「等 N 项」。 */
const MAX_SUMMARY_ISSUES = 3;

/**
 * 转义一个 CSV 单元格.
 *
 * 含逗号、双引号、换行或首尾空格的取值整体加引号，内部双引号翻倍。
 */
export function escapeCsvCell(value: string): string {
  const text = String(value ?? '');
  const needsQuotes = /[",\r\n]/.test(text) || text !== text.trim();
  if (!needsQuotes) return text;
  return `"${text.replace(/"/g, '""')}"`;
}

function fieldValue(item: BatchItem, key: string): string {
  return item.result?.fields[key]?.value.trim() ?? '';
}

function studentName(item: BatchItem): string {
  return fieldValue(item, 'name') || extractNameFromFileName(item.fileName);
}

/** 一行台账记录。 */
export function buildAuditRow(item: BatchItem): string[] {
  const result = item.result;
  if (!result) {
    return [
      item.fileName,
      studentName(item),
      '',
      '',
      '0',
      '无法解析',
      '1',
      item.error ?? '文件无法解析',
    ];
  }

  const issues = collectRejectIssues(result);
  const verdict = issues.length === 0 ? '通过' : '需退回修改';
  const headline = issues
    .slice(0, MAX_SUMMARY_ISSUES)
    .map((diagnostic) => describeIssue(diagnostic))
    .join('；');
  const summary =
    issues.length > MAX_SUMMARY_ISSUES
      ? `${headline}；等 ${issues.length} 项`
      : headline || '无';

  return [
    item.fileName,
    studentName(item),
    fieldValue(item, 'studentId'),
    fieldValue(item, 'className'),
    String(result.score),
    verdict,
    String(issues.length),
    summary,
  ];
}

/** 生成完整 CSV 文本（含 BOM、表头与 CRLF 换行）。 */
export function buildAuditCsv(items: BatchItem[]): string {
  const lines = [
    AUDIT_CSV_HEADERS.map(escapeCsvCell).join(','),
    ...items.map((item) => buildAuditRow(item).map(escapeCsvCell).join(',')),
  ];
  return `${UTF8_BOM}${lines.join('\r\n')}\r\n`;
}

/** 台账文件名：`UniForm-审核台账-<规则包ID>-<YYYYMMDD>.csv`。 */
export function auditCsvFileName(pack: RulePack, now: Date = new Date()): string {
  const stamp = now.toISOString().slice(0, 10).replace(/-/g, '');
  return `UniForm-审核台账-${pack.id}-${stamp}.csv`;
}

/** 触发浏览器下载。 */
export function downloadAuditCsv(items: BatchItem[], pack: RulePack): string {
  const csv = buildAuditCsv(items);
  const fileName = auditCsvFileName(pack);
  downloadBlob(new Blob([csv], { type: 'text/csv;charset=utf-8' }), fileName);
  return fileName;
}
