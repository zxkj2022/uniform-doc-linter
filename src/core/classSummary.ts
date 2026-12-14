import JSZip from 'jszip';
import { applyStudentIdOutliers, collectRejectIssues, describeIssue, extractNameFromFileName, type BatchItem } from './batch';
import { fixDocument, inspectBytesDeep } from './pipeline';
import type { RosterEntry } from './rosterDiff';
import { profileCells } from './studentProfile';
import type { RulePack, TemplateBaseline } from '../types';

export const SUMMARY_FILE = '全班审核与上报汇总表.csv';
const fields = ['name', 'studentId', 'gender', 'ethnic', 'political', 'birthYearMonth', 'enrollmentDate', 'idCard', 'phone', 'college', 'className'] as const;
const header = ['序号', '原文件名', '归档文件名', '姓名', '学号', '性别', '民族', '政治面貌', '出生年月', '入学时间', '身份证号', '联系电话', '所属学院', '班级', '代修前评分', '代修后评分', '自动代修项数', '核验状态', '剩余需处理项'];

export interface SummaryRow {
  item: BatchItem;
  originalName: string;
  beforeScore?: number;
  conflict?: boolean;
  failure?: string;
}

export function summaryRows(items: BatchItem[]): SummaryRow[] {
  return items.map(item => ({ item, originalName: item.fileName, beforeScore: item.result?.score }));
}

function csvCell(value: string | number): string {
  let text = String(value);
  // 只允许由纯数字构建的文本公式。所有外部文本先阻断公式，再做 RFC 4180 转义。
  if (/^(?:\d{11,}|0\d+)$/.test(text)) text = `="${text}"`;
  else if (/^[\s\u0000-\u001f]*[=+@-]/.test(text)) text = `'${text}`;
  return /[",\r\n]/.test(text) ? `"${text.replace(/"/g, '""')}"` : text;
}

function pending(item: BatchItem): string[] {
  if (item.error || !item.result) return [item.error || '无法解析，请重新提交 .docx'];
  return collectRejectIssues(item.result).map(describeIssue);
}

export function buildClassSummaryCsv(rows: readonly SummaryRow[]): string {
  const lines = rows.map(({ item, originalName, beforeScore, conflict, failure }, index) => {
    const { result, fixed } = item;
    const issues = pending(item);
    if (failure) issues.push(failure);
    const status = item.readOnly ? '只读 PDF' : item.formatIssue || item.error ? '需补交' : issues.length ? '需处理' : '通过';
    // 宽松识别可能将“经济学院”本身当作标签，使学院和班级指向同一格。
    // 冲突或未提取时只取唯一、精确标签旁的原文，不猜测其他位置。
    const exact = new Map(item.parsed ? profileCells(item.parsed).map(({ key, cell }) => [key, cell.text.trim()]) : []);
    const values = fields.map(key => {
      const field = result?.fields[key];
      const shared = field?.tc && fields.some(other => other !== key && result?.fields[other]?.tc === field.tc);
      return field && !shared ? field.value.trim() : exact.get(key) ?? '';
    });
    return [index + 1, originalName, fixed?.fileName ?? '', ...values,
      beforeScore ?? '', fixed ? result?.score ?? '' : '', fixed?.applied.length ?? 0,
      conflict ? `${status}（归档重名冲突）` : status, issues.join('；')].map(csvCell).join(',');
  });
  return '\uFEFF' + [header.join(','), ...lines].join('\r\n') + '\r\n';
}

export function buildPendingReminder(items: BatchItem[], missing: RosterEntry[]) {
  const people = new Map<string, { name: string; studentId: string; issues: Set<string> }>();
  const names = new Map<string, number>();
  function add(name: string, studentId: string, issues: string[]) {
    const key = studentId ? `id:${studentId}` : `name:${name}`;
    let person = people.get(key);
    if (!person) {
      person = { name, studentId, issues: new Set() };
      people.set(key, person);
      names.set(name, (names.get(name) ?? 0) + 1);
    }
    issues.forEach(issue => person.issues.add(issue));
  }
  for (const item of items) {
    const name = item.result?.fields.name?.value.trim() || extractNameFromFileName(item.fileName) || item.fileName;
    add(name, item.result?.fields.studentId?.value.trim() ?? '', pending(item));
  }
  for (const { name, studentId } of missing) {
    add(name || studentId, studentId, ['缺交，请补交材料']);
  }
  const lines = [...people.values()].filter(person => person.issues.size).map(({ name, studentId, issues }) => {
    const suffix = names.get(name)! > 1 && studentId ? `（学号尾号 ${studentId.slice(-4)}）` : '';
    return `@${name}${suffix}：${[...issues].join('；')}`;
  });
  return { count: lines.length, message: lines.length ? `【催改清单】请补填或补交材料\n${lines.join('\n')}` : '已全部通过，无需补填或补交。' };
}

/** 不改动批审输入。按规范名复检，归档用的消歧后缀不应产生新的命名错误。 */
export async function buildClassArchive(items: BatchItem[], pack: RulePack, baseline?: TemplateBaseline) {
  const zip = new JSZip();
  const rows = summaryRows(items);
  const used = new Map<string, SummaryRow>();
  for (const row of rows) {
    const { item } = row;
    if (!item.parsed || !item.result || item.readOnly || item.formatIssue || !/\.docx$/i.test(item.fileName)) continue;
    try {
      // fixDocument 会就地修改 DOM，使用独立副本以便失败重试及保留修前分数。
      const input = await inspectBytesDeep(item.bytes, item.fileName, pack, { baseline });
      const outcome = input.result.autoFixableCount > 0
        ? await fixDocument(input.parsed, input.result)
        : { bytes: item.bytes, fileName: item.fileName, applied: [] };
      const base = outcome.fileName.replace(/[\\/:*?"<>|\u0000-\u001f]/g, '_');
      const verified = await inspectBytesDeep(outcome.bytes, base, pack, { baseline });
      let name = base;
      let n = 1;
      while (used.has(name.toLowerCase())) {
        used.get(name.toLowerCase())!.conflict = true;
        row.conflict = true;
        name = base.replace(/\.docx$/i, `_重复${++n}.docx`);
      }
      used.set(name.toLowerCase(), row);
      zip.file(name, outcome.bytes);
      row.item = { ...item, ...verified, bytes: outcome.bytes, fileName: name, fixed: { ...outcome, fileName: name } };
    } catch {
      row.failure = '代修或复检失败，未归档，请人工核对原件';
    }
  }
  // 单份复检无法判断学号是否偏离全班主流位数，需按修后整批重新对账。
  const checked = applyStudentIdOutliers(rows.map(row => row.item), pack);
  rows.forEach((row, index) => { row.item = checked[index]; });
  const csv = buildClassSummaryCsv(rows);
  zip.file(SUMMARY_FILE, csv);
  const zipBytes = await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE', compressionOptions: { level: 6 } });
  return { zipBytes, csv, items: checked, count: used.size };
}
