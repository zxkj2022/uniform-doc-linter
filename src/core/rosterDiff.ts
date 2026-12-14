/**
 * rosterDiff.ts — 班委「粘贴全班花名册一键查缺交 / 重交」.
 *
 * 纯前端集合对账：把任意常见格式的班级名单文本解析成 `{ 学号, 姓名 }`，
 * 再与已载入的批量文档结果做集合比对，输出 4 组统计与一键可复制的催交文案。
 *
 * 匹配优先级：学号精确匹配 → 学号缺失时按姓名匹配。全程不联网、不落盘。
 */
import { collectRejectIssues, extractNameFromFileName } from './batch';
import type { BatchItem } from './batch';

/* ------------------------------------------------------------------ */
/* 粘贴文本解析                                                        */
/* ------------------------------------------------------------------ */

export interface RosterEntry {
  /** 学号；名单里只有姓名时为空串。 */
  studentId: string;
  name: string;
  /** 原始行，便于班委核对。 */
  raw: string;
}

/** 表头 / 汇总行里出现的一眼不是学生的词。 */
const HEADER_WORDS = new Set([
  '序号', '学号', '姓名', '班级', '专业', '学院', '名单', '备注', '性别', '民族',
  '合计', '总计', '人数', '制表', '审核',
]);

/** 序号前缀：`1.` `01、` `3)` `（4）` 等。 */
const INDEX_PREFIX = /^\s*[（(]?\d{1,3}[.、)）]\s*/;
const STUDENT_ID_TOKEN = /^\d{6,20}$/;
const NAME_TOKEN = /^[\u4e00-\u9fa5·•]{2,12}$/;

function isHeaderLine(line: string): boolean {
  const compact = line.replace(/\s/g, '');
  if (compact === '') return true;
  if (/学号/.test(compact) && /姓名/.test(compact)) return true;
  if (/^(序号|姓名|学号|班级|名单)$/.test(compact)) return true;
  return false;
}

function parseLine(line: string): RosterEntry | null {
  if (isHeaderLine(line)) return null;
  const stripped = line.replace(INDEX_PREFIX, '').trim();
  if (stripped === '') return null;

  const tokens = stripped
    .split(/[\t,，;；|]+|\s+/)
    .map((token) => token.trim())
    .filter((token) => token !== '');
  if (tokens.length === 0) return null;

  let studentId = '';
  let name = '';
  for (const token of tokens) {
    if (!studentId && STUDENT_ID_TOKEN.test(token)) {
      studentId = token;
      continue;
    }
    if (!name && NAME_TOKEN.test(token) && !HEADER_WORDS.has(token)) {
      name = token;
    }
  }

  if (!studentId && !name) return null;
  return { studentId, name, raw: line.trim() };
}

/**
 * 解析粘贴的班级名单。
 *
 * 每行支持 `学号 姓名`、`学号\t姓名`、`姓名 学号`、`学号,姓名` 以及纯 `姓名`；
 * 表头行、序号前缀与空行会被自动跳过。
 */
export function parseRosterText(text: string): RosterEntry[] {
  const out: RosterEntry[] = [];
  const seen = new Set<string>();

  for (const line of text.split(/\r?\n/)) {
    const entry = parseLine(line);
    if (!entry) continue;
    const key = entry.studentId ? `id:${entry.studentId}` : `name:${entry.name}`;
    if (seen.has(key)) continue;
    seen.add(key);
    out.push(entry);
  }
  return out;
}

/* ------------------------------------------------------------------ */
/* 与批量结果对账                                                      */
/* ------------------------------------------------------------------ */

export interface SubmissionRef {
  id?: string;
  fileName: string;
  studentId: string;
  name: string;
  passed: boolean;
  /** 需要退回修改的问题条数。 */
  issueCount: number;
}

export interface DuplicateGroup {
  /** 学号（缺失时为空串）与姓名，用于班委定位。 */
  studentId: string;
  name: string;
  fileNames: string[];
  ids: string[];
}

export interface RosterDiff {
  /** 名单总人数（去重后）。 */
  rosterSize: number;
  /** 已交且通过。 */
  submittedPassed: { entry: RosterEntry; submission: SubmissionRef }[];
  /** 已交需修改。 */
  submittedNeedsFix: { entry: RosterEntry; submission: SubmissionRef }[];
  /** 未提交（缺交名单）。 */
  missing: RosterEntry[];
  /** 疑似重复提交。 */
  duplicates: DuplicateGroup[];
  /** 名单里没有、却交上来的文件。 */
  unexpected: SubmissionRef[];
}

function submissionOf(item: BatchItem): SubmissionRef {
  const result = item.result;
  const studentId = result?.fields.studentId?.value.trim() ?? '';
  const name =
    result?.fields.name?.value.trim() || extractNameFromFileName(item.fileName) || '';
  const issues = result ? collectRejectIssues(result) : [];
  return {
    id: item.id,
    fileName: item.fileName,
    studentId,
    name,
    passed: !!result && issues.length === 0,
    issueCount: issues.length,
  };
}

function matches(entry: RosterEntry, submission: SubmissionRef): boolean {
  if (entry.studentId && submission.studentId) return entry.studentId === submission.studentId;
  if (entry.name && submission.name) return entry.name === submission.name;
  return false;
}

/** 同一学号（或同一姓名）对应 ≥ 2 份文件即视为疑似重复提交。 */
export function findDuplicates(submissions: SubmissionRef[]): DuplicateGroup[] {
  // 同时索引学号、姓名。补交件可能只填了其中一项，后来的完整版本可以连接两个分组。
  const aliases = new Map<string, number>();
  const parent = submissions.map((_, i) => i);
  function root(i: number): number {
    while (parent[i] !== i) i = parent[i] = parent[parent[i]];
    return i;
  }
  submissions.forEach(({ studentId, name, fileName }, i) => {
    // 填写参考中常有具体示例姓名和掩码学号，二者都不能作为提交人凭据。
    if (/示例|样表|填写参考|填写范例|填写规范/.test(fileName) && /[X×*]{3,}/i.test(studentId)) return;
    for (const [kind, raw] of [['id', studentId], ['name', name]]) {
      const value = raw.normalize('NFKC').replace(/\s/g, '').toUpperCase();
      if (!value || HEADER_WORDS.has(value) || /^(?:无|未填|待填|[-—_×*X]+)$/.test(value)) continue;
      if (/请填|填写|不得|示例|[X×*]{3,}/.test(value)) continue;
      const key = `${kind}:${value}`;
      const match = aliases.get(key);
      if (match === undefined) aliases.set(key, i);
      else parent[root(i)] = root(match);
    }
  });
  const groups = new Map<number, DuplicateGroup>();
  submissions.forEach(({ id, studentId, name, fileName }, i) => {
    const key = root(i);
    const group = groups.get(key) ?? { studentId, name, fileNames: [], ids: [] };
    group.studentId ||= studentId;
    group.name ||= name;
    group.fileNames.push(fileName);
    group.ids.push(id ?? fileName);
    groups.set(key, group);
  });
  return [...groups.values()].filter(group => group.fileNames.length > 1);
}

/** 名单与批量结果对账，输出 4 组统计。 */
export function buildRosterDiff(items: BatchItem[], roster: RosterEntry[]): RosterDiff {
  const submissions = items.map(submissionOf);
  const used = new Set<SubmissionRef>();

  const submittedPassed: RosterDiff['submittedPassed'] = [];
  const submittedNeedsFix: RosterDiff['submittedNeedsFix'] = [];
  const missing: RosterEntry[] = [];

  for (const entry of roster) {
    const hit = submissions.find(
      (submission) => !used.has(submission) && matches(entry, submission),
    );
    if (!hit) {
      missing.push(entry);
      continue;
    }
    used.add(hit);
    if (hit.passed) submittedPassed.push({ entry, submission: hit });
    else submittedNeedsFix.push({ entry, submission: hit });
  }

  return {
    rosterSize: roster.length,
    submittedPassed,
    submittedNeedsFix,
    missing,
    duplicates: findDuplicates(submissions),
    unexpected: submissions.filter((submission) => !used.has(submission)),
  };
}

/* ------------------------------------------------------------------ */
/* 班级群催交文案                                                      */
/* ------------------------------------------------------------------ */

export interface ReminderOptions {
  /** 表名，如 `家庭经济困难认定表`。 */
  formName: string;
  /** 截止说明，如 `本周五 18:00 前`；留空则用通用说法。 */
  deadline?: string;
}

/** 生成一键可复制的「班级群缺交催交文案」。 */
export function buildMissingReminder(
  missing: RosterEntry[],
  options: ReminderOptions,
): string {
  if (missing.length === 0) {
    return `【未交提醒】《${options.formName}》全班已全部提交，无需催交。`;
  }
  const deadline = options.deadline?.trim() || '截止前';
  const mentions = missing.map((entry) => `@${entry.name || entry.studentId}`).join(' ');
  return `【未交提醒】以下 ${missing.length} 位同学尚未提交《${options.formName}》，请于${deadline}提交：${mentions}`;
}

/** 内置演示名单：7 位已交 + 2 位未交（苏念安、江屿白）。 */
export const DEMO_ROSTER_TEXT = [
  '序号\t学号\t姓名',
  '1\t2024010101\t林清扬',
  '2\t2024010102\t陆知行',
  '3\t2024010103\t周予安',
  '4\t2024010104\t陈知夏',
  '5\t2024010105\t沈砚舟',
  '6\t2024010106\t许听澜',
  '7\t2024010107\t顾星野',
  '8\t2024010108\t苏念安',
  '9\t2024010109\t江屿白',
].join('\n');
