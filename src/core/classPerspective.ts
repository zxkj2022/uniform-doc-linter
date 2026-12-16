import type { BatchItem } from './batch';
import type { PlagiarismPair } from './crossFileAudit';

const fields = {
  college: '学院全称', major: '专业名称', className: '班级名称',
  majorSize: '专业总人数', classSize: '班级总人数', totalStudents: '专业/班级总人数',
  requiredCourses: '必修课总门数',
} as const;
type CaliberKey = keyof typeof fields;
type Student = Pick<BatchItem, 'id' | 'fileName'> & { name: string };

export interface CaliberOutlierGroup {
  key: CaliberKey;
  fieldName: string;
  majorityValue: string;
  majorityCount: number;
  sampleCount: number;
  outliers: { value: string; students: Student[] }[];
}

export interface StudentIdOutlierGroup {
  kind: 'length' | 'prefix';
  majorityLength?: number;
  majorityCount: number;
  sampleCount: number;
  students: Student[];
}

export interface TableStructureOutlierGroup {
  title: string;
  majoritySignature: string;
  majorityCount: number;
  sampleCount: number;
  outliers: { signature: string; students: Student[] }[];
}

const labels: Record<CaliberKey, RegExp> = {
  college: /^(?:所属|所在|就读)?(?:学院|院系|院\(系\)|系部)(?:名称|全称)?$/,
  major: /^(?:所学|所属|就读|学科)?专业(?:名称|全称)?$/,
  className: /^(?:所在|行政|专业)?班级(?:名称|全称)?$|^行政班$/,
  majorSize: /^本?专业总?人数$/,
  classSize: /^本?班(?:级)?总?人数$/,
  totalStudents: /^(?:专业[/或]班级)?总人数$/,
  requiredCourses: /^必修课(?:程)?(?:总门数|门数|总数|共)?$/,
};
const keys = Object.keys(labels) as CaliberKey[];
const compact = (text: string) => text.normalize('NFKC').replace(/[\s\u200b\ufeff]/g, '');
const proseLabel = /^(?:申请理由|申请事由|资助申请理由|个人总结|自我鉴定|个人鉴定|自我评价|主要事迹\/个人总结)(?:[（(][^）)]*[）)])?$/;

/** 精确标签优先。不能把「所属学院」之后隔了两格的班级当成学院。 */
export function classFields(item: BatchItem) {
  const values: Partial<Record<CaliberKey, string>> = {};
  const texts = new Map<string, string>();
  const extracted = item.result!.fields;
  function add(key: CaliberKey, raw: string) {
    const value = compact(raw);
    if (key === 'college' || key === 'major' || key === 'className') {
      if (value.length > 50 || !/[\u4e00-\u9fffa-z0-9]/i.test(value) || /示例|请填|填写|样例|^无$/.test(value)) return;
      if (keys.some(k => labels[k].test(value))) return;
      values[key] = value;
    } else {
      const n = value.match(/^(\d{1,5})[人门]?$/)?.[1];
      if (n && Number(n)) values[key] = String(Number(n));
    }
  }
  for (const key of keys) {
    const field = extracted[key];
    if (field && !(key === 'college' && field.coordinate && field.coordinate === extracted.className?.coordinate)) add(key, field.value);
  }
  for (const table of item.parsed?.tables ?? []) {
    for (const row of table.rows) {
      row.forEach(({ text }, i) => {
        const [, heading, inline] = text.match(/^([^:：\n]{1,40})(?:[:：\n]\s*([\s\S]*))?$/) ?? [];
        if (!heading) return;
        const label = compact(heading).replace(/\([人门]\)$/, '');
        const value = (inline || row[i + 1]?.text || '').trim();
        if (proseLabel.test(label) && value) texts.set(value, label);
        const key = keys.find(k => labels[k].test(label));
        if (key) add(key, value);
        else if (/^(?:专业|班级)?(?:学习|综合)?成绩排名(?:\/总人数|\(名次\/总人数\))?$/.test(label)) {
          const total = compact(value).match(/^第?\d+名?\/(\d+)人?$/)?.[1];
          if (total) add(label.startsWith('专业') ? 'majorSize' : label.startsWith('班级') ? 'classSize' : 'totalStudents', total);
        }
      });
    }
  }
  for (const field of Object.values(extracted)) {
    if (proseLabel.test(field.label) || /^(?:reason|summary|selfEvaluation|aidReason|applyReason|deeds|autobiography|researchContent|abstract)$/.test(field.key)) {
      const value = field.value.trim();
      if (value && !texts.has(value)) texts.set(value, field.label);
    }
  }
  return { values, longTexts: Array.from(texts, ([text, label]) => ({ label, text })) };
}

/** 各字段独立计算分母，缺填、无效文件和缺交均不投票。 */
export function detectCaliberOutliers(members: (Student & { values: Partial<Record<CaliberKey, string>> })[]): CaliberOutlierGroup[] {
  const result: CaliberOutlierGroup[] = [];
  for (const key of keys) {
    const votes = new Map<string, Student[]>();
    let sampleCount = 0;
    for (const { id, name, fileName, values } of members) {
      const value = values[key];
      if (!value) continue;
      const group = votes.get(value) ?? [];
      group.push({ id, name, fileName });
      votes.set(value, group);
      sampleCount++;
    }
    if (sampleCount < 3 || votes.size < 2) continue;
    const rankedVotes = [...votes].sort((a, b) => b[1].length - a[1].length);
    if (rankedVotes[1]?.[1].length === rankedVotes[0]?.[1].length) continue;
    const majority = rankedVotes.find(([, group]) => group.length * 5 >= sampleCount * 3);
    if (!majority) continue;
    const [majorityValue, students] = majority;
    votes.delete(majorityValue);
    result.push({ key, fieldName: fields[key], majorityValue, majorityCount: students.length, sampleCount,
      outliers: Array.from(votes, ([value, students]) => ({ value, students })),
    });
  }
  return result;
}

export function detectStudentIdOutliers(members: (Student & { studentId: string })[]): StudentIdOutlierGroup[] {
  const voters = members
    .map(member => ({ ...member, studentId: compact(member.studentId) }))
    .filter(member => /^\d{8,16}$/.test(member.studentId));
  if (voters.length < 3) return [];

  const lengths = new Map<number, typeof voters>();
  for (const member of voters) {
    const group = lengths.get(member.studentId.length) ?? [];
    group.push(member);
    lengths.set(member.studentId.length, group);
  }
  const sortedLengths = [...lengths].sort((a, b) => b[1].length - a[1].length);
  if (sortedLengths[1]?.[1].length === sortedLengths[0][1].length) return [];
  const [majorityLength, majorityLengthMembers] = sortedLengths[0];
  if (majorityLengthMembers.length / voters.length < 0.6) return [];

  const outliers: StudentIdOutlierGroup[] = [];
  const lengthStudents = voters.filter(member => member.studentId.length !== majorityLength);
  if (lengthStudents.length) {
    outliers.push({ kind: 'length', majorityLength, majorityCount: majorityLengthMembers.length,
      sampleCount: voters.length, students: lengthStudents.map(({ id, name, fileName }) => ({ id, name, fileName })) });
  }

  const sameLength = majorityLengthMembers.filter(member => member.studentId.length > 6);
  const prefixes = new Map<string, typeof voters>();
  for (const member of sameLength) {
    const prefix = member.studentId.slice(0, 4);
    const group = prefixes.get(prefix) ?? [];
    group.push(member);
    prefixes.set(prefix, group);
  }
  const sortedPrefixes = [...prefixes].sort((a, b) => b[1].length - a[1].length);
  const [majorityPrefix, majorityPrefixMembers] = sortedPrefixes[0] ?? ['', []];
  if (sortedPrefixes[1]?.[1].length !== majorityPrefixMembers.length
    && sameLength.length >= 5 && majorityPrefixMembers.length >= 4
    && majorityPrefixMembers.length / sameLength.length >= 0.8 && prefixes.size > 1) {
    const prefixStudents = sameLength.filter(member => member.studentId.slice(0, 4) !== majorityPrefix);
    outliers.push({ kind: 'prefix', majorityLength, majorityCount: majorityPrefixMembers.length,
      sampleCount: sameLength.length, students: prefixStudents.map(({ id, name, fileName }) => ({ id, name, fileName })) });
  }
  return outliers;
}

const formTitlePattern = /\d{4}-\d{4}学年.{1,80}?申请表/;

export function extractFormTitle(item: BatchItem): string {
  const doc = item.parsed;
  if (!doc) return '';
  const texts = [
    ...doc.paragraphs,
    ...doc.tables.flatMap(table => table.rows.flatMap(row => row.map(cell => cell.text))),
  ];
  for (const text of texts) {
    const normalized = text.normalize('NFKC').replace(/[\s\u200b\ufeff]/g, '')
      .replace(/[—–~～至]/g, '-');
    const title = normalized.match(formTitlePattern)?.[0];
    if (title) return title;
  }
  return '';
}

export function detectTableStructureOutliers(members: (Student & { title: string; signature: string })[]): TableStructureOutlierGroup[] {
  const titles = new Map<string, typeof members>();
  for (const member of members) {
    if (!member.title || !member.signature) continue;
    const group = titles.get(member.title) ?? [];
    group.push(member);
    titles.set(member.title, group);
  }

  const result: TableStructureOutlierGroup[] = [];
  for (const [title, titledMembers] of titles) {
    if (titledMembers.length < 3) continue;
    const votes = new Map<string, Student[]>();
    for (const { id, name, fileName, signature } of titledMembers) {
      const group = votes.get(signature) ?? [];
      group.push({ id, name, fileName });
      votes.set(signature, group);
    }
    if (votes.size < 2) continue;
    const sortedVotes = [...votes].sort((a, b) => b[1].length - a[1].length);
    const majority = sortedVotes[0];
    if (sortedVotes[1]?.[1].length === majority[1].length
      || majority[1].length / titledMembers.length < 0.6) continue;
    votes.delete(majority[0]);
    result.push({ title, majoritySignature: majority[0], majorityCount: majority[1].length,
      sampleCount: titledMembers.length,
      outliers: Array.from(votes, ([signature, students]) => ({ signature, students })) });
  }
  return result;
}

export function reviewReminder(
  groups: CaliberOutlierGroup[], pairs: PlagiarismPair[],
  studentIds: StudentIdOutlierGroup[] = [], structures: TableStructureOutlierGroup[] = [],
) {
  const lines: string[] = [];
  if (groups.length) {
    lines.push('【口径校准 · 请核对】');
    for (const group of groups) {
      for (const { value, students } of group.outliers) {
        const names = students.map(s => `@${s.name || '未识别姓名'}`).join(' ');
        lines.push(`${names} 的${group.fieldName}为「${value}」，班级多数填写「${group.majorityValue}」，请对照学院通知确认。`);
      }
    }
  }
  if (studentIds.length) {
    lines.push('【学号格式 · 请核对】');
    for (const group of studentIds) {
      lines.push(`${group.students.length} 份材料的学号${group.kind === 'length' ? `位数与班级主流（${group.majorityLength} 位）不一致` : '前缀与同批主流不一致'}，请各自对照花名册核对。`);
    }
  }
  if (structures.length) {
    lines.push('【表格结构 · 请核对】');
    for (const group of structures) {
      for (const { students } of group.outliers) {
        lines.push(`${students.length} 份材料的「${group.title}」表格结构与同标题多数不同，请核对是否误删/误增行列。`);
      }
    }
  }
  if (pairs.length) {
    lines.push('【长文雷同 · 请核对】');
    for (const { a, b } of pairs) lines.push(`@${a.name || '未识别姓名'} 与 @${b.name || '未识别姓名'} 的长文有较多相同表述，请核对个人经历，统一模板内容可忽略。`);
  }
  return lines.join('\n');
}
