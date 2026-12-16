import type { TableModel } from '../types';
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
  majorityLength: number;
  majorityCount: number;
  sampleCount: number;
  students: Student[];
}

interface StructureDeviation {
  signature: string;
  clues: string[];
  students: Student[];
}

export interface TableStructureOutlierGroup {
  title: string;
  majoritySignature: string;
  majorityCount: number;
  sampleCount: number;
  outliers: StructureDeviation[];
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
      group.push({ id, name: name ?? '', fileName });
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

/** 至少三份有效材料，达到 60% 的值必然唯一。前缀采用更保守的门槛。 */
function majorityOf<T>(values: T[], minimum = 3, share = 0.6) {
  if (values.length < minimum) return;
  const counts = new Map<T, number>();
  for (const value of values) counts.set(value, (counts.get(value) ?? 0) + 1);
  return [...counts].find(([, count]) => count / values.length >= share);
}

/** 单份诊断和班级透视共用同一轮投票规则，不使用文件名猜测的学号。 */
export function studentIdLengthVote<T>(members: T[], readId: (member: T) => string) {
  const voters = members.map(member => ({ member, digits: compact(readId(member)) }))
    .filter(({ digits }) => /^\d{8,16}$/.test(digits));
  const majority = majorityOf(voters.map(({ digits }) => digits.length));
  if (!majority) return;
  const [majorityLength, majorityCount] = majority;
  return { majorityLength, majorityCount, sampleCount: voters.length,
    sameLength: voters.filter(({ digits }) => digits.length === majorityLength),
    outliers: voters.filter(({ digits }) => digits.length !== majorityLength) };
}

export function detectStudentIdOutliers(members: (Student & { studentId: string })[]): StudentIdOutlierGroup[] {
  const vote = studentIdLengthVote(members, member => member.studentId);
  if (!vote) return [];
  const { majorityLength, majorityCount, sampleCount, sameLength, outliers } = vote;
  const student = ({ member: { id, name = '', fileName } }: typeof outliers[number]) => ({ id, name, fileName });
  const result: StudentIdOutlierGroup[] = [];
  if (outliers.length) {
    result.push({ kind: 'length', majorityLength, majorityCount, sampleCount, students: outliers.map(student) });
  }
  const prefix = majorityOf(sameLength.map(({ digits }) => digits.slice(0, 4)), 5, 0.8);
  if (prefix && prefix[1] < sameLength.length) {
    result.push({ kind: 'prefix', majorityLength, majorityCount: prefix[1], sampleCount: sameLength.length,
      students: sameLength.filter(({ digits }) => !digits.startsWith(prefix[0])).map(student) });
  }
  return result;
}

const formTitlePattern = /\d{4}-\d{4}学年[^:：@\d]{1,80}?申请表/;

export function extractFormTitle(item: BatchItem): string {
  const doc = item.parsed;
  if (!doc) return '';
  const texts = [
    ...doc.paragraphs,
    ...doc.tables.flatMap(table => table.rows.flatMap(row => row.map(cell => cell.text))),
  ];
  for (const text of texts) {
    const title = compact(text).replace(/[—–~至]/g, '-').match(formTitlePattern)?.[0];
    if (title && !/姓名|学号|身份证|电话/.test(title)) return title;
  }
  return '';
}

/** 只输出行号与固定标签，不拼接可能含姓名、院系或学号的单元格原文。 */
export function tableStructureClues(tables: TableModel[]): string[] {
  const clues: string[] = [];
  tables.forEach((table, index) => {
    table.rows.forEach((row, r) => {
      const cells = row.map(cell => cell.continuation ? null : compact(cell.text));
      const where = `${tables.length > 1 ? `表${index + 1} ` : ''}第${r + 1}行`;
      if (cells.some((text, i) => text === '年' && cells[i + 1] === '级' && cells[i + 2] === '')) {
        clues.push(`${where}「年级」拆格（年｜级｜空白）`);
      }
      if (cells.some(text => text?.includes('学院学院(系)'))) {
        clues.push(`${where}「学院学院（系）」粘连`);
      }
    });
  });
  return clues;
}

export function formatTableSignature(signature: string) {
  return signature.replaceAll('x', '×').replaceAll('|', '、');
}

export function describeStructure({ signature, clues }: StructureDeviation) {
  const size = formatTableSignature(signature);
  return clues.length ? `${size} · ${clues.join('；')}，疑似 PDF 转 Word 跑版` : size;
}

export function detectTableStructureOutliers(members: (Student & { title: string; signature: string; clues?: string[] })[]): TableStructureOutlierGroup[] {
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
    const majority = majorityOf(titledMembers.map(member => member.signature));
    if (!majority || majority[1] === titledMembers.length) continue;
    const [majoritySignature, majorityCount] = majority;
    // 只按行列数投票；同尺寸但证据不同的偏离文件不能共用跑版提示。
    const deviations = new Map<string, StructureDeviation>();
    for (const { id, name, fileName, signature, clues = [] } of titledMembers) {
      if (signature === majoritySignature) continue;
      const key = [signature, ...clues].join('|');
      const group = deviations.get(key) ?? { signature, clues, students: [] };
      group.students.push({ id, name: name ?? '', fileName });
      deviations.set(key, group);
    }
    result.push({ title, majoritySignature, majorityCount, sampleCount: titledMembers.length,
      outliers: [...deviations.values()] });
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
      const differences = group.outliers.map(o => `${o.students.length} 份为 ${describeStructure(o)}`);
      lines.push(`同标题表格主流为 ${formatTableSignature(group.majoritySignature)}，${differences.join('；')}。请对照原表核对行列。`);
    }
  }
  if (pairs.length) {
    lines.push('【长文雷同 · 请核对】');
    for (const { a, b } of pairs) lines.push(`@${a.name || '未识别姓名'} 与 @${b.name || '未识别姓名'} 的长文有较多相同表述，请核对个人经历，统一模板内容可忽略。`);
  }
  return lines.join('\n');
}
