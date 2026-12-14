import type { Diagnostic, ParsedDocx, RulePack } from '../types';
import { coordinateLabel } from './docxEngine';

type Finding = Omit<Diagnostic, 'id'>;
type Cell = { row: number; col: number; text: string };
type Report = (cell: Cell, issue: Omit<Finding, 'coordinate' | 'location' | 'autoFixable'>) => void;
type Field = { label: string; value: string; cell: Cell };
type Award = 'national' | 'encouragement' | 'other' | null;

const compact = (s: string) => s.normalize('NFKC').replace(/[\s\u200b\ufeff]/g, '');
const example = /示例|样例|样表|范例|举例|例如|参考样式|(?:^|[,(])(?:例|如):/;
const instruction = /^(?:填表说明|填写说明|填表须知|填报说明|说明|备注|注意事项|注:|请填写|请按)/;

// 只在同一行读标签和紧邻的值。空单元格和纵向合并的续格不能被跳过。
function readField(row: Cell[], i: number, pattern: RegExp, prefix = ''): Field | undefined {
  const text = prefix + row[i].text;
  const label = pattern.exec(text)?.[0];
  if (!label) return;
  const rest = text.slice(label.length).replace(/^:/, '');
  const cell = !rest && row[i + 1] ? row[i + 1] : row[i];
  const value = cell === row[i] ? rest : cell.text.replace(/^:/, '');
  return { label, value, cell };
}

// 一行自成一组的记录优先。仅当表内各标签唯一时才允许分行配对。
function records<K extends string>(rows: Cell[][], labels: Record<K, RegExp>): Partial<Record<K, Field>>[] {
  const keys = Object.keys(labels) as K[];
  const all: Partial<Record<K, Field>> = {};
  const groups: Partial<Record<K, Field>>[] = [];
  let unique = true;
  for (const row of rows) {
    const group: Partial<Record<K, Field>> = {};
    let repeated = false;
    for (let i = 0; i < row.length; i++) {
      for (const key of keys) {
        const field = readField(row, i, labels[key]);
        if (!field) continue;
        if (all[key]) unique = false;
        if (group[key]) repeated = true;
        group[key] = all[key] = field;
        break;
      }
    }
    if (!repeated && Object.keys(group).length > 1) groups.push(group);
  }
  return unique ? [all] : groups;
}

function awardKind(headings: string[], fallback: Award): Award {
  for (const text of headings) {
    if (instruction.test(text) || example.test(text) || text.length > 80) continue;
    if (/励志奖|国励/.test(text)) return 'encouragement';
    if (/国家奖学金|国奖/.test(text)) return 'national';
    if (/奖学金/.test(text)) return 'other';
    if (/助学金|评优评先|三好学生|困难认定/.test(text)) return null;
  }
  return fallback;
}

const rankLabel = /^(?:上(?:一)?学[年期]|本学年)?(?:专业|班级|年级)?(?:学习成绩|成绩|(?:综测|综合(?:素质)?(?:测评|考评)|素质测评)(?:成绩)?)(?:专业|班级|年级)?(?:排名(?:名次)?|名次)(?:\/总人数)?(?:\((?:名次\/总人数|百分比|专业或年级|(?:要求|须在|限)?前\d{1,3}(?:\.\d{1,2})?%)\))?/;
const assessment = /综测|测评|考评/;
const rankPair = /^第?(\d+)名?\/(\d+)人?(?:\((?:名次\/(?:总人数)?|\d+(?:\.\d+)?%)\)|名次\/总人数)?$/;
const localLimit = /\((?:要求|须在|限)?前(\d{1,3}(?:\.\d{1,2})?)%\)$/;

function rankField(row: Cell[], i: number, above: Cell[] = []): Field | undefined {
  const { text, col } = row[i];
  const prev = row[i - 1]?.text ?? '';
  const split = /^(?:学习成绩|成绩|综测|综合(?:素质)?(?:测评|考评))$/.test(prev) && /^(?:排名|名次)/.test(text);
  let field = readField(row, i, rankLabel, split ? prev : '');
  if (!field && /^如是,?排名/.test(text)) {
    // 国奖原表中，只有同列上方是综合考评开关，才认「如是，排名」。
    const toggle = above.filter((c) => c.col === col).map((c) => c.text).join(';');
    if (/^实行综合(?:考评|测评)排名/.test(toggle) && !/排名:否|否[☑√■]|[☑√■]否/.test(toggle)) {
      field = readField(row, i, /^如是,?排名/);
    }
  }
  if (!field) return;
  let j = row.indexOf(field.cell) + 1;
  if (/^名次:?$/.test(field.value) && row[j]) {
    field.cell = row[j++];
    field.value = field.cell.text;
  }
  if (/^第?\d+名?$/.test(field.value) && row[j]) {
    const next = row[j].text;
    if (next === '/' || /^总人数:?$/.test(next)) field.value += '/' + (row[j + 1]?.text ?? '');
    else if (/^总人数:\d+人?$/.test(next)) field.value += '/' + next.slice(4);
    else if (field.label.includes('/总人数')) field.value += '/' + next;
  }
  return field;
}

// 比例以万分之一为单位，明确的成绩要求不自动套用到综测（反之亦然）。
function rankLimit(texts: string[], isAssessment: boolean): number | undefined {
  for (const text of texts) {
    if (example.test(text)) continue;
    const m = text.match(/(?:^|[,:;。(])(?:上(?:一)?学[年期])?(?:专业|年级|班级)?(综测|综合(?:素质)?(?:测评|考评)|学习成绩|成绩)?(?:专业|年级|班级)?排名(?:比例)?(?:要求|必须|应|须|需|限定)?(?:进入|达到|在|为|:)?(?:本专业|本年级|班级)?(?:前|不得超过|不超过|≤)(\d{1,3}(?:\.\d{1,2})?)%/);
    if (!m || (m[1] && assessment.test(m[1]) !== isAssessment)) continue;
    const limit = Math.round(Number(m[2]) * 100);
    if (limit > 0 && limit <= 10000) return limit;
  }
}

function checkRanks(rows: Cell[][], headings: string[], award: Award, report: Report) {
  const requirements = [...headings, ...rows.flat().map((cell) => cell.text)];
  const limits = [false, true].map((kind) => award === 'national' ? 1000 : rankLimit(requirements, kind));
  for (const [r, row] of rows.entries()) {
    for (let i = 0; i < row.length; i++) {
      const field = rankField(row, i, rows[r - 1]);
      if (!field || monthPattern.test(field.value)) continue;
      const m = rankPair.exec(field.value.replace(localLimit, ''));
      if (!m) continue;
      const rank = Number(m[1]);
      const total = Number(m[2]);
      if (!Number.isSafeInteger(rank) || !Number.isSafeInteger(total)) continue;
      const isAssessment = assessment.test(field.label) || field.label.startsWith('如是');
      const title = isAssessment ? '综合测评排名' : '成绩排名';
      const originalValue = `${rank}/${total}`;
      if (rank < 1 || total < 1 || rank > total) {
        report(field.cell, {
          code: 'RANK_INVALID', layer: 'field', severity: 'error', title, originalValue,
          expected: '1 ≤ 名次 ≤ 总人数', message: `请核对${title}的名次和总人数，二者应为正整数且名次不能超过总人数`,
          evidence: { type: 'formula', text: `名次 ${rank}，总人数 ${total}` },
        });
        continue;
      }
      const local = localLimit.exec(field.label) ?? localLimit.exec(field.value);
      const percentLimit = local && Math.round(Number(local[1]) * 100);
      const limit = award !== 'national' && percentLimit && percentLimit <= 10000 ? percentLimit : limits[Number(isAssessment)];
      if (limit === undefined || BigInt(rank) * 10000n <= BigInt(limit) * BigInt(total)) continue;
      const target = (limit / 100).toFixed(2);
      const percent = rank / total * 100;
      const rounded = percent.toFixed(2);
      const ratio = `${rank} ÷ ${total}`;
      // 临界值在两位小数下可能看似相等，避免显示「10.00% > 10.00%」。
      const display = `${ratio} = ${rounded === target ? percent.toString() : rounded}%`;
      report(field.cell, {
        code: 'RANK_PERCENT_EXCEEDED', layer: 'cross', severity: 'error', title, originalValue,
        expected: `${title}在前 ${target}% 以内`, message: `${title}超出前 ${target}% 的范围，请核对名次和参评总人数`,
        evidence: { type: 'formula', text: `${display} > ${target}%` },
      });
    }
  }
}

function count(field: Field, unit: '人' | '门'): number | undefined {
  const text = field.value.endsWith(unit) ? field.value.slice(0, -1) : field.value;
  const n = Number(text);
  if (/^\d+$/.test(text) && Number.isSafeInteger(n)) return n;
}

function checkCourses(rows: Cell[][], award: Award, report: Report) {
  const labels = {
    total: /^必修课(?:程)?(?:总门数|门数|总数|共)?(?:\(门\))?/,
    passed: /^(?:其中)?及格(?:及)?以上(?:课程?)?(?:门数|总数|共)?(?:\(门\))?/,
  };
  for (const { total, passed } of records(rows, labels)) {
    if (!total || !passed) continue;
    const n = count(total, '门');
    const p = count(passed, '门');
    if (n === undefined || p === undefined || p === n || (p < n && !award)) continue;
    const invalid = p > n;
    report(passed.cell, {
      code: invalid ? 'COURSE_COUNT_INVALID' : 'COURSE_NOT_PASSED', layer: 'cross', severity: invalid ? 'error' : 'warning',
      title: '必修课及格门数', originalValue: `${p} 门`, expected: invalid ? `不超过 ${n} 门` : '核实奖学金对必修课成绩的要求',
      message: invalid ? '及格以上门数超过了必修课门数，请核对两处数字' : `有 ${n - p} 门必修课未达到及格，请核对成绩和奖学金申请条件`,
      evidence: { type: 'formula', text: `及格以上 ${p} 门 ${invalid ? '>' : '<'} 必修课 ${n} 门` },
    });
  }
}

function checkCards(rows: Cell[][], report: Report) {
  for (const row of rows) {
    for (let i = 0; i < row.length; i++) {
      const field = readField(row, i, /^(?:本人)?银行卡号|^本人(?:银行)?[账帐]号/);
      if (!field || !/^\d+(?:-\d+)*$/.test(field.value)) continue;
      const digits = field.value.replaceAll('-', '');
      if (!/^\d{16,19}$/.test(digits)) continue;
      let sum = 0;
      for (let j = 0; j < digits.length; j++) {
        const digit = Number(digits[digits.length - 1 - j]) * (j % 2 ? 2 : 1);
        sum += digit > 9 ? digit - 9 : digit;
      }
      if (sum % 10 === 0) continue;
      report(field.cell, {
        code: 'BANK_CARD_LUHN', layer: 'field', severity: 'error', title: '银行卡号',
        originalValue: `尾号 ${digits.slice(-4)}`, expected: '16–19 位且通过 Luhn 校验',
        message: '银行卡号校验未通过，请对照本人银行卡逐位核对',
        evidence: { type: 'formula', text: `Luhn 校验和 ${sum} ÷ 10 余 ${sum % 10}` },
      });
    }
  }
}

const incomeLabels = {
  size: /^(?:家庭(?:总?人口(?:总?数)?|人数|成员人数)|人口数?)(?:\(人\))?/,
  total: /^(?:(?:家庭)?[年月]?总[年月]?收入|家庭[年月]收入)(?:\((?:人民币)?(?:万?元(?:\/[年月])?|[年月])\))?/,
  per: /^(?:家庭)?(?:[年月]?人均[年月]?收入)(?:\((?:人民币)?(?:万?元(?:\/[年月])?|[年月])\))?/,
};

function income({ label, value }: Field) {
  const m = value.match(/^[¥￥]?(\d{1,3}(?:,\d{3})+|\d+)(?:\.(\d{1,2}))?(万?元)?(?:\/[年月])?$/);
  if (!m) return;
  const cents = Number(m[1].replaceAll(',', '') + (m[2] ?? '').padEnd(2, '0')) * (label.includes('万元') || m[3] === '万元' ? 10000 : 1);
  if (!Number.isSafeInteger(cents) || cents <= 0) return;
  const units = (label + value).match(/[年月]/g);
  if (units?.includes('年') && units.includes('月')) return;
  return { cents, unit: units?.[0] };
}

function checkIncome(rows: Cell[][], report: Report) {
  for (const { size, total, per } of records(rows, incomeLabels)) {
    if (!size || !total || !per) continue;
    const people = count(size, '人');
    const sum = income(total);
    const individual = income(per);
    if (!people || !sum || !individual) continue;
    const different = sum.unit && individual.unit && sum.unit !== individual.unit;
    const multiply = different && sum.unit === '月' ? 12 : 1;
    const divide = different && sum.unit === '年' ? 12 : 1;
    const actual = BigInt(individual.cents) * BigInt(people) * BigInt(divide);
    const expected = BigInt(sum.cents) * BigInt(multiply);
    if (actual * 100n >= expected * 95n && actual * 100n <= expected * 105n) continue;
    const average = sum.cents * multiply / divide / people / 100;
    const conversion = multiply === 12 ? ' × 12' : divide === 12 ? ' ÷ 12' : '';
    const title = `人均${individual.unit ?? ''}收入`;
    report(per.cell, {
      code: 'FAMILY_INCOME_MISMATCH', layer: 'cross', severity: 'warning', title,
      originalValue: `${individual.cents / 100} 元`, expected: `按所填总收入估算约 ${average.toFixed(2)} 元`,
      message: `${title}与估算值相差超过 5%，请核对家庭人口、年收入与月收入的统计口径`,
      evidence: { type: 'formula', text: `${sum.cents / 100}${conversion} ÷ ${people} ≈ ${average.toFixed(2)} 元，填写 ${individual.cents / 100} 元` },
    });
  }
}

// 年月不能冒充日。用公历回读拒绝自动滚到次月的日期。
function dateNumber(value: string): number | undefined {
  const normalized = value.replace(/^(\d{4})年(\d{1,2})月(\d{1,2})日$/, '$1.$2.$3')
    .replace(/^(\d{4})(\d\d)(\d\d)$/, '$1.$2.$3');
  const m = normalized.match(/^(\d{4})([./-])(\d{1,2})\2(\d{1,2})$/);
  if (!m) return;
  const [, year, , month, day] = m.map(Number);
  const date = new Date(Date.UTC(year, month - 1, day));
  if (year < 1900 || year > 2099 || date.getUTCMonth() + 1 !== month || date.getUTCDate() !== day) return;
  return year * 10000 + month * 100 + day;
}

function checkAge(rows: Cell[][], validId: (id: string) => boolean, report: Report) {
  const labels = {
    birth: /^出生(?:日期|年月日?|时间)/,
    id: /^(?:本人)?(?:居民)?身份证(?:号码|号)?|^公民身份号码/,
    apply: /^(?:首次|第一次)?(?:(?:递交|提交)入党申请书|入党申请书(?:递交|提交)|申请入党)(?:时间|日期|年月日)?/,
  };
  for (const { birth, id, apply } of records(rows, labels)) {
    if (!apply) continue;
    const applied = dateNumber(apply.value);
    if (!applied) continue;
    let born = birth && dateNumber(birth.value);
    const digits = id?.value.toUpperCase();
    if (!born && digits && /^\d{17}[\dX]$/.test(digits) && validId(digits)) born = dateNumber(digits.slice(6, 14));
    if (!born || applied >= born + 180000) continue;
    const format = (n: number) => String(n).replace(/(\d{4})(\d\d)(\d\d)/, '$1.$2.$3');
    report(apply.cell, {
      code: 'PARTY_APPLICATION_UNDERAGE', layer: 'cross', severity: 'error', title: '递交入党申请书日期',
      originalValue: format(applied), expected: '递交时已满 18 周岁', message: '所填递交日期早于 18 周岁生日，请核对出生日期和首次递交日期',
      evidence: { type: 'timeline', text: `${format(born)} 出生 ── ${format(applied)} 递交时未满 18 周岁` },
    });
  }
}

const resume = /个人简历|本人简历|学习简历|学习经历|教育经历|学习(?:或工作|工作)?单位|学校(?:名称|或单位)?|在何处学习/;
const rangeHeader = /^(?:起止(?:年月|时间|日期)|在校时间|学习时间|时间|自何时起(?:至何时|自何)止)(?:\(.*\))?$/;
const startHeader = /^(?:开始|起始|起)(?:时间|年月|日期)$/;
const endHeader = /^(?:结束|终止|止)(?:时间|年月|日期)$/;
const monthPattern = /^(19\d{2}|20\d{2})[./-](0?[1-9]|1[0-2])$/;

function month(value: string): number | undefined {
  const m = monthPattern.exec(value.replace(/^(\d{4})年(\d{1,2})月$/, '$1.$2'));
  if (m) return Number(m[1]) * 12 + Number(m[2]) - 1;
}

function monthLabel(index: number) {
  return `${Math.floor(index / 12)}.${String(index % 12 + 1).padStart(2, '0')}`;
}

type Period = { start: number; end: number; cell: Cell };
function period(row: Cell[], startCol: number, endCol?: number): Period | undefined {
  const cell = row.find((c) => c.col === startCol);
  if (!cell) return;
  const parts = endCol ? [cell.text, row.find((c) => c.col === endCol)?.text ?? '']
    : cell.text.split(/(?:至|到|~|—+|–|－|-+)(?=\d{4}[.年/-])/);
  if (parts.length !== 2) return;
  const start = month(parts[0]);
  const end = month(parts[1]);
  if (start && end) return { start, end, cell };
}

function checkResume(rows: Cell[][], heading: string, report: Report) {
  let records: (Period | undefined)[] = [];
  let startCol: number | undefined;
  let endCol: number | undefined;
  function finish() {
    if (records.filter(Boolean).length < 2) return;
    for (const [i, current] of records.entries()) {
      if (!current) continue;
      const { cell, start, end } = current;
      if (end < start) {
        report(cell, {
          code: 'TIMELINE_REVERSED', layer: 'field', severity: 'error', title: '简历起止年月',
          originalValue: `${monthLabel(start)} → ${monthLabel(end)}`, expected: '开始年月不晚于结束年月',
          message: `简历第 ${cell.row} 行的结束年月早于开始年月，请核对起止顺序`,
          evidence: { type: 'timeline', text: `${monthLabel(start)} ── 起止倒挂 ── ${monthLabel(end)}` },
        });
        continue;
      }
      const previous = records[i - 1];
      if (!previous || previous.end < previous.start || start - previous.end <= 6) continue;
      const gap = start - previous.end;
      report(cell, {
        code: 'TIMELINE_GAP_WARNING', layer: 'field', severity: 'warning', title: '简历时间断档',
        originalValue: `${monthLabel(previous.end)} → ${monthLabel(start)}`, expected: '相邻经历间隔不超过 6 个月',
        message: `第 ${previous.cell.row} 行与第 ${cell.row} 行之间断档 ${gap} 个月，请核对是否漏填经历`,
        evidence: { type: 'timeline', text: `${monthLabel(previous.end)} ── 断档 ${gap} 个月 ── ${monthLabel(start)}` },
      });
    }
  }
  for (const [i, row] of rows.entries()) {
    const range = row.find((c) => rangeHeader.test(c.text));
    const start = row.find((c) => startHeader.test(c.text));
    const end = row.find((c) => endHeader.test(c.text));
    if (range || (start && end)) {
      finish();
      records = [];
      const context = [i === 0 ? heading : '', ...(rows[i - 1] ?? []).map((c) => c.text), ...row.map((c) => c.text)].join('|');
      startCol = resume.test(context) && !/实习|项目|社会实践|工作经历/.test(context) ? (range ?? start)?.col : undefined;
      endCol = range ? undefined : end?.col;
    } else if (startCol) {
      records.push(period(row, startCol, endCol));
    }
  }
  finish();
}

export function studentChecks(
  parsed: ParsedDocx,
  pack: RulePack,
  validId: (id: string) => boolean,
): Omit<Diagnostic, 'id'>[] {
  const issues: Finding[] = [];
  const headings = new Map<number, string[]>();
  let pending: string[] = [];
  for (const block of parsed.blocks) {
    if (block.kind === 'paragraph') pending.push(compact(block.text));
    else {
      headings.set(block.tableIndex, pending);
      pending = [];
    }
  }
  // 续表继承申请类别。比例要求、名次和其他所有数值仅在当前表内查找。
  let award = awardKind([pack.name, pack.fileName.defaultFormName], pack.id === 'cn-uni-scholarship-v1' ? 'national' : null);
  for (const table of parsed.tables) {
    const before = headings.get(table.index) ?? [];
    const heading = before.at(-1) ?? '';
    const firstLine = table.rows[0]?.map((c) => compact(c.text)).join('') ?? '';
    if ([heading, firstLine].some((s) => /(?:样表|样例|示例|范例|填表说明|填写说明|填报说明)[):]?$/.test(s))) continue;
    const rows = table.rows.map((cells) => {
      const row = cells.map(({ row, col, text, continuation }) => ({ row, col, text: continuation ? '' : compact(text) }));
      const first = row.find((c) => c.text)?.text ?? '';
      if (example.test(first) || instruction.test(first)) return [];
      return row.flatMap((cell) => {
        if (instruction.test(cell.text) || example.test(cell.text)) return [{ ...cell, text: '' }];
        return cell.text.split(/[;。、]|(?<!如是),(?!\d)|(?<=[门元人日\d)])(?=(?:其中)?及格|(?:综合(?:考评|测评)|综测|成绩)排名|家庭(?:人口|[年月]?总收入)|(?:家庭)?人均[年月]?收入|(?:首次)?(?:递交|提交)入党申请书|申请入党|出生日期|银行卡号|本人账号)/)
          .map((text) => ({ ...cell, text }));
      });
    });
    const report: Report = ({ row, col }, issue) => {
      issues.push({ ...issue, autoFixable: false, coordinate: coordinateLabel(table.index, row, col), location: { tableIndex: table.index, row, col } });
    };
    award = awardKind([...(rows[0] ?? []).map((c) => c.text), ...before.slice().reverse()], award);
    checkRanks(rows, before, award, report);
    checkCourses(rows, award, report);
    checkCards(rows, report);
    if (pack.id === 'cn-uni-aid-v1') checkIncome(rows, report);
    if (pack.id === 'cn-uni-party-v1') checkAge(rows, validId, report);
    checkResume(rows, heading, report);
  }
  return issues;
}
