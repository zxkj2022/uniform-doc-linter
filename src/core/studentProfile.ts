import { findLabelCells } from './docxEngine';
import { stripInvalidXmlChars } from './dom';
import { parseYearMonth } from './ruleEngine';
import type { CellEditPatch, CellModel, FieldRule, ParsedDocx } from '../types';

export const PROFILE_KEY = 'uniform.student-profile.v1';
export const PROFILE_FIELDS = [
  ['name', '姓名', '学生姓名', '申请人姓名'],
  ['gender', '性别'],
  ['ethnic', '民族'],
  ['political', '政治面貌', '政治面目'],
  ['studentId', '学号', '学生学号'],
  ['idCard', '身份证号', '身份证号码', '居民身份证号', '居民身份证号码', '身份证件号码'],
  ['phone', '联系电话', '手机号码', '手机号', '移动电话', '本人电话', '本人手机号码'],
  ['birthYearMonth', '出生年月'],
  ['enrollmentDate', '入学时间', '入学年月', '入校时间'],
  ['college', '学院', '院系', '所在学院', '二级学院', '所属学院'],
  ['className', '班级', '所在班级', '行政班'],
] as const;

type ProfileKey = typeof PROFILE_FIELDS[number][0];
export type StudentProfile = Partial<Record<ProfileKey, string>>;

export const DEMO_PROFILE = {
  name: '陆知行', gender: '男', ethnic: '汉族', political: '共青团员',
  studentId: '2024010102', idCard: '110108200509151310', phone: '13711223344',
  birthYearMonth: '2005.09', enrollmentDate: '2024.09',
  college: '计算机科学与技术学院', className: '计算机科学与技术2402班',
} satisfies Required<StudentProfile>;

export function cleanProfile(input: StudentProfile): StudentProfile {
  const profile: StudentProfile = {};
  for (const [key] of PROFILE_FIELDS) {
    const value = input?.[key];
    if (typeof value !== 'string') continue;
    const text = stripInvalidXmlChars(value).trim();
    if (text && text.length <= 80 && !/[\r\n\t]/.test(text)) profile[key] = text;
  }
  return profile;
}

export function loadProfile(): StudentProfile {
  try {
    return cleanProfile(JSON.parse(localStorage.getItem(PROFILE_KEY) ?? '{}'));
  } catch {
    return {};
  }
}

const rules: FieldRule[] = PROFILE_FIELDS.map(([key, label, ...aliases]) => ({
  key, label, aliases: [label, ...aliases], kind: 'text', required: false,
}));
const unrelated = /意见|申请理由|事迹|总结|签字|签名|签章|家庭成员|家庭主要|家长|父亲|母亲|关系|联系人|监护人|导师|辅导员|指导教|推荐人|负责人|经办人|紧急联系/;
const normalize = (text: string) => text.replace(/\s/g, '').replace(/[:：]$/, '');

/** 引擎的宽松匹配适合体检，自动写入还须核实精确标签、唯一位置与直接相邻关系。 */
export function profileCells(parsed: ParsedDocx) {
  const cells: { key: ProfileKey; label: string; tableIndex: number; cell: CellModel }[] = [];
  const hits = findLabelCells(parsed.tables, rules).filter(({ field, cell }) => field.aliases.includes(normalize(cell.text)));
  for (const { field, cell: label } of hits) {
    if (label.rowSpan !== 1 || hits.some(hit => hit.field === field && hit.cell !== label)) continue;
    const table = parsed.tables.find(table => table.rows[label.row - 1]?.includes(label));
    if (!table) continue;
    const row = table.matrix[label.row - 1];
    const cell = row[label.col - 1 + label.colSpan];
    if (!cell || cell.row !== label.row || cell.rowSpan !== 1 || cell.continuation || cell.col !== label.col + label.colSpan) continue;
    if (row.some(part => part && unrelated.test(normalize(part.text))) || hits.some(hit => hit.cell === cell)) continue;
    // 逐位分格的证件号、学号等不能把整串数字写入第一格。
    const next = row[cell.col - 1 + cell.colSpan];
    if (next && next.row === cell.row && next.rowSpan === 1 && !next.continuation && /^[0-9Xx]?$/.test(next.text.trim())) continue;
    // 即使可见文本为空，也不能写进嵌套表格、域、图像、修订、勾选框或手签留白。
    const nodes = Array.from(cell.tc.getElementsByTagName('*'));
    if (nodes.some(node => /^(tbl|drawing|pict|object|fldSimple|fldChar|instrText|sdt|sym|del|ins|br|hMerge|altChunk)$/.test(node.localName))) continue;
    if (!cell.text.trim() && (cell.tc.textContent?.trim() || nodes.filter(node => node.localName === 'p').length !== 1)) continue;
    cells.push({ key: field.key as ProfileKey, label: field.label, tableIndex: table.index, cell });
  }
  return cells;
}

export function extractProfile(cells: ReturnType<typeof profileCells>): StudentProfile {
  const values: StudentProfile = {};
  for (const { key, cell } of cells) {
    const text = cell.text.trim();
    if (!text || /填写|不得|示例|例如|[×*＊…]|_{2,}|[Xx]{2,}|^[Xx](族)?$|^—+$/.test(text)) continue;
    if (key === 'gender' && !/^(男|女)$/.test(text)) continue;
    if ((key === 'ethnic' || key === 'political') && /[、/／]/.test(text)) continue;
    if (key === 'studentId' && !/^(?=.*\d)[A-Za-z0-9-]+$/.test(text)) continue;
    if (key === 'idCard' && !/^(?:\d{15}|\d{17}[\dXx])$/.test(text)) continue;
    if (key === 'phone' && !/^\+?[\d ()-]{7,20}$/.test(text)) continue;
    if ((key === 'birthYearMonth' || key === 'enrollmentDate') && !parseYearMonth(text, 'YYYY.MM').ok) continue;
    values[key] = text;
  }
  return cleanProfile(values);
}

export function profileEdits(cells: ReturnType<typeof profileCells>, input: StudentProfile): CellEditPatch[] {
  const profile = cleanProfile(input);
  const edits: CellEditPatch[] = [];
  for (const { key, label, tableIndex, cell } of cells) {
    const newValue = profile[key];
    if (!newValue || cell.text.trim() || cell.tc.textContent?.trim()) continue;
    edits.push({ tableIndex, row: cell.row, col: cell.col, label, newValue, source: '档案预填' });
  }
  return edits;
}
