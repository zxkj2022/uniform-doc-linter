import { blindReviewPack } from '../rules/presets';
import { scholarshipRulePack } from '../rules/scholarshipRulePack';
import type { Diagnostic, DocxOperation, ParsedDocx, RulePack, ValidationResult } from '../types';
import { applyDocxOperations, toDocxBlob } from './docxEngine';
import { withNamingTemplate } from './fileNaming';
import { fixDocument, inspectBytesDeep } from './pipeline';
import { parseYearMonth, withExtraDiagnostics } from './ruleEngine';

export const realDemos = [
  { id: 'award', source: '山东大学 · 国奖', title: '国家奖学金申请审批表', fileName: '国奖申请表（修改版）.docx' },
  { id: 'merit', source: '北京 · 省标', title: '北京市三好学生申请表', fileName: '林清扬-北京市三好学生申请表.docx' },
  { id: 'employment', source: '湖北 · 2026 选调', title: '定向选调生报名推荐表', fileName: '沈星禾-湖北省定向选调生报名推荐表.docx' },
  { id: 'blind', source: '苏州大学 · 盲审', title: '学位论文盲审送审封面', fileName: '学位论文盲审送审封面.docx' },
] as const;
export type RealDemo = (typeof realDemos)[number];
export const blindDemoTerms = ['陆知行', '2026000099', '沈砚舟'];

// Use only headers that exist in each form. The SDU student number is outside the table.
export function practicePack(demo: RealDemo): RulePack {
  const keys = {
    award: ['name', 'gender', 'political', 'ethnic', 'birthYearMonth', 'enrollmentDate'],
    merit: ['name', 'gender', 'studentId', 'political', 'ethnic', 'reason'],
    employment: ['name', 'gender', 'birthYearMonth', 'political', 'ethnic'],
    blind: ['discipline', 'researchDirection'],
  }[demo.id];
  const base = demo.id === 'blind' ? blindReviewPack : scholarshipRulePack;
  return withNamingTemplate({
    ...base,
    name: `${demo.source} · 制式练习`,
    fileName: { ...base.fileName, defaultFormName: demo.title },
    fields: base.fields.filter((field) => keys.includes(field.key)),
    dates: { targetFormat: 'YYYY年MM月' },
    crossChecks: [],
  }, demo.id === 'blind' ? ['docTitle'] : ['name', 'docTitle'], '-');
}

// Beijing's standard form puts both months in the narrative, with no date column.
function mixedMonths(result: ValidationResult): Diagnostic[] {
  const field = result.fields.reason;
  if (!field || !/\d{4}年\d{2}月/.test(field.value)) return [];
  const expected = field.value.replace(/\b\d{4}\.\d{1,2}(?!\d|\.\d)/g, (raw) =>
    parseYearMonth(raw, 'YYYY年MM月').canonical || raw);
  if (field.value === expected) return [];
  return [{
    id: 'merit-months', code: 'DATE_STYLE_MISMATCH', severity: 'warning', layer: 'field',
    title: '主要事迹 · 表内年月格式不统一', fieldKey: field.key, coordinate: field.coordinate,
    location: { tableIndex: field.tableIndex, row: field.row, col: field.col },
    originalValue: field.value, expected, message: '主要事迹混用了两种年月格式，建议统一为 YYYY年MM月。',
    autoFixable: true, fix: { type: 'cellText', fieldKey: field.key, newValue: expected },
  }];
}

export async function inspectPractice(bytes: Uint8Array, fileName: string, pack: RulePack, terms: readonly string[]) {
  const { parsed, result } = await inspectBytesDeep(bytes, fileName, pack, { blindTerms: terms });
  const checked = withExtraDiagnostics(result, mixedMonths(result), pack);
  // 合规原名优先，避免从带年份的多行表头推导出残缺的文件名。
  if (checked.diagnostics.some((issue) => issue.code === 'FILE_NAME_OK')) {
    checked.suggestedFileName = fileName;
  }
  // 仅实战样表明确授权在一键修复时执行整包盲审脱敏，同一操作只执行一次。
  if (terms.length && pack.features?.blindReview) {
    for (const issue of checked.diagnostics) {
      if (issue.code !== 'BLIND_REVIEW_LEAK') continue;
      issue.autoFixable = true;
      issue.fix = { type: 'docxOp', op: { kind: 'blindDesensitize', terms: [...terms] } };
      checked.autoFixableCount += 1;
    }
  }
  return { parsed, result: checked };
}

export async function fixPractice(parsed: ParsedDocx, result: ValidationResult) {
  const outcome = await fixDocument(parsed, result);
  const ops: DocxOperation[] = [];
  for (const { autoFixable, fix } of result.diagnostics) {
    if (!autoFixable || fix?.type !== 'docxOp') continue;
    if (fix.op.kind === 'blindDesensitize' && ops.some((op) => op.kind === 'blindDesensitize')) continue;
    ops.push(fix.op);
  }
  if (!ops.length) return outcome;
  const extra = await applyDocxOperations(new Uint8Array(outcome.bytes).buffer, ops);
  const bytes = new Uint8Array(extra.buffer);
  return { ...outcome, bytes, blob: toDocxBlob(bytes), applied: [...outcome.applied, ...extra.applied] };
}
