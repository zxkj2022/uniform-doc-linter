/**
 * privacyMask.ts — 纯展示层脱敏引擎（确定性、零副作用）.
 *
 * 只在渲染时把敏感信息换成星号，**绝不**触碰原始 `ArrayBuffer`、`.docx` 写回与
 * 归档导出：所有函数都是 `string → string` 的纯映射，底层数据一份都不会被改。
 *
 * 规则：
 *  - 姓名：三字 `陆知行 → 陆*行`，两字 `张三 → 张*`，四字及以上保留首尾；
 *  - 18 位身份证号：`330106********042X`（保留前 6 后 4）；
 *  - 11 位手机号：`139****8842`（保留前 3 后 4）；
 *  - 8–16 位学号：`2024******02`（保留前 4 后 2）；
 *  - 任意文本里内嵌的上述号码自动识别并打码（优先级：身份证 > 手机号 > 学号）。
 */
import type { Diagnostic, FieldExtraction, ValidationResult } from '../types';

/* ------------------------------------------------------------------ */
/* 单值脱敏                                                            */
/* ------------------------------------------------------------------ */

/** 姓名脱敏：保留首字（两字名再保留末字），其余打星号。 */
export function maskName(value: string): string {
  const text = value.trim();
  if (text === '') return value;
  const chars = [...text];
  if (chars.length === 1) return text;
  if (chars.length === 2) return `${chars[0]}*`;
  const middle = '*'.repeat(chars.length - 2);
  return `${chars[0]}${middle}${chars[chars.length - 1]}`;
}

/** 18 位身份证号：保留前 6 后 4。长度不足时整串打码，避免泄露位数。 */
export function maskIdCard(value: string): string {
  const text = value.trim();
  if (text === '') return value;
  const compact = text.replace(/\s/g, '');
  if (compact.length !== 18) return maskUnknownLength(compact);
  return `${compact.slice(0, 6)}${'*'.repeat(8)}${compact.slice(14)}`;
}

/** 11 位手机号：保留前 3 后 4。 */
export function maskPhone(value: string): string {
  const text = value.trim();
  if (text === '') return value;
  const compact = text.replace(/[\s-]/g, '');
  if (compact.length !== 11) return maskUnknownLength(compact);
  return `${compact.slice(0, 3)}${'*'.repeat(4)}${compact.slice(7)}`;
}

/** 8–16 位学号：保留前 4 后 2。 */
export function maskStudentId(value: string): string {
  const text = value.trim();
  if (text === '') return value;
  const compact = text.replace(/\s/g, '');
  if (compact.length < 8 || compact.length > 16) return maskUnknownLength(compact);
  return `${compact.slice(0, 4)}${'*'.repeat(compact.length - 6)}${compact.slice(-2)}`;
}

function maskUnknownLength(compact: string): string {
  if (compact.length === 0) return compact;
  if (compact.length <= 4) return '*'.repeat(compact.length);
  return `${compact.slice(0, 2)}${'*'.repeat(compact.length - 4)}${compact.slice(-2)}`;
}

/* ------------------------------------------------------------------ */
/* 文本内嵌号码自动脱敏                                                */
/* ------------------------------------------------------------------ */

/**
 * 号码识别正则。三条规则都带 `(?<!\d)` / `(?!\d)` 边界，避免在更长数字串里
 * 截出一段冒充手机号；同一起始位置按「身份证 → 手机号 → 学号」的优先级匹配，
 * 因此 18 位身份证号不会被拆成手机号 + 学号。
 */
const SENSITIVE_DIGITS =
  /(?<!\d)(\d{17}[\dXx])(?!\d)|(?<!\d)(1[3-9]\d{9})(?!\d)|(?<!\d)(\d{8,16})(?!\d)/g;

function maskMatched(match: string, group1: string | undefined, group2: string | undefined): string {
  if (group1 !== undefined) return maskIdCard(match);
  if (group2 !== undefined) return maskPhone(match);
  return maskStudentId(match);
}

/** 把任意文本里内嵌的身份证号 / 手机号 / 学号打码，其余内容原样保留。 */
export function maskFreeText(value: string): string {
  if (value === '') return value;
  return value.replace(SENSITIVE_DIGITS, (match, g1?: string, g2?: string) =>
    maskMatched(match, g1, g2),
  );
}

/* ------------------------------------------------------------------ */
/* 按字段名脱敏                                                        */
/* ------------------------------------------------------------------ */

export type MaskKind = 'name' | 'idCard' | 'phone' | 'studentId' | 'free';

export function maskKindOf(fieldKey: string | null | undefined): MaskKind {
  switch (fieldKey) {
    case 'name':
      return 'name';
    case 'idCard':
      return 'idCard';
    case 'phone':
      return 'phone';
    case 'studentId':
      return 'studentId';
    default:
      return 'free';
  }
}

export function maskByKind(kind: MaskKind, value: string): string {
  switch (kind) {
    case 'name':
      return maskName(value);
    case 'idCard':
      return maskIdCard(value);
    case 'phone':
      return maskPhone(value);
    case 'studentId':
      return maskStudentId(value);
    default:
      return maskFreeText(value);
  }
}

/** 按规则包字段 key 脱敏；未知字段退回「内嵌号码自动脱敏」。 */
export function maskFieldValue(fieldKey: string | null | undefined, value: string): string {
  return maskByKind(maskKindOf(fieldKey), value);
}

/* ------------------------------------------------------------------ */
/* 展示层结构脱敏（生成新对象，绝不原地修改）                           */
/* ------------------------------------------------------------------ */

export function maskDiagnostic(diagnostic: Diagnostic): Diagnostic {
  const kind = maskKindOf(diagnostic.fieldKey);
  return {
    ...diagnostic,
    originalValue: maskByKind(kind, diagnostic.originalValue),
    expected: maskFreeText(diagnostic.expected),
    message: maskFreeText(diagnostic.message),
  };
}

export function maskFieldExtraction(field: FieldExtraction): FieldExtraction {
  return { ...field, value: maskFieldValue(field.key, field.value) };
}

/**
 * 产出一份仅用于展示的 `ValidationResult` 副本：字段值、诊断原文与规范值全部
 * 脱敏，但 `diagnostics` 的 id / code / location / fix 完全保持原样，所以打分、
 * 定位与「一键修复」逻辑不受任何影响。
 */
export function maskValidationResult(result: ValidationResult): ValidationResult {
  const fields: Record<string, FieldExtraction> = {};
  for (const [key, field] of Object.entries(result.fields)) {
    fields[key] = maskFieldExtraction(field);
  }
  return {
    ...result,
    fields,
    diagnostics: result.diagnostics.map(maskDiagnostic),
    suggestedFileName: maskFreeText(result.suggestedFileName),
  };
}

/** 展示层文本统一入口：空串原样返回，其余按内嵌号码规则脱敏。 */
export function maskDisplayText(value: string): string {
  return maskFreeText(value);
}

/**
 * 文件名脱敏：先打码内嵌号码，再把已知的姓名片段替换为打码形式
 * （如 `2024010101-陆知行-国家奖学金申请表.docx` → `2024****01-陆*行-…`）。
 */
export function maskFileName(fileName: string, name: string | null | undefined): string {
  let out = maskFreeText(fileName);
  const trimmed = (name ?? '').trim();
  if (trimmed !== '') out = out.split(trimmed).join(maskName(trimmed));
  return out;
}
