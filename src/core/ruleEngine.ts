/**
 * ruleEngine.ts — deterministic three-layer QC engine.
 *
 * Layer 1 文件层: file naming.
 * Layer 2 排版层: pagination marks + font whitelist.
 * Layer 3 字段与交叉逻辑层: required fields, enumerations, GB 11643-1999 ID card,
 *   and cross-field consistency derived from the ID number.
 *
 * The engine is pure data-in / data-out: it never guesses, never calls out to
 * a network service, and every finding carries its own evidence.
 */
import { coordinateLabel, extractFields } from './docxEngine';
import {
  describeTemplate,
  FILE_NAME_SEPARATORS,
  FILE_NAME_TOKENS,
  renderFileName,
  resolveNaming,
  TOKEN_FIELD_KEY,
  TOKEN_LABEL,
  withNamingTemplate,
} from './fileNaming';
import type {
  DateTargetFormat,
  Diagnostic,
  FieldExtraction,
  FieldRule,
  FileNameToken,
  PageBreakSeverity,
  ParsedDocx,
  RulePack,
  RuleSeverity,
  Severity,
  ValidationResult,
} from '../types';

/* ------------------------------------------------------------------ */
/* Normalisation helpers                                               */
/* ------------------------------------------------------------------ */

const ID_WEIGHTS = [7, 9, 10, 5, 8, 4, 2, 1, 6, 3, 7, 9, 10, 5, 8, 4, 2];
const ID_CHECK_CHARS = ['1', '0', 'X', '9', '8', '7', '6', '5', '4', '3', '2'];

export type IdCardFailure = 'ID_LENGTH' | 'ID_FORMAT' | 'ID_REGION' | 'ID_DATE' | 'ID_CHECKSUM';

export interface IdCardCheck {
  valid: boolean;
  failure?: IdCardFailure;
  message?: string;
  /** `YYYY.MM` derived from digits 7–12. */
  birth: string;
  birthYear: number;
  birthMonth: number;
  /** Derived from the parity of digit 17. */
  gender: '男' | '女';
}

function isRealDate(year: number, month: number, day: number): boolean {
  if (month < 1 || month > 12 || day < 1 || day > 31) return false;
  const date = new Date(Date.UTC(year, month - 1, day));
  return (
    date.getUTCFullYear() === year && date.getUTCMonth() === month - 1 && date.getUTCDate() === day
  );
}

/** Strict GB 11643-1999 validation of an 18-digit resident ID number. */
export function checkIdCard(raw: string, pack: RulePack): IdCardCheck {
  const value = raw.replace(/\s/g, '').toUpperCase();
  const empty: IdCardCheck = { valid: false, birth: '', birthYear: 0, birthMonth: 0, gender: '男' };

  if (value.length !== 18) {
    return {
      ...empty,
      failure: 'ID_LENGTH',
      message: `身份证号应为 18 位，当前为 ${value.length} 位`,
    };
  }
  if (!/^\d{17}[\dX]$/.test(value)) {
    return { ...empty, failure: 'ID_FORMAT', message: '身份证号前 17 位必须为数字，末位为数字或 X' };
  }

  const province = value.slice(0, 2);
  if (!pack.idCard.provinceCodes.includes(province)) {
    return { ...empty, failure: 'ID_REGION', message: `地区码前两位 ${province} 不属于有效省级行政区` };
  }
  if (value.slice(2, 6) === '0000') {
    return { ...empty, failure: 'ID_REGION', message: '地区码后四位不能全为 0' };
  }

  const year = Number.parseInt(value.slice(6, 10), 10);
  const month = Number.parseInt(value.slice(10, 12), 10);
  const day = Number.parseInt(value.slice(12, 14), 10);
  if (!isRealDate(year, month, day) || year < pack.idCard.minYear || year > pack.idCard.maxYear) {
    return {
      ...empty,
      failure: 'ID_DATE',
      message: `身份证中的出生日期 ${value.slice(6, 14)} 不是合法日期`,
    };
  }

  let sum = 0;
  for (let i = 0; i < 17; i += 1) sum += Number.parseInt(value[i], 10) * ID_WEIGHTS[i];
  const expectedCheck = ID_CHECK_CHARS[sum % 11];
  if (value[17] !== expectedCheck) {
    return {
      ...empty,
      failure: 'ID_CHECKSUM',
      message: `第 18 位校验码应为 ${expectedCheck}，当前为 ${value[17]}`,
    };
  }

  const genderDigit = Number.parseInt(value[16], 10);
  return {
    valid: true,
    birth: `${year}.${String(month).padStart(2, '0')}`,
    birthYear: year,
    birthMonth: month,
    gender: genderDigit % 2 === 1 ? '男' : '女',
  };
}

/* ------------------------------------------------------------------ */
/* Year-month parsing, formatting and grading                          */
/* ------------------------------------------------------------------ */

/** Every target style the rule pack can require. */
export const DATE_TARGET_FORMATS: DateTargetFormat[] = ['YYYY.MM', 'YYYY年MM月', 'YYYY-MM'];

const EXAMPLE_YEAR = 2005;
const EXAMPLE_MONTH = 4;

/** Render a year-month pair in the requested target style. */
export function formatYearMonth(
  year: number,
  month: number,
  target: DateTargetFormat,
): string {
  const padded = String(month).padStart(2, '0');
  switch (target) {
    case 'YYYY年MM月':
      return `${year}年${padded}月`;
    case 'YYYY-MM':
      return `${year}-${padded}`;
    default:
      return `${year}.${padded}`;
  }
}

/** A sample value for a target style, used in messages and the rule drawer. */
export function yearMonthExample(target: DateTargetFormat): string {
  return formatYearMonth(EXAMPLE_YEAR, EXAMPLE_MONTH, target);
}

/** The other styles a user can switch to from the rule drawer. */
export function alternativeDateFormats(target: DateTargetFormat): string {
  return DATE_TARGET_FORMATS.filter((format) => format !== target).join(' / ');
}

/** Separator style of a parseable year-month value. */
export type YearMonthStyle = 'cn' | 'dot' | 'dash' | 'slash' | 'compact';

/** Why a parseable value is still considered sloppy writing. */
export type YearMonthIssue =
  | 'hasDay'
  | 'slash'
  | 'looseSpacing'
  | 'compact'
  | 'outOfRange'
  | 'unparseable';

export interface YearMonthParse {
  ok: boolean;
  year: number;
  month: number;
  /** Separator style found in the raw input; `null` when unparseable. */
  style: YearMonthStyle | null;
  /** `null` for tidy, semantically complete standard styles. */
  irregular: YearMonthIssue | null;
  /** Value rendered in the requested target style; empty when not parseable. */
  canonical: string;
}

interface YearMonthPattern {
  re: RegExp;
  style: YearMonthStyle;
  hasDay: boolean;
}

const YEAR_MONTH_PATTERNS: YearMonthPattern[] = [
  { re: /^(\d{4})年(\d{1,2})月(\d{1,2})日?$/, style: 'cn', hasDay: true },
  { re: /^(\d{4})年(\d{1,2})月$/, style: 'cn', hasDay: false },
  { re: /^(\d{4})年(\d{1,2})$/, style: 'cn', hasDay: false },
  { re: /^(\d{4})\.(\d{1,2})\.(\d{1,2})$/, style: 'dot', hasDay: true },
  { re: /^(\d{4})\.(\d{1,2})$/, style: 'dot', hasDay: false },
  { re: /^(\d{4})-(\d{1,2})-(\d{1,2})$/, style: 'dash', hasDay: true },
  { re: /^(\d{4})-(\d{1,2})$/, style: 'dash', hasDay: false },
  { re: /^(\d{4})\/(\d{1,2})\/(\d{1,2})$/, style: 'slash', hasDay: true },
  { re: /^(\d{4})\/(\d{1,2})$/, style: 'slash', hasDay: false },
  { re: /^(\d{4})(\d{2})$/, style: 'compact', hasDay: false },
];

const YEAR_MONTH_ISSUE_TEXT: Record<YearMonthIssue, string> = {
  hasDay: '表格仅要求写到年月，多写了具体日期',
  slash: '使用了斜杠分隔',
  looseSpacing: '年月日之间夹杂空格',
  compact: '缺少分隔符',
  outOfRange: '年份或月份不合法',
  unparseable: '无法识别为年月',
};

/** Human-readable reason behind a year-month finding. */
export function describeYearMonthIssue(issue: YearMonthIssue): string {
  return YEAR_MONTH_ISSUE_TEXT[issue];
}

/**
 * Parse any of the year-month spellings found on real 申请表 and classify how
 * tidy the writing is, so the engine can grade style mismatches as Warning and
 * sloppy writing as Error.
 */
export function parseYearMonth(raw: string, target: DateTargetFormat): YearMonthParse {
  const trimmed = raw.replace(/[\u00a0\u3000]/g, ' ').trim();
  const hasInnerSpace = /\s/.test(trimmed);
  const compact = trimmed.replace(/\s/g, '');
  const failed: YearMonthParse = {
    ok: false,
    year: 0,
    month: 0,
    style: null,
    irregular: 'unparseable',
    canonical: '',
  };

  for (const pattern of YEAR_MONTH_PATTERNS) {
    const match = compact.match(pattern.re);
    if (!match) continue;

    const year = Number.parseInt(match[1], 10);
    const month = Number.parseInt(match[2], 10);
    if (year < 1900 || year > 2100 || month < 1 || month > 12) {
      return { ...failed, year, month, style: pattern.style, irregular: 'outOfRange' };
    }

    const irregular: YearMonthIssue | null = pattern.hasDay
      ? 'hasDay'
      : pattern.style === 'slash'
        ? 'slash'
        : hasInnerSpace
          ? 'looseSpacing'
          : pattern.style === 'compact'
            ? 'compact'
            : null;

    return {
      ok: true,
      year,
      month,
      style: pattern.style,
      irregular,
      canonical: formatYearMonth(year, month, target),
    };
  }

  return failed;
}

export function countMeaningfulChars(value: string): number {
  return value.replace(/\s/g, '').length;
}

function detectFormName(paragraphs: string[], fallback: string): string {
  for (const paragraph of paragraphs) {
    const match = paragraph.match(/([\u4e00-\u9fa5]{2,14}(?:申请表|登记表|评审表|推荐表))$/);
    if (match) return match[1].replace(/^(?:学年|年度|学期)/, '');
  }
  return fallback;
}

export interface FileNameProposal {
  /** `null` when the template cannot be filled from the document. */
  fileName: string | null;
  /** Template tokens whose field is absent or blank, in template order. */
  missingFields: { key: string; label: string }[];
}

/**
 * Fill the pack's naming template from the extracted fields. Tokens whose field
 * is missing are reported instead of silently dropped, so the diagnostic can
 * name the exact field the student has to add.
 */
export function proposeFileName(
  pack: RulePack,
  fields: Record<string, FieldExtraction>,
  paragraphs: string[],
): FileNameProposal {
  const { tokens, separator } = resolveNaming(pack);
  const docTitle = detectFormName(paragraphs, pack.fileName.defaultFormName);

  const source: Record<string, string> = { docTitle };
  const missingFields: { key: string; label: string }[] = [];
  for (const token of tokens) {
    const key = TOKEN_FIELD_KEY[token];
    if (key === null) continue;
    const value = fields[key]?.value.trim() ?? '';
    if (!value) {
      missingFields.push({ key, label: TOKEN_LABEL[token] });
      continue;
    }
    source[key] = value;
  }

  if (missingFields.length > 0) return { fileName: null, missingFields };
  return { fileName: renderFileName(tokens, separator, source), missingFields };
}

export function buildStandardFileName(
  pack: RulePack,
  fields: Record<string, FieldExtraction>,
  paragraphs: string[],
): string | null {
  return proposeFileName(pack, fields, paragraphs).fileName;
}

/* ------------------------------------------------------------------ */
/* Diagnostic assembly                                                 */
/* ------------------------------------------------------------------ */

type Draft = Omit<Diagnostic, 'id'>;

class DiagnosticCollector {
  private readonly items: Diagnostic[] = [];

  add(draft: Draft): void {
    this.items.push({ ...draft, id: `${draft.code}#${this.items.length}` });
  }

  all(): Diagnostic[] {
    return this.items;
  }
}

function severityOf(rule: RuleSeverity): Severity | null {
  return rule === 'off' ? null : rule;
}

function fieldBase(field: FieldRule, extraction: FieldExtraction) {
  return {
    fieldKey: field.key,
    title: field.label,
    coordinate: extraction.coordinate,
    location: { tableIndex: extraction.tableIndex, row: extraction.row, col: extraction.col },
    originalValue: extraction.value,
  };
}

/**
 * Grade a year-month cell:
 *  - Error for sloppy writing (extra day, slashes, stray spaces, illegal month)
 *    that still parses, so it stays losslessly fixable;
 *  - Warning when the value is a tidy standard style that merely differs from
 *    the rule pack's target format.
 */
function checkYearMonthField(
  pack: RulePack,
  field: FieldRule,
  extraction: FieldExtraction,
  out: DiagnosticCollector,
): void {
  const target = pack.dates.targetFormat;
  const value = extraction.value.trim();
  const base = fieldBase(field, extraction);
  const parsed = parseYearMonth(value, target);

  if (!parsed.ok) {
    const outOfRange = parsed.irregular === 'outOfRange';
    out.add({
      ...base,
      code: outOfRange ? 'DATE_OUT_OF_RANGE' : 'DATE_UNPARSEABLE',
      layer: 'field',
      severity: 'error',
      expected: `${target}（如 ${yearMonthExample(target)}）`,
      message: outOfRange
        ? `「${field.label}」中的${describeYearMonthIssue('outOfRange')}（年份须在 1900–2100、月份须为 1–12），请核对`
        : `无法识别“${value}”，请按 ${target} 格式填写（如 ${yearMonthExample(target)}）`,
      autoFixable: false,
    });
    return;
  }

  if (parsed.canonical === value) {
    out.add({
      ...base,
      code: 'FIELD_OK',
      layer: 'field',
      severity: 'pass',
      expected: target,
      message: `「${field.label}」格式规范`,
      autoFixable: false,
    });
    return;
  }

  const fixable = field.autoFix !== false;
  const fix = fixable
    ? { type: 'cellText' as const, fieldKey: field.key, newValue: parsed.canonical }
    : undefined;

  if (parsed.irregular) {
    out.add({
      ...base,
      code: 'DATE_IRREGULAR',
      layer: 'field',
      severity: 'error',
      expected: parsed.canonical,
      message: `「${field.label}」书写不规范（${describeYearMonthIssue(
        parsed.irregular,
      )}），“${value}”应写为“${parsed.canonical}”`,
      autoFixable: fixable,
      fix,
    });
    return;
  }

  out.add({
    ...base,
    code: 'DATE_STYLE_MISMATCH',
    layer: 'field',
    severity: 'warning',
    expected: parsed.canonical,
    message: `当前规则包要求 ${target} 格式（可在右上角「规则包」切换为 ${alternativeDateFormats(
      target,
    )}），建议统一为“${parsed.canonical}”`,
    autoFixable: fixable,
    fix,
  });
}

function checkField(
  pack: RulePack,
  field: FieldRule,
  extraction: FieldExtraction,
  out: DiagnosticCollector,
): void {
  const value = extraction.value.trim();
  const base = fieldBase(field, extraction);

  if (value === '') {
    if (field.required) {
      out.add({
        ...base,
        code: 'FIELD_REQUIRED',
        layer: 'field',
        severity: 'error',
        expected: `「${field.label}」为必填项`,
        message: `「${field.label}」未填写，表格中该单元格为空`,
        autoFixable: false,
      });
    }
    return;
  }

  switch (field.kind) {
    case 'text': {
      out.add({
        ...base,
        code: 'FIELD_OK',
        layer: 'field',
        severity: 'pass',
        expected: '已填写',
        message: `「${field.label}」已填写`,
        autoFixable: false,
      });
      return;
    }

    case 'studentId': {
      const { minDigits, maxDigits, patternDescription } = pack.studentId;
      const normalized = value.replace(/\s/g, '');
      const legal =
        /^\d+$/.test(normalized) &&
        normalized.length >= minDigits &&
        normalized.length <= maxDigits;
      if (legal) {
        out.add({
          ...base,
          code: 'FIELD_OK',
          layer: 'field',
          severity: 'pass',
          expected: patternDescription,
          message: `「${field.label}」填写规范`,
          autoFixable: false,
        });
        return;
      }
      out.add({
        ...base,
        code: 'STUDENT_ID_INVALID',
        layer: 'field',
        severity: 'error',
        expected: patternDescription,
        message: `「${field.label}」当前为“${value}”，应为 ${patternDescription}`,
        autoFixable: false,
      });
      return;
    }

    case 'gender': {
      const allowed = field.allowedValues ?? ['男', '女'];
      if (allowed.includes(value)) {
        out.add({
          ...base,
          code: 'FIELD_OK',
          layer: 'field',
          severity: 'pass',
          expected: allowed.join(' / '),
          message: `「${field.label}」填写规范`,
          autoFixable: false,
        });
        return;
      }
      out.add({
        ...base,
        code: 'GENDER_INVALID',
        layer: 'field',
        severity: 'error',
        expected: `仅限 ${allowed.join(' / ')}`,
        message: `「${field.label}」当前为“${value}”，不在允许取值内`,
        autoFixable: false,
      });
      return;
    }

    case 'ethnic': {
      const suffix = field.requiredSuffix ?? '族';
      const normalized = value.replace(/\s/g, '');
      if (pack.ethnicGroups.includes(normalized)) {
        out.add({
          ...base,
          code: 'FIELD_OK',
          layer: 'field',
          severity: 'pass',
          expected: '56 个民族规范全称',
          message: `「${field.label}」填写规范`,
          autoFixable: false,
        });
        return;
      }
      const completed = `${normalized}${suffix}`;
      if (pack.ethnicGroups.includes(completed)) {
        out.add({
          ...base,
          code: 'ETHNIC_MISSING_SUFFIX',
          layer: 'field',
          severity: 'error',
          expected: completed,
          message: `民族缺少“${suffix}”字，应写全称“${completed}”`,
          autoFixable: true,
          fix: { type: 'cellText', fieldKey: field.key, newValue: completed },
        });
        return;
      }
      out.add({
        ...base,
        code: 'ETHNIC_UNKNOWN',
        layer: 'field',
        severity: 'error',
        expected: '56 个民族规范全称（如 汉族、回族、维吾尔族）',
        message: `“${value}”不在 56 个民族字典内`,
        autoFixable: false,
      });
      return;
    }

    case 'political': {
      const allowed = field.allowedValues ?? [];
      if (allowed.includes(value)) {
        out.add({
          ...base,
          code: 'FIELD_OK',
          layer: 'field',
          severity: 'pass',
          expected: allowed.join(' / '),
          message: `「${field.label}」填写规范`,
          autoFixable: false,
        });
        return;
      }
      const canonical = field.aliasMap?.[value];
      if (canonical && allowed.includes(canonical)) {
        out.add({
          ...base,
          code: 'POLITICAL_ALIAS',
          layer: 'field',
          severity: 'error',
          expected: canonical,
          message: `政治面貌应使用标准全称，“${value}”应写为“${canonical}”`,
          autoFixable: true,
          fix: { type: 'cellText', fieldKey: field.key, newValue: canonical },
        });
        return;
      }
      out.add({
        ...base,
        code: 'POLITICAL_INVALID',
        layer: 'field',
        severity: 'error',
        expected: allowed.join(' / '),
        message: `“${value}”不是规范的政治面貌全称`,
        autoFixable: false,
      });
      return;
    }

    case 'yearMonth': {
      checkYearMonthField(pack, field, extraction, out);
      return;
    }

    case 'idCard': {
      const check = checkIdCard(value, pack);
      if (check.valid) {
        out.add({
          ...base,
          code: 'FIELD_OK',
          layer: 'field',
          severity: 'pass',
          expected: 'GB 11643-1999 18 位公民身份号码',
          message: '身份证号长度、地区码、出生日期与校验码均通过',
          autoFixable: false,
        });
        return;
      }
      out.add({
        ...base,
        code: check.failure ?? 'ID_INVALID',
        layer: 'field',
        severity: 'error',
        expected: 'GB 11643-1999 18 位公民身份号码',
        message: check.message ?? '身份证号不合法',
        autoFixable: false,
      });
      return;
    }

    case 'phone': {
      const pattern = new RegExp(pack.phone.pattern);
      if (pattern.test(value.replace(/[\s-]/g, ''))) {
        out.add({
          ...base,
          code: 'FIELD_OK',
          layer: 'field',
          severity: 'pass',
          expected: pack.phone.patternDescription,
          message: `「${field.label}」填写规范`,
          autoFixable: false,
        });
        return;
      }
      out.add({
        ...base,
        code: 'PHONE_INVALID',
        layer: 'field',
        severity: 'error',
        expected: pack.phone.patternDescription,
        message: `“${value}”不是有效手机号（应为 ${pack.phone.patternDescription}）`,
        autoFixable: false,
      });
      return;
    }

    case 'longText': {
      const min = field.minLength ?? 0;
      const length = countMeaningfulChars(value);
      if (length >= min) {
        out.add({
          ...base,
          code: 'FIELD_OK',
          layer: 'field',
          severity: 'pass',
          expected: `不少于 ${min} 字`,
          message: `「${field.label}」共 ${length} 字，满足要求`,
          autoFixable: false,
        });
        return;
      }
      out.add({
        ...base,
        code: 'LONG_TEXT_TOO_SHORT',
        layer: 'field',
        severity: field.minLengthSeverity ?? 'warning',
        expected: `不少于 ${min} 字`,
        message: `「${field.label}」当前 ${length} 字，少于要求的 ${min} 字`,
        autoFixable: false,
      });
      return;
    }

    default:
      return;
  }
}

function checkCrossField(
  pack: RulePack,
  fields: Record<string, FieldExtraction>,
  out: DiagnosticCollector,
): void {
  for (const rule of pack.crossChecks) {
    if (!rule.enabled) continue;
    const source = fields[rule.from];
    const target = fields[rule.to];
    if (!source?.value.trim() || !target?.value.trim()) continue;

    const idCheck = checkIdCard(source.value, pack);
    if (!idCheck.valid) continue; // an invalid ID cannot be trusted as evidence

    if (rule.kind === 'idGender') {
      const actual = target.value.trim();
      if (actual === idCheck.gender) {
        out.add({
          code: 'CROSS_OK',
          layer: 'cross',
          severity: 'pass',
          title: '性别 · 身份证交叉核验',
          fieldKey: rule.to,
          coordinate: target.coordinate,
          location: { tableIndex: target.tableIndex, row: target.row, col: target.col },
          originalValue: actual,
          expected: idCheck.gender,
          message: `身份证第 17 位推算性别为“${idCheck.gender}”，与表内一致`,
          autoFixable: false,
        });
        continue;
      }
      out.add({
        code: 'CROSS_GENDER_MISMATCH',
        layer: 'cross',
        severity: rule.severity,
        title: '性别 · 身份证交叉核验',
        fieldKey: rule.to,
        coordinate: target.coordinate,
        location: { tableIndex: target.tableIndex, row: target.row, col: target.col },
        originalValue: actual,
        expected: idCheck.gender,
        message: `身份证第 17 位为“${source.value.trim()[16]}”，推算性别应为“${idCheck.gender}”，与表内“${actual}”矛盾`,
        autoFixable: false,
      });
      continue;
    }

    if (rule.kind === 'idBirthYearMonth') {
      const parsed = parseYearMonth(target.value.trim(), pack.dates.targetFormat);
      if (!parsed.ok) continue; // format already reported on the field layer
      if (parsed.year === idCheck.birthYear && parsed.month === idCheck.birthMonth) {
        out.add({
          code: 'CROSS_OK',
          layer: 'cross',
          severity: 'pass',
          title: '出生年月 · 身份证交叉核验',
          fieldKey: rule.to,
          coordinate: target.coordinate,
          location: { tableIndex: target.tableIndex, row: target.row, col: target.col },
          originalValue: target.value.trim(),
          expected: idCheck.birth,
          message: `身份证第 7–12 位推算年月为“${idCheck.birth}”，与表内一致`,
          autoFixable: false,
        });
        continue;
      }
      out.add({
        code: 'CROSS_BIRTH_MISMATCH',
        layer: 'cross',
        severity: rule.severity,
        title: '出生年月 · 身份证交叉核验',
        fieldKey: rule.to,
        coordinate: target.coordinate,
        location: { tableIndex: target.tableIndex, row: target.row, col: target.col },
        originalValue: target.value.trim(),
        expected: idCheck.birth,
        message: `身份证第 7–12 位推算年月为“${idCheck.birth}”，与表内“${target.value.trim()}”矛盾`,
        autoFixable: false,
      });
    }
  }
}

/**
 * Explain why a file name cannot match the naming pattern, based on what the
 * form itself contains — never a vague fallback message. Returns `null` when the
 * form content is fine and only the file name is at fault.
 */
function describeFileNameMismatch(
  pack: RulePack,
  fields: Record<string, FieldExtraction>,
  missingFields: { key: string; label: string }[],
): string | null {
  const { tokens, separator } = resolveNaming(pack);
  if (missingFields.length > 0) {
    const names = missingFields.map((item) => `「${item.label}」`).join('、');
    return `表内缺少${names}字段，无法按「${describeTemplate(
      tokens,
      separator,
    )}」模板自动重命名`;
  }

  const studentId = fields.studentId?.value.trim() ?? '';
  const name = fields.name?.value.trim() ?? '';

  if (tokens.includes('studentId')) {
    const { minDigits, maxDigits } = pack.studentId;
    if (!/^\d+$/.test(studentId)) {
      return `表内学号格式不符合命名规范（学号“${studentId}”不是纯数字）`;
    }
    if (studentId.length < minDigits || studentId.length > maxDigits) {
      return `表内学号格式不符合命名规范（学号“${studentId}”为 ${studentId.length} 位，须为 ${minDigits}–${maxDigits} 位）`;
    }
  }
  if (tokens.includes('name')) {
    if (/[-\s]/.test(name)) {
      return `表内姓名格式不符合命名规范（姓名“${name}”含有连字符或空格）`;
    }
    if (name.length < 2 || name.length > 10) {
      return `表内姓名格式不符合命名规范（姓名“${name}”长度须为 2–10 个字符）`;
    }
  }
  return null;
}

function checkFileName(
  pack: RulePack,
  parsed: ParsedDocx,
  fields: Record<string, FieldExtraction>,
  out: DiagnosticCollector,
): string {
  const { tokens, separator } = resolveNaming(pack);
  const proposal = proposeFileName(pack, fields, parsed.paragraphs);
  const suggested = proposal.fileName ?? parsed.fileName;
  const patternDescription = describeTemplate(tokens, separator);
  const pattern = new RegExp(pack.fileName.pattern);

  if (pattern.test(parsed.fileName)) {
    out.add({
      code: 'FILE_NAME_OK',
      layer: 'file',
      severity: 'pass',
      title: '文件命名',
      coordinate: '',
      originalValue: parsed.fileName,
      expected: patternDescription,
      message: '文件名符合命名规范',
      autoFixable: false,
    });
    return suggested;
  }

  const canRename = proposal.fileName !== null && suggested !== parsed.fileName;
  const reason = describeFileNameMismatch(pack, fields, proposal.missingFields);
  const detail = reason ?? '表内学号与姓名均已提取，可按模板自动重命名';
  out.add({
    code: 'FILE_NAME_INVALID',
    layer: 'file',
    severity: 'error',
    title: '文件命名',
    coordinate: '',
    originalValue: parsed.fileName,
    expected: patternDescription,
    message: `文件命名不符合「${patternDescription}」规范：${detail}`,
    autoFixable: canRename,
    fix: canRename ? { type: 'rename', newFileName: suggested } : undefined,
  });
  return suggested;
}

function checkLayout(pack: RulePack, parsed: ParsedDocx, out: DiagnosticCollector): void {
  // Fonts.
  const fontSeverity = severityOf(pack.fonts.severity);
  const whitelist = pack.fonts.whitelist.map((f) => f.toLowerCase());
  const offenders = parsed.fonts.filter((font) => !whitelist.includes(font.toLowerCase()));
  if (fontSeverity) {
    if (offenders.length === 0) {
      out.add({
        code: 'FONT_OK',
        layer: 'layout',
        severity: 'pass',
        title: '字体白名单',
        coordinate: '',
        originalValue: parsed.fonts.join('、') || '（未显式声明字体）',
        expected: `仅允许 ${pack.fonts.whitelist.join('、')}`,
        message: '文档内未出现白名单以外的字体',
        autoFixable: false,
      });
    } else {
      for (const font of offenders) {
        out.add({
          code: 'FONT_NOT_ALLOWED',
          layer: 'layout',
          severity: fontSeverity,
          title: '异常字体',
          coordinate: '',
          originalValue: font,
          expected: `仅允许 ${pack.fonts.whitelist.join('、')}`,
          message: `文档使用了白名单以外的字体“${font}”，打印或报送时可能被替换`,
          autoFixable: false,
        });
      }
    }
  }

  // Pagination.
  const strict = pack.layout?.pageBreakSeverity === 'error';
  const renderedSeverity = strict ? 'error' : severityOf(pack.pagination.renderedPageBreakSeverity);
  const manualInTableSeverity = strict
    ? 'error'
    : severityOf(pack.pagination.manualBreakInTableSeverity);
  const manualInBodySeverity = strict
    ? 'error'
    : severityOf(pack.pagination.manualBreakInBodySeverity);
  let flagged = 0;

  for (const mark of parsed.pageBreaks) {
    const coordinate =
      mark.tableIndex && mark.row && mark.col
        ? `Table ${mark.tableIndex} · R${mark.row}C${mark.col}`
        : mark.tableIndex
          ? `Table ${mark.tableIndex}`
          : '';

    if (mark.kind === 'rendered') {
      if (!mark.inTable || !renderedSeverity) continue;
      flagged += 1;
      out.add({
        code: 'PAGE_BREAK_IN_TABLE',
        layer: 'layout',
        severity: renderedSeverity,
        title: '疑似串页',
        coordinate,
        location:
          mark.tableIndex && mark.row && mark.col
            ? { tableIndex: mark.tableIndex, row: mark.row, col: mark.col }
            : undefined,
        originalValue: mark.context || '（单元格内容为空）',
        expected: '表格应完整位于同一页内',
        message: '该单元格内出现分页标记，表格被拆到两页，属于疑似串页',
        autoFixable: false,
      });
      continue;
    }

    const severity = mark.inTable ? manualInTableSeverity : manualInBodySeverity;
    if (!severity) continue;
    flagged += 1;
    out.add({
      code: mark.inTable ? 'MANUAL_BREAK_IN_TABLE' : 'MANUAL_BREAK_IN_BODY',
      layer: 'layout',
      severity,
      title: mark.inTable ? '表格内手动分页符' : '正文手动分页符',
      coordinate,
      location:
        mark.tableIndex && mark.row && mark.col
          ? { tableIndex: mark.tableIndex, row: mark.row, col: mark.col }
          : undefined,
      originalValue: mark.context || '（段落内容为空）',
      expected: mark.inTable ? '表格内不应插入分页符' : '确认分页位置是否必要',
      message: mark.inTable
        ? '表格单元格内插入了手动分页符，会直接撕裂表格版式'
        : '正文存在手动分页符，请确认是否为有意分页',
      autoFixable: false,
    });
  }

  if (flagged === 0) {
    out.add({
      code: 'PAGINATION_OK',
      layer: 'layout',
      severity: 'pass',
      title: '分页与串页',
      coordinate: '',
      originalValue: `${parsed.pageBreaks.length} 处分页标记`,
      expected: '表格内无分页标记',
      message: '未发现表格被拆分或手动分页符',
      autoFixable: false,
    });
  }

  // Rows locked to an exact height that cannot fit their own text.
  for (const table of parsed.tables) {
    for (const risk of table.rowHeightRisks) {
      const exactPt = (risk.exactTwips / 20).toFixed(1);
      const requiredPt = (risk.requiredTwips / 20).toFixed(1);
      out.add({
        code: 'ROW_HEIGHT_CLIP_RISK',
        layer: 'layout',
        severity: 'warning',
        title: '固定行高裁切风险',
        coordinate: coordinateLabel(table.index, risk.row, risk.col),
        location: { tableIndex: table.index, row: risk.row, col: risk.col },
        originalValue: `固定行高 ${exactPt} pt`,
        expected: `不小于 ${requiredPt} pt`,
        message: `该行被锁定为固定行高（w:hRule="exact"）${exactPt} pt，但单元格内容估算至少需要 ${requiredPt} pt，文字存在被裁切的风险`,
        autoFixable: false,
      });
    }
  }
}

/* ------------------------------------------------------------------ */
/* Entry point                                                         */
/* ------------------------------------------------------------------ */

export function validateDocument(parsed: ParsedDocx, pack: RulePack): ValidationResult {
  const started = performance.now();
  const out = new DiagnosticCollector();
  const fields = extractFields(parsed, pack.fields);

  const suggestedFileName = checkFileName(pack, parsed, fields, out);
  checkLayout(pack, parsed, out);

  for (const field of pack.fields) {
    const extraction = fields[field.key];
    if (!extraction) {
      if (field.required) {
        out.add({
          code: 'FIELD_NOT_FOUND',
          layer: 'field',
          severity: 'error',
          title: field.label,
          fieldKey: field.key,
          coordinate: '',
          originalValue: '',
          expected: `表格中应存在「${field.label}」栏位`,
          message: `未在表格中找到「${field.label}」表头，请确认使用的是标准申请表模板`,
          autoFixable: false,
        });
      }
      continue;
    }
    checkField(pack, field, extraction, out);
  }

  checkCrossField(pack, fields, out);

  const diagnostics = out.all();
  const errorCount = diagnostics.filter((d) => d.severity === 'error').length;
  const warningCount = diagnostics.filter((d) => d.severity === 'warning').length;
  const passCount = diagnostics.filter((d) => d.severity === 'pass').length;
  const autoFixableCount = diagnostics.filter((d) => d.autoFixable && d.fix).length;

  const rawScore =
    pack.scoring.base - errorCount * pack.scoring.errorPenalty - warningCount * pack.scoring.warningPenalty;
  const score = Math.max(0, Math.min(pack.scoring.base, rawScore));

  return {
    fileName: parsed.fileName,
    rulePackId: pack.id,
    diagnostics,
    fields,
    score,
    errorCount,
    warningCount,
    passCount,
    autoFixableCount,
    passed: errorCount === 0,
    suggestedFileName,
    durationMs: Math.max(1, Math.round(performance.now() - started)),
  };
}

/* ------------------------------------------------------------------ */
/* Rule pack import                                                    */
/* ------------------------------------------------------------------ */

const FIELD_KINDS = new Set([
  'text',
  'studentId',
  'gender',
  'ethnic',
  'political',
  'yearMonth',
  'idCard',
  'phone',
  'longText',
]);

const PAGE_BREAK_SEVERITIES: PageBreakSeverity[] = ['error', 'warning'];

function requireString(source: Record<string, unknown>, path: string): string {
  const value = source[path];
  if (typeof value !== 'string' || value.trim() === '') {
    throw new Error(`规则包缺少字符串字段：${path}`);
  }
  return value;
}

function requireArray(source: Record<string, unknown>, path: string): unknown[] {
  const value = source[path];
  if (!Array.isArray(value)) throw new Error(`规则包缺少数组字段：${path}`);
  return value;
}

/** Validate an imported rule pack; throws a readable error when malformed. */
export function assertRulePack(raw: unknown): RulePack {
  if (!raw || typeof raw !== 'object') throw new Error('规则包必须是一个 JSON 对象');
  const source = raw as Record<string, unknown>;

  requireString(source, 'id');
  requireString(source, 'name');
  requireString(source, 'version');

  const fileName = source.fileName as Record<string, unknown> | undefined;
  if (!fileName || typeof fileName !== 'object') throw new Error('规则包缺少 fileName 配置');
  const pattern = requireString(fileName, 'pattern');
  try {
    new RegExp(pattern);
  } catch {
    throw new Error(`fileName.pattern 不是合法正则：${pattern}`);
  }
  requireString(fileName, 'patternDescription');
  requireString(fileName, 'renameTemplate');

  if (fileName.templateTokens !== undefined) {
    const tokens = requireArray(fileName, 'templateTokens');
    if (tokens.length === 0) throw new Error('fileName.templateTokens 不能为空数组');
    for (const token of tokens) {
      if (typeof token !== 'string' || !FILE_NAME_TOKENS.includes(token as FileNameToken)) {
        throw new Error(`fileName.templateTokens 含不支持的字段：${String(token)}`);
      }
    }
  }
  if (
    fileName.separator !== undefined &&
    !FILE_NAME_SEPARATORS.includes(fileName.separator as '-' | '_')
  ) {
    throw new Error('fileName.separator 仅支持 - 或 _');
  }

  const layout = source.layout as Record<string, unknown> | undefined;
  if (layout !== undefined) {
    if (typeof layout !== 'object' || layout === null) throw new Error('规则包 layout 必须为对象');
    const severity = layout.pageBreakSeverity;
    if (
      severity !== undefined &&
      !PAGE_BREAK_SEVERITIES.includes(severity as PageBreakSeverity)
    ) {
      throw new Error(`layout.pageBreakSeverity 必须为 ${PAGE_BREAK_SEVERITIES.join(' / ')} 之一`);
    }
  }

  const fonts = source.fonts as Record<string, unknown> | undefined;
  if (!fonts || typeof fonts !== 'object') throw new Error('规则包缺少 fonts 配置');
  requireArray(fonts, 'whitelist');

  const pagination = source.pagination as Record<string, unknown> | undefined;
  if (!pagination || typeof pagination !== 'object') throw new Error('规则包缺少 pagination 配置');

  const idCard = source.idCard as Record<string, unknown> | undefined;
  if (!idCard || typeof idCard !== 'object') throw new Error('规则包缺少 idCard 配置');
  requireArray(idCard, 'provinceCodes');

  const phone = source.phone as Record<string, unknown> | undefined;
  if (!phone || typeof phone !== 'object') throw new Error('规则包缺少 phone 配置');
  const phonePattern = requireString(phone, 'pattern');
  try {
    new RegExp(phonePattern);
  } catch {
    throw new Error(`phone.pattern 不是合法正则：${phonePattern}`);
  }

  requireArray(source, 'ethnicGroups');

  const fields = requireArray(source, 'fields').map((item, index) => {
    if (!item || typeof item !== 'object') throw new Error(`fields[${index}] 不是对象`);
    const field = item as Record<string, unknown>;
    requireString(field, 'key');
    requireString(field, 'label');
    const kind = requireString(field, 'kind');
    if (!FIELD_KINDS.has(kind)) throw new Error(`fields[${index}].kind 不受支持：${kind}`);
    requireArray(field, 'aliases');
    if (typeof field.required !== 'boolean') throw new Error(`fields[${index}].required 必须为布尔值`);
    return field;
  });

  const fieldKeys = new Set(fields.map((f) => (f as { key: string }).key));
  const crossChecks = requireArray(source, 'crossChecks').map((item, index) => {
    if (!item || typeof item !== 'object') throw new Error(`crossChecks[${index}] 不是对象`);
    const rule = item as Record<string, unknown>;
    const from = requireString(rule, 'from');
    const to = requireString(rule, 'to');
    if (!fieldKeys.has(from) || !fieldKeys.has(to)) {
      throw new Error(`crossChecks[${index}] 引用了不存在的字段：${from} / ${to}`);
    }
    return rule;
  });

  const scoring = source.scoring as Record<string, unknown> | undefined;
  if (!scoring || typeof scoring !== 'object') throw new Error('规则包缺少 scoring 配置');
  for (const key of ['base', 'errorPenalty', 'warningPenalty']) {
    if (typeof scoring[key] !== 'number') throw new Error(`scoring.${key} 必须为数字`);
  }

  const dates = source.dates as Record<string, unknown> | undefined;
  const targetFormat = dates?.targetFormat;
  if (
    typeof targetFormat !== 'string' ||
    !DATE_TARGET_FORMATS.includes(targetFormat as DateTargetFormat)
  ) {
    throw new Error(
      `规则包 dates.targetFormat 必须为 ${DATE_TARGET_FORMATS.join(' / ')} 之一`,
    );
  }

  const studentId = source.studentId as Record<string, unknown> | undefined;
  if (!studentId || typeof studentId !== 'object') throw new Error('规则包缺少 studentId 配置');
  for (const key of ['minDigits', 'maxDigits']) {
    if (typeof studentId[key] !== 'number') throw new Error(`studentId.${key} 必须为数字`);
  }
  requireString(studentId, 'patternDescription');

  const pack: RulePack = {
    ...(source as unknown as RulePack),
    layout: {
      pageBreakSeverity:
        (layout?.pageBreakSeverity as PageBreakSeverity | undefined) ?? 'warning',
    },
    fields: fields as unknown as RulePack['fields'],
    crossChecks: crossChecks as unknown as RulePack['crossChecks'],
  };

  // Re-derive the naming artefacts so an imported pack can never carry a regex
  // that disagrees with its own template.
  const naming = resolveNaming(pack);
  return withNamingTemplate(pack, naming.tokens, naming.separator);
}

/** Alias kept for callers that read better as "validate". */
export const validateRulePack = assertRulePack;

export function parseRulePack(json: string): RulePack {
  let raw: unknown;
  try {
    raw = JSON.parse(json);
  } catch {
    throw new Error('规则包不是合法 JSON');
  }
  return assertRulePack(raw);
}

/** Ensure a pack declares the structured fields v1.2 relies on. */
export function withDefaultLayout(pack: RulePack): RulePack {
  const naming = resolveNaming(pack);
  const normalized = withNamingTemplate(pack, naming.tokens, naming.separator);
  return {
    ...normalized,
    layout: { pageBreakSeverity: pack.layout?.pageBreakSeverity ?? 'warning' },
  };
}
