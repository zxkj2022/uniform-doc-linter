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
import {
  coordinateLabel,
  extractFields,
  extractTemplateBaseline,
  findDetailTables,
  findLabelCells,
  invalidDocxArchive,
  auditBlindLayers,
  probeCoreAuthors,
  probeCustomTrackingProperties,
  probePhotoCells,
  probeRedTemplateHints,
  probeRevisions,
  probeTrailingEmptyParagraphs,
  probeWordStories,
  scanOuterHeaderSlots,
  type RevisionProbe,
} from './docxEngine';
import { descendantElements } from './dom';
import { studentChecks } from './studentChecks';
import { pageChecks } from './pageChecks';
import { pasteChecks } from './pasteChecks';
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
  CellModel,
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
  TemplateBaseline,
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
  const value = extraction.value.trim();
  const target = !pack.dates.locked && pack.dates.targetFormat === 'YYYY.MM' && /^\d{4}年\d{1,2}月$/.test(value)
    ? 'YYYY年MM月' : pack.dates.targetFormat;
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

  const precisionRequired = parsed.irregular === 'hasDay';
  const fixable = field.autoFix !== false && !precisionRequired;
  const fix = fixable
    ? { type: 'cellText' as const, fieldKey: field.key, newValue: parsed.canonical }
    : undefined;

  // 出生年月中的完整斜杠日期按现行表格惯例提示精度，但不主动丢弃已填写的日。
  if (parsed.irregular && !precisionRequired) {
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

  if (precisionRequired) {
    out.add({
      ...base,
      code: 'DATE_IRREGULAR',
      layer: 'field',
      severity: 'error',
      expected: parsed.canonical,
      message: `「${field.label}」只需填写到年月；已填写的具体日期应人工核对后决定是否调整`,
      autoFixable: false,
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

const ETHNIC_ALIASES: Record<string, string> = {
  回民: '回族', 维族: '维吾尔族', 蒙族: '蒙古族', 藏民: '藏族', 鲜族: '朝鲜族',
  汉人: '汉族', 蒙古人: '蒙古族', 满人: '满族', 满洲族: '满族', 哈族: '哈萨克族',
  壮人: '壮族', 苗民: '苗族', 彝人: '彝族', 维吾尔人: '维吾尔族',
};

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
      const alias = ETHNIC_ALIASES[normalized];
      const completed = alias ?? `${normalized}${suffix}`;
      if (pack.ethnicGroups.includes(completed)) {
        out.add({
          ...base,
          code: alias ? 'ETHNIC_ALIAS' : 'ETHNIC_MISSING_SUFFIX',
          layer: 'field',
          severity: 'error',
          expected: completed,
          message: alias ? `“${value}”是俗称，民族全称为“${completed}”` : `民族缺少“${suffix}”字，应写全称“${completed}”`,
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
      const status = value.replace(/\s/g, '');
      if (/^(?:入党积极分子|(?:党员)?发展对象|积极分子|预备)$/.test(status)) {
        const probation = status === '预备';
        out.add({
          ...base, code: 'POLITICAL_INVALID', layer: 'field', severity: 'error', autoFixable: false,
          expected: probation ? '请核实身份，确为预备党员时填写「中共预备党员」' : '请按实际身份填写「共青团员」或「群众」',
          message: probation ? '「预备」不是规范全称，不能据此确定你的政治面貌。'
            : `按学籍和党务规范，「${status}」是入党培养阶段，不属于法定政治面貌。`,
        });
        return;
      }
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

function isReasonLongTextField(field: FieldRule): boolean {
  return field.kind === 'longText' && (
    /reason/i.test(field.key) ||
    /申请理由|申请事由|资助申请理由|家庭经济情况说明|个人实习小结/.test(field.label) ||
    field.aliases.some((alias) => /申请理由|申请事由|资助申请理由|家庭经济情况说明|个人实习小结/.test(alias)) ||
    field.aliases.some((alias) => /reason/i.test(alias))
  );
}

function checkLongTextPunctuation(
  pack: RulePack,
  fields: Record<string, FieldExtraction>,
  out: DiagnosticCollector,
): void {
  for (const field of pack.fields) {
    if (!isReasonLongTextField(field)) continue;
    const extraction = fields[field.key];
    if (!extraction) continue;
    const commaCount = extraction.value.match(/,/g)?.length ?? 0;
    const exclamationCount = extraction.value.match(/!/g)?.length ?? 0;
    if (commaCount === 0 && exclamationCount === 0) continue;

    out.add({
      code: 'LONG_TEXT_PUNCTUATION_STYLE',
      layer: 'field',
      severity: 'warning',
      title: field.label,
      fieldKey: field.key,
      coordinate: extraction.coordinate,
      location: extraction.tc
        ? { tableIndex: extraction.tableIndex, row: extraction.row, col: extraction.col }
        : undefined,
      originalValue: '',
      punctuationCounts: { comma: commaCount, exclamation: exclamationCount },
      expected: '请人工核对中文标点格式',
      message: '该长文本字段中发现英文逗号或感叹号，请人工核对标点格式',
      autoFixable: false,
    });
  }
}

function checkSignatureLabelDots(parsed: ParsedDocx, out: DiagnosticCollector): void {
  const actor = '(?:申请人|学生(?:本人)?|本人|推荐人|辅导员|班主任|院系|学院|学校)?';
  const label = '(?:签名|签字)';
  const extraDots = '(?:·\\s*){2,}';
  const signatureDots = new RegExp(`^(?:${actor}${extraDots}${label}|${extraDots}${actor}${label})$`, 'u');
  for (const { index: tableIndex, rows } of parsed.tables) {
    for (const cells of rows) {
      for (const cell of cells) {
        if (cell.continuation || !signatureDots.test(cell.text.replace(/[\s：:（）()]/g, ''))) continue;
        out.add({
          code: 'SIGNATURE_LABEL_EXTRA_DOTS',
          layer: 'field',
          severity: 'warning',
          title: '签名标签间隔符',
          coordinate: coordinateLabel(tableIndex, cell.row, cell.col),
          location: { tableIndex, row: cell.row, col: cell.col },
          originalValue: '',
          expected: '签名标签前仅保留一个间隔号或按模板格式填写',
          message: '签名标签前出现连续多个间隔号“·”，请人工核对并按模板格式调整',
          autoFixable: false,
        });
      }
    }
  }
}

function checkAcademicYearDashStyle(parsed: ParsedDocx, out: DiagnosticCollector): void {
  const yearRange = /(?<!\d)(19\d{2}|20\d{2}|2100)(－|-)(19\d{2}|20\d{2}|2100)(?!\d)/g;
  const academicCue = /学年(?:度)?|年度/;
  const candidates: { startYear: number; endYear: number; separator: string; coordinate: string; location?: Diagnostic['location'] }[] = [];

  for (const [index, text] of parsed.paragraphs.entries()) {
    if (!academicCue.test(text)) continue;
    for (const match of text.matchAll(yearRange)) {
      const startYear = Number(match[1]);
      const endYear = Number(match[3]);
      if (endYear === startYear + 1) {
        candidates.push({ startYear, endYear, separator: match[2], coordinate: `正文第 ${index + 1} 段` });
      }
    }
  }

  for (const { index: tableIndex, rows } of parsed.tables) {
    for (const cells of rows) {
      if (!academicCue.test(cells.map((cell) => cell.text).join(' '))) continue;
      for (const cell of cells) {
        if (cell.continuation) continue;
        for (const match of cell.text.matchAll(yearRange)) {
          const startYear = Number(match[1]);
          const endYear = Number(match[3]);
          if (endYear === startYear + 1) {
            candidates.push({
              startYear,
              endYear,
              separator: match[2],
              coordinate: coordinateLabel(tableIndex, cell.row, cell.col),
              location: { tableIndex, row: cell.row, col: cell.col },
            });
          }
        }
      }
    }
  }

  const conflict = candidates.find((candidate) =>
    candidates.some((other) =>
      other.startYear === candidate.startYear &&
      other.endYear === candidate.endYear &&
      other.separator !== candidate.separator,
    ),
  );
  if (!conflict) return;

  out.add({
    code: 'ACADEMIC_YEAR_DASH_MIXED',
    layer: 'field',
    severity: 'warning',
    title: '学年连字符格式不统一',
    coordinate: conflict.coordinate,
    location: conflict.location,
    originalValue: '',
    expected: '同一学年范围统一使用全角或半角连字符',
    message: '正文或表格标题中的同一学年范围混用了全角与半角连字符，请人工核对并统一格式',
    autoFixable: false,
  });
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
      if (actual !== '男' && actual !== '女') continue;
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
        message: `身份证第 17 位为“${source.value.replace(/\s/g, '')[16]}”，推算性别应为“${idCheck.gender}”，与表内“${actual}”矛盾`,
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

function checkTemplate(parsed: ParsedDocx, baseline: TemplateBaseline, out: DiagnosticCollector): void {
  const current = extractTemplateBaseline(parsed);
  const base = { layer: 'layout', severity: 'error', autoFixable: false } as const;
  if (baseline.tables.length !== current.tables.length) {
    out.add({ ...base, code: 'TEMPLATE_TABLE_COUNT', title: '表格数量与原表不符', coordinate: '',
      originalValue: `${current.tables.length} 个表格`, expected: `${baseline.tables.length} 个表格`,
      message: `空表有 ${baseline.tables.length} 个表格，当前有 ${current.tables.length} 个，请核对是否增删了整张表。` });
  }
  baseline.tables.forEach((original, index) => {
    const actual = current.tables[index];
    if (!actual) return;
    const tableIndex = index + 1;
    const coordinate = `表 ${tableIndex}`;
    const shape = (table: typeof original) => `${table.rowCount} 行 ${table.columnCount} 列`;
    if (actual.rowCount !== original.rowCount || actual.columnCount !== original.columnCount) {
      out.add({ ...base, code: 'TEMPLATE_DIMENSIONS', title: '表格行列数与原表不符', coordinate,
        originalValue: shape(actual), expected: shape(original),
        message: `${coordinate} 原为 ${shape(original)}，当前为 ${shape(actual)}。` });
      return;
    }
    const changed = original.mergeLayout.findIndex((layout, row) => actual.mergeLayout[row] !== layout);
    if (changed !== -1) {
      out.add({ ...base, code: 'TEMPLATE_MERGES', title: '合并单元格与原表不符', coordinate,
        originalValue: '合并方式变化', expected: '保留原表合并方式',
        message: `${coordinate} 从第 ${changed + 1} 行起出现单元格合并或拆分变化。` });
      return;
    }
    for (const { row, col, text } of original.headers) {
      const value = parsed.tables[index].matrix[row - 1]?.[col - 1]?.text ?? '';
      if (value.replace(/\s+/g, '') === text) continue;
      out.add({ ...base, code: 'TEMPLATE_HEADER_CHANGED', title: '表头文字与原表不符',
        coordinate: coordinateLabel(tableIndex, row, col), location: { tableIndex, row, col },
        originalValue: value || '（空白）', expected: text,
        message: `原表表头为“${text}”，当前为“${value || '空白'}”。` });
    }
  });
}

function checkLayout(pack: RulePack, parsed: ParsedDocx, out: DiagnosticCollector, baseline?: TemplateBaseline): void {
  if (baseline) checkTemplate(parsed, baseline, out);
  const fontSeverity = severityOf(pack.fonts.severity);
  const allowed = [...new Set([...pack.fonts.whitelist, ...(baseline?.fonts ?? [])])];
  const whitelist = allowed.map((f) => f.toLowerCase());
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
        expected: `仅允许 ${allowed.join('、')}`,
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
          expected: `仅允许 ${allowed.join('、')}`,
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
      const original = baseline?.tables[table.index - 1]?.exactRows.find((r) => r.row === risk.row);
      if (original?.twips === risk.exactTwips && original.requiredTwips >= risk.requiredTwips) continue;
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
/* v1.4 · 4 类校园隐形雷区                                             */
/* ------------------------------------------------------------------ */

/** 一寸 / 二寸证件照的合理宽高比区间（5:7 ≈ 0.714）。 */
export const PHOTO_ASPECT_MIN = 0.55;
export const PHOTO_ASPECT_MAX = 0.92;

/** 未勾选方框与已选符号。 */
const UNCHECKED_BOX = /[□☐]/g;
const CHECKED_MARK = /[☑☒■√✓✔\u2705]/;
/** 一个勾选选项 = 一个方框 + 可选标签。 */
const CHECKBOX_OPTION = /([□☐☑☒■√✓✔\u2705])(\s*[^\s□☐☑☒■√✓✔\u2705]*)/g;

/** 模板里没删干净的占位废话。 */
export const PLACEHOLDER_RULES: readonly { re: RegExp; reason: string }[] = [
  {
    re: /[（(][^）)]{0,60}(此处|简述|填写|不少于|不得少于|请写|如实填写)[^）)]{0,60}[）)]/g,
    reason: '括号里的模板提示语没删干净',
  },
  { re: /(?:请)?点击(?:此处|这里)(?:或轻触此处)?输入(?:文字|文本|内容)?[。.]?|此处不少于\s*\d*\s*字?|[（(]\s*可另附页\s*[）)]/g, reason: '仍有模板输入提示' },
  { re: /202[XxＸｘ]年(?:[xXＸｘ_ ]+月(?:[xXＸｘ_ ]+日)?)?/g, reason: '年份仍是模板示例' },
  { re: /(请填写|此处填写|此处简述|请在此处)[^。\n]{0,40}/g, reason: '模板提示语没删干净' },
  { re: /(?:^|[\s，,。；;])如[：:][^\n。；;]{0,20}/g, reason: '示例文字「如：…」没换成真实内容' },
  { re: /(?:^|[\s，,。；;])例[：:][^\n。；;]{0,20}/g, reason: '示例文字「例：…」没换成真实内容' },
  { re: /[xX]{3,}/g, reason: '占位符 XXX 没换成真实内容' },
  { re: /\d{2,4}_+年/g, reason: '年份没填完（如 202_年）' },
  { re: /_{2,}年\s*_{2,}月/g, reason: '落款年月没填完' },
];

/** 把命中的占位废话清掉，保留学生自己写的正文。 */
export function stripPlaceholderText(value: string): string {
  let out = value;
  for (const rule of PLACEHOLDER_RULES) out = out.replace(rule.re, '');
  return out
    .replace(/[（(]\s*[）)]/g, '')
    .replace(/[ \t]{2,}/g, ' ')
    .replace(/^[ \t，,、；;]+/, '')
    .trim();
}

/** 单元格内每个勾选选项的标签，按出现顺序。 */
export function parseCheckboxOptions(text: string): string[] {
  const labels: string[] = [];
  for (const match of text.matchAll(CHECKBOX_OPTION)) labels.push(match[2].trim());
  return labels;
}

/** 勾选第 `index` 个选项，其余全部复位为 `□`。 */
export function applyCheckboxChoice(text: string, index: number): string {
  let cursor = -1;
  return text.replace(CHECKBOX_OPTION, (_match, _mark: string, rest: string) => {
    cursor += 1;
    return `${cursor === index ? '☑' : '□'}${rest}`;
  });
}

/** 签字 / 盖章栏整行不参与内容扫描。 */
const SIGNATURE_ROW = /签字|盖章|签名|印章/;

/** 规则包没声明的日期栏位，用关键字兜底定位。 */
const ENROLLMENT_ALIASES = ['入学时间', '入学年月', '入校时间'];
const GRADUATION_ALIASES = ['毕业时间', '毕业年月', '预计毕业时间', '预计毕业年月'];
const LEAGUE_ALIASES = ['入团时间', '入团年月'];
const BIRTH_ALIASES = ['出生年月', '出生日期'];

function collectScannableCells(
  parsed: ParsedDocx,
  pack: RulePack,
): { cell: CellModel; tableIndex: number }[] {
  const labelCells = new Set<Element>(findLabelCells(parsed.tables, pack.fields).map((h) => h.cell.tc));
  const photoCells = new Set<Element>(probePhotoCells(parsed).map((probe) => probe.tc));
  const out: { cell: CellModel; tableIndex: number }[] = [];

  for (const table of parsed.tables) {
    for (const cells of table.rows) {
      if (cells.some((cell) => SIGNATURE_ROW.test(cell.text))) continue;
      for (const cell of cells) {
        if (cell.continuation) continue;
        if (labelCells.has(cell.tc) || photoCells.has(cell.tc)) continue;
        out.push({ cell, tableIndex: table.index });
      }
    }
  }
  return out;
}

function checkPhotoCells(pack: RulePack, parsed: ParsedDocx, out: DiagnosticCollector): void {
  const labelCells = new Set<Element>(findLabelCells(parsed.tables, pack.fields).map((h) => h.cell.tc));
  const valueCells = new Set<Element>();
  for (const field of Object.values(extractFields(parsed, pack.fields))) {
    if (field.tc) valueCells.add(field.tc);
  }

  for (const probe of probePhotoCells(parsed)) {
    if (labelCells.has(probe.tc) || valueCells.has(probe.tc)) continue;
    const location = { tableIndex: probe.tableIndex, row: probe.row, col: probe.col };

    if (!probe.hasImage || probe.residualPrompt) {
      out.add({
        code: 'PHOTO_MISSING',
        layer: 'layout',
        severity: 'warning',
        title: '证件照',
        coordinate: probe.coordinate,
        location,
        originalValue: probe.text || '（空）',
        expected: '单元格内插入一寸免冠证件照',
        message: '照片格内没有图片节点（或仍残留“粘贴一寸免冠近照”提示文字）',
        autoFixable: false,
      });
    }
  }

  const oversized = new Set<string>();
  for (const { partPath, byteLength, cx, cy, location } of parsed.images) {
    const coordinate = location ? coordinateLabel(location.tableIndex, location.row, location.col) : '';
    const base = { layer: 'layout', severity: 'warning', coordinate, location, autoFixable: false } as const;
    if (byteLength > 1024 * 1024 && !oversized.has(partPath)) {
      oversized.add(partPath);
      const size = `${(byteLength / 1024 ** 2).toFixed(2)} MB`;
      out.add({
        ...base, code: 'PHOTO_TOO_LARGE', title: '嵌入图片体积过大',
        originalValue: size, expected: '单张图片建议不超过 1 MB',
        message: `这张图片占 ${size}，可能导致整份表格超过上传限制。`,
      });
    }
    if (cx <= 0 || cy <= 0) continue;
    const aspect = cx / cy;
    if (aspect < PHOTO_ASPECT_MIN || aspect > PHOTO_ASPECT_MAX) {
      out.add({
        ...base, code: 'PHOTO_ASPECT_DISTORTED', title: '证件照比例',
        originalValue: `宽高比 ${aspect.toFixed(2)}`,
        expected: `5:7 左右（${PHOTO_ASPECT_MIN}–${PHOTO_ASPECT_MAX}）`,
        message: `照片宽高比为 ${aspect.toFixed(2)}，明显偏离一寸证件照的 5:7 比例`,
      });
    }
    const width = cx / 36000;
    const height = cy / 36000;
    if (width < 15 || height < 20 || width > 50 || height > 60) {
      const size = `${width.toFixed(1)} × ${height.toFixed(1)} mm`;
      out.add({
        ...base, code: 'PHOTO_SIZE_ABNORMAL', title: '证件照显示尺寸异常',
        originalValue: size, expected: '一寸约 25 × 35 mm，二寸约 35 × 49 mm',
        message: `图片打印尺寸为 ${size}。若为证件照，请按通知核实照片大小。`,
      });
    }
  }
}

function checkPlaceholderResidual(
  parsed: ParsedDocx,
  pack: RulePack,
  out: DiagnosticCollector,
): void {
  for (const { cell, tableIndex } of collectScannableCells(parsed, pack)) {
    const value = cell.text.trim();
    if (!value) continue;
    const hit = PLACEHOLDER_RULES.find((rule) => new RegExp(rule.re.source).test(value));
    if (!hit) continue;

    const cleaned = stripPlaceholderText(value);
    // 已填写表的「班级 XXX」沿用原有手动补填规则。其他占位语要求同格有学生正文。
    const table = parsed.tables[tableIndex - 1];
    const classPending = /^x{3,}$/i.test(value) && table.rows[cell.row - 1].some((item) => item.text.trim() === '班级')
      && table.rows.flat().some((item) => /^\d{8,18}$/.test(item.text));
    const content = cleaned.replace(/[（(][^）)]*[）)]/g, '').replace(/[\s，。；：:、_（）()×-]/g, '');
    if (!classPending) {
      if (!content || /(?:填报|填写|说明|签字|盖章|签名|不超过|要求|如有|^请|^注|^\[|年月日$|^[Xx]族$|^[Xx年月日]+$)/.test(content)) continue;
      if (/^(?:姓名|班级|户口|专业|申请理由|备注|主要事迹|日期|个人简历|自我鉴定|个人陈述|.*(?:情况|意见|记录|理由|信息|专业|总人数|来源类型))$/.test(content)) continue;
      if (/[Xx]{2,}|例如|格式如|按时间|[如例][：:]|只可选择/.test(value.replace(/[（(][^）)]*[）)]/g, '')) || /只可选择/.test(value)) continue;
      if (/^(?:[年月日]|\d{1,2}[月日]|[XxＸｘ]+[月日])+$/.test(content)) continue;
    }
    const coordinate = coordinateLabel(tableIndex, cell.row, cell.col);
    const location = { tableIndex, row: cell.row, col: cell.col };
    const canClean = cleaned !== value && cleaned !== '' && !/202[XxＸｘ]年/.test(value) && !cleaned.includes('\n');

    out.add({
      code: 'PLACEHOLDER_RESIDUAL',
      layer: 'field',
      severity: 'warning',
      title: '模板提示未删净',
      coordinate,
      location,
      originalValue: value,
      expected: cleaned || '填写真实内容',
      message: `${hit.reason}：${value.slice(0, 40)}`,
      autoFixable: canClean,
      fix: canClean
        ? { type: 'cellTextAt', tableIndex, row: cell.row, col: cell.col, newValue: cleaned }
        : undefined,
    });
  }
}

function checkCheckboxes(parsed: ParsedDocx, out: DiagnosticCollector): void {
  const check = (value: string, coordinate: string, location?: Diagnostic['location']): void => {
    const boxes = value.match(UNCHECKED_BOX)?.length ?? 0;
    if (boxes < 2 || CHECKED_MARK.test(value)) return;

    const options = parseCheckboxOptions(value).map((label, i) => label || `选项 ${i + 1}`);
    out.add({
      code: 'CHECKBOX_UNSELECTED',
      layer: 'field',
      severity: 'warning',
      title: '勾选框未勾选',
      coordinate,
      location,
      originalValue: value,
      expected: `在 ${options.join(' / ')} 中勾选一项`,
      message: `${location ? '该格' : '该段'}有 ${boxes} 个方框，但一个都没勾`,
      autoFixable: false,
    });
  };

  for (const { index: tableIndex, rows } of parsed.tables) {
    for (const cells of rows) {
      for (const { text, row, col, continuation } of cells) {
        if (!continuation) check(text, coordinateLabel(tableIndex, row, col), { tableIndex, row, col });
      }
    }
  }
  parsed.paragraphs.forEach((text, index) => check(text, `正文第 ${index + 1} 段`));
}

/** 用关键字找一处「标签 → 值」单元格，规则包没声明该字段时也能用。 */
function probeLabeledCell(
  parsed: ParsedDocx,
  aliases: string[],
): FieldExtraction | null {
  const extracted = extractFields(parsed, [
    { key: 'probe', label: aliases[0], aliases, required: false, kind: 'text' },
  ]);
  const hit = extracted.probe;
  return hit && hit.value.trim() ? hit : null;
}

function yearMonthOf(
  extraction: FieldExtraction | null,
  target: DateTargetFormat,
): { year: number; month: number } | null {
  if (!extraction) return null;
  const parsed = parseYearMonth(extraction.value.trim(), target);
  return parsed.ok ? { year: parsed.year, month: parsed.month } : null;
}

function monthIndex(value: { year: number; month: number }): number {
  return value.year * 12 + value.month;
}

/** 只取完整标签旁的值，避免把「高中毕业时间」或填表示例当成本次学业的日期。 */
function studyField(parsed: ParsedDocx, aliases: string[]) {
  const labelOf = (cell: CellModel) => cell.text.replace(/\s/g, '').replace(/[：:]$/, '');
  const isStudyLabel = (cell: CellModel) => {
    const text = labelOf(cell);
    return ENROLLMENT_ALIASES.includes(text) || GRADUATION_ALIASES.includes(text);
  };
  for (const { index: tableIndex, rows, matrix } of parsed.tables) {
    for (const row of rows) {
      for (const [index, label] of row.entries()) {
        if (label.continuation || !aliases.includes(labelOf(label))) continue;
        // 两个日期栏并排作表头时只读正下方，否则只读紧邻的值，不跳过空格。
        const right = row[index + 1];
        const left = row[index - 1];
        const stacked = !right || isStudyLabel(right) || (left && isStudyLabel(left));
        const cell = stacked ? matrix[label.row - 1 + label.rowSpan]?.[label.col - 1] : right;
        if (!cell || cell.continuation || (stacked && cell.col !== label.col)) continue;
        return { value: cell.text.trim(), location: { tableIndex, row: cell.row, col: cell.col } };
      }
    }
  }
  const slot = scanOuterHeaderSlots(parsed).find((item) => item.filled && aliases.includes(item.label));
  if (!slot) return null;
  const { tableIndex, row, col } = slot;
  return { value: slot.value, location: slot.kind === 'inlineCell' ? { tableIndex, row, col } : undefined };
}

function studyDate(value: string, target: DateTargetFormat) {
  const text = value.replace(/\s/g, '');
  const year = text.match(/^(19\d{2}|20\d{2}|2100)年?$/);
  if (year) return { year: Number(year[1]), month: null };
  const date = parseYearMonth(text, target);
  if (!date.ok) return null;
  if (date.irregular === 'hasDay') {
    const day = Number(text.match(/(\d{1,2})日?$/)?.[1]);
    if (!isRealDate(date.year, date.month, day)) return null;
  }
  return date;
}

function checkStudySpan(
  parsed: ParsedDocx,
  pack: RulePack,
  fields: Record<string, FieldExtraction>,
  out: DiagnosticCollector,
): void {
  const enrollment = studyField(parsed, ENROLLMENT_ALIASES);
  if (!enrollment) return;
  const start = studyDate(enrollment.value, pack.dates.targetFormat);
  if (!start) return;
  const graduation = studyField(parsed, GRADUATION_ALIASES);
  if (!graduation) return;
  const end = studyDate(graduation.value, pack.dates.targetFormat);
  if (!end) return;

  const { location } = graduation;
  const evidence = {
    severity: 'warning',
    coordinate: location ? coordinateLabel(location.tableIndex, location.row, location.col) : '表外抬头',
    location,
    originalValue: `入学 ${enrollment.value} → 毕业 ${graduation.value}`,
    autoFixable: false,
  } as const;
  const yearDiff = end.year - start.year;
  // 明确填了学制和两端月份时，优先保留原有的精确跨度提醒，只报一次。
  const years = Number(fields.studyLength?.value.trim().match(/^(\d+(?:\.\d+)?)\s*(?:年制?)?$/)?.[1]);
  if (pack.features?.graduateDeep && years > 0 && start.month !== null && end.month !== null) {
    const span = yearDiff * 12 + end.month - start.month;
    if (Math.abs(span - years * 12) > 12) {
      out.add({
        ...evidence,
        code: 'STUDY_SPAN_MISMATCH',
        layer: 'field',
        title: '学制与在读跨度',
        expected: `学制 ${years} 年`,
        message: `入学到毕业跨度 ${Math.round(span / 12 * 10) / 10} 年，与学制 ${years} 年不符`,
      });
      return;
    }
  }
  if (yearDiff >= 2 && yearDiff <= 6) return;
  out.add({
    ...evidence,
    code: 'STUDY_SPAN_OUT_OF_RANGE',
    layer: 'cross',
    title: '请核对入学与毕业年份',
    expected: '毕业年份通常比入学年份晚 2–6 年（含）',
    message: `入学年份为 ${start.year} 年，毕业年份为 ${end.year} 年。两者通常相隔 2–6 年，如有特殊安排请以学校规定为准。`,
  });
}

function checkSignatureDateSpacing(parsed: ParsedDocx, out: DiagnosticCollector): void {
  const dateMarker = /(?<![0-9０-９])年([ \t]*)月([ \t]*)日(?![0-9０-９])\s*$/;
  const signatureContext = /落款|签名|签字|推荐人|推荐意见|院系意见|学院意见|学校意见|公章|盖章/;
  const signatureLabel = /^(?:落款(?:日期)?|(?:申请人|学生(?:本人)?|本人|推荐人|辅导员|班主任|院系|学院|学校)?(?:签名|签字)|推荐人(?:意见)?|院系意见|学院意见|学校意见|(?:院系|学院|学校)?意见(?:公章)?|公章|盖章|(?:申请人|学生|本人|推荐人|辅导员|班主任|院系|学院|学校)(?:签名|签字)?日期)$/;

  for (const { index: tableIndex, rows } of parsed.tables) {
    for (const cells of rows) {
      for (const cell of cells) {
        if (cell.continuation) continue;
        const neighboringLabel = cells.some((candidate) => {
          if (candidate === cell || Math.abs(candidate.col - cell.col) > 1) return false;
          const label = candidate.text.replace(/[\s：:（）()]/g, '');
          return signatureLabel.test(label)
            || /推荐人.{0,16}(?:签名|签字)/.test(label)
            || /^(?:院系|学院|学校).*意见/.test(label);
        });
        for (const line of cell.text.split('\n')) {
          const match = dateMarker.exec(line);
          if (!match || (!signatureContext.test(line) && !neighboringLabel)) continue;
          if (/[0-9０-９][ \t]*$/.test(line.slice(0, match.index))) continue;

          const coordinate = coordinateLabel(tableIndex, cell.row, cell.col);
          const location = { tableIndex, row: cell.row, col: cell.col };
          const hasTab = cell.text.includes('\t');
          if (hasTab) {
            out.add({
              code: 'SIGNATURE_DATE_TAB_REVIEW',
              layer: 'field',
              severity: 'warning',
              title: '落款日期请检查打印预览',
              coordinate,
              location,
              originalValue: match[0].trim(),
              expected: '检查打印预览，确认日期之间留有手写填写位置',
              message: '该落款日期使用了制表符，屏幕文本无法据此判断打印后的手写空位；请检查打印预览确认留白。',
              autoFixable: false,
            });
            break;
          }

          if (match[1].length >= 2 && match[2].length >= 2) continue;
          out.add({
            code: 'SIGNATURE_DATE_SPACE_MISSING',
            layer: 'field',
            severity: 'warning',
            title: '落款日期未留手写空位',
            coordinate,
            location,
            originalValue: match[0].trim(),
            expected: '“年”和“月”以及“月”和“日”之间各留至少 2 个空格',
            message: '落款日期未留手写空位：日期字段中的“年、月、日”间隔不足，打印后可能没有填写年月日的位置。',
            autoFixable: false,
          });
          break;
        }
      }
    }
  }
}

function checkTimeline(
  pack: RulePack,
  parsed: ParsedDocx,
  fields: Record<string, FieldExtraction>,
  out: DiagnosticCollector,
): void {
  const target = pack.dates.targetFormat;
  checkStudySpan(parsed, pack, fields, out);

  const birthExtraction = fields.birthYearMonth ?? probeLabeledCell(parsed, BIRTH_ALIASES);
  let birth = yearMonthOf(birthExtraction, target);
  if (!birth) {
    const idCheck = fields.idCard?.value ? checkIdCard(fields.idCard.value, pack) : null;
    if (idCheck?.valid) birth = { year: idCheck.birthYear, month: idCheck.birthMonth };
  }
  if (!birth) return;

  const enrollmentExtraction = fields.enrollmentDate ?? probeLabeledCell(parsed, ENROLLMENT_ALIASES);
  const leagueExtraction = fields.leagueJoinDate ?? probeLabeledCell(parsed, LEAGUE_ALIASES);

  const compare = (
    extraction: FieldExtraction | null,
    minYears: number,
    label: string,
  ): void => {
    const value = yearMonthOf(extraction, target);
    if (!extraction || !value) return;
    if (monthIndex(value) - monthIndex(birth) >= minYears * 12) return;
    out.add({
      code: 'TIMELINE_INCONSISTENT',
      layer: 'cross',
      severity: 'error',
      title: `${label} · 时间线核验`,
      fieldKey: extraction.key === 'probe' ? undefined : extraction.key,
      coordinate: extraction.coordinate,
      location: { tableIndex: extraction.tableIndex, row: extraction.row, col: extraction.col },
      originalValue: extraction.value.trim(),
      expected: `不早于出生年月后 ${minYears} 年`,
      message: `「${label}」早于出生年月 + ${minYears} 年，时间线明显倒挂`,
      autoFixable: false,
    });
  };

  compare(enrollmentExtraction, 14, '入学时间');
  compare(leagueExtraction, 11, '入团时间');

  // 跨年旧表：填表 / 落款日期早于入学时间，或比当前年份早 1 年以上。
  const applied = probeLabeledCell(parsed, [
    '填表日期',
    '申请日期',
    '落款日期',
    '填表时间',
    '申请时间',
    '落款年月',
  ]);
  const appliedDate = yearMonthOf(applied, target);
  if (!applied || !appliedDate) return;

  const enrollment = yearMonthOf(enrollmentExtraction, target);
  const now = new Date();
  const earlierThanEnrollment = enrollment ? monthIndex(appliedDate) < monthIndex(enrollment) : false;
  const staleByYear = now.getFullYear() - appliedDate.year >= 1;
  if (!earlierThanEnrollment && !staleByYear) return;

  const current = formatYearMonth(now.getFullYear(), now.getMonth() + 1, target);
  out.add({
    code: 'STALE_APPLICATION_DATE',
    layer: 'cross',
    severity: 'warning',
    title: '填表 / 落款日期',
    coordinate: applied.coordinate,
    location: { tableIndex: applied.tableIndex, row: applied.row, col: applied.col },
    originalValue: applied.value.trim(),
    expected: current,
    message: earlierThanEnrollment
      ? `填表日期「${applied.value.trim()}」早于入学时间，疑似沿用了学长旧表`
      : `填表日期「${applied.value.trim()}」比当前年份早 ${now.getFullYear() - appliedDate.year} 年，疑似旧表没改底部年份`,
    autoFixable: true,
    fix: {
      type: 'cellTextAt',
      tableIndex: applied.tableIndex,
      row: applied.row,
      col: applied.col,
      newValue: current,
    },
  });
}

/* ------------------------------------------------------------------ */
/* v1.5.1 · 净表黑科技 / 复杂结构 / 场景深度校验                        */
/* ------------------------------------------------------------------ */

function bodyOf(parsed: ParsedDocx): Element | null {
  const root = parsed.document.documentElement;
  if (!root) return null;
  return descendantElements(root, 'body')[0] ?? null;
}

function checkRevisions({ insertions, deletions }: RevisionProbe, out: DiagnosticCollector): void {
  if (!insertions && !deletions) return;
  out.add({
    code: 'TRACK_CHANGES_UNACCEPTED',
    layer: 'layout',
    severity: 'error',
    title: '修订痕迹未接受',
    coordinate: '',
    originalValue: `插入 ${insertions} 处 / 删除 ${deletions} 处`,
    expected: '文档中不含任何未接受的修订',
    message: `文档里还留着 ${insertions + deletions} 处修订记录，收件人可以查看修改历史`,
    autoFixable: true,
    fix: { type: 'docxOp', op: { kind: 'acceptRevisions' } },
  });
}

/** 文末隐藏空行 / 未接受修订 / 模板红字说明——提交前必须净表。 */
function checkCleanTable(parsed: ParsedDocx, out: DiagnosticCollector): void {
  const body = bodyOf(parsed);
  if (!body) return;

  const trailing = probeTrailingEmptyParagraphs(body);
  if (trailing.paragraphs.length >= 2 || trailing.pageBreaks > 0) {
    out.add({
      code: 'TRAILING_EMPTY_PARAGRAPHS',
      layer: 'layout',
      severity: 'warning',
      title: '文末隐藏空行',
      coordinate: '',
      originalValue: `${trailing.paragraphs.length} 个空段落${
        trailing.pageBreaks > 0 ? ` + ${trailing.pageBreaks} 个分页符` : ''
      }`,
      expected: '文末只保留一个压扁到 1pt 的段落',
      message: `正文末尾有 ${trailing.paragraphs.length} 个空段落${
        trailing.pageBreaks > 0 ? '，还带着无意义的分页符' : ''
      }，打印时会多出一张白纸`,
      autoFixable: true,
      fix: { type: 'docxOp', op: { kind: 'compressTrailingEmptyParagraphs' } },
    });
  }

  checkRevisions(probeRevisions(body), out);

  const redHits = probeRedTemplateHints(body);
  if (redHits.length > 0) {
    out.add({
      code: 'RED_TEMPLATE_HINT_RESIDUAL',
      layer: 'layout',
      severity: 'warning',
      title: '模板红字填表说明',
      coordinate: '',
      originalValue: redHits.map((hit) => hit.text).join('；').slice(0, 60),
      expected: '正文与填表区不含模板红字说明',
      message: `还有 ${redHits.length} 处红字填表说明没删干净`,
      autoFixable: true,
      fix: { type: 'docxOp', op: { kind: 'clearRedTemplateHints' } },
    });
  }
}

/** 表外抬头段 & 单格内联冒号键值里的空槽。 */
function checkOuterHeader(parsed: ParsedDocx, out: DiagnosticCollector): void {
  const seen = new Set<string>();
  for (const slot of scanOuterHeaderSlots(parsed)) {
    if (slot.filled) continue;
    const key = `${slot.kind}|${slot.paragraphIndex}|${slot.tableIndex}|${slot.row}|${slot.col}|${slot.label}`;
    if (seen.has(key)) continue;
    seen.add(key);

    const isCell = slot.kind === 'inlineCell';
    out.add({
      code: 'OUTER_HEADER_UNFILLED',
      layer: 'field',
      severity: 'warning',
      title: `表外抬头 · ${slot.label}`,
      coordinate: isCell ? coordinateLabel(slot.tableIndex, slot.row, slot.col) : '',
      location: isCell
        ? { tableIndex: slot.tableIndex, row: slot.row, col: slot.col }
        : undefined,
      originalValue: slot.raw,
      expected: `补全「${slot.label}」`,
      message: `「${slot.label}」还没填（残留下划线或空白年月日）`,
      autoFixable: false,
      fix: isCell
        ? undefined
        : {
            type: 'docxOp',
            op: { kind: 'setParagraphText', paragraphIndex: slot.paragraphIndex, newText: '' },
          },
    });
  }
}

const KEY_COLUMN_SKIP = /备注|说明|意见|签字|盖章|照片|序号/;
const AMOUNT_COLUMN = /金额|预算|经费|支出|收入/;
const TEAM_ID_COLUMN = /学号/;

const DETAIL_KIND_LABEL: Record<string, string> = {
  family: '家庭成员',
  team: '团队成员',
  resume: '个人简历',
  budget: '经费预算',
};

interface MonthPoint {
  year: number;
  month: number;
}

const MONTH_TOKEN = /(\d{4})\s*[.年\-/]\s*(\d{1,2})/g;

function parseMonthPoints(raw: string): MonthPoint[] {
  const points: MonthPoint[] = [];
  for (const match of raw.matchAll(MONTH_TOKEN)) {
    const year = Number.parseInt(match[1], 10);
    const month = Number.parseInt(match[2], 10);
    if (month >= 1 && month <= 12) points.push({ year, month });
  }
  return points;
}

function parseAmount(raw: string): number | null {
  const cleaned = raw.replace(/[¥￥元,，\s]/g, '');
  if (!/^-?\d+(\.\d+)?$/.test(cleaned)) return null;
  return Number.parseFloat(cleaned);
}

function formatAmount(value: number): string {
  return String(Math.round(value * 100) / 100);
}

/** 纵向多行明细子表：半截记录 / 团队学号 / 简历断档 / 预算加总。 */
function checkDetailTables(
  parsed: ParsedDocx,
  pack: RulePack,
  out: DiagnosticCollector,
): void {
  for (const detail of findDetailTables(parsed)) {
    const table = parsed.tables.find((item) => item.index === detail.tableIndex);
    if (!table) continue;
    const kindLabel = DETAIL_KIND_LABEL[detail.kind] ?? '明细';

    const keyColumns = detail.columns.filter(
      (column) => column.label !== '' && !KEY_COLUMN_SKIP.test(column.label),
    );

    for (const row of detail.dataRows) {
      const first = row.cells[0];
      if (!first || first.text === '') continue;
      const blank = row.cells.find(
        (cell) => cell.text === '' && keyColumns.some((column) => column.col === cell.col),
      );
      if (!blank) continue;
      out.add({
        code: 'SUBTABLE_ROW_INCOMPLETE',
        layer: 'field',
        severity: 'warning',
        title: `${kindLabel}明细`,
        coordinate: coordinateLabel(detail.tableIndex, row.row, blank.col),
        location: { tableIndex: detail.tableIndex, row: row.row, col: blank.col },
        originalValue: blank.label || '（空）',
        expected: `补全「${blank.label || '该列'}」`,
        message: `${kindLabel}第 ${row.row} 行「${first.text}」的「${blank.label || '关键列'}」还空着`,
        autoFixable: false,
      });
    }

    if (detail.kind === 'team') {
      const idColumn = detail.columns.find((column) => TEAM_ID_COLUMN.test(column.label));
      if (idColumn) {
        const idPattern = new RegExp(
          `^\\d{${pack.studentId.minDigits},${pack.studentId.maxDigits}}$`,
        );
        for (const row of detail.dataRows) {
          const cell = row.cells.find((item) => item.col === idColumn.col);
          if (!cell || cell.text === '') continue;
          if (idPattern.test(cell.text.replace(/\s/g, ''))) continue;
          out.add({
            code: 'STUDENT_ID_INVALID',
            layer: 'field',
            severity: 'error',
            title: '团队成员学号',
            coordinate: coordinateLabel(detail.tableIndex, row.row, cell.col),
            location: { tableIndex: detail.tableIndex, row: row.row, col: cell.col },
            originalValue: cell.text,
            expected: pack.studentId.patternDescription,
            message: `团队成员学号「${cell.text}」不是 ${pack.studentId.patternDescription}`,
            autoFixable: false,
          });
        }
      }
    }

    if (detail.kind === 'budget' && detail.totalRow !== null) {
      const amountColumn = detail.columns.find((column) => AMOUNT_COLUMN.test(column.label));
      const totalCell = amountColumn
        ? table.rows[detail.totalRow - 1]?.find(
            (cell) => !cell.continuation && cell.col === amountColumn.col,
          )
        : undefined;
      if (!amountColumn || !totalCell) continue;

      const sum = detail.dataRows.reduce((total, row) => {
        const cell = row.cells.find((item) => item.col === amountColumn.col);
        const value = cell ? parseAmount(cell.text) : null;
        return value === null ? total : total + value;
      }, 0);
      const declared = parseAmount(totalCell.text);
      if (declared === null || Math.abs(sum - declared) <= 0.01) continue;

      out.add({
        code: 'BUDGET_SUM_MISMATCH',
        layer: 'field',
        severity: 'error',
        title: '经费合计',
        coordinate: coordinateLabel(detail.tableIndex, detail.totalRow, amountColumn.col),
        location: { tableIndex: detail.tableIndex, row: detail.totalRow, col: amountColumn.col },
        originalValue: totalCell.text,
        expected: formatAmount(sum),
        message: `分项加总为 ${formatAmount(sum)}，与合计行「${totalCell.text}」不一致`,
        autoFixable: true,
        fix: {
          type: 'cellTextAt',
          tableIndex: detail.tableIndex,
          row: detail.totalRow,
          col: amountColumn.col,
          newValue: formatAmount(sum),
        },
      });
    }
  }
}

/* ---------------- 场景深度校验（按 pack.features 开关） --------------- */

const FULL_DATE = /(\d{4})\s*[.年\-/]\s*(\d{1,2})\s*[.月\-/]\s*(\d{1,2})\s*日?/g;

function parseDateRange(raw: string): { start: Date; end: Date } | null {
  const dates: Date[] = [];
  for (const match of raw.matchAll(FULL_DATE)) {
    const year = Number.parseInt(match[1], 10);
    const month = Number.parseInt(match[2], 10);
    const day = Number.parseInt(match[3], 10);
    if (month < 1 || month > 12 || day < 1 || day > 31) continue;
    dates.push(new Date(Date.UTC(year, month - 1, day)));
  }
  if (dates.length >= 2) return { start: dates[0], end: dates[dates.length - 1] };

  const months = parseMonthPoints(raw);
  if (months.length < 2) return null;
  const first = months[0];
  const last = months[months.length - 1];
  return {
    start: new Date(Date.UTC(first.year, first.month - 1, 1)),
    end: new Date(Date.UTC(last.year, last.month, 0)),
  };
}

const INTERNSHIP_PERIOD_ALIASES = [
  '实习起止日期',
  '实习起止时间',
  '实习起止年月',
  '实习时间',
  '实习期限',
];

function checkInternshipRange(
  parsed: ParsedDocx,
  fields: Record<string, FieldExtraction>,
  out: DiagnosticCollector,
): void {
  const field = fields.internshipPeriod;
  const probe = field?.value.trim() ? field : probeLabeledCell(parsed, INTERNSHIP_PERIOD_ALIASES);
  if (!probe) return;
  const raw = probe.value.trim();
  if (raw === '') return;

  const range = parseDateRange(raw);
  if (!range) return;
  const coordinate = probe.coordinate;
  const location = probe.tc
    ? { tableIndex: probe.tableIndex, row: probe.row, col: probe.col }
    : undefined;

  if (range.end.getTime() < range.start.getTime()) {
    out.add({
      code: 'INTERNSHIP_RANGE_INVALID',
      layer: 'field',
      severity: 'error',
      title: '实习起止日期',
      coordinate,
      location,
      originalValue: raw,
      expected: '结束日期不早于开始日期',
      message: `实习结束日期早于开始日期：${raw}`,
      autoFixable: false,
    });
    return;
  }

  const days = Math.round((range.end.getTime() - range.start.getTime()) / 86_400_000);
  if (days < 14) {
    out.add({
      code: 'INTERNSHIP_TOO_SHORT',
      layer: 'field',
      severity: 'warning',
      title: '实习时长',
      coordinate,
      location,
      originalValue: raw,
      expected: '不少于 2 周',
      message: `实习时长仅 ${days} 天，不足 2 周`,
      autoFixable: false,
    });
  }
}

const PROVINCE_ONLY =
  /^(北京|天津|上海|重庆|河北|山西|辽宁|吉林|黑龙江|江苏|浙江|安徽|福建|江西|山东|河南|湖北|湖南|广东|海南|四川|贵州|云南|陕西|甘肃|青海|台湾)市?$|^(内蒙古|广西壮族|西藏|宁夏回族|新疆维吾尔)自治区?$|^(香港|澳门)特别行政区$/;

function checkGraduateDeep(
  fields: Record<string, FieldExtraction>,
  out: DiagnosticCollector,
): void {
  const hometown = fields.hometown;
  if (hometown && hometown.value.trim() && PROVINCE_ONLY.test(hometown.value.trim())) {
    out.add({
      code: 'HOMETOWN_PRECISION',
      layer: 'field',
      severity: 'warning',
      title: '生源地精度',
      coordinate: hometown.coordinate,
      location: hometown.tc
        ? { tableIndex: hometown.tableIndex, row: hometown.row, col: hometown.col }
        : undefined,
      originalValue: hometown.value,
      expected: '精确到地级市（如 浙江省杭州市）',
      message: `生源地只写到省级「${hometown.value}」，档案转递需要精确到地级市`,
      autoFixable: false,
    });
  }

  const political = fields.political;
  const partyJoin = fields.partyJoinDate;
  if (political && /党员/.test(political.value)) {
    const missing = !partyJoin || partyJoin.value.trim() === '';
    if (missing) {
      out.add({
        code: 'PARTY_JOIN_DATE_MISSING',
        layer: 'field',
        severity: 'warning',
        title: '入党时间',
        coordinate: political.coordinate,
        location: political.tc
          ? { tableIndex: political.tableIndex, row: political.row, col: political.col }
          : undefined,
        originalValue: political.value,
        expected: '政治面貌为党员时须填写入党时间',
        message: `政治面貌为「${political.value}」，但没有填入党时间`,
        autoFixable: false,
      });
    }
  }
}

function coverTitleOf(parsed: ParsedDocx, pack: RulePack): string {
  const formName = pack.fileName.defaultFormName;
  for (const text of parsed.paragraphs) {
    const flat = text.trim();
    if (flat.length < 6) continue;
    if (formName && flat.includes(formName)) continue;
    if (/^(填表说明|注|说明|注意事项|承诺)/.test(flat)) continue;
    if (/[：:]/.test(flat)) continue;
    return flat;
  }
  return '';
}

function checkThesisFlow(
  parsed: ParsedDocx,
  pack: RulePack,
  fields: Record<string, FieldExtraction>,
  out: DiagnosticCollector,
): void {
  const title = fields.thesisTitle;
  if (title && title.value.trim()) {
    const cover = coverTitleOf(parsed, pack);
    const normalize = (value: string): string =>
      value.replace(/[\s《》「」“”"']/g, '').replace(/[（）()]/g, '');
    if (cover && normalize(cover) !== normalize(title.value)) {
      out.add({
        code: 'THESIS_TITLE_MISMATCH',
        layer: 'field',
        severity: 'warning',
        title: '论文题目一致性',
        coordinate: title.coordinate,
        location: title.tc
          ? { tableIndex: title.tableIndex, row: title.row, col: title.col }
          : undefined,
        originalValue: `封面「${cover}」 / 表内「${title.value}」`,
        expected: '封面与表内题目完全一致',
        message: '封面题目与表内题目不一致，答辩材料会被退回',
        autoFixable: false,
      });
    }
  }

  const stages: { key: string; label: string }[] = [
    { key: 'openingDate', label: '开题' },
    { key: 'midtermDate', label: '中期' },
    { key: 'defenseDate', label: '答辩' },
  ];
  const points = stages
    .map((stage) => {
      const field = fields[stage.key];
      if (!field || !field.value.trim()) return null;
      const parsedDate = parseYearMonth(field.value, pack.dates.targetFormat);
      if (!parsedDate.ok) return null;
      return { ...stage, field, index: parsedDate.year * 12 + parsedDate.month };
    })
    .filter(
      (item): item is { key: string; label: string; field: FieldExtraction; index: number } =>
        item !== null,
    );

  for (let i = 1; i < points.length; i += 1) {
    const previous = points[i - 1];
    const current = points[i];
    if (current.index >= previous.index) continue;
    out.add({
      code: 'THESIS_DATE_ORDER',
      layer: 'field',
      severity: 'error',
      title: '论文阶段日期',
      coordinate: current.field.coordinate,
      location: current.field.tc
        ? {
            tableIndex: current.field.tableIndex,
            row: current.field.row,
            col: current.field.col,
          }
        : undefined,
      originalValue: `${previous.label} ${previous.field.value} → ${current.label} ${current.field.value}`,
      expected: '开题 ≤ 中期 ≤ 答辩',
      message: `${current.label}时间早于${previous.label}时间`,
      autoFixable: false,
    });
  }
}

const APPROVAL_LABEL =
  /任课教师意见|学院意见|院系意见|教务处意见|导师意见|辅导员意见|系主任意见|审核意见|审批意见|签字|盖章|签名/;

function checkAcademicApprovals(parsed: ParsedDocx, out: DiagnosticCollector): void {
  for (const table of parsed.tables) {
    for (const cells of table.rows) {
      const labels = cells.filter((cell) => !cell.continuation && APPROVAL_LABEL.test(cell.text));
      if (labels.length === 0) continue;
      for (const cell of cells) {
        if (cell.continuation) continue;
        if (APPROVAL_LABEL.test(cell.text)) continue;
        const value = cell.text.trim();
        if (value === '') continue;
        if (/^[_\s]+$/.test(value)) continue;
        out.add({
          code: 'APPROVAL_SECTION_MISFILLED',
          layer: 'field',
          severity: 'error',
          title: '审批栏误填',
          coordinate: coordinateLabel(table.index, cell.row, cell.col),
          location: { tableIndex: table.index, row: cell.row, col: cell.col },
          originalValue: value.slice(0, 40),
          expected: '审批 / 签字栏留空，由老师填写',
          message: `「${labels[0].text.trim()}」栏被学生填了内容，必须留空`,
          autoFixable: false,
        });
      }
    }
  }
}

/* ---------------- 异步深度审计（批注 / 盲审） ------------------------ */

export interface DeepAuditOptions {
  /** 盲审敏感词：本人姓名、学号、导师姓名、学院/实验室简称。 */
  blindTerms?: readonly string[];
}

/**
 * 需要读取 ZIP 其他部件的深度审计：残留批注 + 盲审反向隐私合规。
 * 同步的 `validateDocument` 不变，额外诊断通过 `withExtraDiagnostics` 合并。
 */
export async function auditDocumentDeep(
  parsed: ParsedDocx,
  pack: RulePack,
  options: DeepAuditOptions = {},
): Promise<Diagnostic[]> {
  const out = new DiagnosticCollector();

  const body = bodyOf(parsed);
  const [{ comments, otherRevisions }, authors, trackingProperties] = await Promise.all([
    probeWordStories(parsed.zip, body ?? undefined),
    probeCoreAuthors(parsed.zip),
    probeCustomTrackingProperties(parsed.zip),
  ]).catch(() => { throw invalidDocxArchive(parsed.fileName); });
  if (otherRevisions.insertions || otherRevisions.deletions) {
    const main = body && probeRevisions(body);
    checkRevisions({
      insertions: (main?.insertions ?? 0) + otherRevisions.insertions,
      deletions: (main?.deletions ?? 0) + otherRevisions.deletions,
    }, out);
  }
  if (comments.hasPart || comments.markers > 0) {
    out.add({
      code: 'COMMENTS_RESIDUAL',
      layer: 'layout',
      severity: 'error',
      title: '残留批注',
      coordinate: '',
      originalValue: `${comments.markers} 处批注引用或锚点${comments.hasPart ? '，另有批注部件或声明' : ''}`,
      expected: '文档中不含任何批注',
      message: comments.hasPart
        ? '文档还带有批注部件或相关声明，提交前请清除'
        : '批注内容已不存在，文档里仍留有批注引用或范围标记',
      autoFixable: true,
      fix: { type: 'docxOp', op: { kind: 'stripComments' } },
    });
  }

  if (authors.length) {
    const isPhone = (node: Element) => /^(?:861\d{9,}|1\d{10})$/.test((node.textContent ?? '').trim());
    const sensitiveLastModified = authors.some((node) => node.localName === 'lastModifiedBy' && isPhone(node));
    out.add({
      code: 'AUTHOR_METADATA_RESIDUAL',
      layer: 'file',
      severity: pack.features?.blindReview ? 'error' : 'warning',
      title: '文档作者信息未清空',
      evidence: { type: 'layer', layer: 'core', text: 'core.xml · 作者 / 最后修改者' },
      coordinate: '',
      originalValue: authors.map((node) => {
        if (node.localName === 'creator') return '作者（creator）';
        const value = (node.textContent ?? '').trim();
        return `最后修改者（lastModifiedBy${isPhone(node) ? ` · 疑似手机号，${value.length} 位` : ''}）`;
      }).join('、'),
      expected: '文档属性中的作者和最后修改者为空',
      message: sensitiveLastModified
        ? '最后修改者属性疑似包含手机号；仅显示类型与长度，请人工确认，不会展示具体值'
        : 'docProps/core.xml 中的作者信息会在文件属性中显示，可能泄露身份',
      autoFixable: true,
      fix: { type: 'docxOp', op: { kind: 'clearAuthorMetadata' } },
    });
  }

  if (trackingProperties) out.add({
    code: 'CUSTOM_METADATA_TRACKING', layer: 'file', severity: 'warning', title: '自定义属性含账户或设备标记',
    coordinate: '', originalValue: `${trackingProperties} 个非空身份追踪属性`,
    expected: '确认自定义属性中没有不需要保留的账户或设备标记',
    message: '自定义属性中检测到账户或设备追踪标记；仅显示属性层和数量，请人工确认，避免自动删除影响属性',
    evidence: { type: 'layer', layer: 'custom', text: 'custom.xml · 账户 / 设备标记', count: trackingProperties },
    autoFixable: false,
  });

  if (pack.features?.blindReview) {
    for (const issue of await auditBlindLayers(parsed, options.blindTerms ?? [])) out.add(issue);
  }

  return out.all();
}

/** 把异步审计的额外诊断并入结果并重算计数与分数。 */
export function withExtraDiagnostics(
  result: ValidationResult,
  extra: Diagnostic[],
  pack: RulePack,
): ValidationResult {
  if (extra.length === 0) return result;
  // 附属部件也有修订时，深度审计的合计数替换正文计数，避免重复扣分。
  const base = extra.some((item) => item.code === 'TRACK_CHANGES_UNACCEPTED')
    ? result.diagnostics.filter((item) => item.code !== 'TRACK_CHANGES_UNACCEPTED')
    : result.diagnostics;
  const diagnostics = [...base, ...extra];
  const errorCount = diagnostics.filter((d) => d.severity === 'error').length;
  const warningCount = diagnostics.filter((d) => d.severity === 'warning').length;
  const passCount = diagnostics.filter((d) => d.severity === 'pass').length;
  const autoFixableCount = diagnostics.filter((d) => d.autoFixable && d.fix).length;
  const rawScore =
    pack.scoring.base -
    errorCount * pack.scoring.errorPenalty -
    warningCount * pack.scoring.warningPenalty;

  return {
    ...result,
    diagnostics,
    errorCount,
    warningCount,
    passCount,
    autoFixableCount,
    score: Math.max(0, Math.min(pack.scoring.base, rawScore)),
    passed: errorCount === 0,
  };
}

/* ------------------------------------------------------------------ */
/* Entry point                                                         */
/* ------------------------------------------------------------------ */

export function validateDocument(parsed: ParsedDocx, pack: RulePack, baseline?: TemplateBaseline): ValidationResult {
  const started = performance.now();
  const out = new DiagnosticCollector();
  if (!pack.dates.locked && pack.dates.targetFormat === 'YYYY.MM' &&
    parsed.paragraphs.some((line) => /(?:日期|年月)[^。；]{0,16}YYYY\s*年\s*MM\s*月/.test(line))) {
    pack = { ...pack, dates: { targetFormat: 'YYYY年MM月' } };
  }
  const fields = extractFields(parsed, pack.fields);

  const suggestedFileName = checkFileName(pack, parsed, fields, out);
  checkLayout(pack, parsed, out, baseline);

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

  checkLongTextPunctuation(pack, fields, out);
  checkAcademicYearDashStyle(parsed, out);
  checkSignatureLabelDots(parsed, out);
  checkCrossField(pack, fields, out);

  // v1.4 · 4 类校园隐形雷区
  checkPhotoCells(pack, parsed, out);
  checkPlaceholderResidual(parsed, pack, out);
  checkCheckboxes(parsed, out);
  checkSignatureDateSpacing(parsed, out);
  checkTimeline(pack, parsed, fields, out);

  // v1.5.1 · 净表黑科技 + 复杂结构
  checkCleanTable(parsed, out);
  checkOuterHeader(parsed, out);
  checkDetailTables(parsed, pack, out);
  for (const issue of studentChecks(parsed, pack, (value) => checkIdCard(value, pack).valid)) out.add(issue);
  for (const issue of pasteChecks(parsed, baseline)) out.add(issue);
  for (const issue of pageChecks(parsed, baseline)) out.add(issue);

  // v1.5.1 · 场景深度校验
  if (pack.features?.internshipRange) checkInternshipRange(parsed, fields, out);
  if (pack.features?.graduateDeep) checkGraduateDeep(fields, out);
  if (pack.features?.thesis) checkThesisFlow(parsed, pack, fields, out);
  if (pack.features?.academic) checkAcademicApprovals(parsed, out);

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
