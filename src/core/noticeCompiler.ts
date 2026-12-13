/**
 * noticeCompiler.ts — 辅导员群通知 → RulePack 规则编译器（纯本地、确定性）.
 *
 * Zero latency, zero hallucination, zero upload: the parser is a fixed set of
 * deterministic matchers over the notice text. Every change it produces carries
 * the exact notice fragment it came from (`matchedSnippet`), so a 班委 can audit
 * each rule before applying it.
 */
import {
  buildFileNameExample,
  describeTemplate,
  FILE_NAME_TOKENS,
  resolveNaming,
  TOKEN_LABEL,
  withNamingTemplate,
} from './fileNaming';
import { validateRulePack, yearMonthExample } from './ruleEngine';
import { extractChecklist, cleanNotice, noticePublisher } from './noticeExtraction';
import type { NoticeChecklist } from './noticeChecklist';
import type {
  DateTargetFormat,
  FieldRule,
  FileNameSeparator,
  FileNameToken,
  PageBreakSeverity,
  RuleChangeDimension,
  RuleChangeItem,
  RulePack,
  RulePatch,
} from '../types';

export interface NoticeCompileResult {
  changes: RuleChangeItem[];
  publisher: string;
  checklist: NoticeChecklist;
  /** Preset whose scenario the notice clearly belongs to. */
  suggestedPresetId: string | null;
  suggestedPresetLabel: string | null;
  /** Clauses that looked rule-ish but could not be mapped deterministically. */
  notes: string[];
}

export const DIMENSION_LABEL: Record<RuleChangeDimension, string> = {
  fileNameTemplate: '文件命名模板',
  dateFormat: '日期格式',
  longTextMinLength: '正文字数下限',
  pageBreakSeverity: '跨页严格度',
  studentIdDigits: '学号位数',
  fonts: '字体要求',
};

/* ------------------------------------------------------------------ */
/* Clause splitting                                                    */
/* ------------------------------------------------------------------ */

const SENTENCE_SPLIT = /[。；;！!\n]+/;

function splitClauses(text: string): string[] {
  return text
    .split(SENTENCE_SPLIT)
    .map((clause) => clause.trim())
    .filter((clause) => clause.length > 0);
}

/* ------------------------------------------------------------------ */
/* Patch → human readable diff                                         */
/* ------------------------------------------------------------------ */

function fieldOf(pack: RulePack, key: string): FieldRule | undefined {
  return pack.fields.find((field) => field.key === key);
}

/** Render the `变更前 → 变更后` pair for a patch against the current pack. */
function describePatch(pack: RulePack, patch: RulePatch): { before: string; after: string } {
  switch (patch.kind) {
    case 'fileNameTemplate': {
      const { tokens, separator } = resolveNaming(pack);
      return {
        before: describeTemplate(tokens, separator),
        after: describeTemplate(patch.tokens, patch.separator),
      };
    }
    case 'dateFormat':
      return {
        before: `${pack.dates.targetFormat}（${yearMonthExample(pack.dates.targetFormat)}）`,
        after: `${patch.targetFormat}（${yearMonthExample(patch.targetFormat)}）`,
      };
    case 'longTextMinLength': {
      const field = fieldOf(pack, patch.fieldKey);
      return {
        before: field ? `不少于 ${field.minLength ?? 0} 字` : `当前规则包无「${patch.label}」字段`,
        after: `不少于 ${patch.minLength} 字`,
      };
    }
    case 'pageBreakSeverity':
      return {
        before: pack.layout?.pageBreakSeverity === 'error' ? 'Error（严禁跨页）' : 'Warning',
        after: patch.severity === 'error' ? 'Error（严禁跨页）' : 'Warning',
      };
    case 'studentIdDigits':
      return {
        before: `${pack.studentId.minDigits}–${pack.studentId.maxDigits} 位`,
        after: `${patch.digits} 位`,
      };
    case 'fonts': {
      const whitelist = pack.fonts.whitelist;
      const before = [
        ...patch.add.filter((font) => !whitelist.includes(font)).map((font) => `未含「${font}」`),
        ...patch.remove.filter((font) => whitelist.includes(font)).map((font) => `含「${font}」`),
      ];
      const after = [
        ...patch.add.map((font) => `加入「${font}」`),
        ...patch.remove.map((font) => `移出「${font}」`),
      ];
      return {
        before: before.length > 0 ? before.join('、') : '白名单无需调整',
        after: after.length > 0 ? after.join('、') : '白名单不变',
      };
    }
  }
}

/** Build a fully described, individually checkable change item. */
export function buildRuleChange(
  pack: RulePack,
  patch: RulePatch,
  matchedSnippet: string,
  id: string,
): RuleChangeItem {
  const { before, after } = describePatch(pack, patch);
  return {
    id,
    dimension: patch.kind,
    label: DIMENSION_LABEL[patch.kind],
    matchedSnippet,
    beforeValue: before,
    afterValue: after,
    enabled: true,
    patch,
  };
}

/* ------------------------------------------------------------------ */
/* 1. 文件命名模板                                                     */
/* ------------------------------------------------------------------ */

const TOKEN_WORDS: Record<string, FileNameToken> = {
  学院: 'college',
  院系: 'college',
  所在学院: 'college',
  二级学院: 'college',
  所属学院: 'college',
  班级: 'className',
  专业班级: 'className',
  所在班级: 'className',
  行政班: 'className',
  学号: 'studentId',
  学生学号: 'studentId',
  姓名: 'name',
  学生姓名: 'name',
  表名: 'docTitle',
  文件名: 'docTitle',
  表格名称: 'docTitle',
};

const NAMING_CONTEXT = /命名|文件名|文件名称|重命名|名称格式|格式为|格式：|格式:/;

/** `班级-学号-姓名-表名` style runs: 2+ segments joined by `-` or `_`. */
const TEMPLATE_CANDIDATE = /[\u4e00-\u9fa5A-Za-z0-9]{1,32}(?:[-_][\u4e00-\u9fa5A-Za-z0-9]{1,32})+/g;

interface NamingHit {
  patch: RulePatch;
  snippet: string;
  /** Character range of the candidate inside the clause. */
  start: number;
  end: number;
}

function detectNaming(clause: string): NamingHit | null {
  if (!/[-_]/.test(clause)) return null;
  for (const match of clause.matchAll(TEMPLATE_CANDIDATE)) {
    const candidate = match[0];
    const start = match.index ?? 0;
    const separator: FileNameSeparator = candidate.includes('_') && !candidate.includes('-') ? '_' : '-';
    const segments = candidate.split(/[-_]/).filter((part) => part.length > 0);
    if (segments.length < 2) continue;
    // 序号、固定学校代码和文件夹命名只能作为交付提示，不能用 Word 表名替代。
    if (segments.some((part) => /^(?:\d+|编号|序号|学校代码|单位代码)$/.test(part)) || clause.includes('文件夹')) continue;

    let known = 0;
    const tokens: FileNameToken[] = segments.map((segment) => {
      const token = TOKEN_WORDS[segment];
      if (token) known += 1;
      return token ?? 'docTitle';
    });
    if (known === 0) continue;
    if (known < 2 && !NAMING_CONTEXT.test(clause)) continue;
    if (tokens.length > 5) continue;

    // Reject degenerate templates that repeat the same token twice.
    if (new Set(tokens).size !== tokens.length) continue;

    return {
      patch: { kind: 'fileNameTemplate', tokens, separator },
      snippet: clause,
      start,
      end: start + candidate.length,
    };
  }
  return null;
}

/* ------------------------------------------------------------------ */
/* 2. 日期格式                                                         */
/* ------------------------------------------------------------------ */

const DATE_CONTEXT = /出生年月|出生日期|入学时间|入学年月|入团时间|日期|年月|时间|统一用|统一写|写成|填写/;

const DATE_PATTERNS: { re: RegExp; format: DateTargetFormat }[] = [
  { re: /(?:19|20)\d{2}\s*年\s*\d{1,2}\s*月|YYYY\s*年\s*MM\s*月/, format: 'YYYY年MM月' },
  { re: /(?:19|20)\d{2}\s*\.\s*\d{1,2}(?!\d)|YYYY\s*\.\s*MM/, format: 'YYYY.MM' },
  { re: /(?:19|20)\d{2}\s*-\s*\d{1,2}(?!\d)|YYYY\s*-\s*MM/, format: 'YYYY-MM' },
];

function detectDateFormat(clause: string, blocked: Array<[number, number]>): RulePatch | null {
  if (!DATE_CONTEXT.test(clause)) return null;
  let best: { index: number; format: DateTargetFormat } | null = null;
  for (const { re, format } of DATE_PATTERNS) {
    for (const match of clause.matchAll(new RegExp(re.source, 'g'))) {
      const index = match.index ?? 0;
      if (blocked.some(([start, end]) => index >= start && index < end)) continue;
      if (/^\d/.test(match[0]) && (/^\s*(?:\d{1,2}\s*[日号]|[.-]\d)/.test(clause.slice(index + match[0].length)) ||
        !/出生|年月|入学|统一|格式|写成|示例|日期用|时间用|填写为/.test(clause))) continue;
      // A clause may quote several styles ("用 2005-04，不要写成 2005.4");
      // the first one stated is the requirement.
      if (!best || index < best.index) best = { index, format };
    }
  }
  return best ? { kind: 'dateFormat', targetFormat: best.format } : null;
}

/* ------------------------------------------------------------------ */
/* 3. 正文字数下限                                                     */
/* ------------------------------------------------------------------ */

/** Long-text keywords mapped to a canonical field when the pack lacks one. */
const LONG_TEXT_CANON: { keywords: string[]; key: string; label: string; aliases: string[] }[] = [
  { keywords: ['申请理由'], key: 'reason', label: '申请理由', aliases: ['申请理由', '申请理由/主要事迹'] },
  {
    keywords: ['主要事迹', '先进事迹', '事迹'],
    key: 'deeds',
    label: '主要事迹',
    aliases: ['主要事迹', '先进事迹', '主要事迹/个人总结'],
  },
  { keywords: ['个人总结', '总结'], key: 'summary', label: '个人总结', aliases: ['个人总结', '总结'] },
  {
    keywords: ['个人自传', '自传', '思想汇报'],
    key: 'autobiography',
    label: '个人自传',
    aliases: ['个人自传', '自传', '思想汇报', '个人自传/思想汇报'],
  },
];

const MIN_LENGTH_INDICATOR = /不少于|至少|不低于|不得少于|不得低于|以上|及以上|满/;
const LENGTH_VALUE = /(\d{2,4})\s*字/;

export function resolveLongTextField(
  pack: RulePack,
  keyword: string,
): { key: string; label: string; aliases: string[]; existing: boolean } {
  let best: { field: FieldRule; length: number } | null = null;
  for (const field of pack.fields) {
    if (field.kind !== 'longText') continue;
    for (const alias of [field.label, ...field.aliases]) {
      if (!alias) continue;
      if (alias.includes(keyword) || keyword.includes(alias)) {
        if (!best || alias.length > best.length) best = { field, length: alias.length };
      }
    }
  }
  if (best) {
    return {
      key: best.field.key,
      label: best.field.label,
      aliases: best.field.aliases,
      existing: true,
    };
  }

  const canon = LONG_TEXT_CANON.find((entry) => entry.keywords.includes(keyword));
  if (canon) return { ...canon, existing: false };
  return { key: keyword, label: keyword, aliases: [keyword], existing: false };
}

function detectLongText(clause: string, pack: RulePack): RulePatch | null {
  if (!MIN_LENGTH_INDICATOR.test(clause)) return null;
  const value = LENGTH_VALUE.exec(clause);
  if (!value) return null;
  const minLength = Number.parseInt(value[1], 10);
  if (!Number.isFinite(minLength) || minLength < 10 || minLength > 5000) return null;

  const keyword = LONG_TEXT_CANON.flatMap((entry) => entry.keywords)
    .filter((word) => clause.includes(word))
    .sort((a, b) => b.length - a.length)[0];
  if (!keyword) return null;

  const target = resolveLongTextField(pack, keyword);
  return {
    kind: 'longTextMinLength',
    fieldKey: target.key,
    label: target.label,
    minLength,
  };
}

/* ------------------------------------------------------------------ */
/* 4. 跨页严格度                                                       */
/* ------------------------------------------------------------------ */

const STRICT_PAGE_BREAK =
  /严禁跨页|不得跨页|禁止跨页|不可跨页|严禁分页|不得分页|控制在一页|一页纸内|一页内|禁止串页|不得串页|严禁串页/;

function detectPageBreak(clause: string): RulePatch | null {
  if (!STRICT_PAGE_BREAK.test(clause)) return null;
  return { kind: 'pageBreakSeverity', severity: 'error' };
}

/* ------------------------------------------------------------------ */
/* 5. 学号位数                                                         */
/* ------------------------------------------------------------------ */

const STUDENT_ID_PATTERNS = [
  /(\d{1,2})\s*位(?:的)?学号/,
  /学号(?:为|是|统一为|均为|共|须为|应为)?\s*(\d{1,2})\s*位/,
];

function detectStudentIdDigits(clause: string): RulePatch | null {
  if (!clause.includes('学号')) return null;
  for (const re of STUDENT_ID_PATTERNS) {
    const match = re.exec(clause);
    if (!match) continue;
    const digits = Number.parseInt(match[1], 10);
    if (digits < 4 || digits > 20) continue;
    return { kind: 'studentIdDigits', digits };
  }
  return null;
}

/* ------------------------------------------------------------------ */
/* 6. 字体要求                                                         */
/* ------------------------------------------------------------------ */

const KNOWN_FONTS = [
  '仿宋_GB2312',
  '楷体_GB2312',
  '方正小标宋简体',
  '华文中宋',
  '微软雅黑',
  'Times New Roman',
  '仿宋',
  '楷体',
  '黑体',
  '宋体',
];

const FONT_BAN = /严禁|不得使用|禁止使用|不要使用|不要用|不能用|禁用|不允许|不使用/;

/** Longest name first so `仿宋_GB2312` is never read as plain `仿宋`. */
const FONT_RE = new RegExp(
  `(${[...KNOWN_FONTS]
    .sort((a, b) => b.length - a.length)
    .map((font) => font.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'))
    .join('|')})`,
  'g',
);

/**
 * Each font mention is judged by the words right before it, so a single clause
 * can require one font and ban another ("统一用宋体，不要使用微软雅黑").
 */
function detectFonts(clause: string): RulePatch | null {
  if (!/字体|宋体|仿宋|楷体|黑体|雅黑|小标宋|中宋/.test(clause)) return null;
  const add = new Set<string>();
  const remove = new Set<string>();
  for (const match of clause.matchAll(FONT_RE)) {
    const index = match.index ?? 0;
    const before = clause.slice(Math.max(0, index - 12), index);
    (FONT_BAN.test(before) ? remove : add).add(match[1]);
  }
  for (const font of remove) add.delete(font);
  if (add.size === 0 && remove.size === 0) return null;
  return { kind: 'fonts', add: [...add], remove: [...remove] };
}

/* ------------------------------------------------------------------ */
/* 7. 场景识别                                                         */
/* ------------------------------------------------------------------ */

const SCENARIO_HINTS: { re: RegExp; presetId: string; label: string }[] = [
  { re: /转专业|学籍异动|转学申请|休学申请|复学申请/, presetId: 'cn-uni-academic-v1', label: '教务与学籍异动' },
  { re: /盲审|双盲|送审|论文评审及答辩|优秀博士硕士学位论文/, presetId: 'cn-uni-blind-review-v1', label: '论文盲审' },
  { re: /毕业论文|毕业设计|论文答辩|开题报告/, presetId: 'cn-uni-thesis-v1', label: '毕业论文流程' },
  { re: /创新创业训练|创新训练项目|毕业实习|大创项目/, presetId: 'cn-uni-internship-v1', label: '毕业实习与大创' },
  { re: /生源所在|毕业确认|毕业生就业|就业推荐|毕业生登记|优秀毕业生/, presetId: 'cn-uni-graduate-v1', label: '毕业登记与就业推荐' },
  { re: /家庭经济困难学生认定工作|家庭经济困难认定申请/, presetId: 'cn-uni-aid-v1', label: '困难认定' },
  { re: /入党|推优|积极分子|发展对象|党支部/, presetId: 'cn-uni-party-v1', label: '入党推优' },
  { re: /优秀团员|三好学生|优秀学生干部|评优评先|评先/, presetId: 'cn-uni-merit-v1', label: '评优评先' },
  { re: /奖学金|助学金|国奖/, presetId: 'cn-uni-scholarship-v1', label: '国奖/助学金' },
];

/* ------------------------------------------------------------------ */
/* Entry point                                                         */
/* ------------------------------------------------------------------ */

export function detectNoticeScenario(clean: string) {
  const title = clean.slice(0, 130).replace(/\s/g, '');
  return SCENARIO_HINTS.find((entry) => entry.re.test(title)) ?? SCENARIO_HINTS.find((entry) => entry.re.test(clean));
}

const RULE_HINT = /命名|文件名|日期|年月|字|跨页|串页|学号|字体|宋体|仿宋|楷体|黑体|雅黑/;

/** A patch that would leave the pack exactly as it is. */
function isNoOpPatch(pack: RulePack, patch: RulePatch): boolean {
  switch (patch.kind) {
    case 'fileNameTemplate': {
      const current = resolveNaming(pack);
      return (
        current.separator === patch.separator &&
        current.tokens.join(',') === patch.tokens.join(',')
      );
    }
    case 'dateFormat':
      return pack.dates.targetFormat === patch.targetFormat && (patch.targetFormat !== 'YYYY.MM' || !!pack.dates.locked);
    case 'longTextMinLength': {
      const field = fieldOf(pack, patch.fieldKey);
      return !!field && (field.minLength ?? 0) === patch.minLength;
    }
    case 'pageBreakSeverity':
      return (pack.layout?.pageBreakSeverity ?? 'warning') === patch.severity;
    case 'studentIdDigits':
      return (
        pack.studentId.minDigits === patch.digits && pack.studentId.maxDigits === patch.digits
      );
    case 'fonts': {
      const whitelist = pack.fonts.whitelist;
      return (
        patch.add.every((font) => whitelist.includes(font)) &&
        patch.remove.every((font) => !whitelist.includes(font))
      );
    }
  }
}

/**
 * Deterministically compile a pasted 群通知 into individually checkable rule
 * changes. Runs entirely in the browser; the notice never leaves the machine.
 */
export function compileNoticeLocally(
  noticeText: string,
  basePack: RulePack,
): NoticeCompileResult {
  const clean = cleanNotice(noticeText);
  const clauses = splitClauses(clean);
  const changes: RuleChangeItem[] = [];
  const notes: string[] = [];
  const seen = new Set<string>();
  let counter = 0;

  for (const clause of clauses) {
    if (!RULE_HINT.test(clause) && !/时间|事迹|总结|自传|姓名|连页|分成|超出|一页|两页/.test(clause)) continue;
    const naming = detectNaming(clause);
    const candidates: RulePatch[] = [];

    if (naming) candidates.push(naming.patch);

    const datePatch = detectDateFormat(clause, naming ? [[naming.start, naming.end]] : []);
    if (datePatch) candidates.push(datePatch);

    const longTextPatch = detectLongText(clause, basePack);
    if (longTextPatch) candidates.push(longTextPatch);

    const pageBreakPatch = detectPageBreak(clause);
    if (pageBreakPatch) candidates.push(pageBreakPatch);

    const studentIdPatch = detectStudentIdDigits(clause);
    if (studentIdPatch) candidates.push(studentIdPatch);

    const fontPatch = detectFonts(clause);
    if (fontPatch) candidates.push(fontPatch);

    if (candidates.length === 0) {
      if (RULE_HINT.test(clause)) notes.push(clause);
      continue;
    }

    const effective = candidates.filter((patch) => !isNoOpPatch(basePack, patch));
    if (effective.length === 0) {
      notes.push(`已满足，无需变更：${clause}`);
      continue;
    }

    for (const patch of effective) {
      const key = JSON.stringify(patch);
      if (seen.has(key)) continue;
      seen.add(key);
      counter += 1;
      changes.push(buildRuleChange(basePack, patch, clause, `${patch.kind}#${counter}`));
    }
  }

  const hint = detectNoticeScenario(clean);

  return {
    publisher: noticePublisher(clean),
    checklist: extractChecklist(clean),
    changes,
    suggestedPresetId: hint?.presetId ?? null,
    suggestedPresetLabel: hint?.label ?? null,
    notes,
  };
}

/* ------------------------------------------------------------------ */
/* Applying changes                                                    */
/* ------------------------------------------------------------------ */

function applyPatch(pack: RulePack, patch: RulePatch): RulePack {
  switch (patch.kind) {
    case 'fileNameTemplate':
      return withNamingTemplate(pack, patch.tokens, patch.separator);

    case 'dateFormat':
      return { ...pack, dates: { targetFormat: patch.targetFormat, ...(patch.targetFormat === 'YYYY.MM' && { locked: true }) } };

    case 'longTextMinLength': {
      const exists = pack.fields.some((field) => field.key === patch.fieldKey);
      const fields = exists
        ? pack.fields.map((field) =>
            field.key === patch.fieldKey
              ? { ...field, kind: 'longText' as const, minLength: patch.minLength }
              : field,
          )
        : [
            ...pack.fields,
            {
              key: patch.fieldKey,
              label: patch.label,
              aliases: [patch.label],
              required: false,
              kind: 'longText' as const,
              minLength: patch.minLength,
              minLengthSeverity: 'warning' as const,
            } satisfies FieldRule,
          ];
      return { ...pack, fields };
    }

    case 'pageBreakSeverity': {
      const severity: PageBreakSeverity = patch.severity;
      return { ...pack, layout: { ...pack.layout, pageBreakSeverity: severity } };
    }

    case 'studentIdDigits': {
      const next: RulePack = {
        ...pack,
        studentId: {
          minDigits: patch.digits,
          maxDigits: patch.digits,
          patternDescription: `${patch.digits} 位纯数字`,
        },
      };
      // The naming regex embeds the digit bounds, so it must be re-derived.
      const naming = resolveNaming(next);
      return withNamingTemplate(next, naming.tokens, naming.separator);
    }

    case 'fonts': {
      const remove = new Set(patch.remove);
      const whitelist = [
        ...pack.fonts.whitelist.filter((font) => !remove.has(font)),
        ...patch.add.filter((font) => !pack.fonts.whitelist.includes(font)),
      ];
      return { ...pack, fonts: { ...pack.fonts, whitelist } };
    }
  }
}

/**
 * Apply every enabled change and re-validate the result, so a compiled pack can
 * never reach the engine in an invalid shape.
 */
export function applyRuleChanges(pack: RulePack, changes: RuleChangeItem[]): RulePack {
  const next = changes
    .filter((change) => change.enabled)
    .reduce((current, change) => applyPatch(current, change.patch), pack);
  return validateRulePack(JSON.parse(JSON.stringify(next)) as unknown);
}

/** Human-readable summary of a compiled pack's naming rule. */
export function describeNamingRule(pack: RulePack): string {
  const { tokens, separator } = resolveNaming(pack);
  return `${describeTemplate(tokens, separator)}（如 ${buildFileNameExample(
    tokens,
    separator,
    pack.fileName.defaultFormName,
  )}）`;
}

/** Tokens a pack's naming template relies on, for UI hints. */
export function namingTokenLabels(pack: RulePack): string[] {
  return resolveNaming(pack).tokens.map((token) => TOKEN_LABEL[token]);
}

export { FILE_NAME_TOKENS };
