/**
 * ruleShare.ts — 纯前端「本院专属自查链接」编解码.
 *
 * 零后端：把「预设 ID + 相对预设的精简规则差异」编码进 URL Hash（`#rule=…`）。
 * 任何人打开这个链接，应用在本地解码、严格校验、自动切到学生自查并应用该规则包。
 *
 * 安全兜底：Hash 是完全不可信的输入。解码器只接受白名单内的字段与取值，
 * 任何畸形、越界或被篡改的内容都会被拒绝并回落到默认预设，绝不会把
 * 非法规则包送进引擎。
 */
import { resolveNaming, withNamingTemplate, FILE_NAME_SEPARATORS, FILE_NAME_TOKENS } from './fileNaming';
import { DATE_TARGET_FORMATS, validateRulePack } from './ruleEngine';
import { CHECKLIST_GROUPS, emptyChecklist, type NoticeChecklist } from './noticeChecklist';
import { getPresetById } from '../rules/presets';
import type {
  DateTargetFormat,
  FieldRule,
  FileNameSeparator,
  FileNameToken,
  PageBreakSeverity,
  RulePack,
} from '../types';

export const RULE_HASH_KEY = 'rule';
export const RULE_SHARE_VERSION = 1;

/** 单条链接允许携带的最大长度，避免超长 Hash 攻击。 */
const MAX_TOKEN_LENGTH = 4096;
const MAX_LABEL_LENGTH = 40;
const MAX_FONT_COUNT = 24;
const MAX_FONT_LENGTH = 40;
const MAX_LONG_TEXT_FIELDS = 8;
const MIN_LENGTH_BOUNDS = { min: 10, max: 5000 };
const DIGIT_BOUNDS = { min: 4, max: 20 };

export interface SharedLongTextOverride {
  key: string;
  label: string;
  aliases: string[];
  minLength: number;
}

/** 相对预设的精简差异——只有真正改动过的维度才会被编码进链接。 */
export interface SharedRuleOverrides {
  naming?: { tokens: FileNameToken[]; separator: FileNameSeparator };
  dateFormat?: DateTargetFormat;
  longText?: SharedLongTextOverride[];
  pageBreakSeverity?: PageBreakSeverity;
  studentId?: { min: number; max: number };
  fonts?: { add: string[]; remove: string[] };
}

interface RuleSharePayload {
  v: number;
  /** 预设 ID —— 差异永远相对于它。 */
  p: string;
  /** 可选的学院 / 学工办名称标签。 */
  n?: string;
  o: SharedRuleOverrides;
  c?: Record<string, string[]>;
}

export interface SharedRule {
  presetId: string;
  /** 发布方标签，如「机电学院学工办」；没有则为 null。 */
  label: string | null;
  pack: RulePack;
  overrides: SharedRuleOverrides;
  token: string;
  checklist?: NoticeChecklist;
}

export type RuleShareParse =
  | { status: 'none' }
  | { status: 'ok'; rule: SharedRule }
  | { status: 'invalid'; error: string };

/* ------------------------------------------------------------------ */
/* base64url（浏览器与 Node 均可用，不依赖 Buffer）                     */
/* ------------------------------------------------------------------ */

function toBase64Url(bytes: Uint8Array): string {
  let binary = '';
  for (const byte of bytes) binary += String.fromCharCode(byte);
  return btoa(binary).replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '');
}

function fromBase64Url(token: string): Uint8Array {
  const base64 = token.replace(/-/g, '+').replace(/_/g, '/');
  const padded = base64 + '='.repeat((4 - (base64.length % 4)) % 4);
  const binary = atob(padded);
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i += 1) bytes[i] = binary.charCodeAt(i);
  return bytes;
}

/* ------------------------------------------------------------------ */
/* 差异计算                                                            */
/* ------------------------------------------------------------------ */

function longTextOverrides(base: RulePack, current: RulePack): SharedLongTextOverride[] {
  const out: SharedLongTextOverride[] = [];
  for (const field of current.fields) {
    if (field.kind !== 'longText') continue;
    const baseField = base.fields.find((item) => item.key === field.key);
    if (baseField && baseField.minLength === field.minLength) continue;
    out.push({
      key: field.key,
      label: field.label,
      aliases: [...field.aliases],
      minLength: field.minLength ?? 0,
    });
  }
  return out;
}

/** 计算当前规则包相对预设的差异；没有差异时返回空对象。 */
export function buildRuleOverrides(base: RulePack, current: RulePack): SharedRuleOverrides {
  const overrides: SharedRuleOverrides = {};

  const baseNaming = resolveNaming(base);
  const currentNaming = resolveNaming(current);
  if (
    baseNaming.separator !== currentNaming.separator ||
    baseNaming.tokens.join(',') !== currentNaming.tokens.join(',')
  ) {
    overrides.naming = { tokens: [...currentNaming.tokens], separator: currentNaming.separator };
  }

  if (base.dates.targetFormat !== current.dates.targetFormat || current.dates.locked) {
    overrides.dateFormat = current.dates.targetFormat;
  }

  const longText = longTextOverrides(base, current);
  if (longText.length > 0) overrides.longText = longText;

  if (base.layout.pageBreakSeverity !== current.layout.pageBreakSeverity) {
    overrides.pageBreakSeverity = current.layout.pageBreakSeverity;
  }

  if (
    base.studentId.minDigits !== current.studentId.minDigits ||
    base.studentId.maxDigits !== current.studentId.maxDigits
  ) {
    overrides.studentId = {
      min: current.studentId.minDigits,
      max: current.studentId.maxDigits,
    };
  }

  const add = current.fonts.whitelist.filter((font) => !base.fonts.whitelist.includes(font));
  const remove = base.fonts.whitelist.filter((font) => !current.fonts.whitelist.includes(font));
  if (add.length > 0 || remove.length > 0) overrides.fonts = { add, remove };

  return overrides;
}

/* ------------------------------------------------------------------ */
/* 应用差异                                                            */
/* ------------------------------------------------------------------ */

function describeDigits(min: number, max: number): string {
  return min === max ? `${min} 位纯数字` : `${min}–${max} 位纯数字`;
}

/** 把差异叠加到预设上，得到与发布方完全一致的规则包。 */
export function applyRuleOverrides(base: RulePack, overrides: SharedRuleOverrides): RulePack {
  let next: RulePack = base;

  if (overrides.naming) {
    next = withNamingTemplate(next, overrides.naming.tokens, overrides.naming.separator);
  }

  if (overrides.dateFormat) {
    next = { ...next, dates: { targetFormat: overrides.dateFormat, ...(overrides.dateFormat === 'YYYY.MM' && { locked: true }) } };
  }

  if (overrides.longText) {
    let fields: FieldRule[] = [...next.fields];
    for (const item of overrides.longText) {
      const exists = fields.some((field) => field.key === item.key);
      fields = exists
        ? fields.map((field) =>
            field.key === item.key
              ? { ...field, kind: 'longText' as const, minLength: item.minLength }
              : field,
          )
        : [
            ...fields,
            {
              key: item.key,
              label: item.label,
              aliases: [...item.aliases],
              required: false,
              kind: 'longText' as const,
              minLength: item.minLength,
              minLengthSeverity: 'warning' as const,
            },
          ];
    }
    next = { ...next, fields };
  }

  if (overrides.pageBreakSeverity) {
    next = {
      ...next,
      layout: { ...next.layout, pageBreakSeverity: overrides.pageBreakSeverity },
    };
  }

  if (overrides.studentId) {
    next = {
      ...next,
      studentId: {
        minDigits: overrides.studentId.min,
        maxDigits: overrides.studentId.max,
        patternDescription: describeDigits(overrides.studentId.min, overrides.studentId.max),
      },
    };
  }

  if (overrides.fonts) {
    const removed = new Set(overrides.fonts.remove);
    const whitelist = [
      ...next.fonts.whitelist.filter((font) => !removed.has(font)),
      ...overrides.fonts.add.filter((font) => !next.fonts.whitelist.includes(font)),
    ];
    next = { ...next, fonts: { ...next.fonts, whitelist } };
  }

  return next;
}

/* ------------------------------------------------------------------ */
/* 编码                                                                */
/* ------------------------------------------------------------------ */

export interface RuleShareInput {
  /** 当前正在使用的规则包（可能已被通知编译或手动微调过）。 */
  pack: RulePack;
  /** 差异所相对的预设 ID。 */
  presetId: string;
  /** 可选的学院 / 学工办名称标签。 */
  label?: string | null;
  checklist?: NoticeChecklist;
}

// 1,350 UTF-8 bytes yield at most 1,800 base64url characters. Keep whole items
// and rotate through groups so a long timetable cannot crowd out the materials.
const SHARE_BYTES = 1350;
const textEncoder = new TextEncoder();
function fitChecklist(payload: RuleSharePayload, checklist: NoticeChecklist) {
  const groups = CHECKLIST_GROUPS.map(({ key, short, limit }) => ({ short, items:
    [...new Set(checklist[key].map((item) => item.replace(/[\u0000-\u001f\u007f]/g, '').trim()).filter(Boolean))].slice(0, limit),
  }));
  const output: Record<string, string[]> = {};
  let bytes = textEncoder.encode(JSON.stringify(payload)).length + 6;
  for (let index = 0; index < Math.max(...groups.map((group) => group.items.length)); index++) {
    for (const { short, items } of groups) {
      const item = items[index];
      if (!item || item.length > 80) continue;
      const size = textEncoder.encode(JSON.stringify(item)).length + (output[short] ? 1 : 7);
      if (bytes + size > SHARE_BYTES) continue;
      (output[short] ??= []).push(item);
      bytes += size;
    }
  }
  if (Object.keys(output).length) payload.c = output;
}

/** 编码为 `#rule=` 之后的 token（base64url，无填充）。 */
export function encodeRuleShare(input: RuleShareInput): string {
  const preset = getPresetById(input.presetId);
  if (!preset) throw new Error(`未找到预设：${input.presetId}`);

  const payload: RuleSharePayload = {
    v: RULE_SHARE_VERSION,
    p: preset.id,
    o: buildRuleOverrides(preset.pack, input.pack),
  };
  const label = input.label?.trim().slice(0, MAX_LABEL_LENGTH);
  if (label) payload.n = label;

  if (input.checklist) fitChecklist(payload, input.checklist);
  const bytes = textEncoder.encode(JSON.stringify(payload));
  if (bytes.length > SHARE_BYTES) throw new Error('规则过长，请精简格式要求后再生成链接');
  return toBase64Url(bytes);
}

/** 生成可直接发到班级群的完整链接。 */
export function buildRuleShareUrl(input: RuleShareInput, base: string): string {
  const token = encodeRuleShare(input);
  return `${base.split('#')[0]}#${RULE_HASH_KEY}=${token}`;
}

/* ------------------------------------------------------------------ */
/* 解码（严格白名单校验）                                              */
/* ------------------------------------------------------------------ */

function fail(message: string): never {
  throw new Error(message);
}

function asRecord(value: unknown, what: string): Record<string, unknown> {
  if (!value || typeof value !== 'object' || Array.isArray(value)) fail(`${what} 不是对象`);
  return value as Record<string, unknown>;
}

function asTokens(value: unknown): FileNameToken[] {
  if (!Array.isArray(value) || value.length === 0 || value.length > 5) fail('命名模板字段数量非法');
  const tokens = value.map((item) => {
    if (typeof item !== 'string' || !FILE_NAME_TOKENS.includes(item as FileNameToken)) {
      fail('命名模板含不支持的字段');
    }
    return item as FileNameToken;
  });
  if (new Set(tokens).size !== tokens.length) fail('命名模板字段重复');
  return tokens;
}

function asStringList(value: unknown, what: string, maxCount = MAX_FONT_COUNT): string[] {
  if (!Array.isArray(value) || value.length > maxCount) fail(`${what} 数量非法`);
  return value.map((item) => {
    if (typeof item !== 'string') fail(`${what} 含非字符串项`);
    const text = item.trim();
    if (text === '' || text.length > MAX_FONT_LENGTH) fail(`${what} 含非法条目`);
    return text;
  });
}

function asInt(value: unknown, bounds: { min: number; max: number }, what: string): number {
  if (typeof value !== 'number' || !Number.isInteger(value)) fail(`${what} 不是整数`);
  if (value < bounds.min || value > bounds.max) fail(`${what} 超出允许范围`);
  return value;
}

function parseOverrides(raw: unknown): SharedRuleOverrides {
  const source = asRecord(raw, '规则差异');
  const allowed = new Set([
    'naming',
    'dateFormat',
    'longText',
    'pageBreakSeverity',
    'studentId',
    'fonts',
  ]);
  for (const key of Object.keys(source)) {
    if (!allowed.has(key)) fail(`规则差异含未知字段：${key}`);
  }

  const overrides: SharedRuleOverrides = {};

  if (source.naming !== undefined) {
    const naming = asRecord(source.naming, '命名模板');
    for (const key of Object.keys(naming)) {
      if (key !== 'tokens' && key !== 'separator') fail(`命名模板含未知字段：${key}`);
    }
    const separator = naming.separator;
    if (
      typeof separator !== 'string' ||
      !FILE_NAME_SEPARATORS.includes(separator as FileNameSeparator)
    ) {
      fail('命名分隔符仅支持 - 或 _');
    }
    overrides.naming = {
      tokens: asTokens(naming.tokens),
      separator: separator as FileNameSeparator,
    };
  }

  if (source.dateFormat !== undefined) {
    const format = source.dateFormat;
    if (typeof format !== 'string' || !DATE_TARGET_FORMATS.includes(format as DateTargetFormat)) {
      fail('日期格式不在允许列表内');
    }
    overrides.dateFormat = format as DateTargetFormat;
  }

  if (source.longText !== undefined) {
    if (!Array.isArray(source.longText) || source.longText.length > MAX_LONG_TEXT_FIELDS) {
      fail('字数要求数量非法');
    }
    overrides.longText = source.longText.map((entry) => {
      const item = asRecord(entry, '字数要求');
      for (const key of Object.keys(item)) {
        if (key !== 'key' && key !== 'label' && key !== 'aliases' && key !== 'minLength') {
          fail(`字数要求含未知字段：${key}`);
        }
      }
      if (typeof item.key !== 'string' || item.key.trim() === '') fail('字数要求缺少字段 key');
      if (typeof item.label !== 'string' || item.label.trim() === '') fail('字数要求缺少字段 label');
      const aliases = asStringList(item.aliases, '表头匹配词', 8);
      if (aliases.length === 0) fail('字数要求缺少表头匹配词');
      return {
        key: item.key.trim(),
        label: item.label.trim(),
        aliases,
        minLength: asInt(item.minLength, MIN_LENGTH_BOUNDS, '字数下限'),
      };
    });
  }

  if (source.pageBreakSeverity !== undefined) {
    const severity = source.pageBreakSeverity;
    if (severity !== 'error' && severity !== 'warning') fail('跨页严格度非法');
    overrides.pageBreakSeverity = severity;
  }

  if (source.studentId !== undefined) {
    const digits = asRecord(source.studentId, '学号位数');
    for (const key of Object.keys(digits)) {
      if (key !== 'min' && key !== 'max') fail(`学号位数含未知字段：${key}`);
    }
    const min = asInt(digits.min, DIGIT_BOUNDS, '学号最少位数');
    const max = asInt(digits.max, DIGIT_BOUNDS, '学号最多位数');
    if (min > max) fail('学号位数区间非法');
    overrides.studentId = { min, max };
  }

  if (source.fonts !== undefined) {
    const fonts = asRecord(source.fonts, '字体要求');
    for (const key of Object.keys(fonts)) {
      if (key !== 'add' && key !== 'remove') fail(`字体要求含未知字段：${key}`);
    }
    overrides.fonts = {
      add: asStringList(fonts.add ?? [], '字体白名单新增'),
      remove: asStringList(fonts.remove ?? [], '字体白名单移出'),
    };
  }

  return overrides;
}

function parsePayload(raw: unknown) {
  const source = asRecord(raw, '链接内容');
  for (const key of Object.keys(source)) {
    if (key !== 'v' && key !== 'p' && key !== 'n' && key !== 'o' && key !== 'c') fail(`链接含未知字段：${key}`);
  }

  if (source.v !== RULE_SHARE_VERSION) fail('链接版本不受支持');
  if (typeof source.p !== 'string' || source.p.trim() === '') fail('链接缺少预设 ID');

  let label: string | null = null;
  if (source.n !== undefined) {
    if (typeof source.n !== 'string') fail('发布方标签不是字符串');
    // 控制字符一律剔除，标签只用于展示。
    const cleaned = source.n.replace(/[\u0000-\u001f\u007f]/g, '').trim().slice(0, MAX_LABEL_LENGTH);
    label = cleaned === '' ? null : cleaned;
  }

  let checklist: NoticeChecklist | undefined;
  if (source.c !== undefined) {
    const result = emptyChecklist();
    for (const [key, items] of Object.entries(asRecord(source.c, '通知要点'))) {
      const group = CHECKLIST_GROUPS.find(({ short }) => key === short);
      if (!group || !Array.isArray(items) || items.length > group.limit ||
        items.some((item) => typeof item !== 'string' || !item.trim() || item.length > 80 || /[\u0000-\u001f\u007f]/.test(item))) {
        fail('通知要点非法');
      }
      result[group.key] = items;
    }
    if (Object.values(result).some((items) => items.length)) checklist = result;
  }
  return { presetId: source.p.trim(), label, overrides: parseOverrides(source.o), checklist };
}

/** 解码 token 并还原规则包；任何不合法输入都抛出可读的中文错误。 */
export function decodeRuleShare(token: string): SharedRule {
  if (typeof token !== 'string' || token === '') fail('链接内容为空');
  if (token.length > MAX_TOKEN_LENGTH) fail('链接内容过长');
  if (!/^[A-Za-z0-9_-]+$/.test(token)) fail('链接内容包含非法字符');

  let json: string;
  try {
    json = new TextDecoder('utf-8', { fatal: true }).decode(fromBase64Url(token));
  } catch {
    fail('链接内容无法解码');
  }

  let raw: unknown;
  try {
    raw = JSON.parse(json);
  } catch {
    fail('链接内容不是合法的规则描述');
  }

  const { presetId, label, overrides, checklist } = parsePayload(raw);
  const preset = getPresetById(presetId);
  if (!preset) fail(`链接指向的预设不存在：${presetId}`);

  const applied = applyRuleOverrides(preset.pack, overrides);
  // 最后一道闸：产出的规则包必须能通过引擎的合法性校验。
  const pack = validateRulePack(JSON.parse(JSON.stringify(applied)) as unknown);

  return { presetId: preset.id, label, pack, overrides, token, checklist };
}

/** 从 `location.hash`（含或不含 `#`）中读取专属规则。 */
export function parseRuleShareHash(hash: string): RuleShareParse {
  const raw = hash.startsWith('#') ? hash.slice(1) : hash;
  if (raw === '') return { status: 'none' };

  const params = new URLSearchParams(raw);
  const token = params.get(RULE_HASH_KEY);
  if (token === null) return { status: 'none' };

  try {
    return { status: 'ok', rule: decodeRuleShare(token) };
  } catch (error) {
    return { status: 'invalid', error: error instanceof Error ? error.message : '链接无法识别' };
  }
}
