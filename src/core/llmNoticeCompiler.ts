/**
 * llmNoticeCompiler.ts — 可选的自定义 OpenAI 兼容 API 深度解析.
 *
 * Privacy red line: only the 群通知 text and the rule schema are ever sent.
 * No student document, no extracted field, no file name crosses the network.
 * The API key lives in React memory only — this module never touches storage.
 *
 * The model is treated as untrusted input: its JSON is validated against a
 * strict whitelist schema, every `matchedSnippet` must appear verbatim in the
 * notice, and anything that fails is dropped. On any failure the caller falls
 * back to the deterministic local compiler.
 */
import {
  buildRuleChange,
  compileNoticeLocally,
  resolveLongTextField,
  type NoticeCompileResult,
} from './noticeCompiler';
import { DATE_TARGET_FORMATS } from './ruleEngine';
import { recordOutbound } from './noticeTraffic';
import { FILE_NAME_SEPARATORS, FILE_NAME_TOKENS } from './fileNaming';
import type {
  DateTargetFormat,
  FileNameSeparator,
  FileNameToken,
  PageBreakSeverity,
  RuleChangeItem,
  RulePack,
  RulePatch,
} from '../types';

export interface LlmConfig {
  baseUrl: string;
  apiKey: string;
  model: string;
}

export interface LlmCompileOutcome {
  changes: RuleChangeItem[];
  /** Non-null when the API path failed and the local result was used. */
  error: string | null;
  /** True when `changes` came from the deterministic local parser. */
  fallback: boolean;
  /** Changes the model returned that failed strict validation. */
  rejected: number;
}

export const DEFAULT_LLM_BASE_URL = 'https://api.openai.com/v1';
export const DEFAULT_LLM_MODEL = 'deepseek-chat';

/** The exact response shape the model must produce. */
export const LLM_RESPONSE_SCHEMA = {
  changes: [
    {
      dimension: 'fileNameTemplate | dateFormat | longTextMinLength | pageBreakSeverity | studentIdDigits | fonts',
      matchedSnippet: '通知原文中命中该规则的片段，必须逐字出现',
      tokens: ['className | college | studentId | name | docTitle'],
      separator: '- | _',
      targetFormat: 'YYYY.MM | YYYY年MM月 | YYYY-MM',
      fieldLabel: '申请理由 / 主要事迹 / 个人自传 等',
      minLength: '整数',
      severity: 'error | warning',
      digits: '整数',
      add: ['字体名'],
      remove: ['字体名'],
    },
  ],
} as const;

export function buildLlmMessages(noticeText: string): {
  role: 'system' | 'user';
  content: string;
}[] {
  return [
    {
      role: 'system',
      content:
        '你是高校学工材料规则提取器。只输出 JSON，不要解释，不要 Markdown 代码块。' +
        `输出结构：${JSON.stringify(LLM_RESPONSE_SCHEMA)}。` +
        'matchedSnippet 必须逐字摘自通知原文；无法确定的规则不要输出。',
    },
    {
      role: 'user',
      content: `请从以下群通知中提取格式规则：\n\n${noticeText}`,
    },
  ];
}

/* ------------------------------------------------------------------ */
/* Strict schema validation                                            */
/* ------------------------------------------------------------------ */

const DIMENSIONS = new Set([
  'fileNameTemplate',
  'dateFormat',
  'longTextMinLength',
  'pageBreakSeverity',
  'studentIdDigits',
  'fonts',
]);

function asRecord(value: unknown): Record<string, unknown> | null {
  return value && typeof value === 'object' && !Array.isArray(value)
    ? (value as Record<string, unknown>)
    : null;
}

function asInt(value: unknown, min: number, max: number): number | null {
  if (typeof value !== 'number' || !Number.isInteger(value)) return null;
  return value >= min && value <= max ? value : null;
}

function asStringArray(value: unknown): string[] | null {
  if (!Array.isArray(value)) return null;
  if (!value.every((item) => typeof item === 'string' && item.trim() !== '')) return null;
  return value as string[];
}

/**
 * Turn one model-produced item into a validated patch.
 * Returns `null` for anything outside the whitelist — never throws.
 */
function patchFromItem(
  item: Record<string, unknown>,
  noticeText: string,
  basePack: RulePack,
): { patch: RulePatch; snippet: string } | null {
  const dimension = item.dimension;
  if (typeof dimension !== 'string' || !DIMENSIONS.has(dimension)) return null;

  const snippet = item.matchedSnippet;
  if (typeof snippet !== 'string' || snippet.trim() === '') return null;
  // Anti-hallucination: the evidence must exist verbatim in the notice.
  if (!noticeText.includes(snippet)) return null;

  switch (dimension) {
    case 'fileNameTemplate': {
      const tokens = asStringArray(item.tokens);
      if (!tokens || tokens.length === 0 || tokens.length > 5) return null;
      if (!tokens.every((token) => FILE_NAME_TOKENS.includes(token as FileNameToken))) return null;
      if (new Set(tokens).size !== tokens.length) return null;
      const separator = item.separator;
      if (
        typeof separator !== 'string' ||
        !FILE_NAME_SEPARATORS.includes(separator as FileNameSeparator)
      ) {
        return null;
      }
      return {
        patch: {
          kind: 'fileNameTemplate',
          tokens: tokens as FileNameToken[],
          separator: separator as FileNameSeparator,
        },
        snippet,
      };
    }

    case 'dateFormat': {
      const targetFormat = item.targetFormat;
      if (
        typeof targetFormat !== 'string' ||
        !DATE_TARGET_FORMATS.includes(targetFormat as DateTargetFormat)
      ) {
        return null;
      }
      return { patch: { kind: 'dateFormat', targetFormat: targetFormat as DateTargetFormat }, snippet };
    }

    case 'longTextMinLength': {
      const minLength = asInt(item.minLength, 10, 5000);
      const fieldLabel = item.fieldLabel;
      if (minLength === null || typeof fieldLabel !== 'string' || fieldLabel.trim() === '') {
        return null;
      }
      const target = resolveLongTextField(basePack, fieldLabel.trim());
      return {
        patch: {
          kind: 'longTextMinLength',
          fieldKey: target.key,
          label: target.label,
          minLength,
        },
        snippet,
      };
    }

    case 'pageBreakSeverity': {
      const severity = item.severity;
      if (severity !== 'error' && severity !== 'warning') return null;
      return { patch: { kind: 'pageBreakSeverity', severity: severity as PageBreakSeverity }, snippet };
    }

    case 'studentIdDigits': {
      const digits = asInt(item.digits, 4, 20);
      if (digits === null) return null;
      return { patch: { kind: 'studentIdDigits', digits }, snippet };
    }

    case 'fonts': {
      const add = asStringArray(item.add) ?? [];
      const remove = asStringArray(item.remove) ?? [];
      if (add.length === 0 && remove.length === 0) return null;
      return { patch: { kind: 'fonts', add, remove }, snippet };
    }

    default:
      return null;
  }
}

/**
 * Validate a raw model response. Throws only when the envelope itself is not a
 * `{ changes: [...] }` object; individual bad items are silently dropped.
 */
export function parseLlmResponse(
  raw: unknown,
  noticeText: string,
  basePack: RulePack,
): { changes: RuleChangeItem[]; rejected: number } {
  const root = asRecord(raw);
  if (!root) throw new Error('模型返回的不是 JSON 对象');
  if (!Array.isArray(root.changes)) throw new Error('模型返回缺少 changes 数组');

  const changes: RuleChangeItem[] = [];
  const seen = new Set<string>();
  let rejected = 0;

  for (const entry of root.changes) {
    const item = asRecord(entry);
    if (!item) {
      rejected += 1;
      continue;
    }
    const parsed = patchFromItem(item, noticeText, basePack);
    if (!parsed) {
      rejected += 1;
      continue;
    }
    const key = JSON.stringify(parsed.patch);
    if (seen.has(key)) continue;
    seen.add(key);
    changes.push(
      buildRuleChange(basePack, parsed.patch, parsed.snippet, `${parsed.patch.kind}#${changes.length + 1}`),
    );
  }

  return { changes, rejected };
}

/** Strip ```json fences the model may wrap its answer in. */
export function extractJsonText(content: string): string {
  const fenced = content.match(/```(?:json)?\s*([\s\S]*?)```/);
  return (fenced ? fenced[1] : content).trim();
}

/* ------------------------------------------------------------------ */
/* Network call                                                        */
/* ------------------------------------------------------------------ */

export type FetchLike = (input: string, init: RequestInit) => Promise<Response>;

function localFallback(noticeText: string, basePack: RulePack, error: string): LlmCompileOutcome {
  const local: NoticeCompileResult = compileNoticeLocally(noticeText, basePack);
  return { changes: local.changes, error, fallback: true, rejected: 0 };
}

/**
 * Deep-parse a notice through an OpenAI-compatible endpoint.
 *
 * Only `noticeText` and the schema are transmitted — never any student
 * document. Any failure degrades to the deterministic local compiler.
 */
export async function compileNoticeWithLlm(
  noticeText: string,
  basePack: RulePack,
  config: LlmConfig,
  fetchImpl: FetchLike = (input, init) => fetch(input, init),
): Promise<LlmCompileOutcome> {
  if (!config.apiKey.trim()) return localFallback(noticeText, basePack, '未填写 API Key，已回退本地解析');
  if (!noticeText.trim()) return localFallback(noticeText, basePack, '群通知为空，已回退本地解析');

  const endpoint = `${config.baseUrl.replace(/\/+$/, '')}/chat/completions`;

  try {
    recordOutbound(noticeText);
    const response = await fetchImpl(endpoint, {
      method: 'POST',
      headers: {
        'Content-Type': 'application/json',
        Authorization: `Bearer ${config.apiKey.trim()}`,
      },
      body: JSON.stringify({
        model: config.model.trim() || DEFAULT_LLM_MODEL,
        temperature: 0,
        messages: buildLlmMessages(noticeText),
      }),
    });

    if (!response.ok) {
      return localFallback(noticeText, basePack, `接口返回 HTTP ${response.status}，已回退本地解析`);
    }

    const payload: unknown = await response.json();
    const record = asRecord(payload);
    const choices = record && Array.isArray(record.choices) ? record.choices : null;
    const first = choices && choices.length > 0 ? asRecord(choices[0]) : null;
    const message = first ? asRecord(first.message) : null;
    const content = message && typeof message.content === 'string' ? message.content : null;
    if (!content) return localFallback(noticeText, basePack, '模型未返回内容，已回退本地解析');

    let raw: unknown;
    try {
      raw = JSON.parse(extractJsonText(content));
    } catch {
      return localFallback(noticeText, basePack, '模型返回的不是合法 JSON，已回退本地解析');
    }

    const { changes, rejected } = parseLlmResponse(raw, noticeText, basePack);
    if (changes.length === 0) {
      return localFallback(noticeText, basePack, '模型结果未通过严格校验，已回退本地解析');
    }
    return { changes, error: null, fallback: false, rejected };
  } catch (error) {
    const detail = error instanceof Error ? error.message : '网络请求失败';
    return localFallback(noticeText, basePack, `${detail}，已回退本地解析`);
  }
}
