/**
 * fileNaming.ts — the single source of truth for 文件命名模板.
 *
 * A naming rule is declared structurally (`templateTokens` + `separator`) and
 * every derived artefact — validation regex, display template, rename template
 * and example — is generated from it. Changing a template is therefore one data
 * change, never four hand-edited strings that can drift apart.
 */
import type {
  FileNameSeparator,
  FileNameToken,
  RulePack,
} from '../types';

/** Display name of every token, used in templates and error messages. */
export const TOKEN_LABEL: Record<FileNameToken, string> = {
  college: '学院',
  className: '班级',
  studentId: '学号',
  name: '姓名',
  docTitle: '表名',
};

/** `{…}` placeholder each token renders to inside `renameTemplate`. */
export const TOKEN_PLACEHOLDER: Record<FileNameToken, string> = {
  college: '{学院}',
  className: '{班级}',
  studentId: '{学号}',
  name: '{姓名}',
  docTitle: '{表名}',
};

/** Field key the engine extracts each token from; `docTitle` comes from the title. */
export const TOKEN_FIELD_KEY: Record<FileNameToken, string | null> = {
  college: 'college',
  className: 'className',
  studentId: 'studentId',
  name: 'name',
  docTitle: null,
};

export const FILE_NAME_TOKENS: FileNameToken[] = [
  'college',
  'className',
  'studentId',
  'name',
  'docTitle',
];

export const FILE_NAME_SEPARATORS: FileNameSeparator[] = ['-', '_'];

const PLACEHOLDER_TO_TOKEN = new Map<string, FileNameToken>(
  FILE_NAME_TOKENS.map((token) => [TOKEN_PLACEHOLDER[token], token]),
);

/** Text a token contributes to a concrete file name. */
export interface TokenSource {
  college?: string;
  className?: string;
  studentId?: string;
  name?: string;
  docTitle?: string;
}

/** Literal character class body for a separator inside `[...]`. */
function separatorClass(separator: FileNameSeparator): string {
  return separator === '-' ? '-' : '_';
}

/** Regex fragment for one token; `studentId` follows the pack's digit bounds. */
export function tokenPattern(
  token: FileNameToken,
  separator: FileNameSeparator,
  studentId: { minDigits: number; maxDigits: number },
): string {
  switch (token) {
    case 'studentId':
      // `\d{12}` reads better than `\d{12,12}` when a notice pins an exact length.
      return studentId.minDigits === studentId.maxDigits
        ? `\\d{${studentId.minDigits}}`
        : `\\d{${studentId.minDigits},${studentId.maxDigits}}`;
    case 'name':
      return `[^${separatorClass(separator)}\\s]{2,10}`;
    case 'college':
    case 'className':
      return `[^${separatorClass(separator)}\\s]{2,24}`;
    default:
      return '.+';
  }
}

/** Full validation regex for a template, derived from tokens + separator. */
export function buildFileNamePattern(
  tokens: FileNameToken[],
  separator: FileNameSeparator,
  studentId: { minDigits: number; maxDigits: number },
): string {
  const body = tokens.map((token) => tokenPattern(token, separator, studentId)).join(separator);
  return `^${body}\\.docx$`;
}

/** `{学号}-{姓名}-{表名}.docx` — the rename template shown in the rule drawer. */
export function buildRenameTemplate(
  tokens: FileNameToken[],
  separator: FileNameSeparator,
): string {
  return `${tokens.map((token) => TOKEN_PLACEHOLDER[token]).join(separator)}.docx`;
}

/** `学号-姓名-表名.docx` — the human-readable rule description. */
export function describeTemplate(tokens: FileNameToken[], separator: FileNameSeparator): string {
  return `${tokens.map((token) => TOKEN_LABEL[token]).join(separator)}.docx`;
}

const EXAMPLE_STUDENT_ID = '2024010101';
const EXAMPLE_NAME = '林清扬';
const EXAMPLE_COLLEGE = '公共管理学院';
const EXAMPLE_CLASS = '公共管理2401班';

/** A concrete sample file name for the current template. */
export function buildFileNameExample(
  tokens: FileNameToken[],
  separator: FileNameSeparator,
  defaultFormName: string,
): string {
  const sample: Record<FileNameToken, string> = {
    college: EXAMPLE_COLLEGE,
    className: EXAMPLE_CLASS,
    studentId: EXAMPLE_STUDENT_ID,
    name: EXAMPLE_NAME,
    docTitle: defaultFormName,
  };
  return `${tokens.map((token) => sample[token]).join(separator)}.docx`;
}

/** Tokens that carry no field of their own and therefore need a fallback. */
export function templateFieldKeys(tokens: FileNameToken[]): string[] {
  return tokens
    .map((token) => TOKEN_FIELD_KEY[token])
    .filter((key): key is string => key !== null);
}

/**
 * Recover `templateTokens` + `separator` from a legacy `renameTemplate` such as
 * `{学号}-{姓名}-{表名}.docx`, so rule packs exported before v1.2 keep working.
 */
export function parseRenameTemplate(renameTemplate: string): {
  tokens: FileNameToken[];
  separator: FileNameSeparator;
} {
  const tokens: FileNameToken[] = [];
  for (const [placeholder, token] of PLACEHOLDER_TO_TOKEN) {
    if (renameTemplate.includes(placeholder)) tokens.push(token);
  }
  const ordered = tokens.sort(
    (a, b) => renameTemplate.indexOf(TOKEN_PLACEHOLDER[a]) - renameTemplate.indexOf(TOKEN_PLACEHOLDER[b]),
  );
  const separator: FileNameSeparator = /[^-]_[^-]|{[^}]+}_/.test(renameTemplate) ? '_' : '-';
  return {
    tokens: ordered.length > 0 ? ordered : ['studentId', 'name', 'docTitle'],
    separator,
  };
}

/** Tokens + separator of any pack, filling in defaults for legacy shapes. */
export function resolveNaming(pack: RulePack): {
  tokens: FileNameToken[];
  separator: FileNameSeparator;
} {
  const tokens = pack.fileName.templateTokens;
  const separator = pack.fileName.separator;
  if (Array.isArray(tokens) && tokens.length > 0 && FILE_NAME_SEPARATORS.includes(separator)) {
    return { tokens, separator };
  }
  return parseRenameTemplate(pack.fileName.renameTemplate);
}

/**
 * Rebuild every derived naming field from `tokens` + `separator`, keeping the
 * regex in lock-step with the pack's 学号 digit bounds.
 */
export function withNamingTemplate(
  pack: RulePack,
  tokens: FileNameToken[],
  separator: FileNameSeparator,
): RulePack {
  const { studentId, fileName } = pack;
  return {
    ...pack,
    fileName: {
      ...fileName,
      templateTokens: [...tokens],
      separator,
      pattern: buildFileNamePattern(tokens, separator, studentId),
      patternDescription: describeTemplate(tokens, separator),
      renameTemplate: buildRenameTemplate(tokens, separator),
      example: buildFileNameExample(tokens, separator, fileName.defaultFormName),
    },
  };
}

/**
 * Keep a pack self-consistent: re-derive the naming regex from its tokens and
 * the current 学号 bounds, and normalise a legacy pack in place.
 */
export function normalizeNaming(pack: RulePack): RulePack {
  const { tokens, separator } = resolveNaming(pack);
  return withNamingTemplate(pack, tokens, separator);
}

/** Render a concrete file name for the given template and extracted values. */
export function renderFileName(
  tokens: FileNameToken[],
  separator: FileNameSeparator,
  source: TokenSource,
): string {
  const parts = tokens.map((token) => (source[token] ?? '').trim());
  return `${parts.join(separator)}.docx`;
}
