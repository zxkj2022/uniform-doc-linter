/**
 * pdfInspector.ts — PDF 终稿只读复核引擎（pdfjs-dist 按需懒加载）.
 *
 * 设计要点：
 *  - 二进制魔数 `%PDF-`（`25 50 44 46`）识别，与旧版 `.doc` / 伪 `.docx` 明确区分；
 *  - 只有真正拖入 `.pdf` 时才 `import('pdfjs-dist')`，该模块会被 Vite 拆成独立
 *    异步 chunk，首屏体积不受影响；Worker 走本地静态资源（见 `pdfWorkerUrl.ts`），
 *    零 CDN 依赖；
 *  - 页数来自 `pdf.numPages` —— 100% 精准，不做任何估算；
 *  - 文本抽取后复用现有规则引擎的校验能力：文件命名、18 位身份证校验码、
 *    民族 / 政治面貌常见漏写、日期格式风格、占位废话残留与正文总字数估算。
 *
 * 只读边界：本模块只产出诊断，不提供任何写回能力。
 */
import {
  checkIdCard,
  countMeaningfulChars,
  parseYearMonth,
  PLACEHOLDER_RULES,
} from './ruleEngine';
import { describeTemplate, resolveNaming } from './fileNaming';
import type {
  Diagnostic,
  FieldExtraction,
  RulePack,
  Severity,
  ValidationResult,
} from '../types';

/* ------------------------------------------------------------------ */
/* 魔数识别                                                            */
/* ------------------------------------------------------------------ */

/** `%PDF-` — 任何合法 PDF 的前 5 个字节。 */
export const PDF_MAGIC: readonly number[] = [0x25, 0x50, 0x44, 0x46];

export function isPdfBytes(input: ArrayBuffer | Uint8Array): boolean {
  const bytes = input instanceof Uint8Array ? input : new Uint8Array(input);
  if (bytes.length < PDF_MAGIC.length) return false;
  return PDF_MAGIC.every((byte, index) => bytes[index] === byte);
}

/**
 * 是否把一份文件当作「PDF 终稿」处理。
 *
 * 魔数与扩展名必须同时成立：把 PDF 直接改名为 `.docx` 交上来的材料仍然是
 * 「非法 OOXML 包」，要留在退回清单里，而不是被悄悄当成终稿放行。
 */
export function isPdfDocument(input: ArrayBuffer | Uint8Array, fileName: string): boolean {
  return PDF_EXTENSION.test(fileName) && isPdfBytes(input);
}

export const PDF_EXTENSION = /\.pdf$/i;

/* ------------------------------------------------------------------ */
/* 懒加载 pdf.js                                                       */
/* ------------------------------------------------------------------ */

type PdfJsModule = typeof import('pdfjs-dist');

let pdfjsPromise: Promise<PdfJsModule> | null = null;

/**
 * 首次需要解析 PDF 时才加载 pdf.js，并只在浏览器环境里挂上本地 Worker 地址。
 * Node（单元测试）环境下走 pdf.js 自带的无 Worker 模式。
 */
export function loadPdfJs(): Promise<PdfJsModule> {
  if (pdfjsPromise) return pdfjsPromise;

  pdfjsPromise = (async (): Promise<PdfJsModule> => {
    const pdfjs = await import('pdfjs-dist');
    if (typeof window !== 'undefined') {
      const { default: workerUrl } = await import('./pdfWorkerUrl');
      pdfjs.GlobalWorkerOptions.workerSrc = workerUrl;
    }
    return pdfjs;
  })();

  return pdfjsPromise;
}

/** 仅供测试使用：清空模块缓存，让下一次调用重新走一遍动态 import。 */
export function resetPdfJsCache(): void {
  pdfjsPromise = null;
}

/* ------------------------------------------------------------------ */
/* 文档句柄                                                            */
/* ------------------------------------------------------------------ */

export interface PdfDocumentHandle {
  pageCount: number;
  /** 通知导入可保留行尾，终稿校验默认仍拼接为连续文本。 */
  pageText(pageNumber: number, preserveLineBreaks?: boolean): Promise<string>;
  /** 把指定页渲染到给定 canvas，返回实际像素尺寸。 */
  renderPage(canvas: HTMLCanvasElement, pageNumber: number, targetWidth: number): Promise<{ width: number; height: number }>;
  destroy(): Promise<void>;
}

function toUint8Array(input: ArrayBuffer | Uint8Array): Uint8Array {
  return input instanceof Uint8Array ? input : new Uint8Array(input);
}

export async function openPdfDocument(input: ArrayBuffer | Uint8Array): Promise<PdfDocumentHandle> {
  if (!isPdfBytes(input)) throw new Error('这不是合法的 PDF 文件（缺少 %PDF- 文件头）');

  const pdfjs = await loadPdfJs();
  const data = toUint8Array(input);
  const task = pdfjs.getDocument({
    data: data.slice(),
    isEvalSupported: false,
    useSystemFonts: false,
    verbosity: 0,
  });
  const doc = await task.promise;

  return {
    pageCount: doc.numPages,
    async pageText(pageNumber: number, preserveLineBreaks = false): Promise<string> {
      const page = await doc.getPage(pageNumber);
      const content = await page.getTextContent();
      return content.items
        .map((item) => ('str' in item ? item.str + (preserveLineBreaks && item.hasEOL ? '\n' : '') : ''))
        .join('')
        .replace(/\u00a0/g, ' ');
    },
    async renderPage(
      canvas: HTMLCanvasElement,
      pageNumber: number,
      targetWidth: number,
    ): Promise<{ width: number; height: number }> {
      const page = await doc.getPage(pageNumber);
      const base = page.getViewport({ scale: 1 });
      const scale = targetWidth / base.width;
      const viewport = page.getViewport({ scale });
      const context = canvas.getContext('2d');
      if (!context) throw new Error('当前浏览器不支持 Canvas 2D，无法渲染 PDF 预览');
      canvas.width = Math.round(viewport.width);
      canvas.height = Math.round(viewport.height);
      await page.render({ canvasContext: context, viewport }).promise;
      return { width: canvas.width, height: canvas.height };
    },
    async destroy(): Promise<void> {
      await doc.destroy();
    },
  };
}

/* ------------------------------------------------------------------ */
/* 诊断组装                                                            */
/* ------------------------------------------------------------------ */

export interface PdfInspection {
  fileName: string;
  /** `pdf.numPages` 给出的真实页数。 */
  pageCount: number;
  /** 每页抽取到的文本。 */
  pageTexts: string[];
  /** 全文档拼接文本。 */
  fullText: string;
  /** 尽力而为提取到的姓名 / 学号，供批审汇总使用。 */
  name: string | null;
  studentId: string | null;
  result: ValidationResult;
}

/** 终稿只允许 1 页（跨页即串页）。 */
export const PDF_PAGE_LIMIT = 1;

const NAME_PATTERN = /姓\s*名[：:\s]{0,4}([\u4e00-\u9fa5]{2,4})/;
const STUDENT_ID_PATTERN = /学\s*号[：:\s]{0,4}(\d{8,16})/;
const ETHNIC_PATTERN = /民\s*族[：:\s]{0,4}([\u4e00-\u9fa5]{1,4})/;
const POLITICAL_PATTERN = /政治面貌[：:\s]{0,4}([\u4e00-\u9fa5]{2,8})/;
const ID_CARD_PATTERN = /(?<!\d)\d{17}[\dXx](?!\d)/g;
const YEAR_MONTH_PATTERN = /\d{4}\s*[年.\-/]\s*\d{1,2}\s*月?/g;

function baseDiagnostic(
  code: string,
  severity: Severity,
  title: string,
  originalValue: string,
  expected: string,
  message: string,
  fieldKey?: string,
): Diagnostic {
  return {
    id: code,
    code,
    layer: code === 'FILE_NAME_INVALID' || code === 'FILE_NAME_OK' ? 'file' : 'field',
    severity,
    title,
    fieldKey,
    coordinate: '',
    originalValue,
    expected,
    message,
    autoFixable: false,
  };
}

/** PDF 终稿沿用与 `.docx` 相同的命名规范，只是扩展名不同。 */
function checkFileName(fileName: string, pack: RulePack, out: Diagnostic[]): void {
  const { tokens, separator } = resolveNaming(pack);
  const patternDescription = describeTemplate(tokens, separator);
  const base = fileName.replace(/\.[^.]+$/, '');
  const probe = `${base}.docx`;
  const pattern = new RegExp(pack.fileName.pattern);

  if (pattern.test(probe)) {
    out.push(
      baseDiagnostic(
        'FILE_NAME_OK',
        'pass',
        '文件命名',
        fileName,
        patternDescription,
        '文件名符合命名规范',
      ),
    );
    return;
  }
  out.push(
    baseDiagnostic(
      'FILE_NAME_INVALID',
      'error',
      '文件命名',
      fileName,
      patternDescription,
      `文件命名不符合「${patternDescription}」规范，请改成对应格式后再提交终稿`,
    ),
  );
}

function checkPageCount(pageCount: number, pack: RulePack, out: Diagnostic[]): void {
  if (pageCount <= PDF_PAGE_LIMIT) {
    out.push(
      baseDiagnostic(
        'PDF_PAGE_COUNT_OK',
        'pass',
        '真实页数',
        `${pageCount} 页`,
        `不超过 ${PDF_PAGE_LIMIT} 页`,
        `PDF 实际共 ${pageCount} 页，未超出 ${PDF_PAGE_LIMIT} 页限制`,
      ),
    );
    return;
  }
  const severity: Severity = pack.layout.pageBreakSeverity === 'error' ? 'error' : 'warning';
  out.push(
    baseDiagnostic(
      'PDF_PAGE_OVERFLOW',
      severity,
      '真实页数超限',
      `${pageCount} 页`,
      `不超过 ${PDF_PAGE_LIMIT} 页`,
      `当前 PDF 实际共 ${pageCount} 页，超出 ${PDF_PAGE_LIMIT} 页限制，打印会串页`,
    ),
  );
}

function checkIdCards(fullText: string, pack: RulePack, out: Diagnostic[]): void {
  const seen = new Set<string>();
  for (const match of fullText.matchAll(ID_CARD_PATTERN)) {
    const value = match[0].toUpperCase();
    if (seen.has(value)) continue;
    seen.add(value);
    const check = checkIdCard(value, pack);
    if (check.valid) {
      out.push(
        baseDiagnostic(
          'FIELD_OK',
          'pass',
          '身份证号',
          value,
          'GB 11643-1999 18 位公民身份号码',
          '身份证号长度、地区码、出生日期与校验码均通过',
          'idCard',
        ),
      );
      continue;
    }
    out.push(
      baseDiagnostic(
        check.failure ?? 'ID_INVALID',
        'error',
        '身份证号',
        value,
        'GB 11643-1999 18 位公民身份号码',
        check.message ?? '身份证号不合法',
        'idCard',
      ),
    );
  }
}

function checkEthnic(fullText: string, pack: RulePack, out: Diagnostic[]): void {
  const match = fullText.match(ETHNIC_PATTERN);
  if (!match) return;
  const value = match[1].replace(/\s/g, '');
  if (pack.ethnicGroups.includes(value)) {
    out.push(
      baseDiagnostic('FIELD_OK', 'pass', '民族', value, '56 个民族规范全称', '民族填写规范', 'ethnic'),
    );
    return;
  }
  const completed = `${value}族`;
  if (pack.ethnicGroups.includes(completed)) {
    out.push(
      baseDiagnostic(
        'ETHNIC_MISSING_SUFFIX',
        'error',
        '民族',
        value,
        completed,
        `民族缺少“族”字，应写全称“${completed}”`,
        'ethnic',
      ),
    );
    return;
  }
  out.push(
    baseDiagnostic(
      'ETHNIC_UNKNOWN',
      'error',
      '民族',
      value,
      '56 个民族规范全称（如 汉族、回族、维吾尔族）',
      `“${value}”不在 56 个民族字典内`,
      'ethnic',
    ),
  );
}

function checkPolitical(fullText: string, pack: RulePack, out: Diagnostic[]): void {
  const field = pack.fields.find((item) => item.kind === 'political');
  if (!field) return;
  const match = fullText.match(POLITICAL_PATTERN);
  if (!match) return;
  const value = match[1].replace(/\s/g, '');
  const allowed = field.allowedValues ?? [];
  if (allowed.includes(value)) {
    out.push(
      baseDiagnostic('FIELD_OK', 'pass', '政治面貌', value, allowed.join(' / '), '政治面貌填写规范', 'political'),
    );
    return;
  }
  const canonical = field.aliasMap?.[value];
  if (canonical && allowed.includes(canonical)) {
    out.push(
      baseDiagnostic(
        'POLITICAL_ALIAS',
        'error',
        '政治面貌',
        value,
        canonical,
        `政治面貌应使用标准全称，“${value}”应写为“${canonical}”`,
        'political',
      ),
    );
    return;
  }
  out.push(
    baseDiagnostic(
      'POLITICAL_INVALID',
      'error',
      '政治面貌',
      value,
      allowed.join(' / '),
      `“${value}”不是规范的政治面貌全称`,
      'political',
    ),
  );
}

function checkDates(fullText: string, pack: RulePack, out: Diagnostic[]): void {
  const target = pack.dates.targetFormat;
  const seen = new Set<string>();
  for (const match of fullText.matchAll(YEAR_MONTH_PATTERN)) {
    const raw = match[0].replace(/\s/g, '');
    if (seen.has(raw)) continue;
    seen.add(raw);

    const parsed = parseYearMonth(raw, target);
    if (!parsed.ok) continue;
    const chineseMonth = !pack.dates.locked && /^\d{4}年\d{2}月$/.test(raw);
    if (parsed.canonical === raw || chineseMonth) {
      const format = chineseMonth ? 'YYYY年MM月' : target;
      out.push(
        baseDiagnostic('FIELD_OK', 'pass', '日期写法', raw, format, `日期符合 ${format} 格式`),
      );
      continue;
    }
    if (parsed.irregular) {
      out.push(
        baseDiagnostic(
          'DATE_IRREGULAR',
          'error',
          '日期写法',
          raw,
          parsed.canonical,
          `日期书写不规范，“${raw}”应写为“${parsed.canonical}”`,
        ),
      );
      continue;
    }
    out.push(
      baseDiagnostic(
        'DATE_STYLE_MISMATCH',
        'warning',
        '日期写法',
        raw,
        parsed.canonical,
        `当前规则包要求 ${target} 格式，建议统一为“${parsed.canonical}”`,
      ),
    );
  }
}

function checkPlaceholders(fullText: string, out: Diagnostic[]): void {
  for (const rule of PLACEHOLDER_RULES) {
    const hit = new RegExp(rule.re.source).exec(fullText);
    if (!hit) continue;
    out.push(
      baseDiagnostic(
        'PLACEHOLDER_RESIDUAL',
        'warning',
        '模板占位废话',
        hit[0].slice(0, 40),
        '填写真实内容',
        `${rule.reason}：${hit[0].slice(0, 40)}`,
      ),
    );
  }
}

function checkTextLength(fullText: string, pack: RulePack, out: Diagnostic[]): void {
  const total = countMeaningfulChars(fullText);
  const floor = pack.fields
    .filter((field) => field.kind === 'longText')
    .reduce((max, field) => Math.max(max, field.minLength ?? 0), 0);

  if (floor > 0 && total < floor) {
    out.push(
      baseDiagnostic(
        'PDF_TEXT_TOO_SHORT',
        'warning',
        '正文总字数',
        `${total} 字`,
        `不少于 ${floor} 字`,
        `PDF 全文约 ${total} 字，低于长文本栏要求的 ${floor} 字`,
      ),
    );
    return;
  }
  out.push(
    baseDiagnostic(
      'PDF_TEXT_LENGTH',
      'pass',
      '正文总字数',
      `${total} 字`,
      floor > 0 ? `不少于 ${floor} 字` : '未设下限',
      `PDF 全文约 ${total} 字`,
    ),
  );
}

function extraction(key: string, label: string, value: string): FieldExtraction {
  return {
    key,
    label,
    value,
    coordinate: '',
    tableIndex: 0,
    row: 0,
    col: 0,
    tc: null,
    fonts: [],
  };
}

function scoreOf(diagnostics: Diagnostic[], pack: RulePack): ValidationResult {
  const errorCount = diagnostics.filter((item) => item.severity === 'error').length;
  const warningCount = diagnostics.filter((item) => item.severity === 'warning').length;
  const passCount = diagnostics.filter((item) => item.severity === 'pass').length;
  const raw = pack.scoring.base - errorCount * pack.scoring.errorPenalty - warningCount * pack.scoring.warningPenalty;

  return {
    fileName: '',
    rulePackId: pack.id,
    diagnostics,
    fields: {},
    score: Math.max(0, Math.min(pack.scoring.base, raw)),
    errorCount,
    warningCount,
    passCount,
    autoFixableCount: 0,
    passed: errorCount === 0,
    suggestedFileName: '',
    durationMs: 1,
  };
}

/**
 * 对一份 PDF 终稿做只读复核：真实页数 + 文本层核心规则。
 * 全程在本机浏览器内完成，文件不会离开本机。
 */
export async function inspectPdf(
  input: ArrayBuffer | Uint8Array,
  fileName: string,
  pack: RulePack,
): Promise<PdfInspection> {
  const handle = await openPdfDocument(input);
  const pageTexts: string[] = [];
  for (let page = 1; page <= handle.pageCount; page += 1) {
    pageTexts.push(await handle.pageText(page));
  }
  await handle.destroy();

  const fullText = pageTexts.join('\n');
  const nameMatch = fullText.match(NAME_PATTERN);
  const studentIdMatch = fullText.match(STUDENT_ID_PATTERN);

  const diagnostics: Diagnostic[] = [];
  checkFileName(fileName, pack, diagnostics);
  checkPageCount(handle.pageCount, pack, diagnostics);
  checkIdCards(fullText, pack, diagnostics);
  checkEthnic(fullText, pack, diagnostics);
  checkPolitical(fullText, pack, diagnostics);
  checkDates(fullText, pack, diagnostics);
  checkPlaceholders(fullText, diagnostics);
  checkTextLength(fullText, pack, diagnostics);
  // 稳定 id：同一份 PDF 每次复核得到的编号完全一致。
  diagnostics.forEach((diagnostic, index) => {
    diagnostic.id = `${diagnostic.code}#${index}`;
  });

  const result = scoreOf(diagnostics, pack);
  result.fileName = fileName;
  result.suggestedFileName = fileName;

  const fields: Record<string, FieldExtraction> = {};
  const name = nameMatch?.[1] ?? null;
  const studentId = studentIdMatch?.[1] ?? null;
  if (name) fields.name = extraction('name', '姓名', name);
  if (studentId) fields.studentId = extraction('studentId', '学号', studentId);
  result.fields = fields;

  return { fileName, pageCount: handle.pageCount, pageTexts, fullText, name, studentId, result };
}
