/**
 * docxEngine.ts — OOXML parse / inspect / lossless write-back engine.
 *
 * Follows `.trae/skills/docx-ooxml-engine`:
 *  - OPC parts are preserved byte-for-byte; only `word/document.xml` is rewritten.
 *  - Text is merged at `<w:p>` level (fragmented `<w:r><w:t>` runs, proofErr,
 *    bookmarks and `lastRenderedPageBreak` are ignored while scanning).
 *  - Table matrices are rebuilt from `<w:gridSpan>` + `<w:vMerge>`.
 *  - Write-back only touches the target cell's `<w:t>` nodes; `<w:rPr>`,
 *    borders, column widths and every other part stay untouched.
 *  - XML is edited through the DOM (never regex on the serialised string) and
 *    re-serialised with an XML declaration, UTF-8, no BOM.
 */
import JSZip from 'jszip';
import { nativeMarks, cleanPaste } from './pasteChecks';
import { pageStatus, protectRow } from './pageChecks';
import {
  childElements,
  closestElement,
  createW,
  descendantElements,
  firstElement,
  isElement,
  localNameOf,
  parseXml,
  rAttr,
  serializeXml,
  setWAttr,
  stripInvalidXmlChars,
  wAttr,
  W_NS,
  XML_NS,
} from './dom';
import type {
  AppliedFix,
  BinaryFormatCode,
  BinaryFormatInspection,
  BinaryMagic,
  BodyBlock,
  CellEditPatch,
  CellModel,
  CheckboxItem,
  CheckboxTrack,
  CellImageRef,
  Diagnostic,
  DocxOperation,
  EditDiffEntry,
  FieldExtraction,
  FieldRule,
  PageBreakMark,
  PageGeometry,
  ParsedDocx,
  RowHeightRisk,
  TableModel,
  TemplateBaseline,
  TextChange,
} from '../types';

export const DOCX_MIME =
  'application/vnd.openxmlformats-officedocument.wordprocessingml.document';

export const DOCUMENT_PART = 'word/document.xml';
export const DOCUMENT_RELS_PART = 'word/_rels/document.xml.rels';
export const STYLES_PART = 'word/styles.xml';

/* ------------------------------------------------------------------ */
/* Magic-byte format guard                                             */
/* ------------------------------------------------------------------ */

/** OLE2 / Compound File Binary Format — what Word 97–2003 `.doc` really is. */
const OLE2_MAGIC = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1];
/** Local file header of every ZIP archive — what a real `.docx` starts with. */
const ZIP_MAGIC = [0x50, 0x4b, 0x03, 0x04];

// CFB 目录项以 UTF-16LE 保存流名，部分导出工具也会留下 ASCII 标记。
function hasEncryptedPackage(bytes: Uint8Array): boolean {
  const marker = 'EncryptedPackage';
  for (let start = bytes.indexOf(0x45, 8); start !== -1; start = bytes.indexOf(0x45, start + 1)) {
    const stride = bytes[start + 1] === 0 ? 2 : 1;
    let i = 0;
    while (i < marker.length && bytes[start + i * stride] === marker.charCodeAt(i) &&
      (stride === 1 || bytes[start + i * stride + 1] === 0)) i++;
    if (i === marker.length) return true;
  }
  return false;
}
/** `%PDF-` — the only reliable marker of a real PDF document. */
const PDF_MAGIC = [0x25, 0x50, 0x44, 0x46];

function startsWith(bytes: Uint8Array, magic: number[]): boolean {
  if (bytes.length < magic.length) return false;
  return magic.every((byte, index) => bytes[index] === byte);
}

function extensionOf(fileName: string): string {
  const dot = fileName.lastIndexOf('.');
  return dot === -1 ? '' : fileName.slice(dot).toLowerCase();
}

const RESAVE_STEPS = [
  '用 Word 或 WPS 打开该文件',
  '依次点击 文件 → 另存为',
  '在「保存类型」中选择 Word 文档 (*.docx)',
  '保存后重新上传新的 .docx 文件',
];

const PDF_STEPS = [
  'PDF 终稿只做只读复核：真实页数、文件命名与文本层核心规则',
  '如需一键无损修复，请回到 Word / WPS 导出源 .docx 文件后重新上传',
  '源 .docx 修复后再导出 PDF 终稿，两份材料保持一致',
];

function guardResult(
  code: BinaryFormatCode,
  extension: string,
  magic: BinaryMagic,
  title: string,
  message: string,
  steps: string[] = RESAVE_STEPS,
): BinaryFormatInspection {
  return { code, ok: code === 'OK', extension, magic, title, message, steps };
}

/**
 * Inspect a file's leading bytes before anything tries to unzip it.
 *
 * A `.doc` renamed to `.docx` still starts with the OLE2 signature, so the
 * extension alone can never be trusted — this is the only reliable check.
 * A real PDF is recognised by its `%PDF-` magic so the workbench can route it
 * to the read-only reviewer instead of mislabelling it as a broken `.docx`.
 */
export function inspectBinaryFormat(
  input: ArrayBuffer | Uint8Array,
  fileName: string,
): BinaryFormatInspection {
  const bytes = input instanceof Uint8Array ? input : new Uint8Array(input);
  const extension = extensionOf(fileName);

  const header = bytes.subarray(0, 8);
  if (extension === '.pdf' && startsWith(header, PDF_MAGIC)) {
    return guardResult(
      'PDF_FORMAT',
      extension,
      'pdf',
      '这是 PDF 终稿（只读复核）',
      '文件头为 %PDF-，属于 PDF 终稿。本工具可以对它做只读复核（真实页数 + 文本层规则），但无法无损写回。',
      PDF_STEPS,
    );
  }

  if (startsWith(header, OLE2_MAGIC)) {
    if (hasEncryptedPackage(bytes)) {
      return guardResult(
        'ENCRYPTED_DOCX', extension, 'ole2', '这是加密文档',
        '该文档已加密，请用 Word 或 WPS 打开，取消密码保护后另存为 .docx 再上传。',
        ['在 Word 或 WPS 中输入密码打开原件', '在「文件」中取消打开密码或文档加密', '另存为未加密的 .docx 文件后重新上传'],
      );
    }
    return extension === '.docx'
      ? guardResult(
          'FAKE_DOCX_FORMAT',
          extension,
          'ole2',
          '这是手动改后缀的伪 .docx',
          '文件头为 OLE2，可能是旧版 .doc 直接改了后缀。请用 Word 或 WPS 打开，另存为 .docx 后重新上传。',
        )
      : guardResult(
          'LEGACY_DOC_FORMAT',
          extension,
          'ole2',
          '这是旧版 .doc 文件',
          '这是旧版 .doc 文件，请用 Word 或 WPS 打开，另存为 .docx 后重新上传。请勿直接修改后缀名。',
        );
  }

  if (startsWith(header, ZIP_MAGIC)) {
    return guardResult('OK', extension, 'zip', '合法的 .docx 包', '文件头为 ZIP（OOXML）结构。');
  }

  return guardResult(
    'INVALID_OOXML_ARCHIVE',
    extension,
    'unknown',
    '假 .docx / 格式损坏',
    '文件不是有效的 .docx，可能已损坏或仅修改了后缀名。请用 Word 或 WPS 重新另存为 .docx 后上传。',
  );
}

/** Thrown instead of a bare `Error` so the UI can render structured guidance. */
export class BinaryFormatError extends Error {
  readonly inspection: BinaryFormatInspection;

  constructor(inspection: BinaryFormatInspection) {
    super(inspection.message);
    this.name = 'BinaryFormatError';
    this.inspection = inspection;
  }
}


/* ------------------------------------------------------------------ */
/* v1.5.1 · 三轨勾选框（Unicode / <w:sym> / 表单域）                    */
/* ------------------------------------------------------------------ */

export const W14_NS = 'http://schemas.microsoft.com/office/word/2010/wordml';

interface SymCheckboxSpec {
  /** 读：未选 / 已选的全部字符码（大写，无 0x 前缀）。 */
  unchecked: readonly string[];
  checked: readonly string[];
  /** 写：低位（00xx）与高位（F0xx）两套成对字符码 `[未选, 已选]`。 */
  low: readonly [string, string];
  high: readonly [string, string];
}

/**
 * 全国真表高频的符号字体勾选框。
 *  - `Wingdings 2`：未选 `00A3` / `F0A3`，已选 `0052` / `F052` / `0051` / `F051`
 *  - `Wingdings`  ：未选 `00A8` / `F0A8` / `006F` / `F06F`，已选 `00FE` / `F0FE`
 */
const SYM_CHECKBOX: Record<string, SymCheckboxSpec> = {
  'wingdings 2': {
    unchecked: ['00A3', 'F0A3'],
    checked: ['0052', 'F052', '0051', 'F051'],
    low: ['00A3', '0052'],
    high: ['F0A3', 'F052'],
  },
  wingdings: {
    unchecked: ['00A8', 'F0A8', '006F', 'F06F'],
    checked: ['00FE', 'F0FE', '00FC', 'F0FC', '00FD', 'F0FD'],
    low: ['00A8', '00FE'],
    high: ['F0A8', 'F0FE'],
  },
};

/** Unicode 轨：未选 / 已选字符。 */
const UNICODE_CHECKED = new Set(['☑', '☒', '■', '√', '✓', '✔', '\u2705']);
const UNICODE_BOXES = new Set(['□', '☐', ...UNICODE_CHECKED]);

function normalizeCharCode(raw: string | null): string {
  return (raw ?? '').trim().toUpperCase().replace(/^0X/, '');
}

function symSpecOf(sym: Element): SymCheckboxSpec | null {
  const font = (wAttr(sym, 'font') ?? '').trim().toLowerCase();
  return SYM_CHECKBOX[font] ?? null;
}

/** `checked` / `unchecked` / `null`（不是勾选框符号）。 */
function symCheckboxState(sym: Element): 'checked' | 'unchecked' | null {
  const char = normalizeCharCode(wAttr(sym, 'char'));
  if (/^(?:2611|2612|2713|2714)$/.test(char)) return 'checked';
  if (/^(?:2610|25A1)$/.test(char)) return 'unchecked';
  const spec = symSpecOf(sym);
  if (!spec) return null;
  if (spec.checked.includes(char)) return 'checked';
  if (spec.unchecked.includes(char)) return 'unchecked';
  return null;
}

/** 写回时保持原字符码的位段（`00xx` 还是 `F0xx`）。 */
function symTargetChar(sym: Element, checked: boolean): string | null {
  const spec = symSpecOf(sym);
  if (!spec) return null;
  const char = normalizeCharCode(wAttr(sym, 'char'));
  const pair = char.startsWith('F') ? spec.high : spec.low;
  return checked ? pair[1] : pair[0];
}

/** 任意前缀的属性读取（`w14:val` 等）。 */
function attrByLocalName(el: Element, localName: string): string | null {
  const attrs = el.attributes;
  for (let i = 0; i < attrs.length; i += 1) {
    const attr = attrs.item(i);
    if (attr && localNameOf(attr) === localName && attr.value !== '') return attr.value;
  }
  return null;
}

function onOffValue(el: Element | null): boolean {
  if (!el) return false;
  const raw = attrByLocalName(el, 'val');
  if (raw === null) return true; // 缺省 val 视为 true
  return /^(?:1|true|on)$/i.test(raw);
}

/** 旧式表单域 `<w:ffData><w:checkBox>` 的勾选状态。 */
function legacyCheckboxState(checkBox: Element): boolean {
  const checked = firstElement(checkBox, 'checked');
  if (checked) return onOffValue(checked);
  return onOffValue(firstElement(checkBox, 'default'));
}

/** 内容控件 `<w14:checkbox>` 的勾选状态。 */
function sdtCheckboxState(box: Element): boolean {
  return onOffValue(firstElement(box, 'checked'));
}

function glyphOf(checked: boolean): '□' | '☑' {
  return checked ? '☑' : '□';
}

/* ------------------------------------------------------------------ */
/* Text extraction                                                     */
/* ------------------------------------------------------------------ */

/** Elements that never contribute visible text. */
const NON_TEXT_TAGS = new Set([
  'pPr',
  'rPr',
  'sectPr',
  'tblPr',
  'trPr',
  'tcPr',
  'proofErr',
  'bookmarkStart',
  'bookmarkEnd',
  'lastRenderedPageBreak',
  'del',
  'instrText',
  'drawing',
  'pict',
  // 嵌套表格与文本框不参与外层单元格文本，避免污染外层矩阵。
  'tbl',
  'txbxContent',
]);

function collectText(node: Node, out: string[], nodes?: Element[]): void {
  const children = node.childNodes;
  for (let i = 0; i < children.length; i += 1) {
    const child = children.item(i);
    if (!child) continue;
    if (child.nodeType === 3) {
      out.push(child.nodeValue ?? '');
      continue;
    }
    if (!isElement(child)) continue;
    const name = localNameOf(child);

    // 勾选框三轨：把符号 / 表单域还原成可读的 □ / ☑。
    if (name === 'sym') {
      const state = symCheckboxState(child);
      if (state) out.push(glyphOf(state === 'checked'));
      continue;
    }
    if (name === 'fldChar' || name === 'fldSimple' || name === 'ffData') {
      const box = descendantElements(child, 'checkBox')[0];
      if (box) out.push(glyphOf(legacyCheckboxState(box)));
      continue;
    }
    if (name === 'sdtPr') {
      const box = descendantElements(child, 'checkbox')[0];
      if (box) out.push(glyphOf(sdtCheckboxState(box)));
      continue;
    }

    if (NON_TEXT_TAGS.has(name)) continue;
    if (nodes && (name === 't' || name === 'tab')) nodes[out.length] = child;
    if (name === 't') {
      out.push(child.textContent ?? '');
      continue;
    }
    if (name === 'tab') {
      out.push('\t');
      continue;
    }
    if (name === 'br' || name === 'cr') {
      out.push('\n');
      continue;
    }
    collectText(child, out, nodes);
  }
}

/** Merge every `<w:t>` fragment of one paragraph, in document order. */
export function paragraphText(p: Element): string {
  const parts: string[] = [];
  collectText(p, parts);
  return parts.join('');
}

/**
 * 深度读取：把嵌套 `<w:tbl>` 与 `<w:txbxContent>` 里的段落也纳入。
 * 用于占位符 / 红字 / 批注 / 修订 / 关键字段扫描，绝不改动外层矩阵。
 */
export function deepParagraphs(root: Element): Element[] {
  return descendantElements(root, 'p');
}

/** 深度文本（段落以 `\n` 连接），包含嵌套表格与文本框内容。 */
export function deepText(root: Element): string {
  return deepParagraphs(root)
    .map((p) => paragraphText(p).replace(/\u00a0/g, ' ').trim())
    .filter((line) => line !== '')
    .join('\n');
}

/** Direct paragraphs of a cell (including `<w:sdt><w:sdtContent>` wrappers). */
export function cellParagraphs(tc: Element): Element[] {
  const out: Element[] = [];
  for (const child of childElements(tc)) {
    const name = localNameOf(child);
    if (name === 'p') {
      out.push(child);
    } else if (name === 'sdt') {
      const content = firstElement(child, 'sdtContent');
      if (!content) continue;
      for (const inner of childElements(content)) {
        if (localNameOf(inner) === 'p') out.push(inner);
      }
    }
  }
  return out;
}

/** Cell text: paragraphs joined by `\n`, each line trimmed, edges cleaned. */
export function cellText(tc: Element): string {
  const lines = cellParagraphs(tc).map((p) => paragraphText(p).replace(/\u00a0/g, ' ').trim());
  for (const sdt of childElements(tc, 'sdt')) {
    const pr = firstElement(sdt, 'sdtPr');
    const box = pr && descendantElements(pr, 'checkbox')[0];
    if (box && sdtCheckboxState(box)) lines.unshift('☑');
  }
  while (lines.length > 0 && lines[lines.length - 1] === '') lines.pop();
  return lines.join('\n');
}

/** Every font name referenced by `<w:rFonts>` under `root`. */
export function fontsIn(root: Element): string[] {
  const found = new Set<string>();
  for (const rFonts of descendantElements(root, 'rFonts')) {
    for (const attrName of ['ascii', 'eastAsia', 'hAnsi', 'cs']) {
      const value = wAttr(rFonts, attrName);
      if (value) found.add(value.trim());
    }
  }
  return [...found];
}

/* ------------------------------------------------------------------ */
/* 勾选框扫描与定点无损改写                                            */
/* ------------------------------------------------------------------ */

interface RawCheckbox {
  track: CheckboxTrack;
  /** 定点写回锚点。 */
  node: Element;
  /** unicode 轨：方框字符在 `<w:t>` 文本里的偏移。 */
  offset: number;
  font: string;
  char: string;
  checked: boolean;
  /** 域的缓存结果也可能是 <w:t>，只占显示位置，不可当普通文本改写。 */
  readOnly?: boolean;
}

type CheckboxToken =
  | { type: 'box'; box: RawCheckbox }
  | { type: 'text'; value: string };

function scanCheckboxTokens(root: Element): CheckboxToken[] {
  const tokens: CheckboxToken[] = [];
  let fieldDepth = 0;
  const walk = (node: Node): void => {
    const children = node.childNodes;
    for (let i = 0; i < children.length; i += 1) {
      const child = children.item(i);
      if (!isElement(child)) continue;
      const name = localNameOf(child);
      if (NON_TEXT_TAGS.has(name)) continue;

      if (name === 'fldChar' || name === 'fldSimple') {
        const type = wAttr(child, 'fldCharType');
        if (type === 'begin') fieldDepth += 1;
        if (type === 'end') fieldDepth = Math.max(0, fieldDepth - 1);
        // 与 collectText 一致：简单域不展示内部的缓存文本。
        const data = descendantElements(child, 'ffData')[0];
        if (data) walk(data);
        continue;
      }

      if (name === 'sym') {
        const state = symCheckboxState(child);
        if (state) {
          tokens.push({
            type: 'box',
            box: {
              track: 'sym',
              node: child,
              offset: 0,
              font: (wAttr(child, 'font') ?? '').trim(),
              char: normalizeCharCode(wAttr(child, 'char')),
              checked: state === 'checked',
            },
          });
        }
        continue;
      }

      if (name === 't') {
        const text = child.textContent ?? '';
        let start = 0;
        for (let offset = 0; offset < text.length; offset += 1) {
          const char = text[offset];
          if (!UNICODE_BOXES.has(char)) continue;
          if (start < offset) tokens.push({ type: 'text', value: text.slice(start, offset) });
          start = offset + 1;
          tokens.push({
            type: 'box',
            box: {
              track: 'unicode',
              node: child,
              offset,
              font: '',
              char,
              checked: UNICODE_CHECKED.has(char),
              readOnly: fieldDepth > 0 || !!closestElement(child, 'sdt') || child.namespaceURI !== root.namespaceURI,
            },
          });
        }
        if (start < text.length) tokens.push({ type: 'text', value: text.slice(start) });
        continue;
      }

      if (name === 'checkBox') {
        tokens.push({
          type: 'box',
          box: {
            track: 'field',
            node: child,
            offset: 0,
            font: '',
            char: '',
            checked: legacyCheckboxState(child),
          },
        });
        continue;
      }

      if (name === 'checkbox') {
        tokens.push({
          type: 'box',
          box: {
            track: 'field',
            node: child,
            offset: 0,
            font: '',
            char: '',
            checked: sdtCheckboxState(child),
          },
        });
        continue;
      }

      if (name === 'br' || name === 'cr' || name === 'tab') {
        tokens.push({ type: 'text', value: '\n' });
        continue;
      }

      walk(child);
    }
  };
  walk(root);
  return tokens;
}

const BOX_LABEL = /^\s*(\S*)/;

function rawCheckboxes(root: Element): { boxes: RawCheckbox[]; labels: string[] } {
  const tokens = scanCheckboxTokens(root);
  const boxes: RawCheckbox[] = [];
  const labels: string[] = [];
  let buffer = '';

  const flush = (): void => {
    if (boxes.length === 0) return;
    const match = buffer.match(BOX_LABEL);
    labels[boxes.length - 1] = match ? match[1] : '';
    buffer = '';
  };

  for (const token of tokens) {
    if (token.type === 'box') {
      flush();
      boxes.push(token.box);
      labels.push('');
      continue;
    }
    if (boxes.length === 0) continue;
    if (token.value.includes('\n')) {
      buffer += token.value.slice(0, token.value.indexOf('\n'));
      flush();
      buffer = token.value.slice(token.value.indexOf('\n') + 1);
      continue;
    }
    buffer += token.value;
  }
  flush();
  return { boxes, labels };
}

export type CheckboxTarget = { paragraphIndex: number } | { tableIndex: number; row: number; col: number };

/** index 是三轨合并后的序号，char 用于防止预览过期时误改。 */
export type UnicodeCheckboxEdit = CheckboxTarget & {
  kind: 'toggleUnicodeCheckbox';
  index: number;
  char: string;
};

function canToggleUnicode(box: RawCheckbox): boolean {
  return box.track === 'unicode' && !box.readOnly && /[□☐☑☒■]/.test(box.char);
}

/** 按显示顺序对齐三轨。预览可能已裁去空格或脱敏，不能用显示位置写回 XML。 */
export function previewUnicodeCheckboxes(root: Element, text: string) {
  if (!/[□☐☑☒■]/.test(text)) return [];
  const { boxes } = rawCheckboxes(root);
  const items: { position: number; index: number; char: string; checked: boolean }[] = [];
  let index = 0;
  for (let position = 0; position < text.length; position += 1) {
    const char = text[position];
    if (!UNICODE_BOXES.has(char)) continue;
    const box = boxes[index];
    if (!box || char !== (box.track === 'unicode' ? box.char : glyphOf(box.checked))) return [];
    if (canToggleUnicode(box)) items.push({ position, index, char, checked: box.checked });
    index += 1;
  }
  return index === boxes.length ? items : [];
}

/** 一个单元格里的全部勾选框（跨三轨，按文档顺序）。 */
export function scanCellCheckboxes(
  tc: Element,
  tableIndex = 0,
  row = 0,
  col = 0,
): CheckboxItem[] {
  const { boxes, labels } = rawCheckboxes(tc);
  return boxes.map((box, index) => ({
    index,
    track: box.track,
    label: labels[index] ?? '',
    checked: box.checked,
    glyph: glyphOf(box.checked),
    tableIndex,
    row,
    col,
    node: box.node,
    offset: box.offset,
    font: box.font,
    char: box.char,
  }));
}

/** 整份文档的勾选框（跳过纵向合并的续行单元格）。 */
export function collectCheckboxItems(parsed: ParsedDocx): CheckboxItem[] {
  const items: CheckboxItem[] = [];
  for (const table of parsed.tables) {
    for (const cells of table.rows) {
      for (const cell of cells) {
        if (cell.continuation) continue;
        items.push(...scanCellCheckboxes(cell.tc, table.index, cell.row, cell.col));
      }
    }
  }
  return items;
}

function setOnOff(el: Element, value: boolean): void {
  const text = value ? '1' : '0';
  const attrs = el.attributes;
  for (let i = 0; i < attrs.length; i += 1) {
    const attr = attrs.item(i);
    if (attr && localNameOf(attr) === 'val') {
      el.setAttribute(attr.name, text);
      return;
    }
  }
  if (el.namespaceURI === W14_NS) {
    el.setAttributeNS(W14_NS, 'w14:val', text);
    return;
  }
  setWAttr(el, 'val', text);
}

function writeUnicodeBox(box: RawCheckbox, checked: boolean): void {
  const text = box.node.textContent ?? '';
  // 仅替换原 <w:t> 内的一个字符，不重建 run，也不移除已有的 xml:space。
  box.node.textContent = text.slice(0, box.offset) + glyphOf(checked) + text.slice(box.offset + 1);
  if (needsSpacePreserve(text)) box.node.setAttributeNS(XML_NS, 'xml:space', 'preserve');
}

/** 预览点选只允许普通文本方框，绝不退回整格或整段覆盖。 */
function toggleUnicodeCheckbox(parsed: ParsedDocx, edit: UnicodeCheckboxEdit): EditDiffEntry | null {
  const root = 'paragraphIndex' in edit
    ? parsed.paragraphNodes[edit.paragraphIndex]
    : findCellByCoordinate(parsed, edit.tableIndex, edit.row, edit.col)?.tc;
  if (!root) return null;
  const box = rawCheckboxes(root).boxes[edit.index];
  if (!box || !canToggleUnicode(box) || box.char !== edit.char) return null;

  writeUnicodeBox(box, !box.checked);
  return {
    field: `勾选框 ${edit.index + 1}`,
    coordinate: 'paragraphIndex' in edit
      ? `正文第 ${edit.paragraphIndex + 1} 段`
      : coordinateLabel(edit.tableIndex, edit.row, edit.col),
    before: box.char,
    after: glyphOf(!box.checked),
    source: '勾选点选',
  };
}

/**
 * 定点无损改写：只翻转第 `index` 个勾选框节点，原轨道、原字体与排版全部保留。
 * 返回 `false` 表示该序号不存在。
 */
export function applyCheckboxSelectionLossless(
  tc: Element,
  index: number,
  checked: boolean,
): boolean {
  const { boxes } = rawCheckboxes(tc);
  const box = boxes[index];
  if (!box) return false;

  if (box.track === 'unicode') {
    if (box.readOnly) return false;
    writeUnicodeBox(box, checked);
    return true;
  }

  if (box.track === 'sym') {
    const target = symTargetChar(box.node, checked);
    if (!target) return false;
    setWAttr(box.node, 'char', target);
    return true;
  }

  // 表单域 / 内容控件：只改 <w:checked>，不碰字体与域结构。
  const document = box.node.ownerDocument;
  if (!document) return false;
  const existing = firstElement(box.node, 'checked');
  if (existing) {
    setOnOff(existing, checked);
    return true;
  }
  const created = box.node.namespaceURI === W14_NS
    ? document.createElementNS(W14_NS, 'w14:checked')
    : createW(document, 'checked');
  setOnOff(created, checked);
  const fallback = firstElement(box.node, 'default');
  if (fallback && fallback.nextSibling) {
    box.node.insertBefore(created, fallback.nextSibling);
  } else {
    box.node.appendChild(created);
  }
  return true;
}

/* ------------------------------------------------------------------ */
/* Table matrix reconstruction                                         */
/* ------------------------------------------------------------------ */

function numericAttr(el: Element | null, name: string): number | null {
  const raw = wAttr(el, name);
  if (raw === null || !/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)$/.test(raw.trim())) return null;
  const parsed = Number.parseFloat(raw);
  return Number.isFinite(parsed) ? parsed : null;
}

function intAttr(el: Element | null, name: string): number {
  const raw = wAttr(el, name);
  if (!raw || !/^[+-]?\d+$/.test(raw.trim())) return 0;
  const parsed = Number.parseInt(raw, 10);
  return Number.isFinite(parsed) ? parsed : 0;
}

/**
 * Read a numeric property stored as a child element, e.g.
 * `<w:gridSpan w:val="3"/>` inside `<w:tcPr>`.
 */
function childInt(parent: Element | null, name: string): number {
  if (!parent) return 0;
  return intAttr(firstElement(parent, name), 'val');
}

function cellProperties(tc: Element): Element | null {
  return firstElement(tc, 'tcPr');
}

/* ------------------------------------------------------------------ */
/* Page geometry (`<w:sectPr>`)                                        */
/* ------------------------------------------------------------------ */

/** A4 portrait — Word's default when a document declares no `<w:sectPr>`. */
const DEFAULT_PAGE_WIDTH = 11906;
const DEFAULT_PAGE_HEIGHT = 16838;
const DEFAULT_PAGE_MARGIN = 1440;

/** 单元格边距兜底：OOXML 规定左右各 108 twips，上下为 0。 */
const DEFAULT_CELL_MARGIN = { left: 108, right: 108, top: 0, bottom: 0 } as const;

/** `w:type="pct"` 的数值单位是「百分之一的五十倍」（5000 = 100%）。 */
const PCT_FULL = 5000;

/** Geometry resolved from a single `<w:sectPr>` element. */
function geometryOfSectPr(sectPr: Element | null): PageGeometry {
  const pgSz = sectPr ? firstElement(sectPr, 'pgSz') : null;
  const pgMar = sectPr ? firstElement(sectPr, 'pgMar') : null;

  let widthTwips = numericAttr(pgSz, 'w') || DEFAULT_PAGE_WIDTH;
  let heightTwips = numericAttr(pgSz, 'h') || DEFAULT_PAGE_HEIGHT;
  const landscape = wAttr(pgSz, 'orient') === 'landscape';
  if (landscape && widthTwips < heightTwips) {
    [widthTwips, heightTwips] = [heightTwips, widthTwips];
  }

  const sideMargin = (name: string) => {
    const value = numericAttr(pgMar, name);
    return value !== null && value >= 0 ? value : DEFAULT_PAGE_MARGIN;
  };
  const marginLeft = sideMargin('left');
  const marginRight = sideMargin('right');
  const marginTop = sideMargin('top');
  const marginBottom = sideMargin('bottom');

  return {
    widthTwips,
    heightTwips,
    sizeDeclared: (numericAttr(pgSz, 'w') ?? 0) > 0 && (numericAttr(pgSz, 'h') ?? 0) > 0,
    marginsDeclared: ['left', 'right'].every((side) => {
      const value = numericAttr(pgMar, side);
      return value !== null && value >= 0;
    }),
    orientation: landscape ? 'landscape' : 'portrait',
    marginLeft,
    marginRight,
    marginTop,
    marginBottom,
    usableWidthTwips: Math.max(1440, widthTwips - marginLeft - marginRight),
    usableHeightTwips: Math.max(1440, heightTwips - marginTop - marginBottom),
  };
}

export function readPageGeometry(document: Document): PageGeometry {
  const root = document.documentElement;
  const body = root ? descendantElements(root, 'body')[0] : undefined;
  const sections = body ? descendantElements(body, 'sectPr') : [];
  const sectPr = sections[sections.length - 1] ?? null;
  return geometryOfSectPr(sectPr);
}

/**
 * 按文档流顺序扫描**全部**分节符（段落级 `<w:pPr><w:sectPr>` + 末尾
 * `<w:body><w:sectPr>`），把每张表格归属到它真实所在的节。
 *
 * OOXML 语义：段落级分节符结束的是「它之前的那一节」，因此扫描时把表格
 * 暂存起来，遇到分节符就整批结算；文档末尾的 `<w:body><w:sectPr>` 结算最后一批。
 */
export function readTableSectionGeometries(body: Element): Map<Element, PageGeometry> {
  const out = new Map<Element, PageGeometry>();
  let pending: Element[] = [];

  const flush = (sectPr: Element | null): void => {
    if (pending.length === 0) return;
    const geometry = geometryOfSectPr(sectPr);
    for (const tbl of pending) out.set(tbl, geometry);
    pending = [];
  };

  const visit = (children: Element[]): void => {
    for (const child of children) {
      const name = localNameOf(child);
      if (name === 'tbl') {
        pending.push(child);
        continue;
      }
      if (name === 'p') {
        const pPr = firstElement(child, 'pPr');
        const sectPr = pPr ? firstElement(pPr, 'sectPr') : null;
        if (sectPr) flush(sectPr);
        continue;
      }
      if (name === 'sdt') {
        const content = firstElement(child, 'sdtContent');
        if (content) visit(childElements(content));
        continue;
      }
      if (name === 'sectPr') {
        // `<w:body><w:sectPr>` —— 文档最后一节。
        flush(child);
      }
    }
  };

  visit(childElements(body));
  // 没有结尾分节符时，用 Word 的 A4 默认值兜底。
  flush(null);
  return out;
}

/* ------------------------------------------------------------------ */
/* Fixed row height estimation                                         */
/* ------------------------------------------------------------------ */

/** Word's default body size (小四 / 10.5 pt) when a run declares no `w:sz`. */
const DEFAULT_FONT_HALF_POINTS = 21;
/** Only flag a row when the estimate clearly exceeds the locked height. */
const CLIP_SAFETY_FACTOR = 1.2;

/** Twips per point — the OOXML unit used by every width and height here. */
const TWIPS_PER_POINT = 20;

/** CJK / full-width glyphs occupy a full em; everything else roughly half. */
function textWidthTwips(text: string, fontPoints: number): number {
  let points = 0;
  for (const char of text) {
    const code = char.codePointAt(0) ?? 0;
    points += code > 0x2e7f ? fontPoints : fontPoints * 0.5;
  }
  return points * TWIPS_PER_POINT;
}

function largestFontHalfPoints(root: Element): number {
  let largest = 0;
  for (const sz of descendantElements(root, 'sz')) {
    largest = Math.max(largest, intAttr(sz, 'val'));
  }
  return largest > 0 ? largest : DEFAULT_FONT_HALF_POINTS;
}

function paragraphHeightTwips(p: Element, usableTwips: number): number {
  const fontPoints = largestFontHalfPoints(p) / 2;
  const pPr = firstElement(p, 'pPr');
  const spacing = pPr ? firstElement(pPr, 'spacing') : null;
  const lineRule = spacing ? wAttr(spacing, 'lineRule') : null;
  const lineValue = spacing ? intAttr(spacing, 'line') : 0;

  let lineTwips = Math.round(fontPoints * TWIPS_PER_POINT * 1.3);
  if (lineValue > 0) {
    lineTwips =
      lineRule === 'exact' || lineRule === 'atLeast'
        ? lineValue
        : Math.round(fontPoints * TWIPS_PER_POINT * (lineValue / 240));
  }

  let lines = 0;
  for (const segment of paragraphText(p).split('\n')) {
    lines += Math.max(1, Math.ceil(textWidthTwips(segment, fontPoints) / usableTwips));
  }

  const before = spacing ? intAttr(spacing, 'before') : 0;
  const after = spacing ? intAttr(spacing, 'after') : 0;
  return lines * lineTwips + before + after;
}

interface CellMargins {
  left: number;
  right: number;
  top: number;
  bottom: number;
}

function marginOf(mar: Element | null, side: string): number | null {
  if (!mar) return null;
  const el = firstElement(mar, side);
  if (!el) return null;
  const value = intAttr(el, 'w');
  return value >= 0 ? value : null;
}

/**
 * 单元格真实边距，按 OOXML 继承顺序读取：
 * `<w:tcPr><w:tcMar>` → `<w:tblPr><w:tblCellMar>` →
 * `word/styles.xml` 中对应 `tblStyle` 定义的 `tblCellMar` → 兜底（左右各 108 twips）。
 */
export function cellMarginsOf(
  tc: Element,
  tbl: Element,
  styleCellMar: Element | null = null,
): CellMargins {
  const tcPr = cellProperties(tc);
  const tcMar = tcPr ? firstElement(tcPr, 'tcMar') : null;
  const tblPr = firstElement(tbl, 'tblPr');
  const tblCellMar = tblPr ? firstElement(tblPr, 'tblCellMar') : null;
  const pick = (side: keyof CellMargins): number =>
    marginOf(tcMar, side) ??
    marginOf(tblCellMar, side) ??
    marginOf(styleCellMar, side) ??
    DEFAULT_CELL_MARGIN[side];
  return { left: pick('left'), right: pick('right'), top: pick('top'), bottom: pick('bottom') };
}

/**
 * 读取 `word/styles.xml` 中每条表格样式定义的 `tblCellMar`。
 *
 * 返回 `styleId → <w:tblCellMar>`，供表格默认边距继承链的第三级使用。
 */
export function readTableStyleCellMargins(stylesXml: string | null): Map<string, Element> {
  const out = new Map<string, Element>();
  if (!stylesXml) return out;
  const root = parseXml(stylesXml).documentElement;
  for (const style of descendantElements(root, 'style')) {
    if (wAttr(style, 'type') !== 'table') continue;
    const styleId = wAttr(style, 'styleId');
    if (!styleId) continue;
    const tblPr = firstElement(style, 'tblPr');
    const tblCellMar = tblPr ? firstElement(tblPr, 'tblCellMar') : null;
    if (tblCellMar) out.set(styleId, tblCellMar);
  }
  return out;
}

/** 表格引用的样式 ID（`<w:tblPr><w:tblStyle w:val="…">`）。 */
function tableStyleId(tbl: Element): string | null {
  const tblPr = firstElement(tbl, 'tblPr');
  const tblStyle = tblPr ? firstElement(tblPr, 'tblStyle') : null;
  return tblStyle ? wAttr(tblStyle, 'val') : null;
}

/** Minimum height a cell needs so that none of its text is clipped. */
function cellRequiredTwips(tc: Element, widthTwips: number, margins: CellMargins): number {
  const usable = Math.max(240, widthTwips - margins.left - margins.right);
  let total = margins.top + margins.bottom;
  for (const p of cellParagraphs(tc)) total += paragraphHeightTwips(p, usable);
  return total;
}

/** 表格总宽：`tblW`（dxa / pct）→ `tblGrid` 合计 → 页面可用宽度。 */
export function tableWidthTwips(tbl: Element, page: PageGeometry): number {
  const tblPr = firstElement(tbl, 'tblPr');
  const tblW = tblPr ? firstElement(tblPr, 'tblW') : null;
  if (tblW) {
    const type = wAttr(tblW, 'type') ?? 'dxa';
    const value = numericAttr(tblW, 'w') ?? 0;
    if (type === 'dxa' && value > 0) return value;
    if (type === 'pct' && value > 0) {
      return Math.round((value / PCT_FULL) * page.usableWidthTwips);
    }
  }
  const tblGrid = firstElement(tbl, 'tblGrid');
  const gridCols = tblGrid ? childElements(tblGrid, 'gridCol') : [];
  const sum = gridCols.reduce((total, col) => total + (numericAttr(col, 'w') ?? 0), 0);
  if (sum > 0) return sum;
  return page.usableWidthTwips;
}

/** 单元格宽度：`tcW`（dxa / pct）→ `tblGrid` 片段 → 表格均分。 */
function cellWidthTwips(
  tc: Element,
  colWidths: number[],
  col: number,
  span: number,
  tableWidth: number,
): number {
  const tcPr = cellProperties(tc);
  const tcW = tcPr ? firstElement(tcPr, 'tcW') : null;
  if (tcW) {
    const type = wAttr(tcW, 'type') ?? 'dxa';
    const declared = numericAttr(tcW, 'w') ?? 0;
    if (type === 'dxa' && declared > 0) return declared;
    if (type === 'pct' && declared > 0) {
      return Math.round((declared / PCT_FULL) * tableWidth);
    }
  }
  const fromGrid = colWidths.slice(col, col + span).reduce((sum, width) => sum + width, 0);
  if (fromGrid > 0) return fromGrid;
  const columns = Math.max(1, colWidths.length);
  return Math.round((tableWidth / columns) * span);
}

/**
 * Detect rows locked to `<w:trHeight w:hRule="exact">` whose content needs more
 * vertical room than the locked height — the text is silently clipped by Word.
 */
function findRowHeightRisks(
  tr: Element,
  tbl: Element,
  rowCells: CellModel[],
  colWidths: number[],
  tableWidth: number,
  row: number,
  styleCellMar: Element | null,
): RowHeightRisk[] {
  const trPr = firstElement(tr, 'trPr');
  const trHeight = trPr ? firstElement(trPr, 'trHeight') : null;
  if (!trHeight || wAttr(trHeight, 'hRule') !== 'exact') return [];

  const exactTwips = intAttr(trHeight, 'val');
  if (exactTwips <= 0) return [];

  let worst: RowHeightRisk | null = null;
  for (const cell of rowCells) {
    if (cell.continuation) continue;
    const width = cellWidthTwips(cell.tc, colWidths, cell.col - 1, cell.colSpan, tableWidth);
    const required = cellRequiredTwips(
      cell.tc,
      width,
      cellMarginsOf(cell.tc, tbl, styleCellMar),
    );
    if (!worst || required > worst.requiredTwips) {
      worst = {
        row,
        col: cell.col,
        exactTwips,
        requiredTwips: required,
        fontHalfPoints: largestFontHalfPoints(cell.tc),
      };
    }
  }

  if (!worst || worst.requiredTwips <= worst.exactTwips * CLIP_SAFETY_FACTOR) return [];
  return [worst];
}

export function extractTemplateBaseline(doc: ParsedDocx): TemplateBaseline {
  return {
    fileName: doc.fileName,
    fonts: [...doc.fonts],
    tables: doc.tables.map((table) => {
      const headers: TemplateBaseline['tables'][number]['headers'] = [];
      const exactRows: TemplateBaseline['tables'][number]['exactRows'] = [];
      const rows = childElements(table.tbl, 'tr');
      const mergeLayout = table.rows.map((cells, offset) => {
        const props = firstElement(rows[offset], 'trPr');
        const height = props && firstElement(props, 'trHeight');
        if (height && wAttr(height, 'hRule') === 'exact') {
          const risk = table.rowHeightRisks.find((r) => r.row === offset + 1);
          exactRows.push({ row: offset + 1, twips: intAttr(height, 'val'), requiredTwips: risk?.requiredTwips ?? 0 });
        }
        const header = props && firstElement(props, 'tblHeader');
        if (offset === 0 || (header && !['0', 'false', 'off'].includes(wAttr(header, 'val') ?? ''))) {
          for (const { row, col, text, continuation } of cells) {
            if (!continuation && text.trim()) headers.push({ row, col, text: text.replace(/\s+/g, '') });
          }
        }
        return cells.map((c) => `${c.col}:${c.colSpan}:${c.continuation ? 0 : c.rowSpan}`).join('|');
      });
      return { rowCount: rows.length, columnCount: table.columnCount, mergeLayout, headers, exactRows,
        pageStatus: pageStatus(table).label, nativeMarks: nativeMarks(table) };
    }),
  };
}

function buildTable(
  tbl: Element,
  index: number,
  cellIndex: Map<Element, CellModel>,
  page: PageGeometry,
  styleCellMar: Element | null = null,
): TableModel {
  const tblGrid = firstElement(tbl, 'tblGrid');
  const gridCols = tblGrid ? childElements(tblGrid, 'gridCol') : [];
  const colWidths = gridCols.map((col) => numericAttr(col, 'w') ?? 0);
  const tableWidth = tableWidthTwips(tbl, page);
  const gridColCount = gridCols.length;
  const rowElements = childElements(tbl, 'tr');
  const rows: CellModel[][] = [];
  const matrix: (CellModel | null)[][] = [];
  const rowHeightRisks: RowHeightRisk[] = [];
  let columnCount = gridColCount;

  rowElements.forEach((tr, rowOffset) => {
    const trPr = firstElement(tr, 'trPr');
    let col = childInt(trPr, 'gridBefore');
    const rowCells: CellModel[] = [];
    const rowMatrix: (CellModel | null)[] = [];

    for (const tc of childElements(tr, 'tc')) {
      const tcPr = cellProperties(tc);
      const span = Math.max(1, childInt(tcPr, 'gridSpan'));
      const vMergeEl = tcPr ? firstElement(tcPr, 'vMerge') : null;
      const vMergeVal = vMergeEl ? (wAttr(vMergeEl, 'val') ?? 'continue') : null;

      const cell: CellModel = {
        row: rowOffset + 1,
        col: col + 1,
        colSpan: span,
        rowSpan: 1,
        text: cellText(tc),
        tc,
        fonts: fontsIn(tc),
        continuation: false,
      };

      let origin: CellModel = cell;
      if (vMergeVal === 'continue' && rowOffset > 0) {
        const above = matrix[rowOffset - 1]?.[col] ?? null;
        if (above) {
          above.rowSpan += 1;
          origin = above;
          cell.continuation = true;
        }
      }

      rowCells.push(cell);
      cellIndex.set(tc, cell);
      for (let i = 0; i < span; i += 1) {
        rowMatrix[col + i] = origin;
      }
      col += span;
    }

    const gridAfter = childInt(trPr, 'gridAfter');
    columnCount = Math.max(columnCount, col + gridAfter, rowMatrix.length);
    rowHeightRisks.push(
      ...findRowHeightRisks(
        tr,
        tbl,
        rowCells,
        colWidths,
        tableWidth,
        rowOffset + 1,
        styleCellMar,
      ),
    );
    rows.push(rowCells);
    matrix.push(rowMatrix);
  });

  for (const rowMatrix of matrix) {
    for (let i = 0; i < columnCount; i += 1) {
      if (rowMatrix[i] === undefined) rowMatrix[i] = null;
    }
  }

  return { index, rows, matrix, columnCount, colWidths, rowHeightRisks, pageGeometry: page, tbl };
}

/* ------------------------------------------------------------------ */
/* Parsing                                                             */
/* ------------------------------------------------------------------ */

export function coordinateLabel(tableIndex: number, row: number, col: number): string {
  return `Table ${tableIndex} · R${row}C${col}`;
}

function truncate(value: string, max = 36): string {
  const flat = value.replace(/\s+/g, ' ').trim();
  return flat.length > max ? `${flat.slice(0, max)}…` : flat;
}

function collectPageBreaks(
  body: Element,
  tables: TableModel[],
  cellIndex: Map<Element, CellModel>,
): PageBreakMark[] {
  const tableIndexByEl = new Map<Element, number>();
  for (const table of tables) tableIndexByEl.set(table.tbl, table.index);

  const marks: PageBreakMark[] = [];
  const push = (el: Element, kind: 'rendered' | 'manual'): void => {
    const tbl = closestElement(el.parentNode, 'tbl');
    const cell = closestElement(el.parentNode, 'tc');
    const model = cell ? cellIndex.get(cell) ?? null : null;
    const ownerParagraph = closestElement(el.parentNode, 'p');
    marks.push({
      kind,
      inTable: !!tbl,
      tableIndex: tbl ? tableIndexByEl.get(tbl) ?? null : null,
      row: model ? model.row : null,
      col: model ? model.col : null,
      context: ownerParagraph ? truncate(paragraphText(ownerParagraph)) : '',
      element: el,
    });
  };

  for (const el of descendantElements(body, 'lastRenderedPageBreak')) push(el, 'rendered');
  for (const br of descendantElements(body, 'br')) {
    if (wAttr(br, 'type') === 'page') push(br, 'manual');
  }
  return marks;
}

export async function parseDocx(
  input: ArrayBuffer | Uint8Array | Blob,
  fileName: string,
): Promise<ParsedDocx> {
  const bytes = input instanceof Blob ? await input.arrayBuffer() : input;
  const { zip, document, body } = await openDocxPackage(bytes, fileName);

  const cellIndex = new Map<Element, CellModel>();
  const page = readPageGeometry(document);
  // 分节横向页边界：每张表格归属到它真实所在的 Section 的页宽 / 页边距 / 方向。
  const tableGeometry = readTableSectionGeometries(body);
  // 表格默认边距继承链第三级：styles.xml 中对应 tblStyle 定义的 tblCellMar。
  const stylesPart = zip.file(STYLES_PART);
  let styleCellMargins: Map<string, Element>;
  try {
    styleCellMargins = readTableStyleCellMargins(stylesPart ? await stylesPart.async('string') : null);
  } catch {
    throw invalidDocxArchive(fileName);
  }
  const tables = descendantElements(body, 'tbl').map((tbl, i) => {
    const styleId = tableStyleId(tbl);
    const styleCellMar = styleId ? (styleCellMargins.get(styleId) ?? null) : null;
    return buildTable(tbl, i + 1, cellIndex, tableGeometry.get(tbl) ?? page, styleCellMar);
  });
  const tableIndexByEl = new Map<Element, number>();
  tables.forEach((table) => tableIndexByEl.set(table.tbl, table.index));

  const paragraphs: string[] = [];
  const paragraphNodes: Element[] = [];
  const blocks: BodyBlock[] = [];
  for (const child of childElements(body)) {
    const name = localNameOf(child);
    if (name === 'p') {
      const text = paragraphText(child).replace(/\u00a0/g, ' ').trim();
      if (!text) continue;
      paragraphs.push(text);
      paragraphNodes.push(child);
      blocks.push({ kind: 'paragraph', text });
      continue;
    }
    if (name === 'tbl') {
      const tableIndex = tableIndexByEl.get(child);
      if (tableIndex) blocks.push({ kind: 'table', tableIndex });
      continue;
    }
    if (name === 'sdt') {
      const content = firstElement(child, 'sdtContent');
      if (!content) continue;
      for (const inner of childElements(content)) {
        if (localNameOf(inner) !== 'tbl') continue;
        const tableIndex = tableIndexByEl.get(inner);
        if (tableIndex) blocks.push({ kind: 'table', tableIndex });
      }
    }
  }

  const fontSet = new Set<string>(fontsIn(body));
  for (const table of tables) {
    for (const row of table.rows) {
      for (const cell of row) cell.fonts.forEach((f) => fontSet.add(f));
    }
  }

  const relationships: Record<string, string> = {};
  const relsPart = zip.file(DOCUMENT_RELS_PART);
  let images: ParsedDocx['images'];
  try {
    if (relsPart) {
      for (const [id, target] of relationshipTargets(await relsPart.async('string'))) {
        if (target.startsWith('http') || target.startsWith('mailto:')) continue;
        relationships[id] = resolveRelPath(target);
      }
    }
    images = await readEmbeddedImages(body, zip, relationships, cellIndex, tableIndexByEl);
  } catch {
    throw invalidDocxArchive(fileName);
  }

  return {
    fileName,
    zip,
    document,
    tables,
    paragraphs,
    paragraphNodes,
    blocks,
    fonts: [...fontSet].sort((a, b) => a.localeCompare(b, 'zh-Hans-CN')),
    pageBreaks: collectPageBreaks(body, tables, cellIndex),
    page,
    relationships,
    images,
  };
}

/* ------------------------------------------------------------------ */
/* Field extraction                                                    */
/* ------------------------------------------------------------------ */

function normalizeLabel(value: string): string {
  return value
    .replace(/[\s\u00a0\u3000]/g, '')
    .replace(/[（()）：:·、,，.。/\\-]/g, '')
    .toLowerCase();
}

interface LabelHit {
  cell: CellModel;
  field: FieldRule;
}

function buildLabelIndex(fields: FieldRule[]): Map<string, FieldRule> {
  const aliasToField = new Map<string, FieldRule>();
  for (const field of fields) {
    for (const alias of field.aliases) {
      const key = normalizeLabel(alias);
      if (key && !aliasToField.has(key)) aliasToField.set(key, field);
    }
  }
  return aliasToField;
}

function matchLabel(text: string, aliasToField: Map<string, FieldRule>): FieldRule | null {
  const normalized = normalizeLabel(text);
  if (!normalized) return null;
  const exact = aliasToField.get(normalized);
  if (exact) return exact;
  for (const [alias, field] of aliasToField) {
    if (normalized.includes(alias) && normalized.length <= alias.length + 6) return field;
  }
  return null;
}

/** All label cells in document order, each tagged with the field it names. */
export function findLabelCells(tables: TableModel[], fields: FieldRule[]): LabelHit[] {
  const aliasToField = buildLabelIndex(fields);
  const hits: LabelHit[] = [];
  for (const table of tables) {
    for (const row of table.rows) {
      for (const cell of row) {
        if (cell.continuation) continue;
        const field = matchLabel(cell.text, aliasToField);
        if (field) hits.push({ cell, field });
      }
    }
  }
  return hits;
}

function resolveValueCell(
  table: TableModel,
  label: CellModel,
  isLabel: (cell: CellModel) => boolean,
): CellModel | null {
  const candidates: CellModel[] = [];
  const rowEnd = Math.min(table.rows.length, label.row - 1 + label.rowSpan);

  // Preferred: the cell to the right of the label, within the label's row span.
  for (let r = label.row - 1; r < rowEnd; r += 1) {
    const row = table.rows[r];
    if (!row) continue;
    for (const cell of row) {
      if (cell.col < label.col + label.colSpan) continue;
      if (cell.continuation) continue;
      if (isLabel(cell)) continue;
      candidates.push(cell);
      break;
    }
  }

  if (candidates.length > 0) {
    return candidates.find((c) => c.text.trim() !== '') ?? candidates[0];
  }

  // Fallback: the cell directly below the label (stacked forms).
  for (let r = label.row - 1 + label.rowSpan; r < table.rows.length; r += 1) {
    const below = table.matrix[r]?.[label.col - 1] ?? null;
    if (!below) continue;
    if (below.row !== r + 1) continue; // covered by a merge from above
    if (isLabel(below)) continue;
    return below;
  }
  return null;
}

export function extractFields(
  parsed: ParsedDocx,
  fields: FieldRule[],
): Record<string, FieldExtraction> {
  const hits = findLabelCells(parsed.tables, fields);
  const labelCells = new Set<Element>(hits.map((hit) => hit.cell.tc));
  const isLabel = (cell: CellModel): boolean => labelCells.has(cell.tc);

  const result: Record<string, FieldExtraction> = {};
  for (const hit of hits) {
    const { field, cell } = hit;
    if (result[field.key]) continue; // first occurrence wins
    const table = parsed.tables.find((t) => t.rows.some((r) => r.includes(cell)));
    if (!table) continue;
    const valueCell = resolveValueCell(table, cell, isLabel);
    if (!valueCell) continue;
    result[field.key] = {
      key: field.key,
      label: field.label,
      value: valueCell.text,
      coordinate: coordinateLabel(table.index, valueCell.row, valueCell.col),
      tableIndex: table.index,
      row: valueCell.row,
      col: valueCell.col,
      tc: valueCell.tc,
      fonts: valueCell.fonts,
    };
  }

  // 表外抬头段 / 单格内联冒号键值兜底：表格里没找到的字段，从已填的抬头槽位补齐。
  const missing = fields.filter((field) => result[field.key] === undefined);
  if (missing.length > 0) {
    const slots = scanOuterHeaderSlots(parsed).filter((slot) => slot.filled);
    if (slots.length > 0) {
      const aliasToField = new Map<string, FieldRule>();
      for (const field of missing) {
        aliasToField.set(normalizeLabel(field.label), field);
        for (const alias of field.aliases) aliasToField.set(normalizeLabel(alias), field);
      }
      for (const slot of slots) {
        const field = matchLabel(slot.label, aliasToField);
        if (!field || result[field.key]) continue;
        const isCell = slot.kind === 'inlineCell';
        result[field.key] = {
          key: field.key,
          label: field.label,
          value: slot.value,
          coordinate: isCell ? coordinateLabel(slot.tableIndex, slot.row, slot.col) : '表外抬头',
          tableIndex: slot.tableIndex,
          row: slot.row,
          col: slot.col,
          tc: isCell ? slot.element : null,
          fonts: [],
        };
      }
    }
  }

  return result;
}

/* ------------------------------------------------------------------ */
/* Lossless write-back                                                 */
/* ------------------------------------------------------------------ */

function needsSpacePreserve(value: string): boolean {
  return /^\s|\s$| {2,}|\t/.test(value);
}

function writeTextNode(t: Element, value: string): void {
  const clean = stripInvalidXmlChars(value);
  t.textContent = clean;
  if (needsSpacePreserve(clean)) {
    t.setAttributeNS(XML_NS, 'xml:space', 'preserve');
  } else {
    t.removeAttributeNS(XML_NS, 'space');
  }
}

function templateRunProperties(paragraph: Element, tc: Element): Element | null {
  const doc = paragraph.ownerDocument;
  if (!doc) return null;

  const pPr = firstElement(paragraph, 'pPr');
  const markRunProps = pPr ? firstElement(pPr, 'rPr') : null;
  if (markRunProps) return markRunProps.cloneNode(true) as Element;

  // Inherit the row's typography so a filled blank keeps the form's font.
  const tr = closestElement(tc.parentNode, 'tr');
  if (tr) {
    for (const sibling of childElements(tr, 'tc')) {
      if (sibling === tc) continue;
      const rPr = descendantElements(sibling, 'rPr')[0];
      if (rPr) return rPr.cloneNode(true) as Element;
    }
  }
  return null;
}

function appendTextWithBreaks(run: Element, document: Document, text: string): void {
  const lines = stripInvalidXmlChars(text).split('\n');
  lines.forEach((line, index) => {
    if (index > 0) run.appendChild(createW(document, 'br'));
    const t = createW(document, 't');
    writeTextNode(t, line);
    run.appendChild(t);
  });
}

/**
 * Replace a cell's text without touching formatting:
 * first `<w:t>` receives the new value, sibling `<w:t>` nodes are emptied,
 * and every `<w:rPr>` / border / width stays exactly as it was.
 */
export function setCellText(tc: Element, text: string): void {
  const document = tc.ownerDocument;
  if (!document) throw new Error('单元格缺少所属文档，无法写回');

  let paragraphs = cellParagraphs(tc);
  if (paragraphs.length === 0) {
    const p = createW(document, 'p');
    tc.appendChild(p);
    paragraphs = [p];
  }

  const first = paragraphs[0];
  const textNodes = descendantElements(first, 't', ['txbxContent', 'drawing', 'pict', 'del']);

  if (textNodes.length > 0) {
    const lines = stripInvalidXmlChars(text).split('\n');
    const head = textNodes[0];
    writeTextNode(head, lines[0]);
    const run = head.parentNode;
    if (run && isElement(run) && lines.length > 1) {
      const anchor = head.nextSibling;
      for (let i = 1; i < lines.length; i += 1) {
        const br = createW(document, 'br');
        const t = createW(document, 't');
        writeTextNode(t, lines[i]);
        run.insertBefore(br, anchor);
        run.insertBefore(t, anchor);
      }
    }
    for (const extra of textNodes.slice(1)) writeTextNode(extra, '');
  } else {
    const run = createW(document, 'r');
    const rPr = templateRunProperties(first, tc);
    if (rPr) run.appendChild(rPr);
    appendTextWithBreaks(run, document, text);
    const pPr = firstElement(first, 'pPr');
    if (pPr && pPr.nextSibling) {
      first.insertBefore(run, pPr.nextSibling);
    } else {
      first.appendChild(run);
    }
  }

  // The cell's remaining paragraphs keep their structure but lose stale text.
  for (const paragraph of paragraphs.slice(1)) {
    for (const t of descendantElements(paragraph, 't', ['txbxContent', 'drawing', 'pict', 'del'])) writeTextNode(t, '');
  }
}

/** Map offsets back through the same trimming and run traversal as cellText. */
function writeTextRanges(target: Element, original: string, changes: TextChange[]): void {
  const isCell = localNameOf(target) === 'tc';
  const paragraphs = isCell ? cellParagraphs(target) : [target];
  const spans: { node: Element; start: number; end: number }[] = [];
  let offset = 0;
  for (const p of paragraphs) {
    const parts: string[] = [];
    const nodes: Element[] = [];
    collectText(p, parts, nodes);
    const raw = parts.join('');
    let start = offset - (raw.length - raw.trimStart().length);
    parts.forEach((part, i) => {
      const end = start + part.length;
      if (nodes[i] && part) spans.push({ node: nodes[i], start, end });
      start = end;
    });
    offset += raw.trim().length + 1;
  }
  // A checked cell-level control contributes a prefix outside the paragraphs.
  if (isCell && childElements(target, 'sdt').length) {
    const prefix = original.length - paragraphs.map(p => paragraphText(p).trim()).join('\n').replace(/\n+$/, '').length;
    for (const span of spans) { span.start += prefix; span.end += prefix; }
  }
  // Reverse order keeps all earlier offsets valid, even inside the same run.
  for (const { start, before, after } of [...changes].sort((a, b) => b.start - a.start)) {
    const end = start + before.length;
    const hits = spans.filter(span => span.start < end && span.end > start);
    if (original.slice(start, end) !== before || !hits.length || hits[0].start > start || hits.at(-1)!.end < end) {
      throw new Error('原文位置已变化，请重新检查后再修复');
    }
    for (const span of hits) {
      const { node } = span;
      if (localNameOf(node) === 'tab') {
        node.parentNode!.removeChild(node);
        continue;
      }
      const text = node.textContent ?? '';
      const replacement = span === hits[0] ? after : '';
      writeTextNode(node, text.slice(0, Math.max(0, start - span.start)) + replacement + text.slice(end - span.start));
    }
  }
}

/** Apply every auto-fixable cell edit described by the diagnostics. */
export function applyDiagnosticFixes(
  fields: Record<string, FieldExtraction>,
  diagnostics: Diagnostic[],
  parsed?: ParsedDocx,
): AppliedFix[] {
  const applied: AppliedFix[] = [];
  const seen = new Set<string>();
  const ranges = new Map<Element, TextChange[]>();

  for (const diagnostic of diagnostics) {
    const fix = diagnostic.fix;
    if (!fix) continue;
    if (fix.type === 'textRanges') {
      if (!parsed || !diagnostic.autoFixable) continue;
      const loc = diagnostic.location;
      const target = fix.paragraphIndex !== undefined ? parsed.paragraphNodes[fix.paragraphIndex]
        : loc && findCellByCoordinate(parsed, loc.tableIndex, loc.row, loc.col)?.tc;
      if (!target) continue;
      const changes = ranges.get(target) ?? [];
      changes.push(...fix.changes);
      ranges.set(target, changes);
      const { code, title, coordinate, originalValue: before, expected: after } = diagnostic;
      applied.push({ code, title, coordinate, before, after });
      continue;
    }
    if (fix.type !== 'cellText' && fix.type !== 'cellTextAt') continue;

    let tc: Element | null = null;
    let dedupeKey: string;
    if (fix.type === 'cellText') {
      tc = fields[fix.fieldKey]?.tc ?? null;
      dedupeKey = `${fix.fieldKey}::${fix.newValue}`;
    } else {
      tc = parsed ? findCellByCoordinate(parsed, fix.tableIndex, fix.row, fix.col)?.tc ?? null : null;
      dedupeKey = `${fix.tableIndex}:${fix.row}:${fix.col}::${fix.newValue}`;
    }
    if (!tc) continue;
    if (seen.has(dedupeKey)) continue;
    seen.add(dedupeKey);

    const before = cellText(tc);
    if (before === fix.newValue) continue;
    setCellText(tc, fix.newValue);
    applied.push({
      code: diagnostic.code,
      title: diagnostic.title,
      coordinate: diagnostic.coordinate,
      before,
      after: fix.newValue,
    });
  }
  for (const [target, changes] of ranges) {
    const text = localNameOf(target) === 'tc' ? cellText(target) : paragraphText(target).replace(/\u00a0/g, ' ').trim();
    writeTextRanges(target, text, changes);
  }
  return applied;
}

/* ------------------------------------------------------------------ */
/* Coordinate-addressed lookup                                         */
/* ------------------------------------------------------------------ */

/**
 * Find the origin cell that owns a logical coordinate.
 * Vertically merged continuations resolve to their merge origin, so a patch
 * always lands on the `<w:tc>` that actually holds the text.
 */
export function findCellByCoordinate(
  parsed: ParsedDocx,
  tableIndex: number,
  row: number,
  col: number,
): CellModel | null {
  const table = parsed.tables.find((item) => item.index === tableIndex);
  if (!table) return null;
  for (const cells of table.rows) {
    for (const cell of cells) {
      if (cell.continuation) continue;
      if (cell.row === row && cell.col === col) return cell;
    }
  }
  return null;
}

/* ------------------------------------------------------------------ */
/* Photo cell probe                                                    */
/* ------------------------------------------------------------------ */

/** 标签 / 提示文字命中即视为证件照格（覆盖全国真表高频写法）。 */
const PHOTO_LABEL =
  /照片|相片|寸照|证件照|近照|免冠[^。\n]{0,4}照|贴照片处|电子照片|1寸彩色照片|一寸证件照/;
/** 还没被照片替换掉的模板提示语 / 占位文字。 */
export const PHOTO_PLACEHOLDER_TEXT =
  /贴照片处|粘贴[^。\n]{0,10}照|请贴[^。\n]{0,8}照|此处[^。\n]{0,8}贴|贴[^。\n]{0,6}照片|一寸免冠[^。\n]{0,8}照|近期免冠[^。\n]{0,8}照|正面免冠[^。\n]{0,8}照|1寸彩色照片|一寸证件照|近期二寸[^。\n]{0,6}照|二寸[^。\n]{0,6}照/;
const PHOTO_RESIDUAL = PHOTO_PLACEHOLDER_TEXT;

export interface PhotoCellProbe {
  tableIndex: number;
  row: number;
  col: number;
  coordinate: string;
  text: string;
  tc: Element;
  /** `<w:drawing>` / `<w:pict>` / `<a:blip>` present inside the cell. */
  hasImage: boolean;
  /** `cx / cy` from `<wp:extent>`, `null` when no extent is declared. */
  aspect: number | null;
  /** The template prompt ("粘贴一寸免冠近照") is still sitting in the cell. */
  residualPrompt: boolean;
}

function imageNodesIn(tc: Element): boolean {
  return (
    descendantElements(tc, 'drawing').length > 0 ||
    descendantElements(tc, 'pict').length > 0 ||
    descendantElements(tc, 'blip').length > 0
  );
}

function extentAspect(tc: Element): number | null {
  for (const extent of descendantElements(tc, 'extent')) {
    const cx = Number.parseInt(extent.getAttribute('cx') ?? '', 10);
    const cy = Number.parseInt(extent.getAttribute('cy') ?? '', 10);
    if (Number.isFinite(cx) && Number.isFinite(cy) && cx > 0 && cy > 0) return cx / cy;
  }
  return null;
}

/**
 * Every cell that looks like a 证件照格 — either because its own text names a
 * photo, or because it already carries an image. Vertically merged big cells
 * on the right edge resolve to their merge origin.
 */
export function probePhotoCells(parsed: ParsedDocx): PhotoCellProbe[] {
  const probes: PhotoCellProbe[] = [];
  for (const table of parsed.tables) {
    for (const cells of table.rows) {
      for (const cell of cells) {
        if (cell.continuation) continue;
        const hasImage = imageNodesIn(cell.tc);
        if (!hasImage && !PHOTO_LABEL.test(cell.text)) continue;
        probes.push({
          tableIndex: table.index,
          row: cell.row,
          col: cell.col,
          coordinate: coordinateLabel(table.index, cell.row, cell.col),
          text: cell.text,
          tc: cell.tc,
          hasImage,
          aspect: hasImage ? extentAspect(cell.tc) : null,
          residualPrompt: PHOTO_RESIDUAL.test(cell.text),
        });
      }
    }
  }
  return probes;
}

/**
 * 单元格里已经嵌入的图片（`a:blip r:embed` → 关系 → ZIP 部件），
 * 供左侧预览实时渲染贴入的证件照缩略图。
 */
export function probeCellImages(parsed: ParsedDocx): CellImageRef[] {
  return parsed.images.flatMap(({ location, partPath, cx, cy }) =>
    location ? [{ ...location, partPath, cx, cy }] : []);
}

async function readEmbeddedImages(
  body: Element, zip: JSZip, relationships: Record<string, string>,
  cells: Map<Element, CellModel>, tables: Map<Element, number>,
): Promise<ParsedDocx['images']> {
  const images: ParsedDocx['images'] = [];
  const sizes = new Map<string, number>();
  for (const node of [...descendantElements(body, 'blip'), ...descendantElements(body, 'imagedata')]) {
    const id = rAttr(node, localNameOf(node) === 'blip' ? 'embed' : 'id');
    const partPath = id && relationships[id];
    if (!partPath || !partPath.startsWith('word/media/')) continue;
    const part = zip.file(partPath);
    if (!part) continue;
    // 同一张图可以多次插入、分别缩放。只解压一次，保留每个放置位置的尺寸。
    let byteLength = sizes.get(partPath);
    if (byteLength === undefined) {
      byteLength = (await part.async('uint8array')).byteLength;
      sizes.set(partPath, byteLength);
    }
    const tc = closestElement(node, 'tc');
    const cell = tc && cells.get(tc);
    const tbl = tc && closestElement(tc, 'tbl');
    const tableIndex = tbl && tables.get(tbl);
    const drawing = closestElement(node, 'drawing');
    const extent = drawing && descendantElements(drawing, 'extent')[0];
    images.push({
      partPath, byteLength,
      cx: Number(extent?.getAttribute('cx')) || 0,
      cy: Number(extent?.getAttribute('cy')) || 0,
      location: tableIndex && cell ? { tableIndex, row: cell.row, col: cell.col } : undefined,
    });
  }
  return images;
}

/* ------------------------------------------------------------------ */
/* Lossless, coordinate-addressed write-back                           */
/* ------------------------------------------------------------------ */

export interface LosslessEditOutcome {
  buffer: ArrayBuffer;
  diffs: EditDiffEntry[];
  /** Empty when `verifyPackage()` found nothing — the only accepted state. */
  problems: string[];
}

function toArrayBuffer(bytes: Uint8Array): ArrayBuffer {
  const copy = new Uint8Array(bytes.byteLength);
  copy.set(bytes);
  return copy.buffer;
}

/**
 * Write cell edits and inline Unicode checkbox toggles back into a `.docx` buffer.
 *
 * Only the targeted `<w:t>` nodes change: `<w:rPr>`, borders, column widths,
 * merge properties and every untouched OPC part stay byte-identical. The
 * repacked archive is always pushed through `verifyPackage()` — a structural
 * problem throws instead of shipping a file Word would refuse to open.
 */
export async function applyCellEditsLosslessDetailed(
  buffer: ArrayBuffer,
  edits: (CellEditPatch | UnicodeCheckboxEdit)[],
): Promise<LosslessEditOutcome> {
  const parsed = await parseDocx(buffer, 'lossless-edit.docx');
  const diffs: EditDiffEntry[] = [];

  for (const edit of edits) {
    if ('kind' in edit) {
      const diff = toggleUnicodeCheckbox(parsed, edit);
      if (diff) diffs.push(diff);
      continue;
    }
    const cell = findCellByCoordinate(parsed, edit.tableIndex, edit.row, edit.col);
    if (!cell) continue;

    if (edit.checkbox) {
      const before = cellText(cell.tc);
      const changed = applyCheckboxSelectionLossless(
        cell.tc,
        edit.checkbox.index,
        edit.checkbox.checked,
      );
      if (!changed) continue;
      const after = cellText(cell.tc);
      if (before === after) continue;
      diffs.push({
        field: edit.label,
        coordinate: coordinateLabel(edit.tableIndex, edit.row, edit.col),
        before,
        after,
        source: edit.source,
      });
      continue;
    }

    const before = cellText(cell.tc);
    if (edit.source === '档案预填' && (before.trim() || cell.tc.textContent?.trim())) continue;
    if (before === edit.newValue) continue;
    setCellText(cell.tc, edit.newValue);
    diffs.push({
      field: edit.label,
      coordinate: coordinateLabel(edit.tableIndex, edit.row, edit.col),
      before,
      after: edit.newValue,
      source: edit.source,
    });
  }

  const bytes = await rebuildDocx(parsed);
  const problems = await verifyPackage(bytes);
  if (problems.length > 0) {
    throw new Error(`写回后包结构校验未通过：${problems.join('；')}`);
  }

  return { buffer: toArrayBuffer(bytes), diffs, problems };
}

/**
 * Lossless write-back entry point: returns the repacked `.docx` buffer, already
 * verified by `verifyPackage()`.
 */
export async function applyCellEditsLossless(
  buffer: ArrayBuffer,
  edits: (CellEditPatch | UnicodeCheckboxEdit)[],
): Promise<ArrayBuffer> {
  const outcome = await applyCellEditsLosslessDetailed(buffer, edits);
  return outcome.buffer;
}

/** Serialise `word/document.xml` with the declaration Word expects. */
export function serializeDocumentXml(document: Document): string {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n${serializeXml(document)}`;
}

/** Repack the archive: untouched parts stay byte-identical. */
export async function rebuildDocx(parsed: ParsedDocx): Promise<Uint8Array> {
  const xml = serializeDocumentXml(parsed.document);
  parsed.zip.file(DOCUMENT_PART, xml);
  return parsed.zip.generateAsync({
    type: 'uint8array',
    compression: 'DEFLATE',
    compressionOptions: { level: 6 },
    mimeType: DOCX_MIME,
  });
}

export function toDocxBlob(bytes: Uint8Array): Blob {
  return new Blob([bytes as unknown as BlobPart], { type: DOCX_MIME });
}

/* ------------------------------------------------------------------ */
/* Package verification (skill §6 checklist)                           */
/* ------------------------------------------------------------------ */

function relationshipTargets(relsXml: string): Map<string, string> {
  const doc = parseXml(relsXml);
  const map = new Map<string, string>();
  for (const rel of descendantElements(doc.documentElement, 'Relationship')) {
    const id = rel.getAttribute('Id');
    const target = rel.getAttribute('Target');
    if (id && target) map.set(id, target);
  }
  return map;
}

function resolveRelPath(target: string, base = DOCUMENT_PART.slice(0, DOCUMENT_PART.lastIndexOf('/') + 1)): string {
  if (target.startsWith('/')) return target.slice(1);
  const segments = `${base}${target}`.split('/');
  const stack: string[] = [];
  for (const segment of segments) {
    if (segment === '' || segment === '.') continue;
    if (segment === '..') {
      stack.pop();
      continue;
    }
    stack.push(segment);
  }
  return stack.join('/');
}

/**
 * Structural audit of a `.docx` buffer. Returns a list of problems; an empty
 * array means the package satisfies the docx-ooxml-engine checklist.
 */
export async function verifyPackage(bytes: Uint8Array | ArrayBuffer): Promise<string[]> {
  const problems: string[] = [];
  const zip = await JSZip.loadAsync(bytes);

  const entries = Object.keys(zip.files).filter((name) => !zip.files[name].dir);

  // 1. Every XML / rels part must parse strictly.
  for (const name of entries) {
    if (!name.endsWith('.xml') && !name.endsWith('.rels')) continue;
    try {
      const xml = await zip.file(name)!.async('string');
      // Some editors store a plain-text save timestamp outside the OPC relationship graph.
      if (name === 'tbak/modified.xml' && /^[A-Z][a-z]{2} [A-Z][a-z]{2} [ \d]\d \d{2}:\d{2}:\d{2} \d{4}\r?\nsave:[A-Z][a-z]{2} [A-Z][a-z]{2} [ \d]\d \d{2}:\d{2}:\d{2} \d{4}\r?\n?$/.test(xml)) {
        const refs = zip.file(/\.rels$|^\[Content_Types\]\.xml$/);
        const linked = await Promise.all(refs.map(async part => /modified\.xml/i.test(await part.async('string'))));
        if (!linked.some(Boolean)) continue;
      }
      parseXml(xml);
    } catch (error) {
      problems.push(`${name} 不是合法 XML：${(error as Error).message}`);
    }
  }

  const documentPart = zip.file(DOCUMENT_PART);
  if (!documentPart) {
    problems.push('缺少 word/document.xml');
    return problems;
  }
  const document = parseXml(await documentPart.async('string'));
  const body = descendantElements(document.documentElement, 'body')[0];
  if (!body) {
    problems.push('缺少 <w:body>');
    return problems;
  }

  // 2 + 3. Cell / row structure.
  for (const tbl of descendantElements(body, 'tbl')) {
    const tblGrid = firstElement(tbl, 'tblGrid');
    const gridCols = tblGrid ? childElements(tblGrid, 'gridCol').length : 0;
    // 嵌套表的行按它自己的 tblGrid 校验一次，不能再套用外层表格列宽。
    descendantElements(tbl, 'tr', ['tbl']).forEach((tr, rowIdx) => {
      const trPr = firstElement(tr, 'trPr');
      let width = childInt(trPr, 'gridBefore') + childInt(trPr, 'gridAfter');
      const cells = childElements(tr, 'tc');
      if (cells.length === 0) problems.push(`第 ${rowIdx + 1} 行没有任何 <w:tc>`);
      for (const tc of cells) {
        width += Math.max(1, childInt(cellProperties(tc), 'gridSpan'));
        const blockChildren = childElements(tc);
        const last = blockChildren[blockChildren.length - 1];
        if (!last || localNameOf(last) !== 'p') {
          problems.push(`第 ${rowIdx + 1} 行存在未以 <w:p> 结尾的单元格`);
        }
        if (blockChildren.filter((c) => localNameOf(c) === 'p').length === 0) {
          problems.push(`第 ${rowIdx + 1} 行存在没有 <w:p> 的单元格`);
        }
      }
      if (gridCols > 0 && width !== gridCols) {
        problems.push(`第 ${rowIdx + 1} 行宽度 ${width} 与 tblGrid 的 ${gridCols} 列不一致`);
      }
    });
  }

  // 4. Relationship integrity.
  const relsPart = zip.file(DOCUMENT_RELS_PART);
  const relTargets = relsPart ? relationshipTargets(await relsPart.async('string')) : new Map();
  const referenced = new Set<string>();
  const collectRefs = (el: Element): void => {
    const attrs = el.attributes;
    for (let i = 0; i < attrs.length; i += 1) {
      const attr = attrs.item(i);
      if (!attr) continue;
      const name = localNameOf(attr);
      if (name !== 'id' && name !== 'embed' && name !== 'link') continue;
      if (!attr.name.includes(':')) continue;
      referenced.add(attr.value);
    }
  };
  const walkAll = (node: Node): void => {
    const children = node.childNodes;
    for (let i = 0; i < children.length; i += 1) {
      const child = children.item(i);
      if (!isElement(child)) continue;
      collectRefs(child);
      walkAll(child);
    }
  };
  walkAll(body);

  for (const id of referenced) {
    if (!/^rId\d+$/.test(id)) continue;
    const target = relTargets.get(id);
    if (!target) {
      problems.push(`document.xml 引用了不存在的关系 ${id}`);
      continue;
    }
    if (target.startsWith('http') || target.startsWith('mailto:')) continue;
    const path = resolveRelPath(target);
    if (!zip.file(path)) problems.push(`关系 ${id} 指向缺失的部件 ${path}`);
  }

  // 5. Content types must declare every XML part.
  const contentTypes = zip.file('[Content_Types].xml');
  if (!contentTypes) {
    problems.push('缺少 [Content_Types].xml');
  } else {
    const typesDoc = parseXml(await contentTypes.async('string'));
    const defaults = new Set(
      descendantElements(typesDoc.documentElement, 'Default').map((el) =>
        (el.getAttribute('Extension') ?? '').toLowerCase(),
      ),
    );
    const overrides = new Set(
      descendantElements(typesDoc.documentElement, 'Override').map((el) =>
        el.getAttribute('PartName') ?? '',
      ),
    );
    for (const name of entries) {
      if (name === '[Content_Types].xml') continue;
      const ext = name.slice(name.lastIndexOf('.') + 1).toLowerCase();
      if (overrides.has(`/${name}`) || defaults.has(ext)) continue;
      // Office 快速保存留下的 ZIP 占位区不属于 OPC 部件，原样保留。仅识别固定标记和零填充。
      if (/^\[trash\]\/\d{4}\.dat$/.test(name) && ![...relTargets.values()].some(target => resolveRelPath(target) === name)) {
        const data = await zip.file(name)!.async('uint8array');
        if (data.length >= 4 && data.every((byte, i) => byte === (i < 4 ? 0xff : 0))) continue;
      }
      problems.push(`[Content_Types].xml 未声明部件 ${name}`);
    }
  }

  return problems;
}

/* ------------------------------------------------------------------ */
/* v1.5.1 · 包级打开 / 写回                                            */
/* ------------------------------------------------------------------ */

export interface DocxPackage {
  zip: JSZip;
  document: Document;
  body: Element;
}

export function invalidDocxArchive(fileName: string): BinaryFormatError {
  return new BinaryFormatError(guardResult(
    'INVALID_OOXML_ARCHIVE', extensionOf(fileName), 'zip', '假 .docx / 格式损坏',
    '文件虽有 ZIP 文件头，但无法读取有效的 Word 文档。请用 Word 或 WPS 重新另存为 .docx 后上传。',
  ));
}

function isWordElement(el: Element): boolean {
  return el.namespaceURI === W_NS || el.namespaceURI === 'http://purl.oclc.org/ooxml/wordprocessingml/main';
}

export async function openDocxPackage(input: ArrayBuffer | Uint8Array, fileName = 'document.docx'): Promise<DocxPackage> {
  const format = inspectBinaryFormat(input, fileName);
  if (!format.ok) throw new BinaryFormatError(format);
  try {
    const zip = await JSZip.loadAsync(input);
    const part = zip.file(DOCUMENT_PART);
    if (!part) throw new Error('缺少 word/document.xml');
    const document = parseXml(await part.async('string'));
    const root = document.documentElement;
    const body = firstElement(root, 'body');
    if (localNameOf(root) !== 'document' || !isWordElement(root) || !body || body.namespaceURI !== root.namespaceURI) {
      throw new Error('缺少 Word 文档主体');
    }
    return { zip, document, body };
  } catch {
    throw invalidDocxArchive(fileName);
  }
}

export async function writeDocxPackage(pkg: DocxPackage, originalXml?: string): Promise<Uint8Array> {
  const xml = serializeDocumentXml(pkg.document);
  if (xml !== originalXml) pkg.zip.file(DOCUMENT_PART, xml);
  return pkg.zip.generateAsync({
    type: 'uint8array',
    compression: 'DEFLATE',
    compressionOptions: { level: 6 },
    mimeType: DOCX_MIME,
  });
}

/** 正文之外的页眉、页脚和批注，Word 部件名并不要求数字后缀。 */
function textPartNames(zip: JSZip): string[] {
  return Object.keys(zip.files)
    .filter((name) => !zip.files[name].dir)
    .filter((name) => /^word\/(?:header|footer)[^/]*\.xml$/i.test(name) || name === 'word/comments.xml')
    .sort();
}

const P_PR_ORDER = [
  'pStyle', 'keepNext', 'keepLines', 'pageBreakBefore', 'numPr', 'pBdr', 'shd',
  'tabs', 'spacing', 'ind', 'jc', 'rPr', 'sectPr',
];
const R_PR_ORDER = [
  'rStyle', 'rFonts', 'b', 'bCs', 'i', 'iCs', 'caps', 'smallCaps', 'strike',
  'color', 'spacing', 'sz', 'szCs', 'highlight', 'u', 'shd', 'vertAlign',
];

/** 按 XSD 子元素顺序插入，避免 Word 报「内容有问题」。 */
function insertOrdered(parent: Element, child: Element, order: readonly string[]): void {
  const target = order.indexOf(localNameOf(child));
  for (const existing of childElements(parent)) {
    const index = order.indexOf(localNameOf(existing));
    if (index > target) {
      parent.insertBefore(child, existing);
      return;
    }
  }
  parent.appendChild(child);
}

function ensureChild(parent: Element, localName: string, order: readonly string[]): Element {
  const existing = firstElement(parent, localName);
  if (existing) return existing;
  const document = parent.ownerDocument;
  if (!document) throw new Error('节点缺少所属文档，无法写回');
  const created = createW(document, localName);
  insertOrdered(parent, created, order);
  return created;
}

function setFontSize(rPr: Element, halfPoints: number): void {
  setWAttr(ensureChild(rPr, 'sz', R_PR_ORDER), 'val', String(halfPoints));
  setWAttr(ensureChild(rPr, 'szCs', R_PR_ORDER), 'val', String(halfPoints));
}

/** 把一个段落压扁到 1pt：行距 exact 20 twips、段前段后 0、字号 2 half-points。 */
function squashParagraphToOnePoint(p: Element): void {
  const document = p.ownerDocument;
  if (!document) return;
  let pPr = firstElement(p, 'pPr');
  if (!pPr) {
    pPr = createW(document, 'pPr');
    p.insertBefore(pPr, p.firstChild);
  }
  const spacing = ensureChild(pPr, 'spacing', P_PR_ORDER);
  setWAttr(spacing, 'before', '0');
  setWAttr(spacing, 'after', '0');
  setWAttr(spacing, 'line', '20');
  setWAttr(spacing, 'lineRule', 'exact');
  setFontSize(ensureChild(pPr, 'rPr', P_PR_ORDER), 2);
  for (const run of childElements(p, 'r')) {
    let rPr = firstElement(run, 'rPr');
    if (!rPr) {
      rPr = createW(document, 'rPr');
      run.insertBefore(rPr, run.firstChild);
    }
    setFontSize(rPr, 2);
  }
}

/* ------------------------------------------------------------------ */
/* 净表黑科技 · 探测                                                   */
/* ------------------------------------------------------------------ */

function isBlankParagraph(p: Element): boolean {
  if (paragraphText(p).replace(/[\u00a0\u3000]/g, ' ').trim() !== '') return false;
  for (const name of ['drawing', 'pict', 'sym', 'checkBox', 'checkbox']) {
    if (descendantElements(p, name).length > 0) return false;
  }
  return true;
}

export interface TrailingEmptyProbe {
  /** 正文末尾（最后一个 `<w:tbl>` 之后）连续的空段落。 */
  paragraphs: Element[];
  /** 这些段落里无意义的分页符数量。 */
  pageBreaks: number;
}

/** 文末隐藏空行 / 无意义分页符——多打一张白纸的头号元凶。 */
export function probeTrailingEmptyParagraphs(body: Element): TrailingEmptyProbe {
  const children = childElements(body);
  let lastTable = -1;
  children.forEach((child, index) => {
    if (localNameOf(child) === 'tbl') lastTable = index;
  });

  const paragraphs: Element[] = [];
  for (let i = children.length - 1; i > lastTable; i -= 1) {
    const child = children[i];
    const name = localNameOf(child);
    if (name === 'sectPr') continue;
    if (name !== 'p') break;
    if (!isBlankParagraph(child)) break;
    paragraphs.unshift(child);
  }

  const pageBreaks = paragraphs.reduce(
    (sum, p) =>
      sum + descendantElements(p, 'br').filter((br) => wAttr(br, 'type') === 'page').length,
    0,
  );
  return { paragraphs, pageBreaks };
}

export interface RevisionProbe {
  insertions: number;
  deletions: number;
}

function wordElements(root: Element, tag: string): Element[] {
  return descendantElements(root, tag).filter(isWordElement);
}

export function probeRevisions(body: Element): RevisionProbe {
  return {
    insertions: wordElements(body, 'ins').length,
    deletions: wordElements(body, 'del').length,
  };
}

const COMMENT_MARKERS = ['commentRangeStart', 'commentRangeEnd', 'commentReference'];

function commentMarkers(root: Element): Element[] {
  return COMMENT_MARKERS.flatMap((tag) => wordElements(root, tag));
}

/** 检测和写回共用同一组正文附属部件。只序列化有实际修改的 XML。 */
async function visitOtherStories(zip: JSZip, visit: (root: Element) => number): Promise<number> {
  let changed = 0;
  for (const name of Object.keys(zip.files)) {
    if (!/^word\/(?:header\d*|footer\d*|footnotes|endnotes)\.xml$/i.test(name)) continue;
    const file = zip.file(name);
    if (!file) continue;
    const doc = parseXml(await file.async('string'));
    const count = visit(doc.documentElement);
    if (!count) continue;
    zip.file(name, serializeDocumentXml(doc));
    changed += count;
  }
  return changed;
}

export interface CommentProbe {
  hasPart: boolean;
  markers: number;
}

export async function probeComments(zip: JSZip): Promise<CommentProbe> {
  const file = zip.file(DOCUMENT_PART);
  const root = file ? parseXml(await file.async('string')).documentElement : undefined;
  return (await probeWordStories(zip, root)).comments;
}

export async function probeWordStories(zip: JSZip, body?: Element) {
  const comments = {
    hasPart: (await commentPackageItems(zip, false)) > 0,
    markers: body ? commentMarkers(body).length : 0,
  };
  const otherRevisions: RevisionProbe = { insertions: 0, deletions: 0 };
  await visitOtherStories(zip, (root) => {
    comments.markers += commentMarkers(root).length;
    const revisions = probeRevisions(root);
    otherRevisions.insertions += revisions.insertions;
    otherRevisions.deletions += revisions.deletions;
    return 0;
  });
  return { comments, otherRevisions };
}

/** 模板红字填表说明关键词。 */
const RED_HINT_KEYWORDS =
  /填表说明|按实际情况填写|如[：:]|例[：:]|XX年X月|XXXX年X月|×××|请删除|不超过.*字/;

function isRedColor(value: string | null): boolean {
  if (!value) return false;
  const hex = value.trim().replace(/^#/, '');
  if (!/^[0-9a-fA-F]{6}$/.test(hex)) return false;
  const r = Number.parseInt(hex.slice(0, 2), 16);
  const g = Number.parseInt(hex.slice(2, 4), 16);
  const b = Number.parseInt(hex.slice(4, 6), 16);
  return r >= 150 && g <= 90 && b <= 90;
}

export interface RedHintHit {
  text: string;
  runs: Element[];
  paragraph: Element;
}

function redRunsOf(p: Element): Element[] {
  const runs: Element[] = [];
  for (const run of descendantElements(p, 'r')) {
    if (closestElement(run.parentNode, 'del')) continue;
    const rPr = firstElement(run, 'rPr');
    const color = rPr ? firstElement(rPr, 'color') : null;
    if (!isRedColor(color ? wAttr(color, 'val') : null)) continue;
    runs.push(run);
  }
  return runs;
}

/** 红系字体 + 说明/占位关键词 = 模板填表说明没删干净。 */
export function probeRedTemplateHints(body: Element): RedHintHit[] {
  const hits: RedHintHit[] = [];
  for (const p of descendantElements(body, 'p')) {
    const runs = redRunsOf(p);
    if (runs.length === 0) continue;
    const text = runs.map((run) => paragraphText(run)).join('').trim();
    if (text === '' || !RED_HINT_KEYWORDS.test(text)) continue;
    hits.push({ text, runs, paragraph: p });
  }
  return hits;
}

/* ------------------------------------------------------------------ */
/* 净表黑科技 · 一键无损执行                                           */
/* ------------------------------------------------------------------ */

function unwrapElement(el: Element): void {
  const parent = el.parentNode;
  if (!parent) return;
  while (el.firstChild) parent.insertBefore(el.firstChild, el);
  parent.removeChild(el);
}

function acceptRevisionsIn(root: Element): number {
  let count = 0;
  for (const del of wordElements(root, 'del')) {
    del.parentNode?.removeChild(del);
    count += 1;
  }
  for (const ins of wordElements(root, 'ins')) {
    unwrapElement(ins);
    count += 1;
  }
  return count;
}

function clearRedHintsIn(root: Element): number {
  let count = 0;
  for (const hit of probeRedTemplateHints(root)) {
    for (const run of hit.runs) {
      run.parentNode?.removeChild(run);
      count += 1;
    }
  }
  return count;
}

const COMMENT_PART = /^word\/(?:glossary\/)?(?:comments(?:Extended|Ids|Extensible|UserData|Ex)?|people)\d*\.xml$/i;
const COMMENT_TYPE = /^(?:comments(?:Extended|Ids|Extensible|UserData|Ex)?|people)$/i;
const WORD_RELATIONSHIP = /^https?:\/\/(?:schemas\.openxmlformats\.org\/officeDocument\/2006|purl\.oclc\.org\/ooxml\/officeDocument|schemas\.microsoft\.com\/office\/\d{4}(?:\/\d{2})?)\/relationships\/(\w+)$/i;

/** 只匹配批注专属部件和关系，不能按 comments 子串删除超链接、图片等资源。 */
async function commentPackageItems(zip: JSZip, remove: boolean): Promise<number> {
  const names = Object.keys(zip.files).filter((name) => !zip.files[name].dir);
  const parts = new Set(names.filter((name) => COMMENT_PART.test(name)));
  const typesName = '[Content_Types].xml';
  const typesFile = zip.file(typesName);
  const types = typesFile && parseXml(await typesFile.async('string'));
  const overrides = types ? childElements(types.documentElement, 'Override') : [];
  for (const entry of overrides) {
    const type = entry.getAttribute('ContentType') ?? '';
    const kind = /^application\/vnd\.(?:openxmlformats-officedocument\.wordprocessingml|ms-word)\.(\w+)\+xml$/i.exec(type)?.[1];
    const path = (entry.getAttribute('PartName') ?? '').replace(/^\//, '');
    if (kind && COMMENT_TYPE.test(kind) && path.startsWith('word/')) parts.add(path);
  }

  const isCommentPart = (path: string) => parts.has(path) || COMMENT_PART.test(path);
  let count = 0;
  for (const name of names) {
    if (!/(^|\/)_rels\/[^/]*\.rels$/.test(name)) continue;
    const source = name.replace(/(^|\/)_rels\/([^/]+)\.rels$/, '$1$2');
    if (isCommentPart(source)) {
      parts.add(name);
      continue;
    }
    const base = name.slice(0, name.lastIndexOf('_rels/'));
    const doc = parseXml(await zip.file(name)!.async('string'));
    const links = childElements(doc.documentElement, 'Relationship').filter((rel) => {
      if (rel.getAttribute('TargetMode') === 'External') return false;
      const type = rel.getAttribute('Type') ?? '';
      const target = rel.getAttribute('Target') ?? '';
      const kind = WORD_RELATIONSHIP.exec(type)?.[1];
      return (kind && COMMENT_TYPE.test(kind)) || isCommentPart(resolveRelPath(target, base));
    });
    count += links.length;
    if (!remove || !links.length) continue;
    for (const link of links) link.parentNode?.removeChild(link);
    zip.file(name, serializeDocumentXml(doc));
  }

  const declarations = overrides.filter((entry) => isCommentPart((entry.getAttribute('PartName') ?? '').replace(/^\//, '')));
  if (remove && types && declarations.length) {
    for (const entry of declarations) entry.parentNode?.removeChild(entry);
    zip.file(typesName, serializeDocumentXml(types));
  }
  for (const name of parts) {
    if (!zip.file(name)) continue;
    if (remove) zip.remove(name);
    count += 1;
  }
  return count + declarations.length;
}

async function stripCommentsFromPackage(pkg: DocxPackage): Promise<number> {
  const stripIn = (root: Element): number => {
    const markers = commentMarkers(root);
    for (const el of markers) el.parentNode?.removeChild(el);
    return markers.length;
  };
  const removed = stripIn(pkg.body) + await visitOtherStories(pkg.zip, stripIn);
  return removed + await commentPackageItems(pkg.zip, true);
}

export interface DocxOperationOutcome {
  buffer: ArrayBuffer;
  applied: AppliedFix[];
}

/**
 * 包级无损操作统一入口。任何操作都只改必要的 XML 节点 / OPC 部件，
 * 输出前强制过 `verifyPackage()`，未触碰部件保持字节一致。
 */
export async function applyDocxOperations(
  input: ArrayBuffer | ParsedDocx,
  ops: DocxOperation[],
  bodyEdited = false,
): Promise<DocxOperationOutcome> {
  const pkg = 'document' in input
    ? { zip: input.zip, document: input.document, body: descendantElements(input.document.documentElement, 'body')[0] }
    : await openDocxPackage(input);
  // 仅清理作者或附属部件时，不重写原始正文 XML。
  const originalXml = bodyEdited ? undefined : serializeDocumentXml(pkg.document);
  const operationTables = descendantElements(pkg.body, 'tbl');
  const applied: AppliedFix[] = [];

  for (const op of ops) {
    switch (op.kind) {
      case 'protectRow':
      case 'cleanPaste': {
        const tbl = operationTables[op.tableIndex - 1];
        if (!tbl) break;
        if (op.kind === 'protectRow') {
          const edit = protectRow(tbl, op.row, op.flag, op.tableIndex);
          if (edit) applied.push(edit);
          break;
        }
        const tr = childElements(tbl, 'tr')[op.row - 1];
        if (!tr) break;
        let column = 1 + childInt(firstElement(tr, 'trPr'), 'gridBefore');
        for (const tc of childElements(tr, 'tc')) {
          if (column === op.col) {
            const edit = cleanPaste(tc, op, writeTextNode);
            if (edit) applied.push(edit);
            break;
          }
          column += Math.max(1, childInt(cellProperties(tc), 'gridSpan'));
        }
        break;
      }

      case 'compressTrailingEmptyParagraphs': {
        const { paragraphs } = probeTrailingEmptyParagraphs(pkg.body);
        if (paragraphs.length === 0) break;
        const keep = paragraphs[paragraphs.length - 1];
        let removed = 0;
        for (const p of paragraphs.slice(0, -1)) {
          p.parentNode?.removeChild(p);
          removed += 1;
        }
        for (const br of descendantElements(keep, 'br')) {
          if (wAttr(br, 'type') === 'page') br.parentNode?.removeChild(br);
        }
        squashParagraphToOnePoint(keep);
        applied.push({
          code: 'TRAILING_EMPTY_PARAGRAPHS',
          title: '文末隐藏空行',
          coordinate: '',
          before: `${paragraphs.length} 个空段落`,
          after: `保留 1 个并压扁至 1pt（删除 ${removed} 个）`,
        });
        break;
      }

      case 'acceptRevisions': {
        const count = acceptRevisionsIn(pkg.body) + await visitOtherStories(pkg.zip, acceptRevisionsIn);
        if (count > 0) {
          applied.push({
            code: 'TRACK_CHANGES_UNACCEPTED',
            title: '修订痕迹',
            coordinate: '',
            before: `${count} 处修订记录`,
            after: '已接受修订，保留插入内容并移除已删除内容',
          });
        }
        break;
      }

      case 'stripComments': {
        const count = await stripCommentsFromPackage(pkg);
        if (count > 0) {
          applied.push({
            code: 'COMMENTS_RESIDUAL',
            title: '残留批注',
            coordinate: '',
            before: `${count} 处批注引用 / 部件`,
            after: '批注、关系项与 Content_Type 已彻底剥离',
          });
        }
        break;
      }

      case 'clearAuthorMetadata': {
        const count = await clearAuthorMetadata(pkg.zip);
        if (count > 0) {
          applied.push({
            code: 'AUTHOR_METADATA_RESIDUAL',
            title: '文档作者信息',
            coordinate: '',
            before: `${count} 个非空作者字段`,
            after: '已清空作者和最后修改者',
          });
        }
        break;
      }

      case 'clearWpsSaveRecord': {
        const count = await clearWpsSaveRecord(pkg.zip);
        if (count) applied.push({
          code: 'WPS_SAVE_RECORD_RESIDUAL',
          title: 'WPS 保存记录',
          coordinate: CUSTOM_PART,
          before: `${count} 项含身份标识的保存记录`,
          after: '已移除对应的 WPS 保存记录，保留其他自定义属性',
        });
        break;
      }

      case 'clearRedTemplateHints': {
        let count = clearRedHintsIn(pkg.body);
        for (const name of textPartNames(pkg.zip)) {
          if (name === 'word/comments.xml') continue;
          const file = pkg.zip.file(name);
          if (!file) continue;
          const doc = parseXml(await file.async('string'));
          if (clearRedHintsIn(doc.documentElement) === 0) continue;
          count += 1;
          pkg.zip.file(
            name,
            `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n${serializeXml(doc)}`,
          );
        }
        if (count > 0) {
          applied.push({
            code: 'RED_TEMPLATE_HINT_RESIDUAL',
            title: '模板红字填表说明',
            coordinate: '',
            before: `${count} 处红字说明`,
            after: '已无损清理',
          });
        }
        break;
      }

      case 'cleanBlindLayer': {
        const count = await cleanBlindParts(pkg, op.terms, op);
        if (count) applied.push({
          code: 'BLIND_LAYER_LEAK',
          title: `${BLIND_LABEL[op.layer]}盲审脱敏`,
          coordinate: op.part,
          before: `${count} 处身份信息`,
          after: op.layer === 'app' ? '已清空单位或负责人' : op.layer === 'custom' ? '已清理敏感属性值' : '仅命中内容替换为 ***',
        });
        break;
      }

      case 'blindDesensitize': {
        const count = await cleanBlindParts(pkg, op.terms);
        if (count) applied.push({
          code: 'BLIND_REVIEW_LEAK',
          title: '盲审脱敏',
          coordinate: '',
          before: `${count} 处身份信息`,
          after: '已替换命中文字并清理敏感文档属性',
        });
        break;
      }

      case 'setParagraphText': {
        const paragraphs = bodyParagraphs(pkg.body);
        const target = paragraphs[op.paragraphIndex];
        if (!target) break;
        const before = paragraphText(target).replace(/\u00a0/g, ' ').trim();
        if (before === op.newText) break;
        setParagraphText(target, op.newText);
        applied.push({
          code: 'OUTER_HEADER_UNFILLED',
          title: '表外抬头',
          coordinate: '',
          before,
          after: op.newText,
        });
        break;
      }
    }
  }

  const bytes = await writeDocxPackage(pkg, originalXml);
  const problems = await verifyPackage(bytes);
  if (problems.length > 0) {
    throw new Error(`写回后包结构校验未通过：${problems.join('；')}`);
  }
  return { buffer: toArrayBuffer(bytes), applied };
}

/* ------------------------------------------------------------------ */
/* 表外抬头段落 & 单格内联键值                                         */
/* ------------------------------------------------------------------ */

/** 与 `parseDocx().paragraphs` 完全一致的正文段落序列（非空段落）。 */
export function bodyParagraphs(body: Element): Element[] {
  return childElements(body)
    .filter((child) => localNameOf(child) === 'p')
    .filter((child) => paragraphText(child).replace(/\u00a0/g, ' ').trim() !== '');
}

/** 只改 `<w:t>`，保留段落与 run 的全部格式。 */
export function setParagraphText(p: Element, text: string): void {
  const document = p.ownerDocument;
  if (!document) throw new Error('段落缺少所属文档，无法写回');
  const textNodes = descendantElements(p, 't').filter((t) => closestElement(t, 'p') === p && isWordElement(t));
  if (textNodes.length > 0) {
    writeTextNode(textNodes[0], text);
    for (const extra of textNodes.slice(1)) writeTextNode(extra, '');
    return;
  }
  const run = createW(document, 'r');
  const pPr = firstElement(p, 'pPr');
  const markProps = pPr ? firstElement(pPr, 'rPr') : null;
  if (markProps) run.appendChild(markProps.cloneNode(true) as Element);
  appendTextWithBreaks(run, document, text);
  if (pPr && pPr.nextSibling) p.insertBefore(run, pPr.nextSibling);
  else p.appendChild(run);
}

export interface OuterHeaderSlot {
  kind: 'paragraph' | 'inlineCell';
  label: string;
  value: string;
  filled: boolean;
  /** 原始文本（段落全文或单元格全文），供原地补填时预填。 */
  raw: string;
  /** `paragraph` 轨：正文段落序号。 */
  paragraphIndex: number;
  /** `inlineCell` 轨：单元格坐标。 */
  tableIndex: number;
  row: number;
  col: number;
  element: Element;
}

const OUTER_LABEL_VALUE = /([\u4e00-\u9fa5A-Za-z（）()]{2,12})\s*[：:]\s*([^：:\n]*)/g;
const OUTER_LABEL_UNDERLINE = /([\u4e00-\u9fa5A-Za-z]{2,12})\s*_{2,}/g;

function isBlankSlotValue(value: string): boolean {
  const flat = value.replace(/[\u00a0\u3000]/g, ' ').trim();
  if (flat === '') return true;
  if (/_{2,}/.test(flat)) return true;
  // 年月日之间没有任何数字 = 还没填。
  return /年\s*月\s*日/.test(flat) || /^\s*年\s*月\s*$/.test(flat);
}

function slotsOfText(text: string): { label: string; value: string }[] {
  const out: { label: string; value: string }[] = [];
  const seen = new Set<string>();
  for (const match of text.matchAll(OUTER_LABEL_VALUE)) {
    const label = match[1].trim();
    const value = match[2].trim();
    if (!seen.has(label)) {
      seen.add(label);
      out.push({ label, value });
    }
  }
  for (const match of text.matchAll(OUTER_LABEL_UNDERLINE)) {
    const label = match[1].trim();
    if (seen.has(label)) continue;
    seen.add(label);
    out.push({ label, value: '' });
  }
  return out;
}

/**
 * 表外抬头段（顶层 `<w:tbl>` 之外）与表格单格内联冒号写法的「标签 → 值」槽位。
 * 已填内容用于字段提取兜底，残留 `___` / 空白年月日的槽位报 `OUTER_HEADER_UNFILLED`。
 */
export function scanOuterHeaderSlots(parsed: ParsedDocx): OuterHeaderSlot[] {
  const slots: OuterHeaderSlot[] = [];

  parsed.paragraphNodes.forEach((node, index) => {
    const text = paragraphText(node).replace(/\u00a0/g, ' ').trim();
    for (const slot of slotsOfText(text)) {
      slots.push({
        kind: 'paragraph',
        label: slot.label,
        value: slot.value,
        filled: !isBlankSlotValue(slot.value),
        raw: text,
        paragraphIndex: index,
        tableIndex: 0,
        row: 0,
        col: 0,
        element: node,
      });
    }
  });

  for (const table of parsed.tables) {
    for (const cells of table.rows) {
      for (const cell of cells) {
        if (cell.continuation) continue;
        const text = cell.text.trim();
        if (!text.includes('：') && !text.includes(':')) continue;
        if (text.includes('\n')) continue;
        for (const slot of slotsOfText(text)) {
          slots.push({
            kind: 'inlineCell',
            label: slot.label,
            value: slot.value,
            filled: !isBlankSlotValue(slot.value),
            raw: text,
            paragraphIndex: -1,
            tableIndex: table.index,
            row: cell.row,
            col: cell.col,
            element: cell.tc,
          });
        }
      }
    }
  }

  return slots;
}

/* ------------------------------------------------------------------ */
/* 纵向多行明细子表                                                    */
/* ------------------------------------------------------------------ */

export type DetailTableKind = 'family' | 'team' | 'resume' | 'budget';

export interface DetailColumn {
  col: number;
  label: string;
}

export interface DetailRow {
  row: number;
  cells: { col: number; label: string; text: string; tc: Element }[];
}

export interface DetailTableInfo {
  tableIndex: number;
  kind: DetailTableKind;
  /** 表头行（1 起）。 */
  headerRow: number;
  columns: DetailColumn[];
  dataRows: DetailRow[];
  /** 合计 / 总计行（1 起），没有则为 null。 */
  totalRow: number | null;
}

const DETAIL_HEADER_HINT =
  /家庭成员|家庭主要成员|称谓|与本人关系|团队成员|项目成员|成员姓名|小组成员|个人简历|学习经历|工作经历|起止时间|起止年月|金额|预算|经费/;
const DETAIL_TOTAL_ROW = /合计|总计|小计/;

function detectDetailKind(labels: string[]): DetailTableKind | null {
  const joined = labels.join('|');
  if (/家庭成员|家庭主要成员|称谓|与本人关系/.test(joined)) return 'family';
  if (/团队成员|项目成员|成员姓名|小组成员/.test(joined)) return 'team';
  if (/个人简历|学习经历|工作经历|起止时间|起止年月/.test(joined)) return 'resume';
  if (/金额|预算|经费/.test(joined)) return 'budget';
  return null;
}

/** 识别「家庭成员 / 团队成员 / 个人简历 / 经费预算」这类纵向多行明细子表。 */
export function findDetailTables(parsed: ParsedDocx): DetailTableInfo[] {
  const out: DetailTableInfo[] = [];

  for (const table of parsed.tables) {
    if (table.rows.length < 3 || table.columnCount < 2) continue;

    let headerRow = -1;
    for (let r = 0; r < Math.min(4, table.rows.length); r += 1) {
      const labels = table.rows[r]
        .filter((cell) => !cell.continuation)
        .map((cell) => cell.text.trim())
        .filter((text) => text !== '');
      if (labels.length >= 2 && labels.some((text) => DETAIL_HEADER_HINT.test(text))) {
        headerRow = r + 1;
        break;
      }
    }
    if (headerRow === -1) continue;

    const columns: DetailColumn[] = table.rows[headerRow - 1]
      .filter((cell) => !cell.continuation)
      .map((cell) => ({ col: cell.col, label: cell.text.trim() }));

    const kind = detectDetailKind(columns.map((column) => column.label));
    if (!kind) continue;

    let totalRow: number | null = null;
    const dataRows: DetailRow[] = [];
    for (let r = headerRow; r < table.rows.length; r += 1) {
      const cells = table.rows[r].filter((cell) => !cell.continuation);
      const texts = cells.map((cell) => cell.text.trim());
      if (texts.every((text) => text === '')) continue;
      if (texts.some((text) => DETAIL_TOTAL_ROW.test(text))) {
        totalRow = r + 1;
        continue;
      }
      dataRows.push({
        row: r + 1,
        cells: cells.map((cell) => ({
          col: cell.col,
          label: columns.find((column) => column.col === cell.col)?.label ?? '',
          text: cell.text.trim(),
          tc: cell.tc,
        })),
      });
    }

    if (dataRows.length === 0) continue;
    out.push({ tableIndex: table.index, kind, headerRow, columns, dataRows, totalRow });
  }

  return out;
}

/* ------------------------------------------------------------------ */
/* 盲审脱敏                                                            */
/* ------------------------------------------------------------------ */

import {
  BLIND_LABEL, blindPropertyHits, blindSection, blindLink, identityHints, paragraphMatches,
  replaceMatches, type BlindLayerOp, type BlindTextLayer,
} from './blindLayers';

export type BlindLeakWhere = BlindTextLayer | 'core' | 'app' | 'custom';

export interface BlindLeak {
  part: string;
  where: BlindLeakWhere;
  term: string;
  snippet: string;
  /** `Table 2` / 空串。 */
  coordinate: string;
}

export function normalizeBlindTerms(terms: readonly string[]): string[] {
  const out: string[] = [];
  for (const raw of terms) {
    const term = raw.trim();
    if (term.length < 2 || /^[*＊×]+$/.test(term)) continue;
    if (out.includes(term)) continue;
    out.push(term);
  }
  return out;
}

const CORE_PART = 'docProps/core.xml';

function coreAuthorNodes(doc: Document): Element[] {
  return childElements(doc.documentElement).filter((node) => {
    if (!(node.textContent ?? '').trim()) return false;
    const tag = localNameOf(node);
    if (tag === 'creator') return node.namespaceURI === 'http://purl.org/dc/elements/1.1/';
    return tag === 'lastModifiedBy' && node.namespaceURI === doc.documentElement.namespaceURI;
  });
}

/** 独立于盲审敏感词，只检查文档属性中实际有值的作者字段。 */
export async function probeCoreAuthors(zip: JSZip): Promise<Element[]> {
  const file = zip.file(CORE_PART);
  if (!file) return [];
  return coreAuthorNodes(parseXml(await file.async('string')));
}

async function clearAuthorMetadata(zip: JSZip): Promise<number> {
  const nodes = await probeCoreAuthors(zip);
  if (!nodes.length) return 0;
  for (const node of nodes) node.textContent = '';
  zip.file(CORE_PART, serializeDocumentXml(nodes[0].ownerDocument));
  return nodes.length;
}

const APP_PART = 'docProps/app.xml';
const CUSTOM_PART = 'docProps/custom.xml';

/** 只解码 WPS 保存记录，审计和清理共用同一命中条件。 */
async function wpsSaveRecords(zip: JSZip) {
  const file = zip.file(CUSTOM_PART);
  if (!file) return [];
  const xml = await file.async('string');
  if (!xml.trim()) return [];
  const root = parseXml(xml).documentElement;
  if (localNameOf(root) !== 'Properties' || ![
    'http://schemas.openxmlformats.org/officeDocument/2006/custom-properties',
    'http://purl.oclc.org/ooxml/officeDocument/customProperties',
  ].includes(root.namespaceURI ?? '')) return [];

  const hits = [];
  for (const property of childElements(root, 'property')) {
    if (property.namespaceURI !== root.namespaceURI || property.getAttribute('name') !== 'KSOTemplateDocerSaveRecord') continue;
    const keys = new Set<string>();
    try {
      const bytes = Uint8Array.from(atob(property.textContent ?? ''), (c) => c.charCodeAt(0));
      const json = new TextDecoder('utf-8', { fatal: true }).decode(bytes);
      JSON.parse(json, (key, value: unknown) => {
        if (key === 'hdid' || key === 'userId') {
          const present = typeof value === 'string' ? !/^0*$/.test(value.trim())
            : typeof value === 'number' && Number.isFinite(value) && value !== 0;
          if (present) keys.add(key);
        }
        return value;
      });
    } catch {
      // 非有效的 Base64 JSON 不作推断，也不记录原始内容。
      continue;
    }
    if (keys.size) hits.push({ property, keys: [...keys] });
  }
  return hits;
}

export async function probeWpsSaveRecord(zip: JSZip): Promise<string[]> {
  const records = await wpsSaveRecords(zip);
  return [...new Set(records.flatMap(({ keys }) => keys))];
}

async function clearWpsSaveRecord(zip: JSZip): Promise<number> {
  const records = await wpsSaveRecords(zip);
  if (!records.length) return 0;
  const doc = records[0].property.ownerDocument;
  for (const { property } of records) doc.documentElement.removeChild(property);
  zip.file(CUSTOM_PART, serializeDocumentXml(doc));
  return records.length;
}

type BlindDiagnostic = Omit<Diagnostic, 'id'>;

/** 只访问允许的部件。正文必须复用当前 DOM，避免覆盖同一批次中已完成的编辑。 */
async function* blindParts(zip: JSZip, document: Document, scope?: BlindLayerOp) {
  for (const part of [DOCUMENT_PART, ...textPartNames(zip), APP_PART, CUSTOM_PART]) {
    if (scope && scope.part !== part) continue;
    const file = zip.file(part);
    if (!file) continue;
    const doc = part === DOCUMENT_PART ? document : parseXml(await file.async('string'));
    const property = part === APP_PART ? 'app' : part === CUSTOM_PART ? 'custom' : undefined;
    yield { part, doc, root: doc.documentElement, property } as const;
  }
}

function* blindParagraphs(root: Element, part: string, terms: string[], hints?: Set<string>, scope?: BlindLayerOp) {
  const story = /^word\/header/i.test(part) ? 'header' : /^word\/footer/i.test(part) ? 'footer'
    : part === 'word/comments.xml' ? 'comment' : 'body';
  const tables = new Map<Element, number>();
  if (story === 'body') descendantElements(root, 'tbl').forEach((tbl, i) => tables.set(tbl, i + 1));
  const localHints = new Map<Element, Set<string>>();
  let index = 0;
  for (const p of descendantElements(root, 'p')) {
    if (!isWordElement(p)) continue;
    const box = story !== 'comment' && closestElement(p, 'txbxContent');
    const table = !box && story === 'body' && closestElement(p, 'tbl');
    const where: BlindTextLayer = box ? 'textbox' : table ? 'table' : story;
    const coordinate = table ? `Table ${tables.get(table)}` : '';
    const auxiliary = where === 'header' || where === 'footer' || where === 'textbox';
    if (scope && (!auxiliary || where !== scope.layer)) continue;
    // 独立文本框/页眉表格内的姓名学号不传播到其他部件。改写前先收齐同层的标记值。
    const container = box || root;
    if (hints && auxiliary && !localHints.has(container)) {
      localHints.set(container, new Set([...hints, ...identityHints(container)]));
    }
    const match = paragraphMatches(p, terms, localHints.get(container));
    yield { p, where, coordinate, match, index: ++index };
  }
}

function manualReview(layer: 'link' | 'body', title: string, coordinate: string): BlindDiagnostic {
  const link = layer === 'link';
  return {
    code: link ? 'BLIND_LINK_REVIEW' : 'BLIND_SECTION_REVIEW', layer: 'field', severity: 'warning',
    title: `盲审复核 · ${title}`, coordinate, originalValue: title, autoFixable: false,
    evidence: { type: 'layer', layer, text: `${title} · ${coordinate}` },
    expected: '按学校盲审要求手工确认是否保留',
    message: link ? '链接目标可能暴露个人账号，请手工核对链接地址' : '请手工核对本节是否包含作者、导师或单位信息',
  };
}

async function collectBlindLeaks(zip: JSZip, document: Document, terms: string[], review?: BlindDiagnostic[]) {
  const leaks: (BlindLeak & { where: Exclude<BlindLeakWhere, 'core'> })[] = [];
  // 整包扫描同时核对正文明确标注的身份。定点修复有指定词时严格限于这些词。
  const hints = review && terms.length ? undefined : identityHints(document.documentElement);
  for await (const { part, root, property } of blindParts(zip, document)) {
    if (property) {
      for (const hit of blindPropertyHits(root, property, terms)) {
        for (const term of hit.terms.length ? hit.terms : ['']) {
          leaks.push({ part, where: property, term, snippet: hit.label, coordinate: '' });
        }
      }
      continue;
    }
    for (const { p, where, coordinate, match, index } of blindParagraphs(root, part, terms, hints)) {
      const { text, spans } = match;
      if (review && where === 'body') {
        const title = blindSection(p, text);
        if (title) review.push(manualReview('body', title, `正文第 ${index} 段`));
      }
      if (!spans.length) continue;
      const found = terms.filter((term) => text.includes(term));
      // 保留旧接口逐段、逐词的命中粒度，不返回自动提取的身份或相邻原文。
      for (const term of found.length ? found : ['']) {
        leaks.push({ part, where, term, snippet: `第 ${index} 段`, coordinate });
      }
    }
    if (!review) continue;
    const rels = zip.file(`word/_rels/${part.slice(5)}.rels`);
    if (!rels) continue;
    const doc = parseXml(await rels.async('string'));
    for (const rel of childElements(doc.documentElement, 'Relationship')) {
      if (!rel.getAttribute('Type')?.endsWith('/hyperlink') || rel.getAttribute('TargetMode') !== 'External') continue;
      const title = blindLink((rel.getAttribute('Target') ?? '').trim());
      if (title) review.push(manualReview('link', title, `${part} · ${rel.getAttribute('Id')}`));
    }
  }
  return leaks;
}

/** 保留旧扫描接口的 core 逐字段匹配，深度审计则由 AUTHOR_METADATA_RESIDUAL 独立报告。 */
export async function scanBlindLeaks(
  input: ArrayBuffer | Uint8Array | JSZip,
  terms: readonly string[],
): Promise<BlindLeak[]> {
  const clean = normalizeBlindTerms(terms);
  const zip = input instanceof JSZip ? input : await JSZip.loadAsync(input);
  const file = zip.file(DOCUMENT_PART);
  if (!file) return [];
  const leaks: BlindLeak[] = await collectBlindLeaks(zip, parseXml(await file.async('string')), clean);
  for (const node of await probeCoreAuthors(zip)) {
    const term = clean.find((term) => node.textContent?.includes(term));
    if (term) leaks.push({ part: CORE_PART, where: 'core', term, snippet: localNameOf(node), coordinate: '' });
  }
  return leaks;
}

export async function auditBlindLayers(parsed: ParsedDocx, terms: readonly string[]): Promise<Omit<Diagnostic, 'id'>[]> {
  const clean = normalizeBlindTerms(terms);
  const review: BlindDiagnostic[] = [];
  const leaks = await collectBlindLeaks(parsed.zip, parsed.document, clean, review);
  const issues: BlindDiagnostic[] = [];
  const groups = new Map<string, BlindLayerOp & { details: Set<string>; count: number }>();
  for (const hit of leaks) {
    const { part, where, coordinate, snippet } = hit;
    if (where === 'body' || where === 'table' || where === 'comment') {
      issues.push({
        code: 'BLIND_REVIEW_LEAK', layer: 'field', severity: 'error', autoFixable: false,
        title: `盲审泄露 · ${BLIND_LABEL[where]}`, coordinate, originalValue: '命中敏感词',
        evidence: { type: 'layer', layer: where, text: `${BLIND_LABEL[where]} · ${snippet}` },
        expected: '盲审材料中不得出现个人身份信息', message: `${BLIND_LABEL[where]}包含敏感词，全文替换前请确认授权`,
      });
      continue;
    }
    const key = `${part}:${where}`;
    let group = groups.get(key);
    if (!group) {
      group = { kind: 'cleanBlindLayer', part, layer: where, terms: [], details: new Set(), count: 0 };
      groups.set(key, group);
    }
    if (hit.term && !group.terms.includes(hit.term)) group.terms.push(hit.term);
    group.details.add(snippet);
    group.count++;
  }
  for (const { count, details, ...op } of groups.values()) {
    const { layer, part } = op;
    const metadata = layer === 'app' || layer === 'custom';
    const label = BLIND_LABEL[layer];
    issues.push({
      code: 'BLIND_LAYER_LEAK', layer: metadata ? 'file' : 'field', severity: 'error',
      title: `盲审泄露 · ${label}`, coordinate: part, originalValue: `${count} 项命中`,
      expected: `${label}不含身份信息`, message: `${label}中发现身份信息，可单独清理`,
      evidence: { type: 'layer', layer, count, text: `${part} · ${[...details].join('、')}` },
      autoFixable: true, fix: { type: 'docxOp', op },
    });
  }
  return issues.concat(review);
}

async function cleanBlindParts(pkg: DocxPackage, terms: readonly string[], scope?: BlindLayerOp): Promise<number> {
  const clean = normalizeBlindTerms(terms);
  const hints = scope && (clean.length || scope.layer === 'app' || scope.layer === 'custom')
    ? undefined : identityHints(pkg.body);
  let total = 0;
  for await (const { part, doc, root, property } of blindParts(pkg.zip, pkg.document, scope)) {
    let count = 0;
    if (property) {
      if (scope && property !== scope.layer) continue;
      for (const { node, replacement } of blindPropertyHits(root, property, clean)) {
        node.textContent = replacement;
        count++;
      }
    } else {
      for (const { match } of blindParagraphs(root, part, clean, hints, scope)) count += replaceMatches(match);
    }
    if (count && part !== DOCUMENT_PART) pkg.zip.file(part, serializeDocumentXml(doc));
    total += count;
  }
  if (!scope) total += await clearAuthorMetadata(pkg.zip);
  return total;
}

/* ------------------------------------------------------------------ */
/* 单元格净尺寸（证件照防撑爆用）                                      */
/* ------------------------------------------------------------------ */

export interface CellNetBox {
  /** 净宽（twips），已扣掉单元格左右边距。 */
  widthTwips: number;
  /** 行高（twips），未声明行高时为 null。 */
  heightTwips: number | null;
  margins: CellMargins;
}

/** 目标单元格的净宽与行高上限，供证件照等比锁死尺寸。 */
export function cellNetBoxTwips(
  parsed: ParsedDocx,
  tableIndex: number,
  row: number,
  col: number,
): CellNetBox | null {
  const table = parsed.tables.find((item) => item.index === tableIndex);
  if (!table) return null;
  const cell = table.rows[row - 1]?.find((item) => !item.continuation && item.col === col);
  if (!cell) return null;

  const tableWidth = tableWidthTwips(table.tbl, parsed.page);
  const margins = cellMarginsOf(cell.tc, table.tbl);
  const width = cellWidthTwips(cell.tc, table.colWidths, cell.col - 1, cell.colSpan, tableWidth);

  const tr = closestElement(cell.tc.parentNode, 'tr');
  const trPr = tr ? firstElement(tr, 'trPr') : null;
  const trHeight = trPr ? firstElement(trPr, 'trHeight') : null;
  const declared = trHeight ? intAttr(trHeight, 'val') : 0;

  return {
    widthTwips: Math.max(240, width - margins.left - margins.right),
    heightTwips: declared > 0 ? Math.max(240, declared - margins.top - margins.bottom) : null,
    margins,
  };
}


