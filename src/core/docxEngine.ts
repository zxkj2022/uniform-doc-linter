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
import {
  childElements,
  closestElement,
  createW,
  descendantElements,
  firstElement,
  isElement,
  localNameOf,
  parseXml,
  serializeXml,
  stripInvalidXmlChars,
  wAttr,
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
  Diagnostic,
  EditDiffEntry,
  FieldExtraction,
  FieldRule,
  PageBreakMark,
  ParsedDocx,
  RowHeightRisk,
  TableModel,
} from '../types';

export const DOCX_MIME =
  'application/vnd.openxmlformats-officedocument.wordprocessingml.document';

export const DOCUMENT_PART = 'word/document.xml';
export const DOCUMENT_RELS_PART = 'word/_rels/document.xml.rels';

/* ------------------------------------------------------------------ */
/* Magic-byte format guard                                             */
/* ------------------------------------------------------------------ */

/** OLE2 / Compound File Binary Format — what Word 97–2003 `.doc` really is. */
const OLE2_MAGIC = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1];
/** Local file header of every ZIP archive — what a real `.docx` starts with. */
const ZIP_MAGIC = [0x50, 0x4b];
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

  if (extension === '.pdf' && startsWith(bytes, PDF_MAGIC)) {
    return guardResult(
      'PDF_FORMAT',
      extension,
      'pdf',
      '这是 PDF 终稿（只读复核）',
      '文件头为 %PDF-，属于 PDF 终稿。本工具可以对它做只读复核（真实页数 + 文本层规则），但无法无损写回。',
      PDF_STEPS,
    );
  }

  if (startsWith(bytes, OLE2_MAGIC)) {
    return extension === '.docx'
      ? guardResult(
          'FAKE_DOCX_FORMAT',
          extension,
          'ole2',
          '这是手动改后缀的伪 .docx',
          '文件后缀写着 .docx，但底层仍是 Word 97–2003 的旧版二进制格式（OLE2），无法解析。',
        )
      : guardResult(
          'LEGACY_DOC_FORMAT',
          extension,
          'ole2',
          '这是旧版 .doc 文件',
          '文件是 Word 97–2003 的旧版二进制格式（OLE2），本引擎只能读取 .docx。',
        );
  }

  if (startsWith(bytes, ZIP_MAGIC)) {
    return guardResult('OK', extension, 'zip', '合法的 .docx 包', '文件头为 ZIP（OOXML）结构。');
  }

  return guardResult(
    'INVALID_OOXML_ARCHIVE',
    extension,
    'unknown',
    '这不是合法的 .docx 文件',
    '文件头既不是 ZIP（OOXML）也不是旧版 OLE2，可能已损坏或根本不是 Word 文档。',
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
  'fldChar',
  'tbl',
  'txbxContent',
  'drawing',
  'pict',
]);

function collectText(node: Node, out: string[]): void {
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
    if (NON_TEXT_TAGS.has(name)) continue;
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
    collectText(child, out);
  }
}

/** Merge every `<w:t>` fragment of one paragraph, in document order. */
export function paragraphText(p: Element): string {
  const parts: string[] = [];
  collectText(p, parts);
  return parts.join('');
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
/* Table matrix reconstruction                                         */
/* ------------------------------------------------------------------ */

function intAttr(el: Element | null, name: string): number {
  const raw = wAttr(el, name);
  if (!raw) return 0;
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
/* Fixed row height estimation                                         */
/* ------------------------------------------------------------------ */

/** Word's default body size (小四 / 10.5 pt) when a run declares no `w:sz`. */
const DEFAULT_FONT_HALF_POINTS = 21;
/** Left + right cell padding assumed when a table declares no explicit margin. */
const CELL_PADDING_TWIPS = 120;
/** Top + bottom cell padding assumed when a table declares no explicit margin. */
const CELL_VERTICAL_PADDING_TWIPS = 80;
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

/** Minimum height a cell needs so that none of its text is clipped. */
function cellRequiredTwips(tc: Element, widthTwips: number): number {
  const usable = Math.max(240, widthTwips - CELL_PADDING_TWIPS);
  let total = CELL_VERTICAL_PADDING_TWIPS;
  for (const p of cellParagraphs(tc)) total += paragraphHeightTwips(p, usable);
  return total;
}

function cellWidthTwips(tc: Element, colWidths: number[], col: number, span: number): number {
  const tcPr = cellProperties(tc);
  const tcW = tcPr ? firstElement(tcPr, 'tcW') : null;
  if (tcW && (wAttr(tcW, 'type') ?? 'dxa') === 'dxa') {
    const declared = intAttr(tcW, 'w');
    if (declared > 0) return declared;
  }
  return colWidths.slice(col, col + span).reduce((sum, width) => sum + width, 0);
}

/**
 * Detect rows locked to `<w:trHeight w:hRule="exact">` whose content needs more
 * vertical room than the locked height — the text is silently clipped by Word.
 */
function findRowHeightRisks(
  tr: Element,
  rowCells: CellModel[],
  colWidths: number[],
  row: number,
): RowHeightRisk[] {
  const trPr = firstElement(tr, 'trPr');
  const trHeight = trPr ? firstElement(trPr, 'trHeight') : null;
  if (!trHeight || wAttr(trHeight, 'hRule') !== 'exact') return [];

  const exactTwips = intAttr(trHeight, 'val');
  if (exactTwips <= 0) return [];

  let worst: RowHeightRisk | null = null;
  for (const cell of rowCells) {
    if (cell.continuation) continue;
    const width = cellWidthTwips(cell.tc, colWidths, cell.col - 1, cell.colSpan);
    const required = cellRequiredTwips(cell.tc, width);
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

function buildTable(tbl: Element, index: number, cellIndex: Map<Element, CellModel>): TableModel {
  const tblGrid = firstElement(tbl, 'tblGrid');
  const gridCols = tblGrid ? childElements(tblGrid, 'gridCol') : [];
  const colWidths = gridCols.map((col) => intAttr(col, 'w'));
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
    rowHeightRisks.push(...findRowHeightRisks(tr, rowCells, colWidths, rowOffset + 1));
    rows.push(rowCells);
    matrix.push(rowMatrix);
  });

  for (const rowMatrix of matrix) {
    for (let i = 0; i < columnCount; i += 1) {
      if (rowMatrix[i] === undefined) rowMatrix[i] = null;
    }
  }

  return { index, rows, matrix, columnCount, colWidths, rowHeightRisks, tbl };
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
  // Magic bytes first: never hand an OLE2 `.doc` to the ZIP reader.
  if (!(input instanceof Blob)) {
    const inspection = inspectBinaryFormat(input, fileName);
    if (!inspection.ok) throw new BinaryFormatError(inspection);
  }

  let zip: JSZip;
  try {
    zip = await JSZip.loadAsync(input);
  } catch {
    throw new Error('无法读取该文件：不是有效的 .docx（ZIP）包');
  }

  const part = zip.file(DOCUMENT_PART);
  if (!part) throw new Error('文件缺少 word/document.xml，不是合法的 Word 文档');

  const xml = await part.async('string');
  const document = parseXml(xml);
  const body = descendantElements(document.documentElement, 'body')[0];
  if (!body) throw new Error('文档缺少 <w:body> 主体结构');

  const cellIndex = new Map<Element, CellModel>();
  const tables = descendantElements(body, 'tbl').map((tbl, i) => buildTable(tbl, i + 1, cellIndex));
  const tableIndexByEl = new Map<Element, number>();
  tables.forEach((table) => tableIndexByEl.set(table.tbl, table.index));

  const paragraphs: string[] = [];
  const blocks: BodyBlock[] = [];
  for (const child of childElements(body)) {
    const name = localNameOf(child);
    if (name === 'p') {
      const text = paragraphText(child).replace(/\u00a0/g, ' ').trim();
      if (!text) continue;
      paragraphs.push(text);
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

  return {
    fileName,
    zip,
    document,
    tables,
    paragraphs,
    blocks,
    fonts: [...fontSet].sort((a, b) => a.localeCompare(b, 'zh-Hans-CN')),
    pageBreaks: collectPageBreaks(body, tables, cellIndex),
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
    t.removeAttributeNS(XML_NS, 'xml:space');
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
  const textNodes = descendantElements(first, 't');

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
    for (const t of descendantElements(paragraph, 't')) writeTextNode(t, '');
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

  for (const diagnostic of diagnostics) {
    const fix = diagnostic.fix;
    if (!fix || (fix.type !== 'cellText' && fix.type !== 'cellTextAt')) continue;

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

/** 标签 / 提示文字命中即视为证件照格。 */
const PHOTO_LABEL = /照片|寸照|证件照|近照|免冠[^。\n]{0,4}照/;
/** 还没被照片替换掉的模板提示语。 */
const PHOTO_RESIDUAL = /粘贴[^。\n]{0,10}照|此处[^。\n]{0,8}贴|贴[^。\n]{0,6}照片|请贴/;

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
 * Write a set of coordinate-addressed cell edits back into a `.docx` buffer.
 *
 * Only the targeted `<w:t>` nodes change: `<w:rPr>`, borders, column widths,
 * merge properties and every untouched OPC part stay byte-identical. The
 * repacked archive is always pushed through `verifyPackage()` — a structural
 * problem throws instead of shipping a file Word would refuse to open.
 */
export async function applyCellEditsLosslessDetailed(
  buffer: ArrayBuffer,
  edits: CellEditPatch[],
): Promise<LosslessEditOutcome> {
  const parsed = await parseDocx(buffer, 'lossless-edit.docx');
  const diffs: EditDiffEntry[] = [];

  for (const edit of edits) {
    const cell = findCellByCoordinate(parsed, edit.tableIndex, edit.row, edit.col);
    if (!cell) continue;
    const before = cellText(cell.tc);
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
  edits: CellEditPatch[],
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

function resolveRelPath(target: string): string {
  if (target.startsWith('/')) return target.slice(1);
  const base = DOCUMENT_PART.slice(0, DOCUMENT_PART.lastIndexOf('/') + 1);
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
      parseXml(await zip.file(name)!.async('string'));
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
    descendantElements(tbl, 'tr').forEach((tr, rowIdx) => {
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
      problems.push(`[Content_Types].xml 未声明部件 ${name}`);
    }
  }

  return problems;
}


