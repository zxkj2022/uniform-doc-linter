import type { AppliedFix, CellModel, Diagnostic, ParsedDocx, TableModel, TemplateBaseline } from '../types';
import { childElements, closestElement, createW, firstElement, localNameOf, setWAttr, wAttr } from './dom';

type Finding = Omit<Diagnostic, 'id'>;
type RowFlag = 'tblHeader' | 'cantSplit';
const twips = (mm: number) => Math.round(mm * 1440 / 25.4);
const mm = (value: number) => Number((value * 25.4 / 1440).toFixed(2));
const rowOptions = {
  tblHeader: { code: 'TABLE_HEADER_MISSING', title: '跨页重复表头', action: '在每页重复首行表头' },
  cantSplit: { code: 'ROW_CANT_SPLIT_MISSING', title: '长文本行分页', action: '保持整行在同一页' },
};

/** Only the section's explicit dimensions and the actual grid count. Never infer a grid from tblW. */
function measure(table: TableModel) {
  const { pageGeometry: page, colWidths } = table;
  const { widthTwips: w, heightTwips: h } = page;
  const sized = page.sizeDeclared && w > 0 && h > 0;
  const short = Math.min(w, h), long = Math.max(w, h);
  const nonA4 = sized && (short < twips(207) || short > twips(213) || long < twips(294) || long > twips(300));
  const paper = !sized ? '纸型未声明' : nonA4 ? `非 A4（${mm(w)} × ${mm(h)} mm）` : 'A4';
  const usable = w - page.marginLeft - page.marginRight;
  const grid = colWidths.length && colWidths.length === table.columnCount && colWidths.every(v => v > 0)
    ? colWidths.reduce((sum, v) => sum + v, 0) : 0;
  const known = sized && page.marginsDeclared && usable > 0 && grid > 0;
  const excess = known ? grid - usable : 0;
  // 制式表可能略宽于版心，5 mm 向上留足到 285 twips。
  const overflow = excess > 285;
  const width = !page.marginsDeclared ? '页边距未声明' : !known ? '版心待核对'
    : overflow ? `超宽 ${mm(excess)} mm` : '版心正常';
  return { paper, width, nonA4, grid, usable, excess, overflow, known };
}

export function tablePageInfo(table: TableModel) {
  const { paper, width, grid, nonA4, overflow } = measure(table);
  const label = table.pageGeometry.sizeDeclared ? `${paper} · ${width}` : paper;
  return { label, abnormal: !!nonA4 || overflow, grid, overflow, paper };
}

export function pageStatus(table: TableModel): { label: string; abnormal: boolean } {
  const { label, abnormal } = tablePageInfo(table);
  return { label, abnormal };
}

const compact = (cell: CellModel) => cell.text.replace(/[\s\u200b\ufeff]/g, '');
const prompt = /[□☐＿_…]|[xX×＊*某]{2,}|请(?:按|填|补|写|简述|在)|示例|例如|按实际情况|不少于[\d.]+(?:字|行)|^年[月日]*$|^(?:签名|盖章|填表说明)/;
const identity = /^(?:学生|本人|申请人)?(姓名|学号|身份证号(?:码)?|手机号码?|联系电话)(?:[：:](.*))?$/;
const columnLabel = /^(?:姓名|学号|年龄|性别|民族|职称|称谓|现名|工号|出生年月|出生日期|政治面貌|联系方式|专业|班级|所在院系|工作单位|项目分工|获奖情况|成绩|备注|未填|待填|待填写)$/;
const recordLabel = /^(?:序号|编号|时间|日期|项目|内容|课程|奖项|经历|成果|活动|事项|起止时间|工作单位|备注)/;

function studentValue(label: string, value: string): boolean {
  if (!value || prompt.test(value) || columnLabel.test(value) || recordLabel.test(value) || identity.test(value)) return false;
  if (label === '姓名') return /^(?:[\p{Script=Han}·]{2,8}|[a-zA-Z]{2,32})$/u.test(value);
  if (label === '学号') return /^(?=.*\d{4})[a-zA-Z0-9-]{5,24}$/.test(value);
  if (label.startsWith('身份证')) return /^\d{17}[\dXx]$/.test(value);
  return /^1[3-9]\d{9}$/.test(value);
}

function hasStudentField(cells: CellModel[]): boolean {
  return cells.some((cell, i) => {
    const match = !cell.continuation && compact(cell).match(identity);
    return !!match && studentValue(match[1], match[2] || (cells[i + 1] ? compact(cells[i + 1]) : ''));
  });
}

/** A column header followed by records, not the first name/value line of a form. */
function recordRows(table: TableModel): CellModel[][] {
  const [head, ...body] = table.rows;
  if (!head?.length || hasStudentField(head) || head.some(c => c.rowSpan > 1 || !compact(c) || compact(c).length > 24)) return [];
  const labels = head.map(compact);
  if (labels.some(s => prompt.test(s))) return [];
  if (!labels.some(s => identity.test(s) || recordLabel.test(s))) return [];
  return body.filter(cells => {
    if (cells.length !== head.length || cells.some((c, i) => c.continuation || c.col !== head[i].col)) return false;
    const values = cells.map(compact);
    if (values.some(v => prompt.test(v))) return false;
    return values.some((v, i) => {
      if (!v || labels.includes(v) || /^(序号|编号)$/.test(labels[i])) return false;
      const field = labels[i].match(identity);
      return field ? studentValue(field[1], v) : /[\p{L}\d]/u.test(v);
    });
  });
}

function enabled(tr: Element, flag: RowFlag): boolean {
  const props = firstElement(tr, 'trPr');
  const el = props && firstElement(props, flag);
  return !!el && !/^(?:0|false|off)$/i.test(wAttr(el, 'val') ?? '');
}

// Look for an explicitly illustrative identity, never a file name or an example in free text.
function exampleIdentity(cells: CellModel[]): boolean {
  return cells.some((cell, i) => {
    const label = compact(cell);
    return /^(?:姓名|学号|单位|学校|学校名称|所在单位|所在院校|毕业院校)[:：]?$/.test(label)
      && cells[i + 1] && /^(?:示例|样例|范例|虚构|演示|举例)/.test(compact(cells[i + 1]));
  });
}

function longText(cells: CellModel[]): CellModel | undefined {
  if (cells.some(c => /^(?:注[:：]|说明[:：]|承诺书|.*(?:承诺|声明)$)|审核意见[:：]|可多选/.test(compact(c)))) return;
  return cells.find(cell => {
    const value = compact(cell);
    return !cell.continuation && value.length >= 100 && !prompt.test(value) && !/\s{3,}元/.test(cell.text);
  });
}

/** No renderer runs in the browser. Offer edits only for an isolated, comfortably single-page table. */
function fitsOnePage(parsed: ParsedDocx, table: TableModel, rows: Element[]): boolean {
  const page = table.pageGeometry;
  if (parsed.pageBreaks.length || parsed.tables.length !== 1 || table.rowHeightRisks.length) return false;
  const body = firstElement(parsed.document.documentElement, 'body');
  if (!body || table.tbl.parentNode !== body || childElements(body).some(el => !['tbl', 'sectPr'].includes(localNameOf(el)))) return false;
  const props = firstElement(table.tbl, 'tblPr');
  const preferred = props && firstElement(props, 'tblW');
  // Preferred widths do not enter the overflow check, but can alter wrapping in Word.
  if (preferred && ((wAttr(preferred, 'type') ?? 'dxa') !== 'dxa'
    || Number(wAttr(preferred, 'w')) !== table.colWidths.reduce((a, b) => a + b, 0))) return false;
  const uncertain = new Set(['pageBreakBefore', 'keepNext', 'tblpPr', 'drawing', 'pict', 'object', 'sdt', 'vMerge',
    'br', 'cr', 'tab', 'lastRenderedPageBreak', 'tblCellSpacing', 'tblStyle', 'pStyle', 'spacing', 'ind', 'tcMar', 'tblCellMar',
    'textDirection', 'headerReference', 'footerReference']);
  for (const el of Array.from(body.getElementsByTagName('*'))) {
    const name = localNameOf(el);
    if (uncertain.has(name) || (name === 'sz' && Number(wAttr(el, 'val')) > 28)
      || (name === 'cols' && Number(wAttr(el, 'num')) > 1)) return false;
  }
  // Budget a full 14 pt em for every character, space for cell padding and
  // paragraph leading, and leave a third of the page free for layout variation.
  let height = 0;
  for (const [i, cells] of table.rows.entries()) {
    const props = firstElement(rows[i], 'trPr');
    let rowHeight = Number(wAttr(props && firstElement(props, 'trHeight'), 'val'));
    for (const cell of cells) {
      const grid = table.colWidths.slice(cell.col - 1, cell.col - 1 + cell.colSpan).reduce((a, b) => a + b, 0);
      const tcPr = firstElement(cell.tc, 'tcPr');
      const tcW = tcPr && firstElement(tcPr, 'tcW');
      if (tcW && ((wAttr(tcW, 'type') ?? 'dxa') !== 'dxa' || Number(wAttr(tcW, 'w')) !== grid)) return false;
      const perLine = Math.floor((grid - 300) / 280);
      if (perLine < 1) return false;
      const lines = childElements(cell.tc, 'p').reduce((n, p) => n + Math.max(1, Math.ceil((p.textContent ?? '').length / perLine)), 0);
      rowHeight = Math.max(rowHeight, lines * 440 + 120);
    }
    height += rowHeight;
  }
  return height * 3 < page.usableHeightTwips * 2;
}

function at(tableIndex: number, row: number, col: number) {
  return { coordinate: `Table ${tableIndex} · R${row}C${col}`, location: { tableIndex, row, col } };
}

export function pageChecks(parsed: ParsedDocx, baseline?: TemplateBaseline): Omit<Diagnostic, 'id'>[] {
  const out: Finding[] = [];
  const base = { layer: 'layout', severity: 'warning', autoFixable: false } as const;
  for (const table of parsed.tables) {
    if (!table.rows.length || closestElement(table.tbl.parentNode, 'tbl')) continue;
    const records = recordRows(table);
    const narratives = table.rows.map(longText);
    const statement = narratives.some((text, i) => text && /^(?:个人陈述|自我鉴定|申请理由|主要事迹|个人总结|实践总结)[:：]?$/.test(compact(table.rows[i][0])));
    if (!records.length && !statement && !table.rows.some(hasStudentField)) continue;
    if (!baseline && table.rows.some(exampleIdentity)) continue;
    const { index: tableIndex, pageGeometry: page } = table;
    const rows = childElements(table.tbl, 'tr');
    const { paper, width, nonA4, grid, usable, excess, overflow, known } = measure(table);
    const [originalPaper, originalWidth] = baseline?.tables[tableIndex - 1]?.pageStatus?.split(' · ') ?? [];
    const anchor = at(tableIndex, 1, table.rows[0][0]?.col ?? 1);
    if (nonA4 && originalPaper !== paper) {
      out.push({ ...base, ...anchor, code: 'PAGE_NOT_A4', title: '纸型与 A4 不符', originalValue: paper,
        expected: 'A4 横向或纵向，宽高误差不超过 3 mm',
        message: `表 ${tableIndex} 所在节为${paper}。请核对提交要求，校方指定其他纸型时可保留。`,
        evidence: { type: 'formula', text: `纸张 ${page.widthTwips} × ${page.heightTwips} twips，A4 短边 210 ± 3 mm，长边 297 ± 3 mm。` } });
    }
    if (overflow && originalWidth !== width) {
      out.push({ ...base, ...anchor, code: 'TABLE_WIDTH_OVERFLOW', title: '表格超出版心', originalValue: width,
        expected: '表格宽度不超过版心宽度加 5 mm',
        message: `表 ${tableIndex} 比版心宽 ${mm(excess)} mm，打印时边框可能被裁掉。请对照原表检查列宽和左右页边距。`,
        evidence: { type: 'formula', text: `版心 ${page.widthTwips} − ${page.marginLeft} − ${page.marginRight} = ${usable} twips，列宽合计 ${grid} − ${usable} = ${excess} twips（${mm(excess)} mm）。` } });
    }
    let safe: boolean | undefined;
    const suggest = (flag: RowFlag, cell: CellModel, reason: string) => {
      const { row, col } = cell;
      if (enabled(rows[row - 1], flag)) return;
      safe ??= !!known && !overflow && fitsOnePage(parsed, table, rows);
      const { code, title, action } = rowOptions[flag];
      out.push({ ...base, ...at(tableIndex, row, col), code, title, originalValue: '未设置', expected: action,
        message: `${reason}。如需跨页，建议${action}。${safe ? '' : '请在打印预览中确认分页位置。'}`,
        evidence: { type: 'layer', layer: 'table', text: `表 ${tableIndex} 第 ${row} 行未启用 w:${flag}` },
        fix: safe ? { type: 'docxOp', op: { kind: 'protectRow', tableIndex, row, flag } } : undefined });
    };
    const dataRows = table.rows.filter(cells => cells.some(c => !c.continuation && compact(c) && !prompt.test(compact(c))));
    if (records.length < 6 && (records.length || dataRows.length < 6)) continue;
    if (records.length >= 6) suggest('tblHeader', table.rows[0][0], `表 ${tableIndex} 有 ${records.length} 行数据`);
    for (const text of narratives) {
      if (text) suggest('cantSplit', text, `第 ${text.row} 行有较长的文字，分页可能拆开同一段内容`);
    }
  }
  return out;
}

/** Direct rows only. CT_TrPr puts cantSplit before trHeight and tblHeader after it. */
export function protectRow(tbl: Element, row: number, flag: RowFlag, tableIndex: number): AppliedFix | null {
  const tr = childElements(tbl, 'tr')[row - 1];
  if (!tr || enabled(tr, flag)) return null;
  const doc = tbl.ownerDocument;
  let props = firstElement(tr, 'trPr');
  if (!props) {
    props = createW(doc, 'trPr');
    tr.insertBefore(props, childElements(tr).find(el => localNameOf(el) !== 'tblPrEx') ?? null);
  }
  const existing = firstElement(props, flag);
  if (existing) setWAttr(existing, 'val', '1');
  else {
    const later = ['tblCellSpacing', 'jc', 'hidden', 'ins', 'del', 'trPrChange'];
    if (flag === 'cantSplit') later.push('trHeight', 'tblHeader');
    const next = childElements(props).find(el => later.includes(localNameOf(el)));
    props.insertBefore(createW(doc, flag), next ?? null);
  }
  const { code, title, action } = rowOptions[flag];
  return { code, title, coordinate: at(tableIndex, row, 1).coordinate, before: '未设置', after: action };
}
