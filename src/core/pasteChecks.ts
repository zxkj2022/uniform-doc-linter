import { childElements, closestElement, descendantElements, firstElement, localNameOf, wAttr } from './dom';
import type { AppliedFix, Diagnostic, DocxOperation, ParsedDocx, TableModel, TemplateBaseline } from '../types';

const SKIP = ['tbl', 'drawing', 'pict', 'txbxContent', 'del', 'moveFrom', 'pPrChange', 'rPrChange', 'tcPr'];
const ZERO = /[\u200B-\u200D\uFEFF]/g;
const DIGIT = /[０-９]/g;
const NUMBER_LABEL = /学号|身份证|证件号|账号|卡号|电话|手机|邮编|年月|时间|日期|生日|名次|排名|门数|人数|成绩|分数|绩点|收入|金额|学费|学分|人口|年龄|身高|体重/;
const LABEL = /^(?:姓名|性别|学号|身份证号码?|证件号码?|民族|政治面貌|所在单位|专业|班级|学历|学位|出生年月|出生日期|入团时间|申请入党时间|首次组织谈话时间|照片|序号|备注|日期|申请理由|获奖情况|联系方式|联系电话|个人简历|家庭住址|通讯地址|工作单位|签名|成绩排名|综测排名|金额|填表说明|表头)[：:]?$/;
const INSTRUCTION = /请填|请在|此处|必须|不得|可另附|填写|示例|例如|签章|盖章|签字|签名|公章|落款|按照|总人数$|[xX]{2,}|[xX]省|[【】]|时间：|支部|在读大学生\/|学生\/教职工|评语|点击这里/;

type PasteOp = Extract<DocxOperation, { kind: 'cleanPaste' }>;

// Compare paragraph/run properties only. Cell fills, deleted content and floating stories belong to other layers.
function paint(tc: Element) {
  const marks: { node: Element; key: string; label: string }[] = [];
  for (const kind of ['shd', 'highlight']) {
    for (const node of descendantElements(tc, kind, SKIP)) {
      const parent = localNameOf(node.parentNode!);
      if ((parent !== 'rPr' && parent !== 'pPr') || tc.namespaceURI !== node.namespaceURI) continue;
      const value = (wAttr(node, kind === 'shd' ? 'fill' : 'val') ?? '').toLowerCase();
      if (!value || /^(?:none|auto|ffffff|white|nil)$/.test(value) || wAttr(node, 'val') === 'nil') continue;
      marks.push({ node, key: `${parent}:${kind}:${value}`, label: kind === 'shd' ? `底纹 #${value.toUpperCase()}` : `高亮 ${value}` });
    }
  }
  return marks;
}

export function nativeMarks(table: TableModel): Record<string, string[]> {
  const result: Record<string, string[]> = {};
  for (const { tc, row, col } of table.rows.flat()) {
    const marks = paint(tc).map((m) => m.key);
    if (marks.length) result[`${row}:${col}`] = marks;
  }
  return result;
}

function cleaned(value: string, numeric: boolean) {
  const text = value.replace(ZERO, '').replace(/\u00a0/g, numeric ? '' : ' ');
  return numeric ? text.replace(DIGIT, (char) => String.fromCharCode(char.charCodeAt(0) - 0xfee0)) : text;
}

function changes(tc: Element, numeric: boolean, keep: string[]) {
  const retained = [...keep];
  const marks = paint(tc).filter((m) => {
    const index = retained.indexOf(m.key);
    if (index === -1) return true;
    retained.splice(index, 1);
    return false;
  });
  const nodes = descendantElements(tc, 't', SKIP).filter((t) => t.namespaceURI === tc.namespaceURI);
  const text = nodes.map((t) => t.textContent ?? '').join('');
  const next = cleaned(text, numeric);
  const labels = new Set(marks.map((m) => m.label));
  if (text.match(ZERO)) labels.add('零宽字符');
  if (text.includes('\u00a0')) labels.add('不间断空格');
  if (numeric && text.match(DIGIT)) labels.add('全角数字');
  if (!labels.size) return null;
  const summary = [...labels].join('、');
  return {
    marks, nodes, summary,
    code: marks.length ? 'PASTE_SHADING' : 'PASTE_CHARACTERS',
    title: marks.length ? '网页复制底纹' : '复制带入的异常字符',
    before: text === next ? summary : `${text}（${summary}）`,
    after: text === next ? '已清除复制底纹，保留原文' : next || '已清空不可见字符',
  };
}

export function pasteChecks(parsed: ParsedDocx, baseline?: TemplateBaseline): Omit<Diagnostic, 'id'>[] {
  const result: Omit<Diagnostic, 'id'>[] = [];
  for (const table of parsed.tables) {
    const original = baseline?.tables[table.index - 1];
    const rows = childElements(table.tbl, 'tr');
    for (const [index, cells] of table.rows.entries()) {
      const props = firstElement(rows[index], 'trPr');
      const header = props && firstElement(props, 'tblHeader');
      if (header && !/^(?:0|false|off)$/.test(wAttr(header, 'val') ?? '')) continue;
      for (const [i, { tc, row, col, text, continuation }] of cells.entries()) {
        if (continuation || closestElement(tc, 'txbxContent')) continue;
        const value = text.replace(/\s/g, '');
        if (LABEL.test(value) || INSTRUCTION.test(value) || /[：:].*[：:]$/.test(value)) continue;
        const location = { tableIndex: table.index, row, col };
        const coordinate = `Table ${table.index} · R${row}C${col}`;
        if (!value) {
          const filled = descendantElements(tc, 'txbxContent', ['tbl', 'del']).some((box) => {
            const content = descendantElements(box, 't').map((t) => t.textContent).join('').trim();
            return content && !INSTRUCTION.test(content) && !LABEL.test(content);
          });
          if (filled) result.push({
            code: 'FLOATING_TEXTBOX', layer: 'layout', severity: 'warning', title: '文字浮在空白单元格上',
            location, coordinate, evidence: { type: 'layer', layer: 'textbox', text: `文本框 · 第 ${row} 行第 ${col} 列` },
            message: '表格正文仍是空的，浮动文本框里的内容可能无法被学校系统读取。',
            originalValue: '仅文本框有字', expected: '将文字粘贴到单元格正文，再移除文本框', autoFixable: false,
          });
          continue;
        }
        const label = cells[i - 1]?.text ?? '';
        const above = table.rows[0].find((c) => c.col === col)?.text ?? '';
        const inlineLabel = value.match(/^([^：:]{1,20})[：:]/)?.[1] ?? '';
        const numeric = NUMBER_LABEL.test(`${label}${row > 1 && !label ? above : ''}${inlineLabel}`.replace(/\s/g, '')) ||
          /^[\d０-９.,，．+\-年月日/:%％元人门岁Xx\u200B-\u200D\uFEFF]+$/.test(value);
        // 无原表时，段落标记预设的颜色和该段继承同色的文字一起保留。
        const keep = original?.nativeMarks?.[`${row}:${col}`] ?? [];
        if (!original?.nativeMarks) {
          for (const p of descendantElements(tc, 'p', SKIP)) {
            const marks = paint(p);
            const defaults = marks.filter(m => localNameOf(m.node.parentNode!.parentNode!) === 'pPr');
            for (const mark of marks) if (defaults.some(d => d.key === mark.key)) keep.push(mark.key);
          }
        }
        const change = changes(tc, numeric, keep);
        if (!change) continue;
        result.push({
          code: change.code, layer: 'layout', severity: 'warning', title: change.title, location, coordinate,
          originalValue: change.before, expected: change.after,
          message: change.marks.length ? `含${change.summary}，打印时文字背景可能发灰。` : `含${change.summary}，可能影响复制和录入。`,
          autoFixable: true, fix: { type: 'docxOp', op: { kind: 'cleanPaste', ...location, numeric, keep } },
        });
      }
    }
  }
  return result;
}

export function cleanPaste(tc: Element, op: PasteOp, write: (t: Element, value: string) => void): AppliedFix | null {
  const change = changes(tc, op.numeric, op.keep);
  if (!change) return null;
  for (const { node } of change.marks) node.parentNode!.removeChild(node);
  for (const node of change.nodes) {
    const before = node.textContent ?? '';
    const after = cleaned(before, op.numeric);
    if (before !== after) write(node, after);
  }
  const { code, title, before, after } = change;
  return { code, title, coordinate: `Table ${op.tableIndex} · R${op.row}C${op.col}`, before, after };
}
