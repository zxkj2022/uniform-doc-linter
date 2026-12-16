import type { DocxOperation, EvidenceLayer } from '../types';
import { childElements, closestElement, descendantElements, localNameOf, XML_NS } from './dom';

export type BlindLayerOp = Extract<DocxOperation, { kind: 'cleanBlindLayer' }>;
export type BlindTextLayer = Exclude<EvidenceLayer, 'core' | 'app' | 'custom' | 'link'>;
export const BLIND_LABEL: Record<EvidenceLayer, string> = {
  header: '页眉', footer: '页脚', textbox: '文本框', body: '正文', table: '表格', comment: '批注',
  core: '作者属性', app: '单位属性', custom: '自定义属性', link: '外部链接',
};

interface Span { start: number; end: number }
interface TextRun extends Span { node: Element }

// 按原始 UTF-16 偏移定位。文本框内的段落单独遍历，不能拼入父段或跨制表符匹配。
function readParagraph(p: Element) {
  let text = '';
  const runs: TextRun[] = [];
  function visit(parent: Element) {
    for (const node of childElements(parent)) {
      const tag = localNameOf(node);
      if (node.namespaceURI === p.namespaceURI) {
        if (tag === 't') {
          const start = text.length;
          text += node.textContent ?? '';
          runs.push({ node, start, end: text.length });
          continue;
        }
        if (['p', 'pPr', 'rPr', 'sdtPr', 'del', 'tbl'].includes(tag)) continue;
        if (['tab', 'br', 'cr', 'sym', 'fldChar', 'instrText', 'txbxContent', 'pict', 'drawing'].includes(tag)) {
          text += '\t';
          continue;
        }
      }
      visit(node);
    }
  }
  visit(p);
  return { text, runs };
}

const NAME_LABEL = /^(?:(?:学生|研究生|申请人|论文作者|作者|导师|指导教师|指导老师)?姓名|论文作者|作者|导师|指导教师|指导老师)$/;
const ID_LABEL = /^(?:学生|研究生|申请人|作者)?学号$/;
const LABEL_VALUE = /(姓\s*名|作\s*者|导\s*师|指导教师|指导老师|学\s*号)(?:\s*[:：]\s*|\s+)(\p{Script=Han}{2,4}?|[A-Za-z]{0,3}\d{6,16}[A-Za-z]?)(?=$|[\s）)】,，;；。、|·/（(]|(?:学\s*号|姓\s*名|导师|作者)\s*[:：])/gu;

function validIdentity(label: string, value: string) {
  if (ID_LABEL.test(label)) return /^[A-Za-z]{0,3}\d{6,16}[A-Za-z]?$/.test(value) && !/^0+$/.test(value);
  return NAME_LABEL.test(label) && /^\p{Script=Han}{2,4}$/u.test(value) &&
    !/某|匿名|保密|盲审|签名|签字|填写|补上|示例|样例|学生|研究生|学号|姓名|作者|导师|教师|单位|学院|大学|专业|职称|性别|年级|不详|待填|未知|未填|留空|不填|隐藏|佚名|教授|保留|不得|禁止|不能|要求|说明|格式|信息|不能为空|研究方向|简历|出生|民族|学位|论文|题目|班级|电话|邮箱|^请/.test(value);
}

function labelledValues(text: string): Span[] {
  const spans: Span[] = [];
  for (const m of text.matchAll(LABEL_VALUE)) {
    if (!validIdentity(m[1].replace(/\s/g, ''), m[2])) continue;
    const end = m.index! + m[0].length;
    spans.push({ start: end - m[2].length, end });
  }
  return spans;
}

/** 只信任带明确标签的值。表内提取仅供附属层核对，不能据此改写正文或表格。 */
export function identityHints(root: Element): Set<string> {
  const hints = new Set<string>();
  for (const p of descendantElements(root, 'p', ['tbl', 'txbxContent'])) {
    if (p.namespaceURI !== root.namespaceURI) continue;
    const { text } = readParagraph(p);
    for (const { start, end } of labelledValues(text)) hints.add(text.slice(start, end));
  }
  for (const row of descendantElements(root, 'tr', ['txbxContent'])) {
    const cells = childElements(row, 'tc').map((tc) => descendantElements(tc, 'p', ['tbl', 'txbxContent'])
      .filter((p) => p.namespaceURI === root.namespaceURI).map((p) => readParagraph(p).text.trim()).join(' ').trim());
    cells.forEach((text, i) => {
      const label = text.replace(/[\s：:]/g, '');
      const next = cells[i + 1];
      if (next && validIdentity(label, next)) hints.add(next);
      for (const { start, end } of labelledValues(text)) hints.add(text.slice(start, end));
    });
  }
  return hints;
}

function literalSpans(text: string, terms: Iterable<string>, whole = false) {
  const spans: Span[] = [];
  for (const term of terms) {
    if (!term) continue;
    for (let start = text.indexOf(term); start !== -1; start = text.indexOf(term, start + 1)) {
      const end = start + term.length;
      if (whole && /[\p{L}\p{N}]/u.test(text.charAt(start - 1) + text.charAt(end))) continue;
      spans.push({ start, end });
    }
  }
  return spans;
}

// 重叠命中取并集，避免先替换短词后留下长词尾部。
function mergeSpans(spans: Span[]) {
  const merged: Span[] = [];
  for (const span of spans.sort((a, b) => a.start - b.start)) {
    const last = merged.at(-1);
    if (last && span.start < last.end) last.end = Math.max(last.end, span.end);
    else merged.push(span);
  }
  return merged;
}

export function paragraphMatches(p: Element, terms: readonly string[], hints?: Set<string>) {
  const { text, runs } = readParagraph(p);
  const spans = literalSpans(text, terms);
  if (hints) spans.push(...labelledValues(text), ...literalSpans(text, hints, true));
  return { text, runs, spans: mergeSpans(spans) };
}

/** 只在首命中节点写入掩码，末节点未命中的后缀留在原 run。 */
export function replaceMatches({ runs, spans }: ReturnType<typeof paragraphMatches>) {
  let i = 0;
  for (const { node, start, end } of runs) {
    while (i < spans.length && spans[i].end <= start) i++;
    if (i >= spans.length) break;
    if (start === end || spans[i].start >= end) continue;
    const value = node.textContent ?? '';
    let next = '';
    let offset = start;
    for (let j = i; j < spans.length && spans[j].start < end; j++) {
      const span = spans[j];
      if (span.start >= start) next += value.slice(offset - start, span.start - start) + '***';
      offset = span.end;
    }
    next += value.slice(offset - start);
    node.textContent = next;
    if (/^\s|\s$| {2,}/.test(next)) node.setAttributeNS(XML_NS, 'xml:space', 'preserve');
  }
  return spans.length;
}

// 原表的 Office/OEM 默认值及合成空表出厂值，显式命中时仍按用户授权处理。
const DEFAULT_COMPANY = /^(?:China|Hewlett-Packard Company|UniForm Demo Factory|Microsoft(?: Corporation)?)$/i;
const PRIVATE_KEY = /^(?:论文作者|作者|申请人|学生|研究生|导师|指导教师|指导老师|学校|学校名称|学院|院系|单位|工作单位|作者单位|培养单位|实验室|公司|负责人|邮箱|电子邮箱|手机号|身份证号|author(?:name)?|creator|lastmodifiedby|student(?:name|id|number|no)|(?:advisor|adviser|supervisor|mentor)(?:name)?|company|manager|school|university|college|department|institution|affiliation|email|username|fullname|userid|hdid|deviceid|accountid|machineid|clientid|wps(?:id|uid|user|userid|username|account(?:id)?|device(?:id)?|hdid))$/i;
const APP_NS = ['http://schemas.openxmlformats.org/officeDocument/2006/extended-properties', 'http://purl.oclc.org/ooxml/officeDocument/extendedProperties'];
const CUSTOM_NS = ['http://schemas.openxmlformats.org/officeDocument/2006/custom-properties', 'http://purl.oclc.org/ooxml/officeDocument/customProperties'];
const VT_NS = ['http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes', 'http://purl.oclc.org/ooxml/officeDocument/docPropsVTypes'];
const TRACKING_KEY = /^(?:userid|hdid|deviceid|accountid|machineid|clientid|wps(?:id|uid|user|userid|username|account(?:id)?|device(?:id)?|hdid))$/i;

export function customTrackingPropertyCount(root: Element) {
  if (!CUSTOM_NS.includes(root.namespaceURI ?? '')) return 0;
  return childElements(root).filter((property) => {
    if (property.namespaceURI !== root.namespaceURI || localNameOf(property) !== 'property') return false;
    const key = (property.getAttribute('name') ?? '').replace(/[\s_.-]/g, '');
    return TRACKING_KEY.test(key) && childElements(property).some((node) =>
      VT_NS.includes(node.namespaceURI ?? '') && (node.textContent ?? '').trim());
  }).length;
}

export function blindPropertyHits(root: Element, layer: 'app' | 'custom', terms: readonly string[]) {
  const hits: { node: Element; replacement: string; terms: string[]; label: string }[] = [];
  if (!(layer === 'app' ? APP_NS : CUSTOM_NS).includes(root.namespaceURI ?? '')) return hits;
  for (const property of childElements(root)) {
    if (property.namespaceURI !== root.namespaceURI) continue;
    const tag = localNameOf(property);
    if (layer === 'app') {
      const value = (property.textContent ?? '').trim();
      if (!value || !['Company', 'Manager'].includes(tag)) continue;
      const found = terms.filter((term) => value.includes(term));
      if (tag === 'Company' && !found.length) {
        if (DEFAULT_COMPANY.test(value)) continue;
        // 上交大原表随 Normal.dotm 写入的缩写，不能对其他来源的同名单位一概放行。
        if (value === 'sjtu' && childElements(root, 'Template')[0]?.textContent === 'Normal.dotm' &&
            childElements(root, 'Application')[0]?.textContent === 'Microsoft Office Word') continue;
      }
      hits.push({ node: property, replacement: '', terms: found, label: tag });
      continue;
    }
    if (tag !== 'property') continue;
    const key = (property.getAttribute('name') ?? '').replace(/[\s_.-]/g, '');
    const identity = NAME_LABEL.test(key) || ID_LABEL.test(key) || PRIVATE_KEY.test(key);
    for (const node of childElements(property)) {
      if (!VT_NS.includes(node.namespaceURI ?? '')) continue;
      const type = localNameOf(node);
      const value = node.textContent ?? '';
      if (!value.trim()) continue;
      const found = terms.filter((term) => value.includes(term));
      if (!identity && !found.length) continue;
      let replacement = '';
      if (['lpwstr', 'lpstr', 'bstr'].includes(type)) {
        if (!identity) {
          replacement = value;
          for (const span of mergeSpans(literalSpans(value, found)).reverse()) {
            replacement = replacement.slice(0, span.start) + '***' + replacement.slice(span.end);
          }
        }
      } else if (/^(?:u?i(?:1|2|4|8|nt)|r4|r8|decimal)$/.test(type) && value.trim() !== '0' && (identity || found.includes(value.trim()))) {
        // 空串不是合法的 vt:i4、vt:r8 等数值，保留原类型。
        replacement = '0';
      } else continue;
      if (replacement !== value) hits.push({ node, replacement, terms: found, label: identity ? '身份属性' : '命中词属性' });
    }
  }
  return hits;
}

export function blindSection(p: Element, text: string): string | undefined {
  if (closestElement(p, 'hyperlink') || descendantElements(p, 'hyperlink').length) return;
  const title = text.replace(/\s/g, '').replace(/^(?:第[一二三四五六七八九十\d]+章|[一二三四五六七八九十\d]+[、.．]|附录[A-Z一二三四五六七八九十\d]?[：:]?)/, '').replace(/[:：]$/, '');
  if (/^致谢$/.test(title)) return '致谢';
  if (/^(?:个人|作者|作者个人)简历$/.test(title)) return '个人简历';
  if (/^攻读(?:博士|硕士|博|硕)?学位期间(?:所)?发表(?:的)?(?:(?:学术|科研)?(?:论文|文章|成果)(?:及|与|和|、)?(?:其他)?(?:科研|研究|学术)?(?:成果|论文|目录|清单)?)?$/.test(title)) return '攻读学位期间发表成果';
}

export function blindLink(target: string): string | undefined {
  if (/^mailto:[^\s?]+@[^\s?]+/i.test(target)) return '邮件地址';
  if (/^https?:\/\/(?:www\.)?(?:github\.com|gitee\.com|gitlab\.com|bitbucket\.org)\/(?!topics(?:\/|$)|explore(?:\/|$)|search\b)[\w.-]+(?:[/?#]|$)/i.test(target)) return '个人仓库链接';
}
