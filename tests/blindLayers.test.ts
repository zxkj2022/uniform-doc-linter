import { execFileSync, spawnSync } from 'node:child_process';
import { mkdtempSync, readFileSync, readdirSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import {
  applyDocxOperations, auditBlindLayers, DOCUMENT_PART, DOCUMENT_RELS_PART, parseDocx,
  scanBlindLeaks, verifyPackage,
} from '../src/core/docxEngine';
import { childElements, descendantElements, parseXml, R_NS, W_NS, XML_NS } from '../src/core/dom';
import { fixDocument, inspectBytesDeep } from '../src/core/pipeline';
import { blindReviewPack } from '../src/rules/presets';
import { scholarshipRulePack } from '../src/rules/scholarshipRulePack';
import { HUMANIZED_CODES, humanizeDiagnostic } from '../src/core/humanize';
import type { Diagnostic, DocxOperation } from '../src/types';

const HEADER = 'word/headerOdd.xml';
const FOOTER = 'word/footer-final.xml';
const APP = 'docProps/app.xml';
const CUSTOM = 'docProps/custom.xml';
const CORE = 'docProps/core.xml';
const COMMENTS = 'word/comments.xml';
const terms = ['陆若宁', '2026110789', '沈远舟'];
const confidential = /陆若宁|沈远舟|2026110789|隐藏单位|owner123|private@example|10782345/;
const xml = (zip: JSZip, part: string) => zip.file(part)!.async('string');
const root = async (zip: JSZip, part: string) => parseXml(await xml(zip, part)).documentElement;
const layer = (d: Omit<Diagnostic, 'id'>) => d.evidence?.type === 'layer' && d.evidence.layer;
const operations = (issues: Omit<Diagnostic, 'id'>[]) => issues.flatMap(d =>
  d.autoFixable && d.fix?.type === 'docxOp' ? [d.fix.op] : []);
const run = (text: string) => `<w:r><w:t>${text}</w:t></w:r>`;
const para = (text: string) => `<w:p>${run(text)}</w:p>`;
const box = (id: number, text: string) => `<w:r><w:pict><v:rect id="box${id}" style="width:160pt;height:24pt" stroked="f">
  <v:textbox><w:txbxContent>${para(text)}</w:txbxContent></v:textbox></v:rect></w:pict></w:r>`;
const cell = (text: string, extra = '') => `<w:tc><w:tcPr><w:tcW w:w="2200" w:type="dxa"/></w:tcPr><w:p>${run(text)}${extra}</w:p></w:tc>`;
const prop = (id: number, key: string, type: string, value: string) =>
  `<property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="${id}" name="${key}"><vt:${type}>${value}</vt:${type}></property>`;

/** 独立的完整 OPC 包。页眉、页脚有实际节引用，三处 VML 文本框均可在 Word 中呈现。 */
async function fixture(extraHeader = '', extraBody = '') {
  const zip = new JSZip();
  const ns = `xmlns:w="${W_NS}" xmlns:r="${R_NS}" xmlns:v="urn:schemas-microsoft-com:vml"`;
  const prefix = 'http://schemas.openxmlformats.org/';
  const packageNs = `${prefix}package/2006`;
  const officeNs = `${prefix}officeDocument/2006`;
  const mime = 'application/vnd.openxmlformats-officedocument.';
  const packageMime = 'application/vnd.openxmlformats-package.';
  const put = (name: string, content: string) => zip.file(name, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n${content}`);
  const rels = (...items: string[]) => `<Relationships xmlns="${packageNs}/relationships">${items.join('')}</Relationships>`;
  const rel = (id: number, type: string, target: string) =>
    `<Relationship Id="rId${id}" Type="${R_NS}/${type}" Target="${target}"${type === 'hyperlink' ? ' TargetMode="External"' : ''}/>`;
  const types = [
    [DOCUMENT_PART, 'wordprocessingml.document.main'], [HEADER, 'wordprocessingml.header'],
    [FOOTER, 'wordprocessingml.footer'], [COMMENTS, 'wordprocessingml.comments'],
    [APP, 'extended-properties'], [CUSTOM, 'custom-properties'],
  ];
  put('[Content_Types].xml', `<Types xmlns="${packageNs}/content-types">
    <Default Extension="rels" ContentType="${packageMime}relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>
    <Override PartName="/${CORE}" ContentType="${packageMime}core-properties+xml"/>
    ${types.map(([name, type]) => `<Override PartName="/${name}" ContentType="${mime}${type}+xml"/>`).join('')}</Types>`);
  put('_rels/.rels', rels(rel(1, 'officeDocument', DOCUMENT_PART),
    `<Relationship Id="rId2" Type="${packageNs}/relationships/metadata/core-properties" Target="${CORE}"/>`,
    rel(3, 'extended-properties', APP), rel(4, 'custom-properties', CUSTOM)));
  put(DOCUMENT_RELS_PART, rels(rel(1, 'header', HEADER.slice(5)), rel(2, 'footer', FOOTER.slice(5)),
    rel(3, 'comments', 'comments.xml'), rel(4, 'hyperlink', 'mailto:private@example.org'),
    rel(5, 'hyperlink', 'https://github.com/owner123/paper'), rel(6, 'hyperlink', 'https://example.edu/paper')));
  put(CORE, `<cp:coreProperties xmlns:cp="${packageNs}/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/">
    <dc:title>KEEP TITLE</dc:title><dc:creator>陆若宁</dc:creator><cp:lastModifiedBy>沈远舟</cp:lastModifiedBy></cp:coreProperties>`);
  put(APP, `<ep:Properties xmlns:ep="${officeNs}/extended-properties"><ep:Manager>沈远舟</ep:Manager><ep:Company>隐藏单位</ep:Company><ep:Application>Writer</ep:Application></ep:Properties>`);
  put(CUSTOM, `<Properties xmlns="${officeNs}/custom-properties" xmlns:vt="${officeNs}/docPropsVTypes">
    ${prop(2, 'Student_Name', 'lpwstr', '陆若宁')}${prop(3, '学号', 'i4', '10782345')}
    ${prop(4, 'Notes', 'lpwstr', 'Keep 陆若宁 &amp; 沈远舟 end')}${prop(5, 'Revision', 'i4', '12')}
    ${prop(6, 'Published', 'bool', 'true')}${prop(7, 'Title', 'lpwstr', 'KEEP TITLE')}
    ${prop(8, 'CreatedAt', 'filetime', '2025-06-01T00:00:00Z')}</Properties>`);
  put(COMMENTS, `<w:comments ${ns}><w:comment w:id="1" w:author="review">${para('批注：沈远舟')}</w:comment></w:comments>`);
  put(HEADER, `<w:hdr ${ns}><w:p>${run('HEAD')}
    <w:r><w:rPr><w:b/></w:rPr><w:t>姓名：陆</w:t></w:r><w:bookmarkStart w:id="2" w:name="Mark"/>
    <w:r><w:rPr><w:i/></w:rPr><w:t>若</w:t></w:r><w:bookmarkEnd w:id="2"/>
    <w:r><w:rPr><w:color w:val="118855"/></w:rPr><w:t>宁 tail</w:t></w:r>${box(1, 'HBOX 姓名：沈远舟')}</w:p>
    ${para('学号：2026110789')}${extraHeader}</w:hdr>`);
  put(FOOTER, `<w:ftr ${ns}><w:p>${run('FOOT · 2026110789 · 陆若宁')}${box(2, 'FBOX 学号：2026110789')}</w:p></w:ftr>`);
  put(DOCUMENT_PART, `<w:document ${ns}><w:body>
    <w:p><w:commentRangeStart w:id="1"/>${run('BODY 陆')}${run('若宁 OK')}<w:commentRangeEnd w:id="1"/><w:r><w:commentReference w:id="1"/></w:r></w:p>
    <w:tbl><w:tblPr><w:tblW w:w="8800" w:type="dxa"/></w:tblPr><w:tblGrid>${'<w:gridCol w:w="2200"/>'.repeat(4)}</w:tblGrid>
    <w:tr>${cell('姓 名')}${cell('陆若宁')}${cell('学号：')}${cell('2026110789')}</w:tr>
    <w:tr>${cell('TABLE', box(3, 'DBOX 姓名：沈远舟'))}${cell('A')}${cell('B')}${cell('C')}</w:tr></w:tbl>
    ${para('致 谢')}${para('个人简历')}${para('攻读硕士学位期间发表的学术论文')}
    ${para('正文中提到个人简历、致谢，均不应当作标题。')}${extraBody}
    <w:p><w:hyperlink r:id="rId4">${run('Email')}</w:hyperlink><w:hyperlink r:id="rId5">${run('Code')}</w:hyperlink><w:hyperlink r:id="rId6">${run('Public')}</w:hyperlink></w:p>
    <w:sectPr><w:headerReference w:type="default" r:id="rId1"/><w:footerReference w:type="default" r:id="rId2"/>
    <w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="2160" w:right="1440" w:bottom="2160" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>
    </w:body></w:document>`);
  return zip.generateAsync({ type: 'arraybuffer' });
}

async function unchangedParts(before: JSZip, after: JSZip, changed: string[]) {
  expect(Object.keys(after.files).sort()).toEqual(Object.keys(before.files).sort());
  for (const part of Object.keys(before.files)) {
    if (before.files[part].dir || changed.includes(part)) continue;
    expect(await after.file(part)!.async('uint8array'), part).toEqual(await before.file(part)!.async('uint8array'));
  }
}

describe('盲审分层审计与授权', () => {
  it.each(['13800138000', '8613800138000'])('普通奖助金诊断 lastModifiedBy 裸手机号但不暴露值：%s', async (phone) => {
    const zip = await JSZip.loadAsync(await fixture());
    const core = await xml(zip, CORE);
    zip.file(CORE, core.replace('<cp:lastModifiedBy>沈远舟</cp:lastModifiedBy>',
      `<cp:lastModifiedBy>${phone}</cp:lastModifiedBy>`));
    const { result } = await inspectBytesDeep(await zip.generateAsync({ type: 'arraybuffer' }), '奖助金.docx', scholarshipRulePack);
    const issue = result.diagnostics.find(d => d.code === 'AUTHOR_METADATA_RESIDUAL')!;
    expect(issue.originalValue).toContain(`${phone.length} 位`);
    expect(issue.originalValue).toContain('疑似手机号');
    expect(issue.message).toContain('人工确认');
    expect(JSON.stringify(issue)).not.toContain(phone);
  });

  it('普通奖助金独立浅扫 custom.xml 账户追踪键，只提示层和计数，不披露值或自动删除', async () => {
    const zip = await JSZip.loadAsync(await fixture());
    const custom = await xml(zip, CUSTOM);
    const marker = 'private-wps-device-identity-830173';
    zip.file(CUSTOM, custom.replace('</Properties>',
      `${prop(9, 'userId', 'lpwstr', marker)}${prop(10, 'hdid', 'lpwstr', 'another-private-device-id')}</Properties>`));
    const { parsed, result } = await inspectBytesDeep(await zip.generateAsync({ type: 'arraybuffer' }), '奖助金.docx', scholarshipRulePack);
    const issues = result.diagnostics.filter(d => d.code === 'CUSTOM_METADATA_TRACKING');
    expect(issues).toHaveLength(1);
    expect(issues[0]).toMatchObject({
      severity: 'warning', originalValue: '2 个非空身份追踪属性', autoFixable: false, evidence: { type: 'layer', layer: 'custom', count: 2 },
    });
    expect(issues[0].fix).toBeUndefined();
    expect(JSON.stringify(issues)).not.toMatch(/private-wps-device-identity-830173|another-private-device-id/);
    expect(await xml(parsed.zip, CUSTOM)).toContain(marker);
    expect(result.diagnostics.some(d => d.code === 'BLIND_LAYER_LEAK' || d.code === 'BLIND_REVIEW_LEAK')).toBe(false);
    const human = humanizeDiagnostic(issues[0] as Diagnostic, scholarshipRulePack);
    expect(HUMANIZED_CODES).toContain('CUSTOM_METADATA_TRACKING');
    expect(`${human.headline} ${human.explanation} ${human.howToFix}`).not.toMatch(/private-wps-device-identity-830173|another-private-device-id/);
    expect(parsed.zip.file(CUSTOM)).toBeTruthy();
  });

  it('扫描全包，文本框只计入所属层，手工确认区块和链接，core 由独立规则报告', async () => {
    const input = await fixture();
    expect(await verifyPackage(input)).toEqual([]);
    const { parsed, result } = await inspectBytesDeep(input, '论文.docx', blindReviewPack, { blindTerms: terms });
    expect(parsed.tables[0].rows[1][0].text).toBe('TABLE');
    const issues = await auditBlindLayers(parsed, terms);
    expect(result.diagnostics.filter(d => layer(d) === 'core').map(d => d.code)).toEqual(['AUTHOR_METADATA_RESIDUAL']);
    expect(issues.filter(d => d.code === 'BLIND_REVIEW_LEAK').map(layer)).toEqual(['body', 'table', 'table', 'comment']);
    expect(issues.filter(d => d.code === 'BLIND_SECTION_REVIEW').map(layer)).toEqual(['body', 'body', 'body']);
    expect(issues.filter(d => d.code === 'BLIND_LINK_REVIEW').map(layer)).toEqual(['link', 'link']);
    expect(issues.filter(d => !d.autoFixable).every(d => !d.fix)).toBe(true);
    expect(issues.filter(d => d.autoFixable).map(layer).sort()).toEqual(['app', 'custom', 'footer', 'header', 'textbox', 'textbox', 'textbox']);
    expect(JSON.stringify(issues.map(({ fix, ...visible }) => visible))).not.toMatch(confidential);
    const hits = await scanBlindLeaks(parsed.zip, terms);
    expect(hits.filter(h => h.where === 'textbox').map(h => h.part).sort()).toEqual([DOCUMENT_PART, FOOTER, HEADER]);
    expect(hits.filter(h => h.where === 'core')).toHaveLength(2);
    expect(hits.filter(h => h.where === 'table')).toHaveLength(2);
    expect(hits.filter(h => h.where === 'header')).toHaveLength(2);
    expect(hits.filter(h => h.where === 'body')).toHaveLength(1);
    expect(hits.map(h => h.snippet).join()).not.toMatch(confidential);
  });

  it('默认修复按部件和层逐项记录，正文和表格保持原值，显式授权后再清全文', async () => {
    const input = await fixture();
    const { parsed, result } = await inspectBytesDeep(input, '论文.docx', blindReviewPack, { blindTerms: terms });
    const fixed = await fixDocument(parsed, result);
    const applied = fixed.applied.filter(a => a.code === 'BLIND_LAYER_LEAK');
    expect(applied).toHaveLength(7);
    expect(JSON.stringify(applied)).not.toMatch(confidential);
    expect(await verifyPackage(fixed.bytes)).toEqual([]);
    const next = await parseDocx(fixed.bytes, '论文.docx');
    expect(next.paragraphs.join('')).toContain('BODY 陆若宁 OK');
    expect(next.tables[0].rows[0].map(c => c.text)).toEqual(['姓 名', '陆若宁', '学号：', '2026110789']);
    expect((await scanBlindLeaks(next.zip, terms)).map(h => h.where)).toEqual(['body', 'table', 'table']);
    expect((await auditBlindLayers(next, terms)).filter(d => d.autoFixable)).toEqual([]);
    const mask: DocxOperation = { kind: 'blindDesensitize', terms };
    const authorized = await applyDocxOperations(next, [mask]);
    expect(authorized.applied.map(a => a.code)).toEqual(['BLIND_REVIEW_LEAK']);
    expect(await scanBlindLeaks(authorized.buffer, terms)).toEqual([]);
    const after = await parseDocx(authorized.buffer, '论文.docx');
    expect((await auditBlindLayers(after, terms)).map(d => d.code)).toEqual([
      'BLIND_SECTION_REVIEW', 'BLIND_SECTION_REVIEW', 'BLIND_SECTION_REVIEW', 'BLIND_LINK_REVIEW', 'BLIND_LINK_REVIEW',
    ]);
    expect(await xml(after.zip, DOCUMENT_RELS_PART)).toContain('mailto:private@example.org');
    expect((await applyDocxOperations(authorized.buffer, [mask])).applied).toEqual([]);
  });

  it('只清所选页眉，跨 run 后缀、书签、字符格式、前导空白和同部件文本框保持原位', async () => {
    const input = await fixture();
    const before = await JSZip.loadAsync(input);
    const op: DocxOperation = { kind: 'cleanBlindLayer', part: HEADER, layer: 'header', terms: ['陆若', '陆若宁'] };
    const { buffer, applied } = await applyDocxOperations(input, [op, op, { ...op, layer: 'footer' }, { ...op, part: DOCUMENT_PART }]);
    expect(applied).toHaveLength(1);
    const after = await JSZip.loadAsync(buffer);
    await unchangedParts(before, after, [HEADER]);
    const header = await root(after, HEADER);
    const nodes = descendantElements(header, 't');
    expect(nodes.map(n => n.textContent)).toEqual(['HEAD', '姓名：***', '', ' tail', 'HBOX 姓名：沈远舟', '学号：2026110789']);
    expect(nodes[3].getAttributeNS(XML_NS, 'space')).toBe('preserve');
    const original = await root(before, HEADER);
    for (const tag of ['rPr', 'bookmarkStart', 'bookmarkEnd', 'txbxContent']) {
      expect(descendantElements(header, tag).map(String)).toEqual(descendantElements(original, tag).map(String));
    }
  });

  it('无词时利用明确标签和表格值，只遮挡独立命中，跳过占位、无关编号、同名前缀及跨制表符拼接', async () => {
    const keep = '张三 · 20261211 · 20261107890 · 陆若宁静 · 姓名：请填写 · 学号：00000000';
    const input = await fixture(`${para(keep)}<w:p>${run('陆')}<w:r><w:tab/></w:r>${run('若宁')}</w:p>`);
    const parsed = await parseDocx(input, '论文.docx');
    const issues = await auditBlindLayers(parsed, []);
    expect(issues.filter(d => d.code === 'BLIND_REVIEW_LEAK')).toEqual([]);
    expect(JSON.stringify(issues)).not.toMatch(confidential);
    const ops = operations(issues);
    expect(ops).toHaveLength(7);
    const { buffer, applied } = await applyDocxOperations(input, ops);
    expect(applied).toHaveLength(ops.length);
    expect(JSON.stringify(applied)).not.toMatch(confidential);
    const next = await parseDocx(buffer, '论文.docx');
    expect((await root(next.zip, HEADER)).textContent).toContain(keep);
    expect((await root(next.zip, FOOTER)).textContent).toContain('FOOT · *** · ***');
    expect(descendantElements(next.document, 'txbxContent')[0].textContent).toBe('DBOX 姓名：***');
    expect(await scanBlindLeaks(buffer, [])).toEqual([]);
    expect((await applyDocxOperations(buffer, ops)).applied).toEqual([]);
  });

  it('页眉和文本框中的标签与姓名可分居两个单元格，识别结果只作用于本层', async () => {
    const table = (name: string) => `<w:tbl><w:tblPr><w:tblW w:w="4400" w:type="dxa"/></w:tblPr>
      <w:tblGrid><w:gridCol w:w="2200"/><w:gridCol w:w="2200"/></w:tblGrid><w:tr>${cell('姓名')}${cell(name)}</w:tr></w:tbl>`;
    const input = await fixture(table('陈晓清') + para('徐安平'),
      `<w:p>${box(4, '陈晓清').replace('</w:txbxContent>', `${table('徐安平')}${para('OK')}</w:txbxContent>`)}</w:p>`);
    const parsed = await parseDocx(input, '论文.docx');
    const ops = operations(await auditBlindLayers(parsed, []));
    const { buffer } = await applyDocxOperations(input, ops);
    const zip = await JSZip.loadAsync(buffer);
    const header = await root(zip, HEADER);
    expect(descendantElements(header, 'tbl')[0].textContent).not.toContain('陈晓清');
    expect(header.textContent).toContain('徐安平');
    const textbox = descendantElements(await root(zip, DOCUMENT_PART), 'txbxContent')[1];
    expect(textbox.textContent).toContain('陈晓清');
    expect(textbox.textContent).not.toContain('徐安平');
    expect(await scanBlindLeaks(buffer, [])).toEqual([]);
  });

  it('正文明确标记的值可核对页眉，连续的姓名与学号标签只替换各自值', async () => {
    const input = await fixture(para('20260507 · Z20250316') + para('姓名：王宁学号：B20240125'), para('（学号 Z20250316）'));
    const parsed = await parseDocx(input, '论文.docx');
    const ops = operations((await auditBlindLayers(parsed, [])).filter(d => layer(d) === 'header'));
    const { buffer } = await applyDocxOperations(input, ops);
    const zip = await JSZip.loadAsync(buffer);
    const text = (await root(zip, HEADER)).textContent;
    expect(text).toContain('20260507 · ***');
    expect(text).toContain('姓名：***学号：***');
    expect(await xml(zip, DOCUMENT_PART)).toContain('（学号 Z20250316）');
  });

  it('属性清理保留命名空间、键和类型，普通属性只替换命中子串，独立执行不改正文或 core', async () => {
    const input = await fixture();
    const parsed = await parseDocx(input, '论文.docx');
    const ops = operations((await auditBlindLayers(parsed, terms)).filter(d => ['app', 'custom'].includes(String(layer(d)))));
    const { buffer, applied } = await applyDocxOperations(input, ops);
    expect(applied.map(a => a.coordinate)).toEqual([APP, CUSTOM]);
    const zip = await JSZip.loadAsync(buffer);
    await unchangedParts(parsed.zip, zip, [APP, CUSTOM]);
    expect(childElements(await root(zip, APP)).map(n => n.textContent)).toEqual(['', '', 'Writer']);
    const props = childElements(await root(zip, CUSTOM));
    const keys = (nodes: Element[]) => nodes.map(n => [n.getAttribute('name'), n.getAttribute('pid'), n.getAttribute('fmtid'), childElements(n)[0].nodeName]);
    expect(keys(props)).toEqual(keys(childElements(await root(parsed.zip, CUSTOM))));
    expect(props.map(n => n.textContent)).toEqual(['', '0', 'Keep *** & *** end', '12', 'true', 'KEEP TITLE', '2025-06-01T00:00:00Z']);
    expect((await applyDocxOperations(buffer, ops)).applied).toEqual([]);
  });

  it('全文授权一次清理全部附属层和批注文本，版式与关系保持，重复执行零改动', async () => {
    const input = await fixture();
    const ops: DocxOperation[] = [{ kind: 'blindDesensitize', terms }];
    const { buffer, applied } = await applyDocxOperations(input, ops);
    expect(applied).toHaveLength(1);
    expect(JSON.stringify(applied)).not.toMatch(confidential);
    expect(await verifyPackage(buffer)).toEqual([]);
    expect(await scanBlindLeaks(buffer, terms)).toEqual([]);
    const zip = await JSZip.loadAsync(buffer);
    const before = await JSZip.loadAsync(input);
    await unchangedParts(before, zip, [DOCUMENT_PART, HEADER, FOOTER, COMMENTS, APP, CUSTOM, CORE]);
    for (const name of [DOCUMENT_PART, HEADER, FOOTER, COMMENTS, APP, CUSTOM, CORE]) {
      expect((await root(zip, name)).textContent).not.toMatch(confidential);
    }
    for (const tag of ['sectPr', 'tblPr', 'tblGrid', 'tcPr', 'hyperlink']) {
      expect(descendantElements(await root(zip, DOCUMENT_PART), tag).map(String)).toEqual(descendantElements(await root(before, DOCUMENT_PART), tag).map(String));
    }
    const again = await applyDocxOperations(buffer, ops);
    expect(again.applied).toEqual([]);
    await unchangedParts(zip, await JSZip.loadAsync(again.buffer), []);
  });

  it('三份官方盲审原表的出厂 Company 不新增诊断，独立 core 仍报告', async () => {
    const dir = 'public/template-library/08_盲审脱敏与送审';
    const names = readdirSync(dir).filter(n => n.endsWith('.docx'));
    expect(names).toHaveLength(3);
    for (const name of names) {
      const input = readFileSync(join(dir, name));
      const { result, parsed } = await inspectBytesDeep(input, '匿名.docx', blindReviewPack);
      expect(await auditBlindLayers(parsed, []), name).toEqual([]);
      expect(await scanBlindLeaks(parsed.zip, []), name).toEqual([]);
      expect(result.diagnostics.filter(d => d.code === 'AUTHOR_METADATA_RESIDUAL').map(layer)).toEqual(['core']);
    }
  });
});

const hasOffice = ['soffice', 'pdfinfo', 'pdftotext'].every(bin => spawnSync(bin, [bin === 'soffice' ? '--version' : '-v']).status === 0);
it.runIf(hasOffice)('LibreOffice 无修复提示打开原件、分层版、全文版，保持页数和正文、页眉、页脚、文本框内容位置', async () => {
  const input = await fixture();
  const ops = operations(await auditBlindLayers(await parseDocx(input, '论文.docx'), terms));
  const scoped = await applyDocxOperations(input, ops);
  const full = await applyDocxOperations(input, [{ kind: 'blindDesensitize', terms }]);
  const dir = mkdtempSync(join(tmpdir(), 'blind-layers-'));
  try {
    const files = [input, scoped.buffer, full.buffer].map((bytes, i) => {
      const path = join(dir, `${i}.docx`);
      writeFileSync(path, new Uint8Array(bytes));
      return path;
    });
    const result = spawnSync('soffice', [`-env:UserInstallation=${pathToFileURL(join(dir, 'profile')).href}`,
      '--headless', '--convert-to', 'pdf', '--outdir', dir, ...files], { encoding: 'utf8', timeout: 45000 });
    expect(result.status).toBe(0);
    expect(result.stdout + result.stderr).not.toMatch(/error|repair|corrupt|修复|损坏/i);
    for (const i of [0, 1, 2]) {
      const path = join(dir, `${i}.pdf`);
      expect(execFileSync('pdfinfo', [path], { encoding: 'utf8' })).toMatch(/^Pages:\s+1$/m);
      const text = execFileSync('pdftotext', ['-layout', path, '-'], { encoding: 'utf8' });
      for (const keep of ['HEAD', 'tail', 'HBOX', 'FOOT', 'FBOX', 'BODY', 'TABLE', 'DBOX']) expect(text).toContain(keep);
      expect(text.includes('2026110789')).toBe(i !== 2);
    }
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
}, 60000);
