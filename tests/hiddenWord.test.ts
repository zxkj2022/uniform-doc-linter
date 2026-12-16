import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { generateDemoSample, generateV151DemoSample } from '../src/core/demoGenerator';
import {
  applyDocxOperations,
  DOCUMENT_PART,
  DOCUMENT_RELS_PART,
  probeComments,
  scanBlindLeaks,
  serializeDocumentXml,
  verifyPackage,
} from '../src/core/docxEngine';
import { childElements, descendantElements, parseXml, R_NS, W_NS } from '../src/core/dom';
import { fixDocument, inspectBytesDeep } from '../src/core/pipeline';
import { blindReviewPack } from '../src/rules/presets';
import { scholarshipRulePack } from '../src/rules/scholarshipRulePack';

const CORE = 'docProps/core.xml';
const TYPES = '[Content_Types].xml';
const AUTHOR = 'AUTHOR_METADATA_RESIDUAL';
const COMMENTS = 'COMMENTS_RESIDUAL';
const REVISIONS = 'TRACK_CHANGES_UNACCEPTED';
const text = (zip: JSZip, part: string) => zip.file(part)!.async('string');
const pack = (zip: JSZip) => zip.generateAsync({ type: 'arraybuffer' });
const inspect = (input: ArrayBuffer | Uint8Array, rules = scholarshipRulePack) =>
  inspectBytesDeep(input, '申请表.docx', rules);

async function sampleZip() {
  return JSZip.loadAsync((await generateDemoSample(1)).bytes);
}

function coreXml(creator: string, editor: string) {
  return `<c:coreProperties xmlns:c="http://schemas.openxmlformats.org/package/2006/metadata/core-properties"
    xmlns:d="http://purl.org/dc/elements/1.1/" xmlns:other="urn:other">
    <d:title>保留标题</d:title><d:creator>${creator}</d:creator><c:lastModifiedBy>${editor}</c:lastModifiedBy>
    <c:revision>7</c:revision><other:creator>保留自定义字段</other:creator></c:coreProperties>`;
}

async function addElement(zip: JSZip, part: string, tag: string, attrs: Record<string, string>) {
  const doc = parseXml(await text(zip, part));
  const element = doc.createElementNS(doc.documentElement.namespaceURI, tag);
  for (const [key, value] of Object.entries(attrs)) element.setAttribute(key, value);
  doc.documentElement.appendChild(element);
  zip.file(part, serializeDocumentXml(doc));
}

const revisions = `<w:ins w:id="1" w:author="甲"><w:r><w:rPr><w:b/></w:rPr><w:t>插入文字</w:t></w:r></w:ins>
  <w:del w:id="2" w:author="乙"><w:r><w:delText>删除文字</w:delText></w:r></w:del>`;

describe('隐藏 Word 信息 · 作者属性', () => {
  it.each([
    ['甲', '   ', 'creator'],
    ['\n', '乙', 'lastModifiedBy'],
    ['甲', '乙', 'creator'],
  ])('无需关键词即可识别非空字段 %s / %s，按预设分级', async (creator, editor, tag) => {
    const zip = await sampleZip();
    zip.file(CORE, coreXml(creator, editor));
    const bytes = await pack(zip);
    for (const rules of [scholarshipRulePack, blindReviewPack]) {
      const { result } = await inspect(bytes, rules);
      const issues = result.diagnostics.filter((item) => item.code === AUTHOR);
      expect(issues).toHaveLength(1);
      expect(issues[0]).toMatchObject({
        severity: rules === blindReviewPack ? 'error' : 'warning',
        originalValue: expect.stringContaining(tag),
        autoFixable: true,
        fix: { type: 'docxOp', op: { kind: 'clearAuthorMetadata' } },
      });
      expect(result.diagnostics.some((item) => item.code === 'BLIND_REVIEW_LEAK')).toBe(false);
    }
  });

  it('空白、同名自定义字段及缺少 core.xml 均不报错，普通示例仍为 60 分', async () => {
    const sample = await generateDemoSample(1);
    expect((await inspectBytesDeep(sample.bytes, sample.fileName, scholarshipRulePack)).result.score).toBe(60);
    const zip = await JSZip.loadAsync(sample.bytes);
    zip.file(CORE, coreXml(' 　', '\n'));
    for (const bytes of [await pack(zip), await pack(zip.remove(CORE))]) {
      const { result } = await inspect(bytes, blindReviewPack);
      expect(result.diagnostics.some((item) => item.code === AUTHOR)).toBe(false);
      const outcome = await applyDocxOperations(bytes, [{ kind: 'clearAuthorMetadata' }]);
      expect(outcome.applied).toEqual([]);
    }
  });

  it('仅清空两个作者字段，保留标题、版本和其他命名空间，不重写正文', async () => {
    const zip = await sampleZip();
    zip.file(CORE, coreXml('原作者', '修改者'));
    const outcome = await applyDocxOperations(await pack(zip), [{ kind: 'clearAuthorMetadata' }]);
    expect(outcome.applied.map((fix) => fix.code)).toEqual([AUTHOR]);
    const next = await JSZip.loadAsync(outcome.buffer);
    expect(await text(next, DOCUMENT_PART)).toBe(await text(zip, DOCUMENT_PART));
    const core = parseXml(await text(next, CORE));
    expect(childElements(core.documentElement).map((el) => el.textContent)).toEqual([
      '保留标题', '', '', '7', '保留自定义字段',
    ]);
    const { result } = await inspect(outcome.buffer, blindReviewPack);
    expect(result.diagnostics.some((item) => item.code === AUTHOR)).toBe(false);
  });

  it('故意泄露样例保留，作者清理和原有全文盲审脱敏分别生效', async () => {
    const sample = await generateV151DemoSample(1);
    const terms = ['林清扬', '王思远'];
    const { result, parsed } = await inspectBytesDeep(sample.bytes, sample.fileName, blindReviewPack, { blindTerms: terms });
    expect(result.diagnostics.some((item) => item.code === AUTHOR)).toBe(true);
    expect(result.diagnostics.some((item) => item.code === 'BLIND_REVIEW_LEAK' && !item.autoFixable)).toBe(true);
    expect((await scanBlindLeaks(parsed.zip, terms)).filter((hit) => hit.where === 'core')).toHaveLength(2);
    const fixed = await fixDocument(parsed, result);
    const remaining = await scanBlindLeaks(fixed.bytes, terms);
    expect(remaining.some((hit) => hit.where === 'core')).toBe(false);
    expect(remaining.some((hit) => hit.where === 'header')).toBe(true);
    const masked = await applyDocxOperations(new Uint8Array(fixed.bytes).buffer, [{ kind: 'blindDesensitize', terms }]);
    expect(await scanBlindLeaks(masked.buffer, terms)).toEqual([]);
  });
});

describe('隐藏 Word 信息 · 修订和批注', () => {
  it.each(['commentRangeStart', 'commentRangeEnd', 'commentReference'])('没有批注部件时单个残留 %s 也可清理', async (tag) => {
    const zip = await sampleZip();
    const doc = parseXml(await text(zip, DOCUMENT_PART));
    const p = descendantElements(doc.documentElement, 'p')[0];
    const marker = doc.createElementNS(W_NS, `w:${tag}`);
    marker.setAttributeNS(W_NS, 'w:id', '8');
    (tag === 'commentReference' ? descendantElements(p, 'r')[0] : p).appendChild(marker);
    zip.file(DOCUMENT_PART, serializeDocumentXml(doc));
    expect(await probeComments(zip)).toEqual({ hasPart: false, markers: 1 });
    const { result } = await inspect(await pack(zip));
    expect(result.diagnostics.find((item) => item.code === COMMENTS)).toMatchObject({
      severity: 'error', autoFixable: true, fix: { type: 'docxOp', op: { kind: 'stripComments' } },
    });
    const fixed = await applyDocxOperations(await pack(zip), [{ kind: 'stripComments' }]);
    expect(await probeComments(await JSZip.loadAsync(fixed.buffer))).toEqual({ hasPart: false, markers: 0 });
  });

  it('只存在扩展部件也可检测，移除专属关系及声明，保留相似文件名、超链接和图片', async () => {
    const zip = await sampleZip();
    const extensions = ['commentsExtended', 'commentsIds', 'commentsExtensible', 'people'];
    for (const kind of extensions) {
      zip.file(`word/${kind}.xml`, `<${kind}/>`);
      await addElement(zip, TYPES, 'Override', {
        PartName: `/word/${kind}.xml`, ContentType: `application/vnd.ms-word.${kind}+xml`,
      });
      await addElement(zip, DOCUMENT_RELS_PART, 'Relationship', {
        Id: `rel-${kind}`, Type: `http://schemas.microsoft.com/office/2011/relationships/${kind}`,
        Target: `./${kind}.xml`,
      });
    }
    zip.file('word/_rels/comments.xml.rels', await text(zip, DOCUMENT_RELS_PART));
    zip.file('word/_rels/commentsExtended.xml.rels', await text(zip, DOCUMENT_RELS_PART));
    zip.file('word/commentsBackup.xml', '<keep/>');
    await addElement(zip, TYPES, 'Override', { PartName: '/word/commentsBackup.xml', ContentType: 'application/xml' });
    await addElement(zip, DOCUMENT_RELS_PART, 'Relationship', {
      Id: 'rId90', Type: `${R_NS}/hyperlink`, TargetMode: 'External', Target: 'https://example.org/comments.xml',
    });
    await addElement(zip, DOCUMENT_RELS_PART, 'Relationship', {
      Id: 'rId91', Type: 'https://example.org/relationships/people', Target: 'commentsBackup.xml',
    });
    const { result } = await inspect(await pack(zip));
    expect(result.diagnostics.some((item) => item.code === COMMENTS)).toBe(true);
    const fixed = await applyDocxOperations(await pack(zip), [{ kind: 'stripComments' }]);
    const next = await JSZip.loadAsync(fixed.buffer);
    const rels = await text(next, DOCUMENT_RELS_PART);
    const types = await text(next, TYPES);
    for (const kind of extensions) {
      expect(next.file(`word/${kind}.xml`)).toBeNull();
      expect(rels).not.toContain(`rel-${kind}`);
      expect(types).not.toContain(`/word/${kind}.xml`);
    }
    expect(next.file('word/_rels/comments.xml.rels')).toBeNull();
    expect(next.file('word/_rels/commentsExtended.xml.rels')).toBeNull();
    expect(rels).toContain('https://example.org/comments.xml');
    expect(rels).toContain('commentsBackup.xml');
    expect(rels).toContain('https://example.org/relationships/people');
    expect(types).toContain('/word/commentsBackup.xml');
    expect(await text(next, 'word/commentsBackup.xml')).toBe('<keep/>');
    const image = 'word/media/image1.png';
    expect(await next.file(image)!.async('uint8array')).toEqual(await zip.file(image)!.async('uint8array'));
    expect(await probeComments(next)).toEqual({ hasPart: false, markers: 0 });
    expect(await verifyPackage(fixed.buffer)).toEqual([]);
  });

  it('主部件已不存在时也清除悬空的 Word 关系及类型声明', async () => {
    const zip = await sampleZip();
    await addElement(zip, DOCUMENT_RELS_PART, 'Relationship', {
      Id: 'rId92', Type: `${R_NS}/comments`, Target: 'lost.xml',
    });
    await addElement(zip, TYPES, 'Override', {
      PartName: '/word/lost.xml', ContentType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml',
    });
    const { result } = await inspect(await pack(zip));
    expect(result.diagnostics.some((item) => item.code === COMMENTS)).toBe(true);
    const fixed = await applyDocxOperations(await pack(zip), [{ kind: 'stripComments' }]);
    expect(fixed.applied.map((fix) => fix.code)).toEqual([COMMENTS]);
    const next = await JSZip.loadAsync(fixed.buffer);
    expect(await text(next, DOCUMENT_RELS_PART)).not.toContain('lost.xml');
    expect(await text(next, TYPES)).not.toContain('lost.xml');
    expect(await text(next, DOCUMENT_PART)).toBe(await text(zip, DOCUMENT_PART));
  });

  it('仅有页眉修订或脚注、尾注里的孤立标记也能写回，未修改的页脚字节不变', async () => {
    const zip = await sampleZip();
    zip.file('word/header1.xml', `<w:hdr xmlns:w="${W_NS}"><w:p>${revisions}</w:p></w:hdr>`);
    zip.file('word/footer1.xml', `<w:ftr xmlns:w="${W_NS}">\n <w:p/>\n</w:ftr>`);
    for (const tag of ['footnote', 'endnote']) {
      zip.file(`word/${tag}s.xml`, `<w:${tag}s xmlns:w="${W_NS}"><w:${tag} w:id="1"><w:p>
        <w:commentRangeEnd w:id="8"/><w:r><w:t>保留注释文字</w:t></w:r></w:p></w:${tag}></w:${tag}s>`);
    }
    const { result } = await inspect(await pack(zip));
    expect(result.diagnostics.find((item) => item.code === REVISIONS)?.originalValue).toBe('插入 1 处 / 删除 1 处');
    expect((await probeComments(zip)).markers).toBe(2);
    const fixed = await applyDocxOperations(await pack(zip), [{ kind: 'acceptRevisions' }, { kind: 'stripComments' }]);
    expect(fixed.applied.map((item) => item.code)).toEqual([REVISIONS, COMMENTS]);
    const next = await JSZip.loadAsync(fixed.buffer);
    const header = await text(next, 'word/header1.xml');
    expect(header).toContain('<w:b/>');
    expect(header).toContain('插入文字');
    expect(header).not.toContain('删除文字');
    expect(await text(next, 'word/footer1.xml')).toBe(await text(zip, 'word/footer1.xml'));
    expect(await text(next, 'word/footnotes.xml')).toContain('保留注释文字');
    expect((await inspect(fixed.buffer)).result.diagnostics.filter((item) => [REVISIONS, COMMENTS].includes(item.code))).toEqual([]);
  });

  it('一般文档一键接受修订、移除批注并清空作者，合并计数，重开后结构和可见内容完整', async () => {
    const sample = await generateV151DemoSample(0);
    const zip = await JSZip.loadAsync(sample.bytes);
    zip.file(CORE, coreXml('甲', '乙'));
    zip.file('word/header1.xml', `<w:hdr xmlns:w="${W_NS}" xmlns:x="urn:other"><w:p>${revisions}
      <x:del>保留其他元素</x:del><x:ins/><x:commentReference/></w:p></w:hdr>`);
    const { parsed, result } = await inspect(await pack(zip));
    const issues = [REVISIONS, COMMENTS, AUTHOR];
    expect(result.diagnostics.filter((item) => issues.includes(item.code))).toHaveLength(3);
    expect(result.diagnostics.find((item) => item.code === REVISIONS)).toMatchObject({
      severity: 'error', originalValue: '插入 2 处 / 删除 2 处', autoFixable: true,
      fix: { type: 'docxOp', op: { kind: 'acceptRevisions' } },
    });
    const fixed = await fixDocument(parsed, result);
    expect(fixed.applied.map((item) => item.code)).toEqual(expect.arrayContaining(issues));
    expect(await verifyPackage(fixed.bytes)).toEqual([]);
    const reopened = await inspect(fixed.bytes);
    expect(reopened.result.diagnostics.filter((item) => issues.includes(item.code))).toEqual([]);
    expect(reopened.parsed.tables).toHaveLength(parsed.tables.length);
    const next = reopened.parsed.zip;
    const body = await text(next, DOCUMENT_PART);
    expect(body).toContain('以上情况属实');
    expect(body).toContain('注：本表一式两份。');
    expect(body).not.toContain('旧的承诺内容');
    expect(body).not.toMatch(/<w:(?:ins|del|commentReference|commentRangeStart|commentRangeEnd)\b/);
    expect(await text(next, 'word/header1.xml')).toContain('<x:del>保留其他元素</x:del><x:ins/><x:commentReference/>');
    expect(await text(next, 'word/styles.xml')).toBe(await text(zip, 'word/styles.xml'));
    expect(next.file('word/comments.xml')).toBeNull();
    expect(await text(next, DOCUMENT_RELS_PART)).not.toContain('comments.xml');
    expect(await text(next, TYPES)).not.toContain('comments.xml');
    const repeat = await applyDocxOperations(new Uint8Array(fixed.bytes).buffer, [
      { kind: 'acceptRevisions' }, { kind: 'stripComments' }, { kind: 'clearAuthorMetadata' },
    ]);
    expect(repeat.applied).toEqual([]);
  });
});

describe('隐藏 Word 信息 · 手机号与 WPS 保存记录', () => {
  const custom = 'docProps/custom.xml';
  const key = 'KSOTemplateDocerSaveRecord';
  const code = 'WPS_SAVE_RECORD_RESIDUAL';
  const mobile = '13900001234';
  const encode = (value: unknown) => Buffer.from(JSON.stringify(value)).toString('base64');
  const property = (value: string, name = key, pid = 2) =>
    `<property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="${pid}" name="${name}"><vt:lpwstr>${value}</vt:lpwstr></property>`;
  const properties = (items: string) =>
    `<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties"
      xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">${items}</Properties>`;

  it.each([
    ['creator', `+86${mobile}`], ['lastModifiedBy', `86${mobile}`], ['creator', mobile],
  ])('%s 的手机号只提升原作者诊断，不泄露原值', async (tag, value) => {
    const zip = await sampleZip();
    zip.file(CORE, tag === 'creator' ? coreXml(value, '') : coreXml('甲', value));
    const { result } = await inspect(await pack(zip));
    const issues = result.diagnostics.filter((d) => d.code === AUTHOR);
    expect(issues).toHaveLength(1);
    expect(issues[0]).toMatchObject({
      severity: 'error', originalValue: expect.stringContaining(tag), message: expect.stringMatching(/高危.*手机号/),
      evidence: { layer: 'core', text: expect.stringContaining('高危') },
      fix: { type: 'docxOp', op: { kind: 'clearAuthorMetadata' } },
    });
    expect(JSON.stringify(result.diagnostics)).not.toContain(mobile);
  });

  it('不把更长数字串中的片段当作手机号', async () => {
    const zip = await sampleZip();
    zip.file(CORE, coreXml(`9${mobile}`, `${mobile}7`));
    const { result } = await inspect(await pack(zip));
    expect(result.diagnostics.find((d) => d.code === AUTHOR)?.severity).toBe('warning');
  });

  it.each([
    [{ hdid: 'device-only', userId: 0 }, 'hdid', 'userId'],
    [{ hdid: ' 0 ', userId: 654321 }, 'userId', 'hdid'],
  ] as const)('盲审也只报告确有值的标识类型：%s', async (record, present, absent) => {
    const zip = await sampleZip();
    const payload = encode(record);
    zip.file(custom, properties(property(payload)));
    const { result } = await inspect(await pack(zip), blindReviewPack);
    const issues = result.diagnostics.filter((d) => d.evidence?.type === 'layer' && d.evidence.layer === 'custom');
    expect(issues).toHaveLength(1);
    expect(issues[0]).toMatchObject({ code, severity: 'warning', originalValue: expect.stringContaining(present) });
    expect(JSON.stringify(issues)).not.toContain(absent);
    expect(JSON.stringify(issues)).not.toContain(payload);
    expect(JSON.stringify(issues)).not.toMatch(/device-only|654321/);
  });

  it('空属性、空白或零标识、损坏的编码和其他属性均不报也不删', async () => {
    const zip = await sampleZip();
    for (const items of [
      '', property(''), property(encode({ hdid: '  ', userId: '0' })), property(encode({ hdid: 0, userId: null })),
      property('%%%'), property(btoa('not JSON')), property(encode({ hdid: 'keep' }), `${key}Copy`),
    ]) {
      zip.file(custom, properties(items));
      const bytes = await pack(zip);
      expect((await inspect(bytes)).result.diagnostics.some((d) => d.code === code)).toBe(false);
      const fixed = await applyDocxOperations(bytes, [{ kind: 'clearWpsSaveRecord' }]);
      expect(fixed.applied).toEqual([]);
      expect(await text(await JSZip.loadAsync(fixed.buffer), custom)).toBe(properties(items));
    }
  });

  it('WPS 与作者独立清理，保留其他属性、关系及正文，一键修复后复检不再命中', async () => {
    const zip = await sampleZip();
    zip.file(CORE, coreXml('甲', `+86 ${mobile}`));
    const payload = encode([{ hdid: '合成设备-A', userId: 'fake-user-A' }]);
    const other = property('保留 &amp; 原样', 'Notes', 3) + property('保留项', `${key}Copy`, 4);
    zip.file(custom, properties(property(payload) + other));
    await addElement(zip, TYPES, 'Override', {
      PartName: `/${custom}`, ContentType: 'application/vnd.openxmlformats-officedocument.custom-properties+xml',
    });
    await addElement(zip, '_rels/.rels', 'Relationship', { Id: 'rId4', Type: `${R_NS}/custom-properties`, Target: custom });
    const bytes = await pack(zip);
    const { result, parsed } = await inspect(bytes);
    const issues = result.diagnostics.filter((d) => d.code === code || d.code === AUTHOR);
    expect(issues.map((d) => d.code).sort()).toEqual([AUTHOR, code]);
    const issue = issues.find((d) => d.code === code)!;
    expect(issue).toMatchObject({
      layer: 'file', severity: 'warning', autoFixable: true, coordinate: custom,
      evidence: { type: 'layer', layer: 'custom', text: expect.stringContaining(key) },
      fix: { type: 'docxOp', op: { kind: 'clearWpsSaveRecord' } },
    });
    expect(issue.originalValue).toContain('hdid');
    expect(issue.originalValue).toContain('userId');
    if (issue.fix?.type !== 'docxOp') throw new Error('缺少 WPS 定点清理操作');
    const scoped = await applyDocxOperations(bytes, [issue.fix.op]);
    expect(scoped.applied.map((f) => f.code)).toEqual([code]);
    expect(await verifyPackage(scoped.buffer)).toEqual([]);
    const next = await JSZip.loadAsync(scoped.buffer);
    for (const part of [CORE, TYPES, '_rels/.rels', DOCUMENT_PART, DOCUMENT_RELS_PART]) {
      expect(await text(next, part)).toBe(await text(zip, part));
    }
    const props = (xml: string) => childElements(parseXml(xml).documentElement).map(String);
    expect(props(await text(next, custom))).toEqual(props(properties(other)));
    expect((await applyDocxOperations(scoped.buffer, [issue.fix.op])).applied).toEqual([]);
    const authorOnly = await applyDocxOperations(bytes, [{ kind: 'clearAuthorMetadata' }]);
    expect(await text(await JSZip.loadAsync(authorOnly.buffer), custom)).toBe(await text(zip, custom));

    const fixed = await fixDocument(parsed, result);
    expect(fixed.applied.map((f) => f.code)).toEqual(expect.arrayContaining([AUTHOR, code]));
    const visible = JSON.stringify([result.diagnostics, scoped.applied, authorOnly.applied, fixed.applied]);
    for (const secret of [mobile, '合成设备-A', 'fake-user-A', payload]) expect(visible).not.toContain(secret);
    const reopened = await inspect(fixed.bytes);
    expect(reopened.result.diagnostics.filter((d) => d.code === code || d.code === AUTHOR)).toEqual([]);
  });
});
