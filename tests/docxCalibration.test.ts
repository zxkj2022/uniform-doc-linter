import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { buildRejectMessage, expandZip, inspectBatch } from '../src/core/batch';
import { extractTemplateBaseline, inspectBinaryFormat, parseDocx, probeCellImages } from '../src/core/docxEngine';
import { extractNoticeText } from '../src/core/noticeImport';
import { inspectBytesDeep } from '../src/core/pipeline';
import { checkIdCard, validateDocument } from '../src/core/ruleEngine';
import { GENERAL_FALLBACK_RULE_PACK as pack } from '../src/rules/generalFallbackRulePack';

const ole = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1];
const encrypted = Uint8Array.from([...ole, ...new Uint8Array(4096), ...Buffer.from('EncryptedPackage', 'utf16le')]);
const w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const r = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const paragraph = (text: string, font = '宋体') => `<w:p><w:r><w:rPr><w:rFonts w:eastAsia="${font}"/></w:rPr><w:t>${text}</w:t></w:r></w:p>`;
const cell = (text: string, props = '', font?: string) => `<w:tc><w:tcPr>${props}</w:tcPr>${paragraph(text, font)}</w:tc>`;
const row = (a: string, b: string) => `<w:tr>${cell(a)}${cell(b)}</w:tr>`;
const table = (rows: string, cols = 2) => `<w:tbl><w:tblGrid>${'<w:gridCol w:w="2300"/>'.repeat(cols)}</w:tblGrid>${rows}</w:tbl>`;

async function bytes(body: string, imageSize?: number) {
  const zip = new JSZip();
  zip.file('word/document.xml', `<w:document xmlns:w="${w}" xmlns:r="${r}" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><w:body>${body}</w:body></w:document>`);
  if (imageSize) {
    zip.file('word/media/pic.png', new Uint8Array(imageSize));
    zip.file('word/_rels/document.xml.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${r}/image" Target="media/pic.png"/></Relationships>`);
  }
  return zip.generateAsync({ type: 'uint8array' });
}

const parse = async (body: string, imageSize?: number) => parseDocx(await bytes(body, imageSize), '申请表.docx');

describe('文件头拦截', () => {
  it.each([
    ['旧表.doc', Uint8Array.from(ole), 'LEGACY_DOC_FORMAT'],
    ['改名.DOCX', Uint8Array.from(ole), 'FAKE_DOCX_FORMAT'],
    ['加密.docx', encrypted, 'ENCRYPTED_DOCX'],
    ['加密.doc', Uint8Array.from([...ole, ...Buffer.from('EncryptedPackage')]), 'ENCRYPTED_DOCX'],
    ['非包.docx', Uint8Array.from([1, 2, 3]), 'INVALID_OOXML_ARCHIVE'],
    ['伪装.docx', Buffer.from('%PDF-1.5'), 'INVALID_OOXML_ARCHIVE'],
    ['截断.docx', Uint8Array.from([80, 75, 3, 4]), 'INVALID_OOXML_ARCHIVE'],
  ] as const)('%s 在学生、Blob 和通知入口一致拒绝', async (name, data, code) => {
    const file = new File([data], name);
    for (const promise of [parseDocx(data, name), parseDocx(file, name), extractNoticeText(file)]) {
      await expect(promise).rejects.toMatchObject({ inspection: { code } });
    }
  });

  it('班委收到截断的外层 ZIP 时给出中文重新打包指引', async () => {
    await expect(expandZip(Uint8Array.from([80, 75, 3, 4]))).rejects.toThrow('请重新打包为 ZIP');
  });

  it.each([
    ['word/document.xml', '<html><body>改名</body></html>'],
    ['word/document.xml', '<document><body/></document>'],
    ['word/document.xml', `<w:document xmlns:w="${w}"><w:p><w:body/></w:p></w:document>`],
    ['word/_rels/document.xml.rels', '<Relationships>'],
    ['word/styles.xml', '<styles>'],
    ['docProps/core.xml', '<coreProperties>'],
    ['word/header1.xml', '<hdr>'],
  ])('损坏的 %s 在深检和批审都归入格式损坏', async (part, xml) => {
    const zip = await JSZip.loadAsync(await bytes(paragraph('文件正文')));
    zip.file(part, xml);
    const data = await zip.generateAsync({ type: 'uint8array' });
    const name = '损坏.docx';
    await expect(inspectBytesDeep(data, name, pack)).rejects.toMatchObject({ inspection: { code: 'INVALID_OOXML_ARCHIVE' } });
    const items = await inspectBatch([{ name, bytes: data }], pack);
    expect(buildRejectMessage(items)).toContain('假 .docx / 格式损坏');
  });

  it('ZIP 内保留伪包、旧版及加密件，退回消息列出每一种原因', async () => {
    const zip = new JSZip();
    zip.file('班级/张三.docx', Uint8Array.from(ole));
    zip.file('班级/李四.docx', 'not a package');
    zip.file('班级/赵六.doc', Uint8Array.from(ole));
    zip.file('班级/王五.docx', encrypted);
    const files = await expandZip(await zip.generateAsync({ type: 'uint8array' }));
    const items = await inspectBatch(files, pack);
    expect(items).toHaveLength(4);
    expect(items.filter((item) => item.formatIssue?.title === '假 .docx / 格式损坏')).toHaveLength(2);
    const reject = buildRejectMessage(items);
    expect(reject.match(/假 \.docx \/ 格式损坏/g)).toHaveLength(2);
    expect(reject).toContain('取消密码保护');
    expect(reject).toContain('旧版 .doc');
    expect(inspectBinaryFormat(Uint8Array.from(ole.slice(0, 7)), '截断.doc').magic).not.toBe('ole2');
  });
});

describe('通用表身份证核验', () => {
  const id = '11010519491231002x';
  const form = (value: string, gender: string, birth: string) => table(row('身份证号', value) + row('性别', gender) + row('出生年月', birth));
  it('小写 x 通过，年月、性别相互独立且给出具体内容', async () => {
    expect(checkIdCard(id, pack)).toMatchObject({ valid: true, gender: '女', birth: '1949.12' });
    const result = validateDocument(await parse(form(id, '男', '1950年3月')), pack);
    expect(result.diagnostics).toEqual(expect.arrayContaining([
      expect.objectContaining({ code: 'CROSS_GENDER_MISMATCH', severity: 'error', message: expect.stringMatching(/第 17 位.*2.*女.*男/) }),
      expect.objectContaining({ code: 'CROSS_BIRTH_MISMATCH', severity: 'error', message: expect.stringMatching(/1949.12.*1950年3月/) }),
    ]));
  });
  it('校验码错误时不基于无效号码推断其他字段', async () => {
    const result = validateDocument(await parse(form(`${id.slice(0, -1)}1`, '男', '1950.03')), pack);
    expect(result.diagnostics.find((d) => d.code === 'ID_CHECKSUM')).toMatchObject({ severity: 'error', message: expect.stringContaining('应为 X') });
    expect(result.diagnostics.some((d) => d.code.startsWith('CROSS_'))).toBe(false);
  });
  it('通用表的勾选说明不当作性别值', async () => {
    const result = validateDocument(await parse(form(id, '□男 ☑女', '1949.12')), pack);
    expect(result.diagnostics.some((d) => d.code === 'CROSS_GENDER_MISMATCH')).toBe(false);
  });
});

describe('嵌入照片', () => {
  const drawing = (cx: number, cy: number) => `<w:p><w:r><w:drawing><wp:inline><wp:extent cx="${cx}" cy="${cy}"/><a:blip r:embed="rId1"/></wp:inline></w:drawing></w:r></w:p>`;
  it('不扫描孤立媒体，空表 100 分', async () => {
    const doc = await parse(table(row('项目', '说明')), 2 ** 21);
    expect(doc.images).toEqual([]);
    expect(validateDocument(doc, pack).score).toBe(100);
  });
  it('同图不同尺寸按引用定位，体积只计一次', async () => {
    const doc = await parse(drawing(900000, 1260000) + table(`<w:tr>${cell('图')}<w:tc>${drawing(3600000, 720000)}</w:tc></w:tr>`), 2 ** 21);
    expect(probeCellImages(doc)).toMatchObject([{ tableIndex: 1, row: 1, col: 2, cx: 3600000, cy: 720000 }]);
    const diagnostics = validateDocument(doc, pack).diagnostics.filter((d) => d.code.startsWith('PHOTO_'));
    expect(diagnostics.map((d) => d.code).sort()).toEqual(['PHOTO_ASPECT_DISTORTED', 'PHOTO_SIZE_ABNORMAL', 'PHOTO_TOO_LARGE']);
    expect(diagnostics.find((d) => d.code === 'PHOTO_SIZE_ABNORMAL')?.location?.col).toBe(2);
  });
  it('一寸 5:7 图和无尺寸元数据均不误报', async () => {
    const doc = await parse(drawing(900000, 1260000) + drawing(0, 0), 1024 * 1024);
    expect(validateDocument(doc, pack).diagnostics.some((d) => d.code.startsWith('PHOTO_'))).toBe(false);
  });
});

describe('空表校准', () => {
  const form = (value = '', header = '所在院系', font = '本校专用字体') => table(
    `<w:tr><w:trPr><w:trHeight w:val="100" w:hRule="exact"/></w:trPr>${cell(header, '', font)}${cell(value)}</w:tr>` +
    `<w:tr>${cell('说明', '<w:gridSpan w:val="2"/>')}</w:tr>`,
  );
  it('保留校方字体、原始固定行高、合并结构和非空表头，清除后恢复默认规则', async () => {
    const doc = await parse(form());
    const baseline = extractTemplateBaseline(doc);
    expect(baseline.fonts).toContain('本校专用字体');
    expect(baseline.tables[0]).toMatchObject({ rowCount: 2, columnCount: 2, headers: [{ row: 1, col: 1, text: '所在院系' }], exactRows: [{ row: 1, twips: 100 }] });
    expect(validateDocument(await parse(form('中文系')), pack, baseline).score).toBe(100);
    expect(validateDocument(doc, pack).diagnostics.map((d) => d.code)).toEqual(expect.arrayContaining(['FONT_NOT_ALLOWED', 'ROW_HEIGHT_CLIP_RISK']));
  });
  it('填写后新增的字体和裁切风险仍被发现', async () => {
    const baseline = extractTemplateBaseline(await parse(form()));
    const doc = await parse(form('内容'.repeat(80), '所在院系', '别的字体'));
    expect(validateDocument(doc, pack, baseline).diagnostics.map((d) => d.code)).toEqual(expect.arrayContaining(['FONT_NOT_ALLOWED', 'ROW_HEIGHT_CLIP_RISK']));
  });
  it.each([
    [form('张三', '学生姓名'), 'TEMPLATE_HEADER_CHANGED'],
    [table(row('所在院系', '') + row('说明', '')), 'TEMPLATE_MERGES'],
    [table(row('所在院系', '')), 'TEMPLATE_DIMENSIONS'],
    [table(row('所在院系', '') + row('', ''), 3), 'TEMPLATE_DIMENSIONS'],
    [form() + form(), 'TEMPLATE_TABLE_COUNT'],
  ])('深检与批审同时报告 %s', async (body, code) => {
    const baseline = extractTemplateBaseline(await parse(form()));
    const input = await bytes(body);
    const single = await inspectBytesDeep(input, '填写.docx', pack, { baseline });
    const [item] = await inspectBatch([{ name: '填写.docx', bytes: input }], pack, baseline);
    for (const result of [single.result, item.result]) {
      expect(result?.diagnostics.find((d) => d.code === code)?.severity).toBe('error');
    }
  });
});
