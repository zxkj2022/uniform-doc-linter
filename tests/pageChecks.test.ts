import { execFileSync, spawnSync } from 'node:child_process';
import { mkdtempSync, readdirSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { applyDocxOperations, extractTemplateBaseline, parseDocx, verifyPackage } from '../src/core/docxEngine';
import { childElements, firstElement, localNameOf, parseXml, serializeXml, W_NS, wAttr } from '../src/core/dom';
import { pageChecks, pageStatus, protectRow } from '../src/core/pageChecks';

const section = (w = 11906, h = 16838, left = 1440, right = 1440, orient = '') =>
  `<w:sectPr><w:pgSz w:w="${w}" w:h="${h}" ${orient}/><w:pgMar w:top="1440" w:bottom="1440" w:left="${left}" w:right="${right}" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>`;
const cell = (value: string) => `<w:tc><w:p><w:r><w:t>${value}</w:t></w:r></w:p></w:tc>`;
const row = (a: string, b: string, props = '') => `<w:tr>${props}${cell(a)}${cell(b)}</w:tr>`;
const nameRow = row('姓名', '王小雨');
const table = (rows = nameRow, width = 9000, props = '') => `<w:tbl><w:tblPr>${props}</w:tblPr>`
  + `<w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="${width - 2000}"/></w:tblGrid>${rows}</w:tbl>`;
const records = (count: number, text = '实验记录', headProps = '') => row('序号', '活动内容', headProps)
  + Array.from({ length: count }, (_, i) => row(String(i + 1), i === 1 ? text : `完成实践任务${i + 1}`)).join('');
const paragraph = '我在社区开展服务，记录并整理居民的反馈。'.repeat(5);

async function docx(body: string) {
  const zip = new JSZip();
  zip.file('[Content_Types].xml', `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
    <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
    <Default Extension="xml" ContentType="application/xml"/>
    <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  </Types>`);
  zip.file('_rels/.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
    <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
  </Relationships>`);
  zip.file('word/document.xml', `<w:document xmlns:w="${W_NS}"><w:body>${body}</w:body></w:document>`);
  return zip.generateAsync({ type: 'arraybuffer' });
}
const parse = async (body: string) => parseDocx(await docx(body), '申请表.docx');
const codes = async (body: string) => pageChecks(await parse(body)).map(d => d.code);

describe('分节纸型和版心', () => {
  it.each([[11906, 16838], [16838, 11906], [11735, 16668], [12076, 17008]])('横竖 A4 含 ±3 mm 边界 %i × %i', async (w, h) => {
    const parsed = await parse(table(nameRow, 8500) + section(w, h));
    expect(pageStatus(parsed.tables[0])).toEqual({ label: 'A4 · 版心正常', abnormal: false });
    expect(pageChecks(parsed)).toEqual([]);
  });
  it.each([[11734, 16838], [11906, 17009], [16667, 11906], [16838, 12077]])('任一边超限 1 twip 就提示 %i × %i', async (w, h) => {
    const parsed = await parse(table(nameRow, 8500) + section(w, h));
    expect(pageStatus(parsed.tables[0])).toMatchObject({ abnormal: true, label: expect.stringMatching(/非 A4.*mm/) });
    expect(pageChecks(parsed)).toMatchObject([{ code: 'PAGE_NOT_A4', autoFixable: false, evidence: { type: 'formula' } }]);
  });
  it('小数 twips 精确计入版心边界', async () => {
    const body = table(nameRow, 9026.25) + `<w:sectPr><w:pgSz w:w="11906.5" w:h="16838.5"/><w:pgMar w:top="1440.5" w:bottom="1440.5" w:left="1440.125" w:right="1440.125"/></w:sectPr>`;
    const parsed = await parse(body);
    expect(parsed.page.widthTwips).toBe(11906.5);
    expect(parsed.page.marginLeft).toBe(1440.125);
    expect(parsed.page.usableWidthTwips).toBe(9026.25);
    expect(parsed.tables[0].colWidths.reduce((sum, width) => sum + width, 0)).toBe(9026.25);
    expect(pageChecks(parsed)).toEqual([]);
  });
  it('非法前缀数值不被部分解析为 page geometry', async () => {
    const body = table(nameRow, 9026) + `<w:sectPr><w:pgSz w:w="11906oops" w:h="16838"/><w:pgMar w:top="1440" w:bottom="1440" w:left="1440" w:right="1440"/></w:sectPr>`;
    const parsed = await parse(body);
    expect(parsed.page.widthTwips).toBe(11906);
    expect(parsed.page.sizeDeclared).toBe(false);
    expect(pageChecks(parsed).map((issue) => issue.code)).not.toContain('PAGE_NOT_A4');
  });
  it.each([9252, 9286])('江西制式表：版心 9094，WPS 网格总宽 %i 不误报', async width => {
    const grid = table(nameRow, width).replace('"2000"', '"727.000000"').replace(`"${width - 2000}"`, `"${width - 727}.000000"`);
    const parsed = await parse(grid + section(11906, 16838, 1406, 1406));
    expect(parsed.tables[0].colWidths).toEqual([727, width - 727]);
    expect(pageStatus(parsed.tables[0])).toEqual({ label: 'A4 · 版心正常', abnormal: false });
    expect(pageChecks(parsed)).toEqual([]);
  });
  it('版心 9026 twips，超出 285 不报、286 报，忽略首选宽度', async () => {
    expect(await codes(table(nameRow, 9311, '<w:tblW w:w="12000" w:type="dxa"/>') + section())).toEqual([]);
    const parsed = await parse(table(nameRow, 9312, '<w:tblW w:w="5000" w:type="pct"/>') + section());
    expect(pageStatus(parsed.tables[0])).toEqual({ label: 'A4 · 超宽 5.04 mm', abnormal: true });
    expect(pageChecks(parsed)).toMatchObject([{ code: 'TABLE_WIDTH_OVERFLOW', autoFixable: false,
      evidence: { type: 'formula', text: expect.stringContaining('9312 − 9026 = 286') } }]);
    expect(await codes(table(nameRow, 12192) + section(11906, 16838, 0, 0))).toEqual(['TABLE_WIDTH_OVERFLOW']);
  });
  it('每表使用所属节，横向由解析层校正，仅定位第二节异常', async () => {
    const parsed = await parse(table(nameRow, 12000) + `<w:p><w:pPr>${section(11906, 16838, 1440, 1440, 'w:orient="landscape"')}</w:pPr></w:p>`
      + table(nameRow, 12000) + section(12240, 15840));
    expect(pageStatus(parsed.tables[0])).toEqual({ label: 'A4 · 版心正常', abnormal: false });
    expect(pageChecks(parsed)).toMatchObject([
      { code: 'PAGE_NOT_A4', location: { tableIndex: 2 } },
      { code: 'TABLE_WIDTH_OVERFLOW', location: { tableIndex: 2 } },
    ]);
  });
  it('缺失、部分声明、无效网格不使用解析兜底值断言正常或超宽', async () => {
    for (const body of [table(nameRow, 15000), table(nameRow, 15000) + '<w:sectPr><w:pgSz w:w="10000"/><w:pgMar w:left="1200" w:right="1200"/></w:sectPr>',
      table(nameRow, 15000) + '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:left="1200"/></w:sectPr>',
      `<w:tbl><w:tblPr><w:tblW w:w="15000" w:type="dxa"/></w:tblPr>${nameRow}</w:tbl>${section()}`,
      `<w:tbl><w:tblGrid><w:gridCol/><w:gridCol w:w="11000"/></w:tblGrid>${nameRow}</w:tbl>${section()}`]) {
      const parsed = await parse(body);
      expect(pageChecks(parsed)).toEqual([]);
      expect(pageStatus(parsed.tables[0]).abnormal).toBe(false);
      expect(pageStatus(parsed.tables[0]).label).not.toContain('版心正常');
    }
    expect(await codes(table(nameRow, 15000) + '<w:sectPr><w:pgSz w:w="10000" w:h="15000"/></w:sectPr>')).toEqual(['PAGE_NOT_A4']);
  });
  it('与原表逐项比较，保留新增或变化的异常', async () => {
    const baseline = extractTemplateBaseline(await parse(table(row('学号', ''), 10500) + section(12240, 15840)));
    const filled = row('学号', '2025123467');
    const parsed = await parse(table(filled, 10500) + section(12240, 15840));
    expect(pageChecks(parsed)).toHaveLength(2);
    expect(pageChecks(parsed, baseline)).toEqual([]);
    expect(pageChecks(await parse(table(filled, 10800) + section(12240, 15840)), baseline).map(d => d.code)).toEqual(['TABLE_WIDTH_OVERFLOW']);
    expect(pageChecks(await parse(table(filled, 10500) + section(12240, 15400)), baseline).map(d => d.code)).toEqual(['PAGE_NOT_A4']);
  });
});

describe('学生填写和可选的分页保护', () => {
  it('剔除空格、仅预编号、占位符，按实际填写的六行数据提示', async () => {
    const blanks = row('6', '　') + row('7', '请填写活动内容') + row('8', '××活动');
    expect(await codes(table(records(5) + blanks) + section())).toEqual([]);
    expect(await codes(table(records(6) + blanks) + section())).toEqual(['TABLE_HEADER_MISSING']);
    expect(await codes(table(row('姓名', '活动内容') + row('王同学', '实习').repeat(6)) + section())).toEqual(['TABLE_HEADER_MISSING']);
    expect(await codes(table(row('序号', '内容') + blanks.repeat(3), 12000) + section(12240, 15840))).toEqual([]);
    expect(await codes(table(row('姓名', '王某某'), 12000) + section())).toEqual([]);
    expect(await codes(table(row('姓名：李明', ''), 12000) + section())).toEqual(['TABLE_WIDTH_OVERFLOW']);
    expect(await codes(table(nameRow + row('院系', '信息学院').repeat(7)) + section())).toEqual([]);
  });
  it('示范身份和普通正文中的示例有别，居中且已保护的真实表仍按 5 mm 判定', async () => {
    const props = '<w:tblW w:w="9400" w:type="dxa"/><w:jc w:val="center"/><w:tblLayout w:type="fixed"/>';
    const protectedRow = (a: string, b: string) => row(a, b, '<w:trPr><w:cantSplit/></w:trPr>');
    const filled = protectedRow('姓名', '王小雨') + protectedRow('备注', '示例代码在附件');
    expect(await codes(table(filled + protectedRow('学校', '示例院校'), 9400, props) + section())).toEqual([]);
    expect(await codes(table(filled + protectedRow('学校', '清华大学'), 9400, props) + section())).toEqual(['TABLE_WIDTH_OVERFLOW']);
  });
  it('短表即便有长文本也不提示跨页，预印说明和承诺不算正文', async () => {
    expect(await codes(table(row('个人陈述', paragraph)) + section())).toEqual([]);
    expect(await codes(table(records(5, paragraph)) + section())).toEqual([]);
    expect(await codes(table(nameRow + row('毕业生承诺', paragraph) + row('说明：' + paragraph, '')) + section())).toEqual([]);
  });
  it('长段落按行提示，已有行保护或明确的表头不重复提示', async () => {
    expect(await codes(table(nameRow + row('申请理由', '文'.repeat(99))) + section())).toEqual([]);
    expect(await codes(table(nameRow + row('院系', '信息学院').repeat(4) + row('文'.repeat(100), '文'.repeat(120))) + section())).toEqual(['ROW_CANT_SPLIT_MISSING']);
    expect(await codes(table(nameRow + row('申请理由', paragraph, '<w:trPr><w:cantSplit/></w:trPr>')) + section())).toEqual([]);
    expect(await codes(table(records(6, '记录', '<w:trPr><w:tblHeader w:val="on"/></w:trPr>')) + section())).toEqual([]);
  });
  it('有分页标记、内容过高、版心不明、字号过大或其他正文时只给提示', async () => {
    const simple = table(records(6, paragraph));
    for (const body of [simple, simple + '<w:p/>' + section(), table(records(30, paragraph)) + section(),
      table(records(6, paragraph.repeat(12))) + section(), table(records(6, paragraph), 12000) + section(),
      table(records(6, paragraph), 9000, '<w:tblW w:w="3000" w:type="dxa"/>') + section(),
      simple.replace('<w:tc>', '<w:tc><w:tcPr><w:tcW w:type="pct" w:w="50"/></w:tcPr>') + section(),
      simple.replace('<w:t>', '<w:lastRenderedPageBreak/><w:t>') + section(),
      simple.replace('<w:t>', '<w:br w:type="page"/><w:t>') + section(),
      simple.replace('<w:t>', '<w:rPr><w:sz w:val="80"/></w:rPr><w:t>') + section()]) {
      const issues = pageChecks(await parse(body));
      expect(issues.map(d => d.code)).toContain('TABLE_HEADER_MISSING');
      expect(issues.every(d => !d.autoFixable && !d.fix)).toBe(true);
    }
  });
  it('trPr 在 tblPrEx 之后，两个开关包围 trHeight，保留修订并幂等', () => {
    const doc = parseXml(`<w:tbl xmlns:w="${W_NS}">${row('甲', '乙', '<w:tblPrEx/>')}
      ${row('丙', '丁', '<w:trPr><w:gridBefore w:val="0"/><w:trHeight w:val="360"/><w:jc w:val="center"/><w:trPrChange w:id="4"/></w:trPr>')}
      ${row('戊', '己', '<w:trPr><w:cantSplit w:val="false"/><w:tblHeader w:val="0"/></w:trPr>')}</w:tbl>`);
    const tbl = doc.documentElement;
    const rows = childElements(tbl, 'tr');
    expect(protectRow(tbl, 0, 'tblHeader', 3)).toBeNull();
    expect(protectRow(tbl, 4, 'cantSplit', 3)).toBeNull();
    expect(protectRow(tbl, 1, 'tblHeader', 3)).toMatchObject({ coordinate: 'Table 3 · R1C1', code: 'TABLE_HEADER_MISSING' });
    expect(childElements(rows[0]).map(localNameOf)).toEqual(['tblPrEx', 'trPr', 'tc', 'tc']);
    for (const n of [2, 3]) for (const flag of ['tblHeader', 'cantSplit'] as const) {
      expect(protectRow(tbl, n, flag, 3)).not.toBeNull();
      const xml = serializeXml(doc);
      expect(protectRow(tbl, n, flag, 3)).toBeNull();
      expect(serializeXml(doc)).toEqual(xml);
    }
    expect(childElements(firstElement(rows[1], 'trPr')!).map(localNameOf))
      .toEqual(['gridBefore', 'cantSplit', 'trHeight', 'tblHeader', 'jc', 'trPrChange']);
    expect(childElements(firstElement(rows[2], 'trPr')!).map(el => wAttr(el, 'val'))).toEqual(['1', '1']);
  });
});

async function protectionSample() {
  const input = await docx(table(records(6, paragraph)) + section());
  const parsed = await parseDocx(input, '申请表.docx');
  const issues = pageChecks(parsed);
  expect(issues).toMatchObject([
    { code: 'TABLE_HEADER_MISSING', autoFixable: false, fix: { type: 'docxOp', op: { kind: 'protectRow', tableIndex: 1, row: 1, flag: 'tblHeader' } } },
    { code: 'ROW_CANT_SPLIT_MISSING', autoFixable: false, fix: { type: 'docxOp', op: { kind: 'protectRow', tableIndex: 1, row: 3, flag: 'cantSplit' } } },
  ]);
  return { input, parsed, ops: issues.flatMap(d => d.fix?.type === 'docxOp' ? [d.fix.op] : []) };
}

it('手动操作可写回并复检，重复操作不改内容或其他部件', async () => {
  const { input, parsed, ops } = await protectionSample();
  const result = await applyDocxOperations(input, ops);
  expect(result.applied.map(a => a.code)).toEqual(['TABLE_HEADER_MISSING', 'ROW_CANT_SPLIT_MISSING']);
  expect(await verifyPackage(result.buffer)).toEqual([]);
  const fixed = await parseDocx(result.buffer, '已修复.docx');
  expect(pageChecks(fixed)).toEqual([]);
  expect(fixed.document.documentElement.textContent).toBe(parsed.document.documentElement.textContent);
  for (const part of ['[Content_Types].xml', '_rels/.rels']) {
    expect(await fixed.zip.file(part)!.async('uint8array')).toEqual(await parsed.zip.file(part)!.async('uint8array'));
  }
  expect((await applyDocxOperations(result.buffer, ops)).applied).toEqual([]);
});

const hasOffice = spawnSync('soffice', ['--version']).status === 0 && spawnSync('pdfinfo', ['-v']).status === 0;
it.runIf(hasOffice)('LibreOffice 转 PDF，原稿、单独补表头、单独禁止断行和两项合并均为一页', async () => {
  const { input, ops } = await protectionSample();
  const dir = mkdtempSync(join(tmpdir(), 'page-checks-'));
  try {
    const variants = [input];
    for (const edits of [[ops[0]], [ops[1]], ops]) variants.push((await applyDocxOperations(input, edits)).buffer);
    const files = variants.map((bytes, i) => {
      const file = join(dir, `${i}.docx`);
      writeFileSync(file, new Uint8Array(bytes));
      return file;
    });
    execFileSync('soffice', [`-env:UserInstallation=${pathToFileURL(join(dir, 'profile')).href}`, '--headless',
      '--convert-to', 'pdf', '--outdir', dir, ...files], { timeout: 45000 });
    const pages = files.map((_, i) => execFileSync('pdfinfo', [join(dir, `${i}.pdf`)], { encoding: 'utf8' }).match(/^Pages:\s+(\d+)/m)?.[1]);
    expect(pages).toEqual(['1', '1', '1', '1']);
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
}, 60000);

it.each([['public/template-library', 90], ['public/real-demos', 4]] as const)('%s 全量改名、无基线直接检查无新增诊断', async (dir, count) => {
  const files = readdirSync(dir, { recursive: true, encoding: 'utf8' }).filter(file => file.endsWith('.docx'));
  expect(files).toHaveLength(count);
  let filled = 0;
  for (const file of files) {
    const parsed = await parseDocx(readFileSync(join(dir, file)), '申请表.docx');
    expect(pageChecks(parsed), file).toEqual([]);
    if (dir !== 'public/template-library') continue;
    // 用同一份解析模型的空姓名格做正向对照，不修改原件或借助文件名定位表格。
    for (const t of parsed.tables) {
      const p = t.pageGeometry;
      const sum = t.colWidths.reduce((a, b) => a + b, 0);
      if (!p.sizeDeclared || !p.marginsDeclared || sum - p.usableWidthTwips <= 283) continue;
      const blank = t.rows.flatMap(r => r.filter((c, i) => i > 0 && r[i - 1].text.replace(/\s/g, '') === '姓名'
        && !c.text.trim() && !c.continuation))[0];
      if (!blank) continue;
      blank.text = '许茗';
      const issues = pageChecks(parsed).filter(d => d.location?.tableIndex === t.index);
      expect(issues.map(d => d.code), file).toContain('TABLE_WIDTH_OVERFLOW');
      filled++;
    }
  }
  if (dir === 'public/template-library') expect(filled).toBeGreaterThan(0);
}, 60000);
