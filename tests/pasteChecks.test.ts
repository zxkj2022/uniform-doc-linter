import { execFileSync, spawnSync } from 'node:child_process';
import { mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { buildDemoDocx, DEMO_SAMPLES } from '../src/core/demoGenerator';
import { extractTemplateBaseline, parseDocx, verifyPackage } from '../src/core/docxEngine';
import { descendantElements, W_NS, XML_NS } from '../src/core/dom';
import { fixDocument, inspectBytes } from '../src/core/pipeline';
import { ETHNIC_GROUPS, scholarshipRulePack } from '../src/rules/scholarshipRulePack';
import { GENERAL_FALLBACK_RULE_PACK as general } from '../src/rules/generalFallbackRulePack';

const sample = buildDemoDocx(DEMO_SAMPLES[0].spec);
const name = '学习申请.docx';
const run = (s: string, style = '') => `<w:r><w:rPr>${style}</w:rPr><w:t>${s}</w:t></w:r>`;
const row = (label: string, value: string, props = '') => `<w:tr>${props}<w:tc><w:p>${run(label)}</w:p></w:tc><w:tc><w:p>${value}</w:p></w:tc></w:tr>`;
const grey = '<w:shd w:val="clear" w:fill="eAeAeA"/>';
const yellow = '<w:highlight w:val="yellow"/>';
const pasted = row('学号', '<w:pPr>' + grey + '</w:pPr>' + run('２０\u200b２\u200c４', yellow + '<w:b/>') + run('\u00a0０\u200d０\uFEFF１２', '<w:i/>' + grey))
  + row('申请理由', run('参加２次\u00a0活动\u00a0')) + row('获奖记录', run('优秀志愿者', grey));
async function bytes(rows: string) {
  const zip = await JSZip.loadAsync(await sample);
  const leadingCols = rows.includes('gridBefore') ? '<w:gridCol w:w="800"/>'.repeat(2) : '';
  zip.file('word/document.xml', `<w:document xmlns:w="${W_NS}"><w:body><w:tbl><w:tblGrid>${leadingCols}<w:gridCol w:w="2200"/><w:gridCol w:w="5800"/></w:tblGrid>${rows}</w:tbl><w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:body></w:document>`);
  return zip.generateAsync({ type: 'uint8array' });
}

async function inspect(rows: string) { return inspectBytes(await bytes(rows), name, general); }

describe('身份称谓', () => {
  it.each([['回民', '回族'], ['维族', '维吾尔族'], ['蒙族', '蒙古族'], ['藏民', '藏族'], ['鲜族', '朝鲜族']])('俗称 %s 定点修复为 %s', async (before, after) => {
    expect(new Set(ETHNIC_GROUPS).size).toBe(56);
    const { parsed, result } = await inspectBytes(await bytes(row('民族', run(before[0]) + run(before.slice(1)))), name, scholarshipRulePack);
    const fix = await fixDocument(parsed, result);
    expect(fix.applied).toContainEqual(expect.objectContaining({ code: 'ETHNIC_ALIAS', before, after, coordinate: 'Table 1 · R1C2' }));
    const reopened = await inspectBytes(fix.bytes, name, scholarshipRulePack);
    expect(reopened.result.fields.ethnic.value).toBe(after);
    expect(reopened.result.diagnostics.some(d => d.code.startsWith('ETHNIC_'))).toBe(false);
  });
  it.each(['入党积极分子', '发展对象', '预备'])('%s 交本人确认，绝不自动猜测', async value => {
    const { parsed, result } = await inspectBytes(await bytes(row('政治面貌', run(value))), name, scholarshipRulePack);
    const issue = result.diagnostics.find(d => d.code === 'POLITICAL_INVALID');
    expect(issue).toMatchObject({ severity: 'error', autoFixable: false });
    expect(issue?.expected).toMatch(value === '预备' ? /核实.*中共预备党员/ : /共青团员.*群众/);
    expect(issue?.fix).toBeUndefined();
    expect((await parseDocx((await fixDocument(parsed, result)).bytes, name)).tables[0].rows[0][1].text).toBe(value);
  });
  it('明确的预备党员可补全称', async () => {
    const { result } = await inspectBytes(await bytes(row('政治面貌', run('预备党员'))), name, scholarshipRulePack);
    expect(result.diagnostics.find(d => d.code === 'POLITICAL_ALIAS')?.expected).toBe('中共预备党员');
  });
});

describe('复制污染与浮动内容', () => {
  it('逐格记录原文、样式与结果，跨 run 清洗后复检通过，保留空格、字体属性与所有其他部件', async () => {
    const { parsed, result } = await inspect(pasted);
    const fixed = await fixDocument(parsed, result);
    const edits = fixed.applied.filter(f => f.code.startsWith('PASTE_'));
    expect(edits).toMatchObject([
      { coordinate: 'Table 1 · R1C2', before: expect.stringMatching(/底纹.*高亮.*零宽字符.*不间断空格.*全角数字/), after: '20240012' },
      { coordinate: 'Table 1 · R2C2', after: '参加２次 活动 ' },
      { coordinate: 'Table 1 · R3C2', before: '底纹 #EAEAEA', after: expect.stringContaining('保留原文') },
    ]);
    expect(await verifyPackage(fixed.bytes)).toEqual([]);
    const reopened = await inspectBytes(fixed.bytes, name, general);
    expect(reopened.result.diagnostics.filter(d => d.code.startsWith('PASTE_'))).toEqual([]);
    const cells = reopened.parsed.tables[0].rows;
    expect(descendantElements(cells[0][1].tc, 't').map(t => t.textContent)).toEqual(['2024', '0012']);
    for (const tag of ['b', 'i']) expect(descendantElements(cells[0][1].tc, tag)).toHaveLength(1);
    for (const tag of ['shd', 'highlight']) expect(descendantElements(reopened.parsed.document, tag)).toHaveLength(0);
    expect(descendantElements(cells[1][1].tc, 't')[0].getAttributeNS(XML_NS, 'space')).toBe('preserve');
    for (const part of Object.values(parsed.zip.files)) if (!part.dir && part.name !== 'word/document.xml') {
      expect(await reopened.parsed.zip.file(part.name)!.async('uint8array')).toEqual(await part.async('uint8array'));
    }
  });
  it('保留表头、校方原生底纹、白色及自动色，移除同格后添高亮', async () => {
    const head = row('表头', run('表内说明', yellow), '<w:trPr><w:tblHeader/></w:trPr>');
    const last = row('备注', run('调研项目', '<w:shd w:fill="FFFFFF"/><w:highlight w:val="none"/>') + run('活动', '<w:shd w:fill="auto"/>'));
    const base = extractTemplateBaseline((await inspect(head + row('项目', run('', grey)) + last)).parsed);
    const { parsed, result } = await inspectBytes(await bytes(head + row('项目', run('田野调查', grey + yellow)) + last), name, general, base);
    expect(result.diagnostics.filter(d => d.code.startsWith('PASTE_'))).toMatchObject([{ originalValue: '高亮 yellow' }]);
    const after = await inspectBytes((await fixDocument(parsed, result)).bytes, name, general, base);
    expect(after.result.diagnostics.filter(d => d.code.startsWith('PASTE_'))).toEqual([]);
    expect(descendantElements(after.parsed.document, 'shd')).toHaveLength(3);
    expect(descendantElements(after.parsed.document, 'highlight')).toHaveLength(2);
  });
  it('按网格坐标跨过 gridBefore 和合并列，仅清除目标正文数字', async () => {
    const rows = `<w:tr><w:trPr><w:gridBefore w:val="1"/></w:trPr><w:tc><w:tcPr><w:gridSpan w:val="2"/></w:tcPr><w:p>${run('身份证号')}</w:p></w:tc><w:tc><w:p>${run('１２３４X')}</w:p></w:tc></w:tr>`;
    const { parsed, result } = await inspect(rows);
    expect((await fixDocument(parsed, result)).applied).toContainEqual(expect.objectContaining({ coordinate: 'Table 1 · R1C4', after: '1234X' }));
  });
  it('仅有文本框内容的空格才提示，排除正文已填和提示语', async () => {
    const box = (value: string) => `<w:r><w:pict><w:txbxContent><w:p>${run(value, yellow)}</w:p></w:txbxContent></w:pict></w:r>`;
    const { parsed, result } = await inspect(row('姓名', box('陈明')) + row('专业', run('文学') + box('图注')) + row('备注', box('点击此处输入文字')));
    expect(parsed.tables[0].rows[0][1].text).toBe('');
    expect(result.diagnostics.filter(d => /^(FLOATING_TEXTBOX|PASTE_)/.test(d.code))).toMatchObject([{ code: 'FLOATING_TEXTBOX', evidence: { layer: 'textbox' }, coordinate: 'Table 1 · R1C2' }]);
  });
  it.each(['此处不少于300字', '点击此处输入', '202X年', '（可另附页）'])('仅同格正文和 %s 共存才提示', async prompt => {
    const { result } = await inspect(row('备注', run(prompt)) + row('活动', run('完成社区调研') + run(prompt)));
    const hits = result.diagnostics.filter(d => d.code === 'PLACEHOLDER_RESIDUAL');
    expect(hits).toMatchObject([{ coordinate: 'Table 1 · R2C2', autoFixable: prompt !== '202X年' }]);
  });
});

it.runIf(spawnSync('soffice', ['--version']).status === 0)('LibreOffice 能打开清洗后文档并导出包含修复学号的 PDF', async () => {
  const { parsed, result } = await inspect(pasted);
  const dir = mkdtempSync(join(tmpdir(), 'uniform-paste-'));
  try {
    const input = join(dir, 'clean.docx');
    writeFileSync(input, (await fixDocument(parsed, result)).bytes);
    execFileSync('soffice', [`-env:UserInstallation=${pathToFileURL(join(dir, 'profile')).href}`, '--headless', '--convert-to', 'pdf', '--outdir', dir, input], { timeout: 45000 });
    const text = execFileSync('pdftotext', [join(dir, 'clean.pdf'), '-'], { encoding: 'utf8' });
    expect(text.replace(/\s/g, '')).toContain('20240012');
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
}, 60000);
