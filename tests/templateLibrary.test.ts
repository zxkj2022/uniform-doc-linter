import { createHash } from 'node:crypto';
import { readdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { afterAll, describe, expect, it } from 'vitest';
import { generateDemoSample } from '../src/core/demoGenerator';
import { childElements, descendantElements, firstElement } from '../src/core/dom';
import { paragraphText, parseDocx, verifyPackage } from '../src/core/docxEngine';
import { inspectBytesDeep } from '../src/core/pipeline';
import { blindDemoTerms, fixPractice, inspectPractice, practicePack, realDemos } from '../src/core/realDemos';
import { libraryUrl, type LibraryManifest } from '../src/core/templateLibrary';
import { validateDocument } from '../src/core/ruleEngine';
import { SCENARIO_PRESETS } from '../src/rules/presets';
import { scholarshipRulePack } from '../src/rules/scholarshipRulePack';
import type { ParsedDocx } from '../src/types';

const root = 'public/template-library';
const manifest: LibraryManifest = JSON.parse(readFileSync(join(root, 'uniform_9scenarios_manifest.json'), 'utf8'));
const stats = Object.fromEntries(Object.keys(manifest.scenario_counts).map((id) => [id, {
  files: 0, tables: 0, paragraphs: 0, cells: 0,
}]));

it('清单、磁盘及 89+1 份原件一一对应，内容无重复', () => {
  const paths = readdirSync(root, { recursive: true, encoding: 'utf8' })
    .filter((path) => path.endsWith('.docx')).map((path) => path.replaceAll('\\', '/')).sort();
  expect(paths).toHaveLength(90);
  expect(manifest.total_files).toBe(paths.length);
  expect(Object.keys(manifest.scenario_counts)).toHaveLength(9);
  expect(paths).toEqual(manifest.templates.map((item) => item.arcname).sort());
  expect(paths).toContain('02_奖助学金/台州科技职业学院_本专科生国家励志奖学金申请表.docx');
  const hashes = paths.map((path) => createHash('sha256').update(readFileSync(join(root, path))).digest('hex'));
  expect(new Set(hashes).size).toBe(paths.length);
  for (const [id, count] of Object.entries(manifest.scenario_counts)) {
    expect(manifest.templates.filter((item) => item.scenario === id)).toHaveLength(count);
  }
  expect(libraryUrl('real-demos', '甲 #1%.docx')).toBe('/real-demos/%E7%94%B2%20%231%25.docx');
});

describe('全国高校与省级空表逐份解析', () => {
  it.each(manifest.templates)('$arcname', async (item) => {
    expect(item.arcname).toBe(`${item.scenario}/${item.filename}`);
    expect(item.source && item.province).toBeTruthy();
    expect(decodeURIComponent(libraryUrl('template-library', item.arcname))).toBe(`/template-library/${item.arcname}`);
    const bytes = readFileSync(join(root, item.arcname));
    expect(bytes.byteLength).toBe(item.size_bytes);
    const doc = await parseDocx(bytes, item.filename);
    expect(doc.tables.length).toBeGreaterThan(0);
    expect(doc.tables).toHaveLength(item.tables);
    for (const { pack } of SCENARIO_PRESETS) {
      const issues = validateDocument(doc, pack).diagnostics.filter((d) =>
        /^(?:STUDY_SPAN_|RANK_|COURSE_|BANK_CARD_|FAMILY_INCOME_|PARTY_APPLICATION_|TIMELINE_(?:GAP|REVERSED)|PASTE_|FLOATING_TEXTBOX|PLACEHOLDER_RESIDUAL|PAGE_NOT_A4|TABLE_WIDTH_OVERFLOW|TABLE_HEADER_MISSING|ROW_CANT_SPLIT_MISSING|ETHNIC_ALIAS)/.test(d.code)
        || (d.code === 'POLITICAL_INVALID' && /积极分子|发展对象|^预备$/.test(d.originalValue)),
      );
      expect(issues, `${pack.id} ${issues.map((d) => `${d.code}: ${d.originalValue.slice(0, 70)}`).join(' / ')}`).toEqual([]);
    }
    const body = firstElement(doc.document.documentElement, 'body')!;
    const paragraphs = childElements(body, 'p').map((node) => paragraphText(node).replace(/\u00a0/g, ' ').trim()).filter(Boolean);
    expect(doc.paragraphs).toEqual(paragraphs);
    expect(doc.paragraphNodes).toHaveLength(paragraphs.length);
    expect(doc.blocks.some((block) => block.kind === 'table')).toBe(true);
    let cells = 0;
    for (const table of doc.tables) {
      const grid = table.rows.flat();
      expect(table.columnCount).toBeGreaterThan(0);
      expect(grid.some((cell) => cell.text.trim())).toBe(true);
      expect(grid.every((cell) => cell.row > 0 && cell.col > 0 && cell.colSpan > 0)).toBe(true);
      cells += grid.length;
    }
    if (item.source === '中国美术学院' && item.scenario.startsWith('09_')) {
      expect(doc.paragraphs[1]).toContain('China Academy of Art');
      expect(doc.tables[0].rows).toHaveLength(10);
      expect(doc.tables[0].rows[0][0].text).toMatch(/姓名\s*Name/);
    }
    if (item.scenario.startsWith('08_')) {
      expect([doc.tables.length, doc.paragraphs.length]).toEqual(({
        上海交通大学: [1, 5], 南京大学: [1, 14], 苏州大学: [10, 21],
      } as Record<string, number[]>)[item.source]);
    }
    const row = stats[item.scenario];
    row.files++;
    row.tables += doc.tables.length;
    row.paragraphs += doc.paragraphs.length;
    row.cells += cells;
  });
  afterAll(() => console.table(stats));
});

// Compare the original and both derivatives, allowing new runs to inherit the template fonts.
function layout(doc: ParsedDocx) {
  const properties = ['tblPr', 'tblGrid', 'trPr', 'tcPr', 'sectPr'];
  return {
    geometry: doc.page,
    fonts: doc.fonts,
    parts: Object.keys(doc.zip.files).filter((part) => !part.endsWith('/')).sort(),
    properties: properties.map((tag) => descendantElements(doc.document, tag).map((el) => el.toString())),
  };
}

const cases = {
  award: { original: '山东大学_本专科生国家奖学金申请审批表_2024_2025.docx', scores: [68, 96],
    fixes: ['FILE_NAME_INVALID', 'ETHNIC_MISSING_SUFFIX', 'DATE_STYLE_MISMATCH'] },
  merit: { original: '北京_北京市三好学生申请表.docx', scores: [80, 96],
    fixes: ['POLITICAL_ALIAS', 'DATE_STYLE_MISMATCH'] },
  employment: { original: '湖北_湖北省定向选调生报名推荐表_2026.docx', scores: [80, 96],
    fixes: ['DATE_IRREGULAR', 'TRAILING_EMPTY_PARAGRAPHS'] },
  blind: { original: '苏州大学_五类学位论文盲审送审封面模板.docx', scores: [40, 80],
    fixes: ['BLIND_REVIEW_LEAK'] },
};

it.each(realDemos)('$source · 修复并重开，保留原表布局和部件', async (demo) => {
  const { original, scores, fixes } = cases[demo.id];
  const path = manifest.templates.find((entry) => entry.filename === original)!.arcname;
  const template = await parseDocx(readFileSync(join(root, path)), original);
  const pack = practicePack(demo);
  const terms = demo.id === 'blind' ? blindDemoTerms : [];
  const bytes = readFileSync(join('public/real-demos', demo.fileName));
  expect(await verifyPackage(bytes)).toEqual([]);
  const before = await inspectPractice(bytes, demo.fileName, pack, terms);
  expect(layout(before.parsed)).toEqual(layout(template));
  const codes = before.result.diagnostics.filter((d) => d.autoFixable).map((d) => d.code);
  expect(codes).toEqual(expect.arrayContaining(fixes));
  const fixed = await fixPractice(before.parsed, before.result);
  expect(await verifyPackage(fixed.bytes)).toEqual([]);
  const after = await inspectPractice(fixed.bytes, fixed.fileName, pack, terms);
  expect(layout(after.parsed)).toEqual(layout(template));
  expect([before.result.score, after.result.score]).toEqual(scores);
  expect(after.result.autoFixableCount).toBe(0);
  expect(after.result.suggestedFileName).toBe(fixed.fileName);
  if (demo.id !== 'award') expect(fixed.fileName).toBe(demo.fileName);
  expect(after.result.diagnostics.filter((d) => fixes.includes(d.code))).toEqual([]);
  const fields = after.result.fields;
  switch (demo.id) {
    case 'award':
      expect(fixed.fileName).toBe('陆知行-国家奖学金申请审批表.docx');
      expect(fields.ethnic.value).toBe('汉族');
      expect(fields.birthYearMonth.value).toBe('2005年07月');
      break;
    case 'merit':
      expect(fields.political.value).toBe('中共党员');
      expect(fields.reason.value).toBe(before.result.fields.reason.value.replace('2023.09', '2023年09月'));
      break;
    case 'employment':
      expect(fields.birthYearMonth.value).toBe('2004年08月');
      break;
    case 'blind':
      expect(codes.filter((code) => code === 'BLIND_REVIEW_LEAK')).toHaveLength(3);
      for (const part of after.parsed.zip.file(/\.xml$/)) {
        const xml = await part.async('string');
        for (const term of terms) expect(xml).not.toContain(term);
      }
  }
});

it('保留 Hero 使用的合成样表及出生具体日 52 分基线', async () => {
  const sample = await generateDemoSample(1);
  expect(sample.meta.id).toBe('naming-ethnic');
  expect((await inspectBytesDeep(sample.bytes, sample.fileName, scholarshipRulePack)).result.score).toBe(52);
});
