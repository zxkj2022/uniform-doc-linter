import JSZip from 'jszip';
import { createElement, type ComponentProps } from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import { describe, expect, it } from 'vitest';
import { TablePreview } from '../src/components/TablePreview';
import { buildDemoDocx, DEMO_SAMPLES } from '../src/core/demoGenerator';
import {
  applyCellEditsLossless,
  applyCellEditsLosslessDetailed,
  parseDocx,
  previewUnicodeCheckboxes,
  scanCellCheckboxes,
  W14_NS,
  type CheckboxTarget,
  type UnicodeCheckboxEdit,
} from '../src/core/docxEngine';
import { descendantElements, parseXml, serializeXml, W_NS } from '../src/core/dom';
import { DocumentHistory } from '../src/core/history';
import { validateDocument } from '../src/core/ruleEngine';
import { GENERAL_FALLBACK_RULE_PACK as pack } from '../src/rules/generalFallbackRulePack';
import type { ParsedDocx } from '../src/types';

const fileName = '勾选测试.docx';
const firstCell = { tableIndex: 1, row: 1, col: 1 };
const run = (text: string) => `<w:r><w:t>${text}</w:t></w:r>`;
const paragraph = (text: string) => `<w:p>${run(text)}</w:p>`;
const sym = '<w:r><w:sym w:font="Wingdings 2" w:char="F0A3"/></w:r>';

function table(...cells: string[]): string {
  const grid = '<w:gridCol w:w="1800"/>'.repeat(cells.length);
  const row = cells.map((content) => `<w:tc>${content}</w:tc>`).join('');
  return `<w:tbl><w:tblGrid>${grid}</w:tblGrid><w:tr>${row}</w:tr></w:tbl>`;
}

function documentXml(body: string): string {
  return `<w:document xmlns:w="${W_NS}" xmlns:w14="${W14_NS}"><w:body>${body}</w:body></w:document>`;
}

// 每例从同一份完整样表字节独立解包，便于核对样式、关系和媒体文件。
const sample = buildDemoDocx(DEMO_SAMPLES[0].spec);
async function docx(body: string): Promise<ArrayBuffer> {
  const zip = await JSZip.loadAsync(await sample);
  zip.file('word/document.xml', documentXml(body));
  return zip.generateAsync({ type: 'arraybuffer' });
}

function toggle(target: CheckboxTarget, index: number, char: string): UnicodeCheckboxEdit {
  return { ...target, kind: 'toggleUnicodeCheckbox', index, char };
}

function warnings(parsed: ParsedDocx) {
  return validateDocument(parsed, pack).diagnostics.filter((d) => d.code === 'CHECKBOX_UNSELECTED');
}

describe('CHECKBOX_UNSELECTED 的统计边界', () => {
  it('同格跨段、同段跨 run 各报一次，不跨格或跨正文段累计', async () => {
    const bytes = await docx(
      paragraph('□甲') + paragraph('☐乙') + '<w:p/>' +
      table(paragraph('□甲'), paragraph('☐乙'), paragraph('□甲') + paragraph('☐乙')) +
      `<w:p>${run('☐丙')}${run('□丁')}${run('□戊')}</w:p>`,
    );
    const issues = warnings(await parseDocx(bytes, fileName));
    expect(issues).toHaveLength(2);
    expect(issues).toContainEqual(expect.objectContaining({
      severity: 'warning', autoFixable: false, coordinate: 'Table 1 · R1C3',
      location: { tableIndex: 1, row: 1, col: 3 }, originalValue: '□甲\n☐乙',
    }));
    const body = issues.find((issue) => !issue.location);
    expect(body).toMatchObject({
      severity: 'warning', autoFixable: false, coordinate: '正文第 3 段', originalValue: '☐丙□丁□戊',
    });
  });

  it.each([
    '<w:sdt><w:sdtPr><w14:checkbox><w14:checked w14:val="on"/></w14:checkbox></w:sdtPr><w:sdtContent><w:p/></w:sdtContent></w:sdt>',
    '<w:p><w:sdt><w:sdtPr><w14:checkbox><w14:checked w14:val="true"/></w14:checkbox></w:sdtPr><w:sdtContent/></w:sdt></w:p>',
    '<w:p><w:r><w:fldChar w:fldCharType="begin"><w:ffData><w:checkBox><w:default w:val="on"/></w:checkBox></w:ffData></w:fldChar></w:r></w:p>',
    '<w:p><w:r><w:ffData><w:checkBox><w:checked/></w:checkBox></w:ffData></w:r></w:p>',
    '<w:p><w:r><w:sym w:font="Wingdings" w:char="F0FC"/></w:r></w:p>',
    '<w:p><w:r><w:sym w:font="Segoe UI Symbol" w:char="2611"/></w:r></w:p>',
  ])('原生控件读取已选状态且不触发漏勾选 #%#', async (box) => {
    const parsed = await parseDocx(await docx(table(box + paragraph('□乙□丙'))), fileName);
    const cell = parsed.tables[0].rows[0][0];
    expect(cell.text).toContain('☑');
    expect(scanCellCheckboxes(cell.tc)[0].checked).toBe(true);
    expect(warnings(parsed)).toEqual([]);
  });

  it('连续无标签的两个空框也预警', async () => {
    const parsed = await parseDocx(await docx(paragraph('☐☐') + table(paragraph('□□'))), fileName);
    const issues = warnings(parsed);
    expect(issues).toHaveLength(2);
    for (const issue of issues) expect(issue.expected).toContain('选项 1 / 选项 2');
  });

  it.each(['☑', '☒', '■', '√', '✓', '✔', '\u2705'])('有 %s 时即使另有两个空框也不报', async (mark) => {
    const body = paragraph(`□甲☐乙${mark}丙`) + table(paragraph(`${mark}甲`) + paragraph('□乙☐丙'));
    expect(warnings(await parseDocx(await docx(body), fileName))).toEqual([]);
  });
});

describe('预览与 Unicode 原位切换', () => {
  it('展示位置按裁剪、脱敏后的文本计算，三轨索引保留符号和对勾占位', async () => {
    const body = `<w:p>${sym}${run('甲✓乙□丙☑丁')}</w:p>`;
    const parsed = await parseDocx(await docx(body), fileName);
    const root = parsed.paragraphNodes[0];
    expect(previewUnicodeCheckboxes(root, '□***✓乙□丙☑丁')).toEqual([
      { position: 6, index: 2, char: '□', checked: false },
      { position: 8, index: 3, char: '☑', checked: true },
    ]);
    for (const stale of ['□甲✓乙□丙', '□甲✓乙☑丙□丁', '□甲✓乙□丙☑丁□']) {
      expect(previewUnicodeCheckboxes(root, stale)).toEqual([]);
    }
  });

  it('只改目标 w:t 中的一个字符，保留相邻选项、格式、空白、书签、换行和其他部件', async () => {
    const body = (mark: string) => table(paragraph('□甲'),
      paragraph('☑乙') + '<w:p><w:bookmarkStart w:id="7" w:name="choice"/>' +
      '<w:r><w:rPr><w:b/></w:rPr><w:t>标题</w:t><w:tab/></w:r>' +
      '<w:r><w:rPr><w:i/><w:color w:val="445566"/></w:rPr>' +
      `<w:t xml:space="preserve">  □丙\u00a0${mark}丁  </w:t><w:br/></w:r>` +
      `${run('尾注')}<w:bookmarkEnd w:id="7"/></w:p>`,
    );
    const bytes = await docx(body('☐'));
    const original = await parseDocx(bytes, fileName);
    const cell = original.tables[0].rows[0][1];
    const item = previewUnicodeCheckboxes(cell.tc, cell.text)[2];
    expect(item).toEqual({ position: cell.text.indexOf('☐'), index: 2, char: '☐', checked: false });
    const target = { ...firstCell, col: 2 };
    const edited = await applyCellEditsLosslessDetailed(bytes, [toggle(target, item.index, item.char)]);
    expect(edited.problems).toEqual([]);
    expect(edited.diffs).toEqual([{
      field: '勾选框 3', coordinate: 'Table 1 · R1C2', before: '☐', after: '☑', source: '勾选点选',
    }]);
    const checked = await parseDocx(edited.buffer, fileName);
    expect(serializeXml(checked.document)).toBe(documentXml(body('☑')));
    expect(Object.keys(checked.zip.files).sort()).toEqual(Object.keys(original.zip.files).sort());
    for (const part of Object.values(original.zip.files)) {
      if (part.dir || part.name === 'word/document.xml') continue;
      expect(await checked.zip.file(part.name)!.async('uint8array'), part.name).toEqual(await part.async('uint8array'));
    }
    const unchecked = await applyCellEditsLossless(edited.buffer, [toggle(target, 2, '☑')]);
    expect(serializeXml((await parseDocx(unchecked, fileName)).document)).toBe(documentXml(body('□')));
  });

  it('空段和表格不占正文序号，点选正文后可独立取消', async () => {
    const body = (mark: string) => paragraph('□甲') + '<w:p/>' + table(paragraph('□甲')) +
      `<w:p>${run('□甲')}${run(`${mark}乙`)}</w:p>`;
    const bytes = await docx(body('□'));
    const target = { paragraphIndex: 1 };
    const result = await applyCellEditsLosslessDetailed(bytes, [toggle(target, 1, '□')]);
    expect(result.diffs).toMatchObject([{ coordinate: '正文第 2 段', before: '□', after: '☑' }]);
    const checked = await parseDocx(result.buffer, fileName);
    expect(serializeXml(checked.document)).toBe(documentXml(body('☑')));
    expect(warnings(checked)).toEqual([]);
    const reversed = await applyCellEditsLossless(result.buffer, [toggle(target, 1, '☑')]);
    const restored = await parseDocx(reversed, fileName);
    expect(serializeXml(restored.document)).toBe(documentXml(body('□')));
    expect(warnings(restored)).toHaveLength(1);
  });

  it('原字符过期、索引越界或坐标不存在时不写回也不产生差异', async () => {
    const body = paragraph('□甲☑乙') + table(paragraph('☐丙'));
    const result = await applyCellEditsLosslessDetailed(await docx(body), [
      toggle(firstCell, 0, '□'), toggle(firstCell, -1, '☐'), toggle({ ...firstCell, col: 2 }, 0, '☐'),
      toggle({ paragraphIndex: 0 }, 1, '□'), toggle({ paragraphIndex: 0 }, 2, '□'),
      toggle({ paragraphIndex: 1 }, 0, '□'),
    ]);
    expect(result.diffs).toEqual([]);
    expect(serializeXml((await parseDocx(result.buffer, fileName)).document)).toBe(documentXml(body));
  });
});

describe('行内限制与原有三轨勾选', () => {
  const legacy = '<w:r><w:fldChar w:fldCharType="begin"><w:ffData><w:checkBox>' +
    '<w:default w:val="0"/></w:checkBox></w:ffData></w:fldChar></w:r>' +
    '<w:r><w:instrText> FORMCHECKBOX </w:instrText><w:fldChar w:fldCharType="separate"/></w:r>' +
    `${run('□')}<w:r><w:fldChar w:fldCharType="end"/></w:r>`;
  const modern = '<w:sdt><w:sdtPr><w14:checkbox><w14:checked w14:val="0"/></w14:checkbox></w:sdtPr>' +
    `<w:sdtContent>${run('☐')}</w:sdtContent></w:sdt>`;

  it('纯符号方框参与预警但不能行内改写，已选符号可消除同段预警', async () => {
    const checkedSym = '<w:r><w:sym w:font="Wingdings" w:char="00FE"/></w:r>';
    const body = table(`<w:p>${sym}${sym}</w:p>`) + `<w:p>${checkedSym}${run('□甲☐乙')}</w:p>`;
    const bytes = await docx(body);
    const parsed = await parseDocx(bytes, fileName);
    expect(warnings(parsed)).toMatchObject([{ coordinate: 'Table 1 · R1C1', originalValue: '□□' }]);
    const cell = parsed.tables[0].rows[0][0];
    expect(previewUnicodeCheckboxes(cell.tc, cell.text)).toEqual([]);
    const result = await applyCellEditsLosslessDetailed(bytes, [
      toggle(firstCell, 0, '□'), toggle({ paragraphIndex: 0 }, 0, '☑'),
    ]);
    expect(result.diffs).toEqual([]);
    expect(serializeXml((await parseDocx(result.buffer, fileName)).document)).toBe(documentXml(body));
  });

  it('跳过符号、域和控件的缓存字符，后续普通方框仍能正确点选', async () => {
    const body = (mark: string) => table(`<w:p>${sym}${legacy}${modern}${run(`${mark}普通`)}</w:p>`);
    const bytes = await docx(body('□'));
    const parsed = await parseDocx(bytes, fileName);
    const cell = parsed.tables[0].rows[0][0];
    const boxes = scanCellCheckboxes(cell.tc);
    const items = previewUnicodeCheckboxes(cell.tc, cell.text);
    expect(items).toEqual([
      { position: cell.text.indexOf('□普通'), index: boxes.length - 1, char: '□', checked: false },
    ]);
    const invalid = boxes.slice(0, -1).map((box) => toggle(firstCell, box.index, box.char));
    const result = await applyCellEditsLosslessDetailed(bytes, [
      ...invalid, toggle(firstCell, items[0].index, items[0].char),
    ]);
    expect(result.diffs).toHaveLength(1);
    expect(serializeXml((await parseDocx(result.buffer, fileName)).document)).toBe(documentXml(body('☑')));
  });

  it('原有显式勾选仍分别改 Wingdings 字码、Unicode 文本、旧式域和内容控件状态', async () => {
    const bytes = await docx(table(`<w:p>${sym}${run('□甲')}${legacy}${modern}</w:p>`));
    const cell = (await parseDocx(bytes, fileName)).tables[0].rows[0][0];
    const items = scanCellCheckboxes(cell.tc).filter((box) => box.track !== 'unicode' || box.label === '甲');
    expect(items.map((item) => item.track)).toEqual(['sym', 'unicode', 'field', 'field']);
    const result = await applyCellEditsLosslessDetailed(bytes, items.map(({ index }) => ({
      ...firstCell, label: '选项', source: '勾选点选', newValue: '不应覆盖整格', checkbox: { index, checked: true },
    })));
    expect(result.diffs).toHaveLength(4);
    const parsed = await parseDocx(result.buffer, fileName);
    const xml = serializeXml(parsed.document);
    expect(xml).toContain('<w:sym w:font="Wingdings 2" w:char="F052"/>');
    expect(xml).toContain(run('☑甲'));
    expect(xml).toContain('<w:default w:val="0"/><w:checked w:val="1"/>');
    expect(xml).toContain('<w14:checked w14:val="1"/>');
    expect(warnings(parsed)).toEqual([]);
  });

  it('表格和正文只为普通方框渲染按钮，结构只读和修复预演不提供对应按钮', async () => {
    const bytes = await docx(paragraph('标题') + table(`<w:p>${sym}${run('甲□乙')}</w:p>`) + paragraph('☑丙'));
    const parsed = await parseDocx(bytes, fileName);
    const props = {
      parsed, pack, diagnostics: [], numbers: new Map(), activeId: null, flashNonce: 0,
      onSelect: () => {}, onToggleCheckbox: async () => {},
    };
    const render = (extra: Partial<ComponentProps<typeof TablePreview>> = {}) =>
      renderToStaticMarkup(createElement(TablePreview, { ...props, ...extra }));
    const buttons = descendantElements(parseXml(render()).documentElement, 'button')
      .filter((button) => button.getAttribute('role') === 'checkbox');
    const attrs = ['data-checkbox-scope', 'data-checkbox-index', 'aria-checked', 'aria-label'];
    expect(buttons.map((button) => attrs.map((attr) => button.getAttribute(attr)))).toEqual([
      ['cell', '1', 'false', 'Table 1 · R1C1 · 乙'],
      ['paragraph', '0', 'true', '正文第 2 段 · 丙'],
    ]);
    expect(render({ structureOnly: true })).not.toContain('role="checkbox"');
    expect(render({ onToggleCheckbox: undefined })).not.toContain('role="checkbox"');
    expect(render({ preview: new Map([['1:1:1', '☑甲□乙']]) })).not.toContain('data-checkbox-scope="cell"');
  });
});

it('勾选仅恢复一条警告的分数，撤销和重做分别恢复对应文档和评分', async () => {
  const buffer = await docx(paragraph('□甲□乙') + table(paragraph('☐丙□丁')));
  const before = { fileName, bytes: new Uint8Array(buffer) };
  const history = new DocumentHistory();
  const result = await applyCellEditsLosslessDetailed(buffer, [toggle(firstCell, 0, '☐')]);
  expect(result.diffs).toHaveLength(1);
  history.record(before);
  const after = { fileName, bytes: new Uint8Array(result.buffer) };
  const undone = history.undo(after)!;
  const redone = history.redo(undone)!;
  expect(undone).toEqual(before);
  expect(redone).toEqual(after);
  const inspect = async (bytes: Uint8Array) => validateDocument(await parseDocx(bytes, fileName), pack);
  const original = await inspect(undone.bytes);
  const edited = await inspect(redone.bytes);
  expect(original.diagnostics.filter((d) => d.code === 'CHECKBOX_UNSELECTED')).toHaveLength(2);
  expect(edited.diagnostics.filter((d) => d.code === 'CHECKBOX_UNSELECTED')).toMatchObject([{ coordinate: '正文第 1 段' }]);
  expect(edited.score).toBe(original.score + pack.scoring.warningPenalty);
});
