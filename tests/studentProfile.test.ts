import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { describe, expect, it } from 'vitest';
import { generateDemoSample } from '../src/core/demoGenerator';
import { applyCellEditsLosslessDetailed, parseDocx, rebuildDocx, setCellText, verifyPackage } from '../src/core/docxEngine';
import { diffsOf, DocumentHistory } from '../src/core/history';
import { fixDocument, inspectBytes } from '../src/core/pipeline';
import { checkIdCard } from '../src/core/ruleEngine';
import { cleanProfile, DEMO_PROFILE, extractProfile, profileCells, profileEdits, type StudentProfile } from '../src/core/studentProfile';
import { scholarshipRulePack as pack } from '../src/rules/scholarshipRulePack';

const profile: StudentProfile = {
  name: '叶清禾', gender: '女', ethnic: '汉族', political: '共青团员', studentId: '001234567890',
  idCard: '430626200509010397', phone: '13711223344', birthYearMonth: '2005.09', enrollmentDate: '2023.09', college: '外语学院', className: '外语一班',
};
const samples = [
  '03_评优评先/上海_上海市普通高等学校优秀毕业生登记表.docx',
  '04_入党推优/苏州大学_团组织推优审核表.docx',
  '06_毕业实习与大创/东华理工大学_毕业实习鉴定表.docx',
  '07_毕业论文流程/南京大学_硕士学位论文答辩申请表.docx',
  '08_盲审脱敏与送审/上海交通大学_博士学位论文免送双盲评审个人申请表.docx',
  '09_教务与学籍异动/上海中医药大学_研究生学籍异动申请表.docx',
  '02_奖助学金/常州大学_江苏省家庭经济困难学生认定暨国家教育资助申请表.docx',
  '06_毕业实习与大创/大连民族大学_大学生创新创业训练计划项目申报书.docx',
];
const read = (file: string) => new Uint8Array(readFileSync(join('public/template-library', file)));

describe('本次逐格改动明细', () => {
  it('自动修复民族、政治面貌和文件名，保留出生具体日且复检后无重复改动', async () => {
    const { bytes, fileName } = await generateDemoSample(1);
    const { parsed, result } = await inspectBytes(bytes, fileName, pack);
    const fixed = await fixDocument(parsed, result);
    const after = await inspectBytes(fixed.bytes, fixed.fileName, pack);
    expect([result.score, after.result.score]).toEqual([52, 88]);
    expect(after.result.fields.birthYearMonth.value).toBe('2005/9/15');
    expect(after.result.diagnostics.find(d => d.code === 'DATE_IRREGULAR')?.autoFixable).toBe(false);
    expect(diffsOf(fixed.applied)).toEqual([
      { source: '自动修复', field: '民族', coordinate: 'Table 1 · R1C8', before: '汉', after: '汉族' },
      { source: '自动修复', field: '政治面貌', coordinate: 'Table 1 · R2C4', before: '团员', after: '共青团员' },
      { source: '自动修复', field: '文件命名', coordinate: '', before: fileName, after: fixed.fileName },
    ]);
    expect(diffsOf((await fixDocument(after.parsed, after.result)).applied)).toEqual([]);
  });

  it('演示档案 11 项有效，分次预填只记本次空格，撤销与重做同步切换明细', async () => {
    expect(Object.keys(cleanProfile(DEMO_PROFILE))).toHaveLength(11);
    expect(checkIdCard(DEMO_PROFILE.idCard, pack)).toMatchObject({ valid: true, gender: DEMO_PROFILE.gender, birth: DEMO_PROFILE.birthYearMonth });
    const fileName = samples[2];
    const bytes = read(fileName);
    const cells = profileCells(await parseDocx(bytes, fileName));
    const first = await applyCellEditsLosslessDetailed(bytes.buffer, profileEdits(cells, { name: DEMO_PROFILE.name }));
    const second = await applyCellEditsLosslessDetailed(first.buffer, profileEdits(cells, DEMO_PROFILE));
    expect(first.diffs).toEqual([{ source: '档案预填', field: '姓名', coordinate: 'Table 1 · R1C2', before: '', after: '陆知行' }]);
    expect(second.diffs).toEqual([{ source: '档案预填', field: '学号', coordinate: 'Table 1 · R1C9', before: '', after: '2024010102' }]);
    const history = new DocumentHistory();
    history.record({ fileName, bytes });
    history.record({ fileName, bytes: new Uint8Array(first.buffer), change: { diffs: first.diffs } });
    const previous = history.undo({ fileName, bytes: new Uint8Array(second.buffer), change: { diffs: second.diffs } })!;
    expect(previous.change?.diffs).toEqual(first.diffs);
    expect(history.redo(previous)?.change?.diffs).toEqual(second.diffs);
  });
});

describe('仅本机个人档案', () => {
  it('只保留 11 个允许的字段，过滤申请理由与非法控制字符', () => {
    expect(cleanProfile({ ...profile, name: ' 叶清\x01禾 ', ...{ reason: '申请理由' } })).toEqual(profile);
  });
  it('只提取已填的基础格，不自动覆盖姓名，过期坐标写回时也复核原文', async () => {
    const { bytes, fileName } = await generateDemoSample(1);
    const parsed = await parseDocx(bytes, fileName);
    const cells = profileCells(parsed);
    expect(extractProfile(cells)).toMatchObject({ name: '陆知行', phone: '13711223344' });
    expect(profileEdits(cells, profile).some(edit => edit.label === '姓名')).toBe(false);
    const { tableIndex, cell } = cells.find(item => item.key === 'name')!;
    const outcome = await applyCellEditsLosslessDetailed(new Uint8Array(bytes).buffer, [
      { tableIndex, row: cell.row, col: cell.col, label: '姓名', newValue: '叶清禾', source: '档案预填' },
    ]);
    expect(outcome.diffs).toHaveLength(0);
    expect(extractProfile(profileCells(await parseDocx(outcome.buffer, fileName))).name).toBe('陆知行');
  });
  it('排除模糊、重复、他人联系方式与意见/申请理由栏的标签', async () => {
    const file = samples[3];
    const doc = await parseDocx(read(file), file);
    expect(profileEdits(profileCells(doc), profile).map(edit => edit.label)).not.toContain('联系电话');
    const rows = doc.tables[0].rows;
    for (const text of ['导师姓名', '姓名（意见）', '申请理由', '学院意见', '学号']) {
      setCellText(rows[0][0].tc, text);
      const parsed = await parseDocx(await rebuildDocx(doc), file);
      expect(profileEdits(profileCells(parsed), profile).some(edit => edit.row === 1 && edit.col === rows[0][1].col)).toBe(false);
    }
  });
  it('身份证号码逐位分格时不把整串号码写进第一格', async () => {
    const file = samples[0];
    const parsed = await parseDocx(read(file), file);
    const numberRow = parsed.tables[0].rows.find(row => row[0].text === '身份证号码')!;
    expect(numberRow).toHaveLength(19);
    expect(profileEdits(profileCells(parsed), { idCard: profile.idCard })).toEqual([]);
  });
  it('从真实样表提取时跳过填写说明、占位年月和未选的多项文本', async () => {
    const file = '02_奖助学金/杭州师范大学_本专科生国家奖学金申请审批表样表.docx';
    const parsed = await parseDocx(read(file), file);
    expect(extractProfile(profileCells(parsed))).toEqual({});
  });
  it('整次预填为一帧，撤销恢复原始字节，重做恢复内容与标记', async () => {
    const fileName = samples[2];
    const bytes = read(fileName);
    const edits = profileEdits(profileCells(await parseDocx(bytes, fileName)), profile);
    const result = await applyCellEditsLosslessDetailed(bytes.buffer, edits);
    const history = new DocumentHistory();
    history.record({ fileName, bytes });
    const filled = { fileName, bytes: new Uint8Array(result.buffer), profileKeys: edits.map(edit => `${edit.tableIndex}:${edit.row}:${edit.col}`) };
    const restored = history.undo(filled)!;
    expect(restored.bytes).toEqual(bytes);
    expect(restored.profileKeys).toBeUndefined();
    const redone = history.redo(restored)!;
    expect(redone.profileKeys).toEqual(filled.profileKeys);
    expect(extractProfile(profileCells(await parseDocx(redone.bytes, fileName)))).toMatchObject({ name: profile.name, studentId: profile.studentId });
  });
  it('保留 Office 占位区原始字节，仍拒绝未声明的非填充数据', async () => {
    const file = samples[6];
    const bytes = read(file);
    const original = await parseDocx(bytes, file);
    const part = '[trash]/0000.dat';
    const outcome = await applyCellEditsLosslessDetailed(bytes.buffer, profileEdits(profileCells(original), profile));
    const after = await parseDocx(outcome.buffer, file);
    expect(await after.zip.file(part)!.async('uint8array')).toEqual(await original.zip.file(part)!.async('uint8array'));
    after.zip.file(part, 'undeclared data');
    expect(await verifyPackage(await rebuildDocx(after))).toContain(`[Content_Types].xml 未声明部件 ${part}`);
  });
  it.each(samples)('原件预填后二次解析，未选中格内容与结构不变 %s', async file => {
    const bytes = read(file);
    const before = await parseDocx(bytes, file);
    const edits = profileEdits(profileCells(before), profile);
    expect(edits.length).toBeGreaterThan(0);
    const outcome = await applyCellEditsLosslessDetailed(bytes.buffer, edits);
    expect(outcome.diffs).toHaveLength(edits.length);
    expect(await verifyPackage(new Uint8Array(outcome.buffer))).toEqual([]);
    const after = await parseDocx(outcome.buffer, file);
    expect(after.tables.length).toBe(before.tables.length);
    for (const [i, table] of before.tables.entries()) {
      const expected = table.rows.map(row => row.map(cell => edits.find(edit => edit.tableIndex === table.index && edit.row === cell.row && edit.col === cell.col)?.newValue ?? cell.text));
      expect(after.tables[i].rows.map(row => row.map(cell => cell.text))).toEqual(expected);
    }
    expect(profileEdits(profileCells(after), profile)).toHaveLength(0);
  });
});
