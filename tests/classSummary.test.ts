import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { auditBatchCrossFiles, batchFixToZip, expandZip, inspectBatch } from '../src/core/batch';
import { buildClassArchive, buildClassSummaryCsv, buildPendingReminder, SUMMARY_FILE, summaryRows } from '../src/core/classSummary';
import { buildDemoDocx, CLASS_DEMO_ROSTER, DEMO_SAMPLES, generateClassDemo, generateDemoSample } from '../src/core/demoGenerator';
import { reconstructLinesFromOcr } from '../src/lib/ocrLayout';
import { buildRosterDiff, parseRosterText } from '../src/core/rosterDiff';
import { parseDocx, verifyPackage } from '../src/core/docxEngine';
import { parseRosterFromOcrText } from '../src/core/rosterOcr';
import { scholarshipRulePack as pack } from '../src/rules/scholarshipRulePack';

async function demo(index: number) {
  const { fileName, bytes } = await generateDemoSample(index);
  return { name: fileName, bytes };
}

describe('班委模拟包 · 国家奖学金', () => {
  const names = ['林清扬', '陆知行', '周予安', '陈思远', '唐小禾', '王雨欣', '李明轩', '赵文博'];
  const standardNames = names.map((name, i) => `${2024010101 + i}-${name}-国家奖学金申请表.docx`);

  it('八人七交，初审仅两份合规，损坏件按文件名对账，无撞号或雷同', async () => {
    const { files, roster } = await generateClassDemo();
    expect(CLASS_DEMO_ROSTER).toBe(names.map((name, i) => `${2024010101 + i} ${name}`).join('\n'));
    expect(roster).toBe(CLASS_DEMO_ROSTER);
    expect(parseRosterFromOcrText(roster)).toBe(CLASS_DEMO_ROSTER);
    expect(files).toHaveLength(7);
    for (const file of files.slice(0, 6)) expect(await verifyPackage(file.bytes), file.name).toEqual([]);
    const items = await inspectBatch(files, pack);
    const diff = buildRosterDiff(items, parseRosterText(roster));
    expect(diff).toMatchObject({ rosterSize: 8, duplicates: [], unexpected: [] });
    expect(diff.submittedPassed.map(row => row.entry.name)).toEqual(['林清扬', '周予安']);
    expect(diff.submittedNeedsFix.map(row => row.entry.name)).toEqual(['陆知行', '陈思远', '唐小禾', '王雨欣', '李明轩']);
    expect(diff.missing.map(row => row.name)).toEqual(['赵文博']);
    expect(auditBatchCrossFiles(items)).toEqual({ collisions: [], plagiarism: [] });

    const fixable = ['DATE_IRREGULAR', 'ETHNIC_MISSING_SUFFIX', 'FILE_NAME_INVALID'];
    expect(items.map(({ result }) => result!.diagnostics.filter(d => d.severity !== 'pass').map(d => d.code).sort()))
      .toEqual([[], fixable, [], fixable, ['CROSS_BIRTH_MISMATCH'], ['FIELD_REQUIRED'], ['INVALID_OOXML_ARCHIVE']]);
    expect(items.map(item => item.result?.autoFixableCount)).toEqual([0, 2, 0, 2, 0, 0, 0]);
    for (const i of [1, 3]) {
      expect(items[i].result?.fields.birthYearMonth.value).toContain('/');
      expect(items[i].result?.diagnostics.find(d => d.code === 'DATE_IRREGULAR')?.autoFixable).toBe(false);
    }
    expect(items[5].result?.fields.reason.value).toBe('');
    expect(items[6]).toMatchObject({ fileName: standardNames[6], parsed: null, formatIssue: { magic: 'unknown' } });
  });

  it('仅代修两份未改名材料，复检民族并保留出生具体日', async () => {
    const { files } = await generateClassDemo();
    const input = await inspectBatch(files, pack);
    const { zipBytes } = await batchFixToZip(input);
    const fixed = await expandZip(zipBytes);
    expect(fixed.map(file => file.name)).toEqual([standardNames[1], standardNames[3]]);
    for (const file of fixed) expect(await verifyPackage(file.bytes), file.name).toEqual([]);
    const items = await inspectBatch(fixed, pack);
    expect(items.map(({ result }) => [result?.score, result?.fields.ethnic.value, result?.fields.birthYearMonth.value]))
      .toEqual([[88, '汉族', '2005/9/15'], [88, '回族', '2004/11/8']]);
  });

  it('全班归档含六份合法文档与七行汇总，出生具体日待人工核对并纳入催改', async () => {
    const { files, roster } = await generateClassDemo();
    const archive = await buildClassArchive(await inspectBatch(files, pack), pack);
    expect(archive.count).toBe(6);
    const zip = await JSZip.loadAsync(archive.zipBytes);
    expect(Object.keys(zip.files).sort()).toEqual([...standardNames.slice(0, 6), SUMMARY_FILE].sort());
    for (const name of standardNames.slice(0, 6)) {
      expect(await verifyPackage(await zip.file(name)!.async('uint8array')), name).toEqual([]);
    }
    const csv = await zip.file(SUMMARY_FILE)!.async('string');
    expect(csv).toBe(archive.csv);
    const rows = csv.trimEnd().split('\r\n').slice(1);
    expect(rows).toHaveLength(7);
    for (const i of [1, 3]) {
      expect(rows[i]).toContain(`${files[i].name},${standardNames[i]},${names[i]},`);
      expect(rows[i]).toContain(`,${i === 1 ? '2005/9/15' : '2004/11/8'},`);
      expect(rows[i]).toContain(',64,88,2,需处理,');
      expect(rows[i]).toContain('出生年月」书写不规范');
    }
    expect(rows[4]).toContain('需处理,出生年月与身份证号矛盾');
    expect(rows[5]).toContain('需处理,「申请理由」未填写');
    expect(rows[6]).toContain('需补交,假 .docx');

    const diff = buildRosterDiff(archive.items, parseRosterText(roster));
    expect(diff.submittedPassed.map(row => row.entry.name)).toEqual([names[0], names[2]]);
    expect(diff.submittedNeedsFix.map(row => row.entry.name)).toEqual([names[1], ...names.slice(3, 7)]);
    expect(diff.missing.map(row => row.name)).toEqual(['赵文博']);
    const reminder = buildPendingReminder(archive.items, diff.missing);
    expect(reminder.count).toBe(6);
    for (const name of [names[1], ...names.slice(3)]) expect(reminder.message).toContain(`@${name}`);
  });
});

describe('全班上报与规范归档', () => {
  it('19 列、BOM、RFC 4180 转义及文本数字保护，普通外部公式不可执行', async () => {
    const rows = summaryRows(await inspectBatch([await demo(1)], pack));
    const fields = rows[0].item.result!.fields;
    rows[0].originalName = '=SUM(1,2)".docx';
    fields.idCard.value = '430626200509010397';
    fields.studentId.value = '12345678901234';
    fields.name.value = '@SUM(1)';
    fields.gender.value = '+1';
    fields.ethnic.value = '-2';
    fields.political.value = '001';
    const csv = buildClassSummaryCsv(rows);
    expect(csv.startsWith('\uFEFF序号')).toBe(true);
    expect(csv.split('\r\n')[0].split(',')).toHaveLength(19);
    for (const value of ['430626200509010397', '12345678901234', '13711223344', '001']) expect(csv).toContain(`"=""${value}"""`);
    expect(csv).toContain(`"'=SUM(1,2)"".docx"`);
    expect(csv).toContain(`'@SUM(1)`);
    expect(csv).toContain(`'+1,'-2`);
  });

  it('撞名不覆盖，已通过的原件也归档，附带修后复检 CSV 且逐份可再解析', async () => {
    const sample = await demo(1);
    const items = await inspectBatch([sample, sample, await demo(0)], pack);
    const result = await buildClassArchive(items, pack);
    const zip = await JSZip.loadAsync(result.zipBytes);
    const names = Object.keys(zip.files).filter(name => name.endsWith('.docx'));
    expect(names).toHaveLength(3);
    expect(names.some(name => name.endsWith('_重复2.docx'))).toBe(true);
    expect(await zip.file(SUMMARY_FILE)!.async('string')).toBe(result.csv);
    expect(result.csv).toContain('重名冲突');
    expect(result.csv).toContain('汉族,共青团员');
    expect(result.csv).toContain(',公共管理学院,公共管理2401班,');
    expect(result.csv).toContain(',52,88,3,需处理');
    for (const name of names) expect((await parseDocx(await zip.file(name)!.async('uint8array'), name)).tables.length).toBeGreaterThan(0);
    expect(items[0].result?.score).toBe(52);
  });

  it('只催代修后未解决的本人问题、假文件和缺交人', async () => {
    const input = await inspectBatch([await demo(1), await demo(2), { name: '王小明.docx', bytes: new Uint8Array(40) }], pack);
    const { items, count } = await buildClassArchive(input, pack);
    expect(count).toBe(2);
    const reminder = buildPendingReminder(items, [{ name: '唐小禾', studentId: '00123456', raw: '' }]);
    expect(reminder.count).toBe(4);
    expect(reminder.message).toContain('陆知行');
    expect(reminder.message).toContain('出生年月');
    expect(reminder.message).toContain('周予安');
    expect(reminder.message).toContain('王小明');
    expect(reminder.message).toContain('唐小禾');
  });

  it('同名不同学号的缺交人逐个保留，重复文件的待办只计一次', async () => {
    const item = await demo(2);
    const items = await inspectBatch([item, item], pack);
    const roster = parseRosterText('2024010103 周予安\n2024010125 周予安\n2024010126 周予安');
    const { missing } = buildRosterDiff(items, roster);
    const reminder = buildPendingReminder(items, missing);
    expect(reminder.count).toBe(3);
    expect(reminder.message.match(/缺交/g)).toHaveLength(2);
    expect(reminder.message).toContain('0125');
    expect(reminder.message).toContain('0126');
    expect(reminder.message).not.toContain('2024010125');
  });

  it('归档复检保留全班学号位数异常，汇总和催改一致', async () => {
    const spec = DEMO_SAMPLES[0].spec;
    const studentId = '202401010190';
    const name = `${studentId}-林清扬-国家奖学金申请表.docx`;
    const bytes = await buildDemoDocx({ ...spec, fileName: name, values: { ...spec.values, studentId } });
    const batch = await inspectBatch([await demo(1), await demo(2), { name, bytes }], pack);
    expect(buildPendingReminder(batch, []).message).toContain('全班主流');
    const archive = await buildClassArchive(batch, pack);
    expect(archive.csv).toContain('全班主流');
    expect(buildPendingReminder(archive.items, []).message).toContain('全班主流');
  });

  it('名单保留 OCR 行列边界，分离序号和学号，支持一行多人并排', () => {
    const text = reconstructLinesFromOcr(['序号 学号 姓名 性别 班级', '1 2024010102 陆知行 男 会计一班'].flatMap((line, row) =>
      line.split(' ').map((text, col) => ({ text, frame: { left: col * 140, top: row * 50, width: 100, height: 20 } }))), 'roster');
    expect(parseRosterFromOcrText(text)).toBe('2024010102 陆知行');
    expect(parseRosterFromOcrText('学号 姓名 学号 姓名\n2024010102 陆知行 2024010103 周予安\n李华 陈颖'))
      .toBe('2024010102 陆知行\n2024010103 周予安\n李华\n陈颖');
    expect(parseRosterFromOcrText('姓名 学号 电话\n张三 2024010102 13711223344')).toBe('2024010102 张三');
  });

  it('名单 OCR 识别多列、逆序、全角与纯姓名，跳过表头和班级', () => {
    expect(parseRosterFromOcrText('序号 学号 姓名 性别 班级\n01 ００１２３４ 张三 男 计科一班\n2|李四|12345678901234|软件二班\n姓名\n陆 知 行\n王小明\n班级\n合计 4人'))
      .toBe('001234 张三\n12345678901234 李四\n陆知行\n王小明');
  });
});
