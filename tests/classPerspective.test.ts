import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { buildRejectMessage, classPerspective, collectBatchFiles, computeStats, crossFileMembersOf, inspectBatch, isBatchJunk, type BatchItem } from '../src/core/batch';
import { detectCaliberOutliers, detectStudentIdOutliers, reviewReminder } from '../src/core/classPerspective';
import { studentIdEvidenceLabel, structureEvidenceLabel, visibleBatchItems } from '../src/components/BatchWorkspace';
import { auditCrossFiles, denoiseForSimilarity, sharedTextRanges, trigramSet, type CrossFileMember } from '../src/core/crossFileAudit';
import { buildDemoDocx, DEMO_SAMPLES, generateClassDemo } from '../src/core/demoGenerator';
import { buildRosterDiff, findDuplicates, parseRosterText } from '../src/core/rosterDiff';
import type { LibraryManifest } from '../src/core/templateLibrary';
import { getPresetById } from '../src/rules/presets';
import { scholarshipRulePack as pack } from '../src/rules/scholarshipRulePack';

const junk = ['~$王小明.docx', '__MACOSX/子目录/王小明.docx', '._副本.docx', '.DS_Store', 'Thumbs.db'];
const empty = new Uint8Array();

describe('班委材料静默过滤', () => {
  it('直接拖入时在读文件前过滤，保留相近但合法的普通文件名', async () => {
    const lock = new File([], '~$临时.zip');
    lock.arrayBuffer = () => { throw new Error('不应读取锁文件'); };
    const names = ['副本~$张三.docx', '资料__MACOSX.docx', 'Thumbs.db.docx'];
    const result = await collectBatchFiles([lock, ...[...junk, ...names].map(name => ({ name, bytes: empty }))]);
    expect(result.skipped).toEqual([lock.name, ...junk]);
    expect(result.files.map(f => f.name)).toEqual(names);
    expect(isBatchJunk('一班\\__MACOSX\\旧表.DOCX')).toBe(true);
    expect(await inspectBatch(junk.map(name => ({ name, bytes: empty })), pack)).toEqual([]);
  });

  it('ZIP 只计文件不计目录，旧版、PDF 保留，催改仅指向真正的伪 DOCX', async () => {
    const zip = new JSZip();
    for (const name of junk) zip.file(`一班/${name}`, 'junk');
    zip.file('一班/李明.docx', 'bad').file('说明.txt', '').file('旧版.doc', '').file('终稿.pdf', '');
    const { files, skipped } = await collectBatchFiles([{ name: '班级.zip', bytes: await zip.generateAsync({ type: 'uint8array' }) }]);
    expect(skipped.sort()).toEqual(junk.map(name => `一班/${name}`).sort());
    expect(files.map(f => f.name).sort()).toEqual(['旧版.doc', '李明.docx', '终稿.pdf'].sort());
    const items = await inspectBatch(files.filter(f => f.name.endsWith('.docx')), pack);
    expect(computeStats(items)).toMatchObject({ total: 1, rejected: 1 });
    expect(buildRejectMessage(items)).toContain('@李明');
    expect(buildRejectMessage(items)).not.toContain('王小明');
    expect(crossFileMembersOf(items)).toEqual([]);
  });
});

function student(i: number) {
  return { id: String(i), name: `同学${i}`, fileName: `表${i}.docx` };
}

function perspectiveItem(i: number, studentId: string, rowCount: number, columnCount: number): BatchItem {
  return {
    ...student(i), bytes: empty, error: null, formatIssue: null, fixed: null, readOnly: false, pdf: null,
    result: { fields: { name: { value: `同学${i}` }, studentId: { value: studentId } }, passed: i === 1 },
    parsed: {
      paragraphs: ['2025—2026 学年国家助学金申请表'],
      tables: [{ rows: Array.from({ length: rowCount }, () => []), columnCount }],
    },
  } as unknown as BatchItem;
}

function vote(...values: string[]) {
  return detectCaliberOutliers(values.map((college, i) => ({ ...student(i), values: { college } })));
}

describe('学号与表格结构横向透视', () => {
  it('三份有效学号中两份主流长度，汇总仅显示离群成员且提醒不泄漏号码', () => {
    const items = [
      perspectiveItem(0, '202401010101', 8, 9),
      perspectiveItem(1, '202401010102', 8, 9),
      perspectiveItem(2, '20240101010102', 8, 9),
    ];
    const audit = classPerspective(items);
    expect(audit.studentIds).toMatchObject([{
      kind: 'length', majorityLength: 12, majorityCount: 2, sampleCount: 3,
      students: [student(2)],
    }]);
    expect(audit.studentIds.map(group => group.kind)).toEqual(['length']);
    expect(reviewReminder([], [], audit.studentIds)).not.toContain('202401');
    expect(studentIdEvidenceLabel(audit.studentIds[0])).toBe('学号长度异常 · 12 位为主流（2/3，66.7%）vs 1 项离群待核对');
    expect(studentIdEvidenceLabel(audit.studentIds[0])).not.toMatch(/202401|同学2/);
  });

  it('同标题三份材料中两份 9x7 主流，识别 9x9 跑版并筛出异常文件', () => {
    const items = [
      perspectiveItem(0, '2024010101', 9, 7),
      perspectiveItem(1, '2024010102', 9, 7),
      perspectiveItem(2, '2024010103', 9, 9),
    ];
    const audit = classPerspective(items);
    expect(audit.structures).toMatchObject([{
      title: '2025-2026学年国家助学金申请表', majoritySignature: '9x7',
      majorityCount: 2, sampleCount: 3,
      outliers: [{ signature: '9x9', students: [student(2)] }],
    }]);
    expect(reviewReminder([], [], [], audit.structures)).toContain('表格结构');
    const evidence = structureEvidenceLabel({
      ...audit.structures[0],
      outliers: [{
        ...audit.structures[0].outliers[0],
        signature: '9x9',
        clues: ['第3行「年级」拆格（年｜级｜空白）', '第5行「学院学院（系）」粘连'],
      }],
    });
    expect(evidence).toEqual({
      summary: '「2025-2026学年国家助学金申请表」结构异常 · 主流 9×7（2 份） vs 9×9（1 份离群）',
      clues: ['第3行「年级」拆格（年｜级｜空白）', '第5行「学院学院（系）」粘连'],
    });
    expect(JSON.stringify(evidence)).not.toMatch(/202401|同学2/);
    expect(visibleBatchItems(items, undefined, 'failed').map(item => item.id)).toEqual(['0', '2']);
    expect(visibleBatchItems(items, ['2'], 'all').map(item => item.id)).toEqual(['2']);
  });

  it('长度无唯一主流时不报异常', () => {
    expect(detectStudentIdOutliers([
      '2024010101', '202401010', '2024010102', '202401010',
    ].map((studentId, i) => ({ ...student(i), studentId })))).toEqual([]);
  });

  it('前缀离群只在至少五份且有清晰主流时提示', () => {
    const members = [
      '2024010101', '2024010102', '2024010103', '2024010104', '2025990105',
    ].map((studentId, i) => ({ ...student(i), studentId }));
    expect(detectStudentIdOutliers(members)).toMatchObject([
      { kind: 'prefix', majorityCount: 4, sampleCount: 5, students: [student(4)] },
    ]);
    expect(detectStudentIdOutliers(members.slice(0, 3))).toEqual([]);
  });
});

describe('各栏独立投票', () => {
  it('小样本、全体一致、平票、最高占比低于 60% 均不提示', () => {
    expect(vote('甲', '乙', '', '')).toEqual([]);
    expect(vote('甲', '甲', '甲')).toEqual([]);
    expect(vote('甲', '乙', '甲', '乙')).toEqual([]);
    expect(vote('甲', '甲', '甲', '甲', '乙', '乙', '丙')).toEqual([]);
  });

  it('三份有效样本即可触发，不将空白计入分母', () => {
    expect(vote('', '乙', '甲', '甲', '')).toEqual([{
      key: 'college', fieldName: '学院全称', majorityValue: '甲', majorityCount: 2, sampleCount: 3,
      outliers: [{ value: '乙', students: [student(1)] }],
    }]);
  });

  it('恰好 60% 时分离不同写法，保留同一写法的全部文件标识', () => {
    const group = vote('甲', '乙', '甲', '丙', '甲', '乙', '甲', '丙', '甲', '甲')[0];
    expect(group).toMatchObject({ majorityCount: 6, sampleCount: 10, outliers: [
      { value: '乙', students: [student(1), student(5)] }, { value: '丙', students: [student(3), student(7)] },
    ] });
  });

  it('从真实表格提取专业、班级、排名分母、总人数、必修课门数和独立长文', async () => {
    const text = '独立完成实训车间测绘并记录每次测量误差。'.repeat(5);
    const bytes = await buildDemoDocx({ ...DEMO_SAMPLES[0].spec, extraRows: [
      { label: '专业名称', value: '机械 工程' }, { label: '班级名称', value: '机械２４０１班' },
      { label: '专业成绩排名', value: '第3名／120人' }, { label: '班级总人数', value: '０３８人' },
      { label: '专业/班级总人数', value: '120' }, { label: '必修课总门数（门）', value: '18门' },
      { label: '自我鉴定', value: text }, { label: '个人总结', value: `${text}下学期继续。` },
    ] });
    const [member] = crossFileMembersOf(await inspectBatch([{ name: '张三.docx', bytes }], pack));
    expect(member.values).toMatchObject({ major: '机械工程', className: '机械2401班', majorSize: '120', classSize: '38', totalStudents: '120', requiredCourses: '18' });
    expect(member.longTexts).toEqual(expect.arrayContaining([{ label: '自我鉴定', text }, { label: '个人总结', text: `${text}下学期继续。` }]));
    const variations = Object.fromEntries(Object.keys(member.values).map(key => [key, '不同']));
    const groups = detectCaliberOutliers([member, { ...student(1), values: member.values }, { ...student(2), values: variations }]);
    expect(groups.map(g => g.key).sort()).toEqual(Object.keys(member.values).sort());
  });
});

const sequence = (length: number, start = 0x5200) => Array.from({ length }, (_, i) => String.fromCharCode(start + i)).join('');
function compare(a: string[], b: string[]) {
  const members: CrossFileMember[] = [a, b].map((texts, i) => ({
    ...student(i), idCard: '', studentId: '', phone: '', reasonText: '',
    longTexts: texts.map((text, j) => ({ text, label: ['申请理由', '个人总结', '自我鉴定'][j] })),
  }));
  return auditCrossFiles(members, { includePartial: false }).plagiarism;
}

describe('班级中文 3-gram Jaccard', () => {
  it('以去套话、去空白标点后的单栏 60 字为界，不能拼接两个短栏', () => {
    const short = `尊敬的学院领导：\n${sequence(59)}。特此申请！`;
    expect(denoiseForSimilarity(short)).toBe(sequence(59));
    expect(compare([short, short], [short, short])).toEqual([]);
    expect(compare([sequence(60)], [sequence(60)])).toHaveLength(1);
    expect([...trigramSet('一二三，一二三')]).toEqual(['一二三', '二三一', '三一二']);
  });

  it('交集 72、并集 100 精确命中，低于 72% 即使有连续大段重合也不报', () => {
    const shared = sequence(74);
    const left = shared + sequence(14, 0x6100);
    const right = shared + sequence(14, 0x7100);
    expect(compare([left], [right])).toMatchObject([{ similarity: 0.72, matchedSnippet: shared }]);
    expect(compare([left], [`${right}尾`])).toEqual([]);
  });

  it('只保留文件对中最相似的一对长文及两侧原文、标签', () => {
    const body = sequence(100);
    const pairs = compare([body + '修改', body], [body + '终稿', '', body]);
    expect(pairs).toMatchObject([{ similarity: 1, a: { label: '个人总结', text: body }, b: { label: '自我鉴定', text: body } }]);
  });

  it('相同片段映射回原文坐标，保留标点且不高亮称呼和套话', () => {
    const original = '尊敬的老师：改进夹具，提升效率。特此申请。整理实验数据！';
    const ranges = sharedTextRanges(original, '改进夹具提升效率。整理实验数据');
    expect(ranges.map(({ start, end }) => original.slice(start, end))).toEqual(['改进夹具，提升效率', '整理实验数据']);
  });
});

describe('疑似一人多版本', () => {
  it('按学号或姓名匹配，支持只有一项的版本，忽略空值与占位符', () => {
    const refs = [['Ａ１２３４５', ''], ['', '张 三'], ['a12345', '张三'], ['123456', '李四'], ['987654', '李四'], ['', ''], ['—', '未填'], ['', '未填']]
      .map(([studentId, name], i) => ({ ...student(i), name, studentId, passed: true, issueCount: 0 }));
    expect(findDuplicates(refs).map(group => group.ids)).toEqual([['0', '1', '2'], ['3', '4']]);
  });

  it('表内缺失身份时仍能从两个版本的文件名归组', async () => {
    const files = ['张三-申请表.docx', '张三-申请表(最终版).docx', '李明-申请表.docx'];
    const items = await inspectBatch(files.map(name => ({ name, bytes: empty })), pack);
    expect(buildRosterDiff(items, []).duplicates).toMatchObject([{ name: '张三', fileNames: files.slice(0, 2) }]);
  });

  it('不同目录同名文件按提交 ID 区分，同一学生在名册里只算一次', async () => {
    const bytes = await buildDemoDocx(DEMO_SAMPLES[0].spec);
    const items = await inspectBatch(['申请表.docx', '申请表.docx'].map(name => ({ name, bytes })), pack);
    const diff = buildRosterDiff(items, parseRosterText(DEMO_SAMPLES[0].spec.values.name));
    expect(diff.duplicates).toMatchObject([{ ids: items.map(item => item.id), fileNames: ['申请表.docx', '申请表.docx'] }]);
    expect(diff.unexpected).toHaveLength(1);
    expect(diff.missing).toEqual([]);
  });
});

it('90 份原始空表按场景及混合批审，校名、填表说明和样例身份不产生横向预警', async () => {
  const root = 'public/template-library';
  const manifest: LibraryManifest = JSON.parse(readFileSync(join(root, 'uniform_9scenarios_manifest.json'), 'utf8'));
  const presets = ['aid', 'scholarship', 'merit', 'party', 'graduate', 'internship', 'thesis', 'blind-review', 'academic'];
  const all = [];
  for (const [i, preset] of presets.entries()) {
    const files = manifest.templates.filter(t => Number(t.scenario.slice(0, 2)) === i + 1)
      .map(t => ({ name: t.filename, bytes: readFileSync(join(root, t.arcname)) }));
    const items = await inspectBatch(files, getPresetById(`cn-uni-${preset}-v1`)!.pack);
    expect(crossFileMembersOf(items)).toHaveLength(files.length);
    expect(classPerspective(items), preset).toMatchObject({ calibers: [], plagiarism: [], collisions: [], studentIds: [], structures: [] });
    expect(buildRosterDiff(items, []).duplicates, preset).toEqual([]);
    all.push(...items);
  }
  expect(all).toHaveLength(90);
  expect(classPerspective(all)).toMatchObject({ calibers: [], plagiarism: [], collisions: [], studentIds: [], structures: [] });
  expect(buildRosterDiff(all, []).duplicates).toEqual([]);
}, 30_000);

it('升级样表包保留七份原场景、一个缺交、一份锁文件、一处简称和一对高雷同', async () => {
  const demo = await generateClassDemo('perspective');
  const { files, skipped } = await collectBatchFiles(demo.files);
  const items = await inspectBatch(files, pack);
  expect(skipped).toEqual(['~$陆知行-奖学金申请表.docx']);
  expect(computeStats(items)).toMatchObject({ total: 7, passed: 2, rejected: 5 });
  expect(items.filter(i => i.formatIssue)).toHaveLength(1);
  expect(buildRosterDiff(items, parseRosterText(demo.roster)).missing).toMatchObject([{ name: '赵文博' }]);
  const { calibers, plagiarism } = classPerspective(items);
  expect(calibers).toMatchObject([{ majorityValue: '机电工程学院', majorityCount: 5, sampleCount: 6,
    outliers: [{ value: '机电学院', students: [{ name: '陆知行' }] }] }]);
  expect(plagiarism).toMatchObject([{ a: { name: '林清扬' }, b: { name: '周予安' } }]);
  expect(plagiarism[0].similarity).toBeGreaterThan(0.8);
  expect(reviewReminder([], [])).toBe('');
  expect(reviewReminder(calibers, [])).toContain('@陆知行');
  expect(reviewReminder([], plagiarism)).toContain('统一模板内容可忽略');
});
