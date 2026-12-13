import { readFile } from 'node:fs/promises';
import { describe, expect, it } from 'vitest';
import { extractNoticeText } from '../src/core/noticeImport';
import { compileNoticeLocally, applyRuleChanges } from '../src/core/noticeCompiler';
import { buildRuleShareUrl, decodeRuleShare, encodeRuleShare } from '../src/core/ruleShare';
import { getDefaultPreset, getPresetById } from '../src/rules/presets';
import { SELECTION_NOTICE } from '../src/rules/demoNotices';
import { CHECKLIST_GROUPS, emptyChecklist } from '../src/core/noticeChecklist';

const library = 'public/notice-library/';
const base = getDefaultPreset();
const manifest: { notices: { scenario: string; filename: string; arcname: string; txt_arcname: string }[] } =
  JSON.parse(await readFile(library + 'notices_manifest.json', 'utf8'));
const categories = ['aid', 'scholarship', 'merit', 'party', 'graduate', 'internship', 'thesis', 'blind-review', 'academic'];

async function extract(path: string) {
  const file = new File([await readFile(path)], path.split('/').pop()!);
  const start = performance.now();
  const text = await extractNoticeText(file);
  return { text, ms: performance.now() - start };
}

describe('真实评选通知', () => {
  it.each(['机电原件', '脱敏节选'])('%s 保留申请与签字、项目截止、资格、电子版及两套装袋顺序', async (name) => {
    const text = name === '机电原件' ? (await extract('tests/fixtures/机电评选通知.docx')).text : SELECTION_NOTICE;
    const { checklist, changes } = compileNoticeLocally(text, base.pack);
    const { dates, eligibility, paper, electronic } = checklist;
    const shared = decodeRuleShare(encodeRuleShare({ ...base, presetId: base.id, label: '机电学院', checklist }));
    expect(changes.some(({ patch }) => patch.kind === 'dateFormat')).toBe(false);
    for (const value of ['申请时间：10月16日', '辅导员签名时间：10月17日', '评审会日期：10月17日', '公示日期：10月17日', '励志 · 材料上交截止日期：10月22日', '助学金 · 材料上交截止日期：10月23日']) expect(dates.join()).toContain(value);
    for (const value of ['前30%', '无挂科', '认定数据库', '二年级及以上', '专升本第二年', '不可兼得']) expect(eligibility.join()).toContain(value);
    expect(paper).toHaveLength(10);
    ['班级评审情况表', '一式两份', '个人申请书', '主干课程成绩表', '证书复印件', '公示照片'].forEach((term, i) => {
      expect(paper[i]).toContain(`励志 ${i + 1}.`);
      expect(paper[i]).toContain(term);
    });
    expect(paper[6]).toContain('助学金 1.');
    expect(electronic.join()).toMatch(/以班级的?名称命名/);
    expect(shared.checklist).toEqual(checklist);
  });

  it('清除断词、页码，区分表格格式和完整日期', () => {
    const compiled = compileNoticeLocally('机电学院\n出生年月统一用YYYY年MM月。申请时间：10 月\n— 2 —\n1 6 日。辅导员签字日期：2024 年 10 月 17 日。材料截止：10月22日17:30', base.pack);
    expect(compiled.publisher).toBe('机电学院');
    expect(compiled.changes.map((entry) => entry.patch)).toContainEqual({ kind: 'dateFormat', targetFormat: 'YYYY年MM月' });
    expect(compiled.checklist.dates).toEqual(['申请时间：10月16日', '辅导员签名时间：2024年10月17日', '材料上交截止日期：10月22日17:30']);
  });

  it('保留编号、学校代码及目录命名原文，不把它们错编为 Word 表名', () => {
    const { changes, checklist } = compileNoticeLocally([
      '审批表要命名为“编号-学生姓名”。以“10055_学号_姓名.pdf”命名。',
      '放入一个文件夹中，以“学号-姓名-学硕毕业材料”命名。',
      '出生年月写成\n“2024.9”式样。',
    ].join('\n'), base.pack);
    expect(changes.map((change) => change.patch)).toEqual([{ kind: 'dateFormat', targetFormat: 'YYYY.MM' }]);
    for (const item of ['编号-学生姓名', '10055_学号_姓名.pdf', '学号-姓名-学硕毕业材料']) expect(checklist.other.join()).toContain(item);
  });

  it('提取逗号后置的上报动作、并列时段和跨日班会，忽略署名日期', () => {
    const { dates } = compileNoticeLocally([
      '1.10月27日前，学院上报奖助学金汇总表。',
      '2.11月6日12：00前，上报纸质版材料。',
      '10月20日至10月23日期间，各班级必须召开班会。',
      '时间：3月29日下午1:30-4:30、3月30日上午8:30-11:30',
      '学院委员会\n2026年10月15日',
    ].join('\n'), base.pack).checklist;
    expect(dates).toEqual([
      '材料上交截止日期：10月27日', '材料上交截止日期：11月6日12：00', '班会时间：10月20日至10月23日',
      '工作时间：3月29日下午1:30-4:30', '工作时间：3月30日上午8:30-11:30',
    ]);
  });

  it('旧版本无清单仍可解码，显式点分可锁定，超长分享优先保留各维度首项', () => {
    const legacy = Buffer.from(JSON.stringify({ v: 1, p: base.id, n: '原学院', o: {} })).toString('base64url');
    expect(decodeRuleShare(legacy)).toMatchObject({ label: '原学院', pack: base.pack, checklist: undefined });
    const checklist = emptyChecklist();
    for (const { key } of CHECKLIST_GROUPS) checklist[key] = ['优先项', '优先项', ...Array.from({ length: 100 }, (_, i) => '测试'.repeat(35) + i)];
    const pack = applyRuleChanges(base.pack, compileNoticeLocally('出生日期统一使用 YYYY.MM 格式', base.pack).changes);
    const token = encodeRuleShare({ presetId: base.id, pack, checklist });
    expect(token.length).toBeLessThanOrEqual(1800);
    const decoded = decodeRuleShare(token);
    expect(decoded.pack.dates.locked).toBe(true);
    for (const { key } of CHECKLIST_GROUPS) expect(decoded.checklist![key].filter((value) => value === '优先项')).toHaveLength(1);
  });
});

it('9 场景 · 26 份文本与 26 份官方原件均能提取、编译并往返 #rule=', async () => {
  expect(manifest.notices).toHaveLength(26);
  expect(new Set(manifest.notices.map((item) => item.scenario)).size).toBe(9);
  const rows: string[] = [];
  for (const entry of manifest.notices) {
    const category = categories[Number(entry.scenario.slice(0, 2)) - 1];
    const preset = getPresetById(`cn-uni-${category}-v1`)!;
    const publisher = entry.filename.split('_')[0];
    const results: string[] = [];
    for (const path of [library + entry.txt_arcname, 'tests/fixtures/official-notices/' + entry.arcname]) {
      const { text, ms } = await extract(path);
      expect(text.length).toBeGreaterThan(20);
      const start = performance.now();
      const compiled = compileNoticeLocally(text, preset.pack);
      const elapsed = performance.now() - start;
      const { checklist, changes, suggestedPresetId } = compiled;
      const { dates, eligibility, electronic, paper, other } = checklist;
      const pack = applyRuleChanges(preset.pack, changes);
      const url = buildRuleShareUrl({ presetId: preset.id, pack, checklist, label: publisher }, 'https://uniform.pages.dev/');
      const hash = new URL(url).hash;
      const shared = decodeRuleShare(hash.slice(6));
      expect(shared.presetId).toBe(suggestedPresetId);
      expect(shared.label).toBe(publisher);
      expect(shared.pack).toEqual(pack);
      expect(Buffer.byteLength(url)).toBeLessThanOrEqual(1850);
      for (const { key } of CHECKLIST_GROUPS) {
        const sent = shared.checklist?.[key] ?? [];
        if (checklist[key].length) expect(sent[0]).toBe(checklist[key][0]);
        expect(sent.every((value) => checklist[key].includes(value))).toBe(true);
      }
      const hits = [changes.length, dates.length, eligibility.length, electronic.length + paper.length + other.length];
      results.push([getPresetById(suggestedPresetId ?? '')?.shortLabel ?? '未知', ms.toFixed(2), elapsed.toFixed(2), hits.join('/'), Buffer.byteLength(hash)].join(' '));
      expect.soft(suggestedPresetId, path).toBe(`cn-uni-${category}-v1`);
      if (Buffer.byteLength(text) > 60_000) expect.soft(elapsed, path).toBeLessThan(50);
    }
    rows.push(`${publisher} ${entry.filename.split('.').pop()} | ${results.join(' | ')}`);
  }
  console.log('发布方 原件类型 | 文本 / 原件分别为：场景 提取ms 编译ms 格/时/资/材 #rule=字节\n' + rows.join('\n'));
}, 60_000);
