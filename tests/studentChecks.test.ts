import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { generateV151DemoSample } from '../src/core/demoGenerator';
import { parseDocx } from '../src/core/docxEngine';
import { checkIdCard } from '../src/core/ruleEngine';
import { studentChecks } from '../src/core/studentChecks';
import type { LibraryManifest } from '../src/core/templateLibrary';
import { getPresetById, SCENARIO_PRESETS } from '../src/rules/presets';
import type { ParsedDocx, RulePack } from '../src/types';

const award = getPresetById('cn-uni-scholarship-v1')!.pack;
const party = getPresetById('cn-uni-party-v1')!.pack;
const aid = getPresetById('cn-uni-aid-v1')!.pack;
const merit = getPresetById('cn-uni-merit-v1')!.pack;
const national = '本专科生国家奖学金申请审批表';
const encouragement = '国家励志奖学金申请表';

// 通过真实解析器构造逻辑坐标、段落与表格顺序。文件名不携带任何场景信息。
async function form(...blocks: (string | string[][])[]) {
  const paragraph = (s: string) => `<w:p><w:r><w:t>${s.replaceAll('&', '&amp;').replaceAll('<', '&lt;')}</w:t></w:r></w:p>`;
  const body = blocks.map((block) => {
    if (typeof block === 'string') return paragraph(block);
    const width = Math.max(...block.map((r) => r.length));
    const grid = '<w:gridCol w:w="1500"/>'.repeat(width);
    const rows = block.map((row) => {
      const cells = Array.from({ length: width }, (_, c) =>
        `<w:tc><w:tcPr><w:tcW w:w="1500" w:type="dxa"/></w:tcPr>${(row[c] ?? '').split('\n').map(paragraph).join('')}</w:tc>`);
      return `<w:tr>${cells.join('')}</w:tr>`;
    });
    return `<w:tbl><w:tblGrid>${grid}</w:tblGrid>${rows.join('')}</w:tbl>`;
  }).join('');
  const zip = new JSZip();
  zip.file('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>');
  zip.file('word/document.xml', `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${body}</w:body></w:document>`);
  return parseDocx(await zip.generateAsync({ type: 'uint8array' }), '材料.docx');
}

function check(parsed: ParsedDocx, pack: RulePack = award) {
  return studentChecks(parsed, pack, (id) => checkIdCard(id, pack).valid);
}

describe('成绩和综测排名', () => {
  it('国奖学习情况两行中独立校验成绩、同列综排和同格必修课门数', async () => {
    const study = async ({ grade = 2, assessment = 2, passed = 21 } = {}) => check(await form(national, [
      ['学习情况', `成绩排名： ${grade} / 57（名次/总人数）`, '实行综合考评排名：是☑；否□'],
      ['', `必修课21门，其中及格以上${passed}门`, `如是，排名： ${assessment}  / 57  （名次/总人数）`],
    ]));
    expect(await study()).toEqual([]);
    expect(await study({ grade: 6 })).toMatchObject([{
      code: 'RANK_PERCENT_EXCEEDED', title: '成绩排名', coordinate: 'Table 1 · R1C2', originalValue: '6/57',
    }]);
    expect(await study({ assessment: 6 })).toMatchObject([{
      code: 'RANK_PERCENT_EXCEEDED', title: '综合测评排名', coordinate: 'Table 1 · R2C3', originalValue: '6/57',
    }]);
    expect(await study({ assessment: 58 })).toMatchObject([{
      code: 'RANK_INVALID', title: '综合测评排名', coordinate: 'Table 1 · R2C3', originalValue: '58/57',
    }]);
    expect(await study({ passed: 20 })).toMatchObject([{
      code: 'COURSE_NOT_PASSED', coordinate: 'Table 1 · R2C2', evidence: { text: '及格以上 20 门 < 必修课 21 门' },
    }]);
    expect(await study({ passed: 22 })).toMatchObject([{
      code: 'COURSE_COUNT_INVALID', coordinate: 'Table 1 · R2C2', evidence: { text: '及格以上 22 门 > 必修课 21 门' },
    }]);
  });

  it('国奖按分数严格比较，只对展示值舍入，定位到填值格', async () => {
    const issues = check(await form(national, [
      ['学习情况', '成绩排名', '５ ／ ４９（名次/总人数）'],
      ['综测排名：5/50', '综合测评排名：4/49'],
    ]));
    expect(issues).toMatchObject([{
      code: 'RANK_PERCENT_EXCEEDED', severity: 'error', autoFixable: false,
      coordinate: 'Table 1 · R1C3', location: { tableIndex: 1, row: 1, col: 3 },
      evidence: { type: 'formula', text: '5 ÷ 49 = 10.20% > 10.00%' },
    }]);
    expect(issues[0]).not.toHaveProperty('id');
    const close = check(await form([['综测排名/总人数（百分比）', '1000/9999'], ['成绩排名：1000/10001']]));
    expect(close).toHaveLength(1);
    expect(close[0].evidence?.text).not.toContain('10.00% > 10.00%');
  });

  it('同格多排名、分格名次/总人数和综合考评续格各自识别', async () => {
    const issues = check(await form(national, [
      ['成绩排名：5/49；综合测评排名：6/49'],
      ['学习成绩专业排名', '5', '/', '49'],
      ['上学年综合素质测评排名（名次/总人数）', '6/49'],
      ['学习情况', '实行综合考评排名：是☑；否□'],
      ['', '如是，排名：8/49（名次/总人数）'],
    ]));
    expect(issues.map((d) => d.evidence?.text.split(' = ')[0])).toEqual(['5 ÷ 49', '6 ÷ 49', '5 ÷ 49', '6 ÷ 49', '8 ÷ 49']);
  });

  it('励志、普通评优不默认套国奖线，名次和总人数必须合理', async () => {
    const rows = [['成绩排名：11/50'], ['综测排名', '51/50'], ['成绩排名：0/50'], ['综合测评排名：5/0']];
    for (const [title, pack] of [[encouragement, award], ['三好学生评选表', merit]] as const) {
      const issues = check(await form(title, rows), pack);
      expect(issues.map((d) => d.code)).toEqual(Array(3).fill('RANK_INVALID'));
      expect(issues.every((d) => d.severity === 'error')).toBe(true);
    }
    expect(check(await form([[encouragement], ['成绩排名：12/50']]))).toEqual([]);
    expect(check(await form([['成绩排名：12/50']]), { ...award, name: encouragement })).toEqual([]);
  });

  it('励志只采用明确的对应排名要求，不把成绩限制套给综测或另表', async () => {
    const issues = check(await form(encouragement, '学习成绩排名须在前30%', [
      ['成绩排名：15/50', '综测排名：25/50'], ['成绩排名：16/50（名次/总人数）'],
    ], encouragement, [['成绩排名：16/50'], ['综测排名（要求前20%）', '11/50']]));
    expect(issues.map((d) => d.evidence?.text)).toEqual(['16 ÷ 50 = 32.00% > 30.00%', '11 ÷ 50 = 22.00% > 20.00%']);
  });

  it('支持分开的名次与总人数，明确选择不排名时跳过续项', async () => {
    const doc = await form(national, [
      ['学习成绩', '排名', '5/49'], ['综测排名', '名次', '6', '总人数', '49'],
      ['成绩排名（名次/总人数）', '7', '49'], ['综合测评', '名次/总人数', '8/49'],
      ['实行综合考评排名：是□；否☑'], ['如是，排名：9/49（名次/总人数）'],
      ['成绩排名', '10', '49'],
    ]);
    expect(check(doc).map((d) => d.originalValue)).toEqual(['5/49', '6/49', '7/49', '8/49']);
  });

  it('区分排名值后的明确条件与填写百分比，励志表续表不改用国奖线', async () => {
    const doc = await form(encouragement, [['学生姓名', '甲']], [
      ['成绩排名：16/50（名次/）\n成绩排名必须进入前30%（含30%），统一用阿拉伯数字填写。'],
      ['综测排名：16/50（32%）'], ['综合测评排名：8/50（要求前15%）'],
    ], national, [['成绩排名', '5/49']]);
    expect(check(doc).map((d) => d.evidence?.text)).toEqual([
      '16 ÷ 50 = 32.00% > 30.00%', '8 ÷ 50 = 16.00% > 15.00%', '5 ÷ 49 = 10.20% > 10.00%',
    ]);
  });

  it('跳过顶部标明填写示例、填写说明的整表，不能把其他项目的要求套给励志排名', async () => {
    expect(check(await form([['填写示例'], ['成绩排名', '5/49']], '填表说明', [['综测排名：6/49']],
      encouragement, '操行排名须在前10%', [['成绩排名：6/49'], ['综测排名：8/49']]))).toEqual([]);
  });

  it('不读日期、说明、裸分数、无关排名、残缺或非整数名次', async () => {
    const doc = await form(national, [
      ['示例', '成绩排名', '5/49'], ['填写说明：成绩排名：6/49'], ['专业排名：8/40'],
      ['排名：5/49'], ['操行成绩排名', '9/40'], ['获奖名次', '8/12'], ['如是，排名：7/49'],
      ['成绩排名', '', '9/49'], ['成绩排名', '2024/05/07'], ['成绩排名：2024/05'], ['成绩排名：/（名次/总人数）'],
      ['成绩排名：-3/40'], ['成绩排名：1.5/10'], ['成绩排名：6/49.5'], ['综测排名：5/49人次示例'],
      ['综测排名：5/'], ['总人数', '49'], ['成绩排名前10%者请填：5/49'],
    ], '填写示例', [['成绩排名：5/49']]);
    expect(check(doc)).toEqual([]);
  });
});

describe('必修课和银行卡', () => {
  it('仅奖学金对未全部及格预警，及格门数不能大于必修课门数', async () => {
    const rows = [['必修课 15 门，其中及格以上 14 门'], ['必修课门数', '10', '及格以上门数', '11'], ['必修课：8门，及格及以上：8门']];
    for (const title of [national, encouragement]) {
      expect(check(await form(title, rows))).toMatchObject([
        { code: 'COURSE_NOT_PASSED', severity: 'warning', evidence: { type: 'formula' } },
        { code: 'COURSE_COUNT_INVALID', severity: 'error', coordinate: 'Table 1 · R2C4' },
      ]);
    }
    expect(check(await form(rows), merit).map((d) => d.code)).toEqual(['COURSE_COUNT_INVALID']);
    expect(check(await form([['必修课程总门数', '5门'], ['其中及格以上门数', '0门']]))).toMatchObject([{ code: 'COURSE_NOT_PASSED' }]);
    expect(check(await form([['必修课 0 门，其中及格以上 2 门']]))).toMatchObject([{ code: 'COURSE_COUNT_INVALID' }]);
  });

  it('不拼凑残缺、非法、示例或分属不同表的门数', async () => {
    expect(check(await form(
      [['必修课门数', '10']], [['及格以上门数', '12']],
      [['必修课门数', '12.5', '及格以上门数', '6'], ['必修课门数', '10', '及格以上门数', '-1']],
      [['必修课 0 门，其中及格以上 0 门'], ['说明：必修课 5 门，其中及格以上 8 门'], ['必修课 门，其中及格以上 门']],
      [['选修课门数', '3', '及格以上门数', '4']],
    ))).toEqual([]);
  });

  it.each(['4111111111111111', '41111111111111113', '411111111111111118', '4111111111111111110'])('按完整卡号校验 Luhn，证据不暴露账号 %s', async (valid) => {
    const bad = `${valid.slice(0, -1)}9`;
    const issues = check(await form([['银行卡号', valid], [`本人账号：${bad.slice(0, 4)} ${bad.slice(4)}`]]), aid);
    expect(issues).toMatchObject([{ code: 'BANK_CARD_LUHN', severity: 'error', coordinate: 'Table 1 · R2C1' }]);
    expect(JSON.stringify(issues)).not.toContain(bad);
  });

  it('只认本人银行卡字段，跳过空槽、掩码、说明与其他编号', async () => {
    const n = '4111111111111119';
    expect(check(await form([['身份证号码', n], ['学号', n], ['开户行', n], ['家长银行卡号', n], ['账号', n],
      ['银行卡号', '4111 **** **** 1119'], ['本人账号', ''], [`示例：银行卡号：${n}`], ['银行卡号', `如：${n}`],
      ['银行卡号', n.slice(1)], ['本人账号', n + '0009']]))).toEqual([]);
  });
});

describe('困难认定收入', () => {
  it('统一年月口径，偏差等于 5% 不报，超过只作温和提醒', async () => {
    const income = (value: string) => [['家庭人口总数', '4人'], ['家庭年总收入（元）', '48,000.00', '人均月收入', value]];
    const doc = await form(income('1000元'), income('950'), income('1050'), income('1050.01'), income('12000'));
    const issues = check(doc, aid);
    expect(issues).toMatchObject([
      { code: 'FAMILY_INCOME_MISMATCH', severity: 'warning', coordinate: 'Table 4 · R2C4', evidence: { type: 'formula' } },
      { severity: 'warning', coordinate: 'Table 5 · R2C4' },
    ]);
    expect(issues[0].evidence?.text).toContain('12');
    expect(issues[1].message).toMatch(/年.*月|月.*年/);
    expect(check(doc, award)).toEqual([]);
  });

  it('反向换算、同格多人均字段、千分位和元/年单位', async () => {
    expect(check(await form(
      [['家庭人口：4人；家庭月总收入：4000元；家庭人均年收入：12000元']],
      [['家庭人数', '4', '家庭总收入（元/年）', '48,000', '人均收入（元/月）', '750']],
    ), aid)).toMatchObject([{ code: 'FAMILY_INCOME_MISMATCH', coordinate: 'Table 2 · R1C6' }]);
  });

  it('仅用家庭总收入，排除家庭成员的个人年收入和矛盾单位', async () => {
    expect(check(await form(
      [['家庭人口', '4', '人均年收入', '5000'], ['家庭成员', '姓名', '年收入', '12000']],
      [['家庭人口', '4', '家庭年总收入', '4000元/月', '人均月收入', '1000']],
    ), aid)).toEqual([]);
  });

  it('人口、总收入、人均收入缺失或无效时均不计算，不跨表取值', async () => {
    const row = (size: string, total: string, per: string) => [['家庭人口数', size, '家庭年总收入', total, '人均月收入', per]];
    expect(check(await form(row('', '12000', '500'), row('0', '12000', '500'), row('2.5', '12000', '500'),
      row('4', '-12000', '500'), row('4', '12,00', '500'), row('4', '12000', '约500'), row('4', '12000', ''),
      [['家庭年总收入', '12000']], [['家庭人口', '4', '人均月收入', '500']],
      [['家庭人口', '4', '父亲年收入', '12000', '人均月收入', '500']],
    ), aid)).toEqual([]);
  });
});

describe('入党推优递交年龄', () => {
  it('精确到生日当天，只有推优场景才比较', async () => {
    const rows = (day: string) => [['出生日期：2005年9月10日'], ['递交入党申请书时间', day]];
    const doc = await form(rows('2023-09-09'), rows('2023.09.10'), rows('2023年9月11日'));
    expect(check(doc, party)).toMatchObject([{
      code: 'PARTY_APPLICATION_UNDERAGE', severity: 'error', coordinate: 'Table 1 · R2C2', evidence: { type: 'timeline' },
    }]);
    expect(check(doc, merit)).toEqual([]);
  });

  it('同一格多个字段按标签拆分，非法日期分隔符不作推断', async () => {
    const doc = await form([['出生年月日：2004年3月2日 递交入党申请书日期：2022年3月1日']],
      [['出生日期：2004-03.02', '申请入党时间：2022-03-01']]);
    expect(check(doc, party)).toMatchObject([{ code: 'PARTY_APPLICATION_UNDERAGE', coordinate: 'Table 1 · R1C1' }]);
  });

  it('缺日时只从回调确认合法的身份证取出生日期，不在诊断中回显身份证', async () => {
    const id = '430626200509010395';
    const doc = await form([['出生年月', '2005.09', '身份证号码', id], ['申请入党时间：2023年08月31日']]);
    const issues = check(doc, party);
    expect(issues).toMatchObject([{ code: 'PARTY_APPLICATION_UNDERAGE' }]);
    expect(JSON.stringify(issues)).not.toContain(id);
    expect(studentChecks(doc, party, () => false)).toEqual([]);
  });

  it('拒绝不完整日期、非法日历日、错校验码、入党或入团时间、说明和跨表配对', async () => {
    const apply = ['递交入党申请书日期', '2021年2月28日'];
    const birth = ['出生年月日', '2004-02-29'];
    expect(check(await form([['出生年月', '2004.02'], apply], [['出生日期', '2005-02-29'], apply],
      [birth, ['提交入党申请书时间', '2021.02.29']], [birth, ['申请入党时间', '2021年02月']],
      [['身份证号', '430626200509010398'], apply], [birth, ['入党时间', '2021.02.28', '入团日期', '2020.01.01']],
      [birth, ['说明：递交入党申请书日期：2021.02.28']], [birth], [apply],
    ), party)).toEqual([]);
  });
});

describe('学习和个人简历子表', () => {
  const header = ['起止年月', '学校名称'];
  const school = ['2019.09—2022.06', '甲校'];
  const college = ['2023年9月至2026年6月', '乙校'];
  const reversed = ['2024-09 ~ 2023-06', '丙校'];

  it('断档按相邻两行的年月差计算，保留旧码与原坐标', async () => {
    const issues = check(await form('学习简历', [header, school, college]), merit);
    expect(issues).toMatchObject([{
      code: 'TIMELINE_GAP_WARNING', severity: 'warning', coordinate: 'Table 1 · R3C1',
      evidence: { type: 'timeline', text: '2022.06 ── 断档 15 个月 ── 2023.09' },
    }]);
    expect(check(await form('个人简历', [header, school, ['2022.12-2025.06', '乙校']]))).toEqual([]);
  });

  it('旧 v151 表格的 5 个月间隔不再预警，同结构改为 7 个月命中旧码', async () => {
    const sample = await generateV151DemoSample(0);
    const doc = await parseDocx(sample.bytes, sample.fileName);
    const time = doc.tables[1].rows[2][0];
    time.text = '2024.06-2025.01';
    expect(check(doc, merit)).toEqual([]);
    time.text = '2024.08-2025.01';
    expect(check(doc, merit)).toMatchObject([{ code: 'TIMELINE_GAP_WARNING', coordinate: 'Table 2 · R3C1' }]);
  });

  it('有两条规范记录才报倒挂，倒挂行不连带产生断档', async () => {
    const doc = await form([['个人简历', ...header], ['', ...school], ['', ...reversed]]);
    expect(check(doc)).toMatchObject([{ code: 'TIMELINE_REVERSED', severity: 'error', coordinate: 'Table 1 · R3C2' }]);
    expect(check(await form('个人简历', [header, reversed, ['2020.13-2022.06', '甲校'], ['2021.09至今', '丙校']]))).toEqual([]);
  });

  it('识别分开的起止列，忽略同表的社会实践和项目时间', async () => {
    const doc = await form([['教育经历', '开始年月', '结束年月', '所在学校'], ['', '2019.09', '2022.06', '甲校'],
      ['', '2023.09', '2026.06', '乙校'], ['社会实践', '开始年月', '结束年月', '实践单位'],
      ['', '2019.09', '2022.06', '甲单位'], ['', '2023.09', '2026.06', '乙单位']]);
    expect(check(doc)).toMatchObject([{ code: 'TIMELINE_GAP_WARNING', coordinate: 'Table 1 · R3C2' }]);
  });

  it('个人简历使用自何时起自何止表头时仍按时间列计算', async () => {
    const doc = await form([['个人简历', '自何时起自何止', '在何处学习（工作）'], ['', ...school], ['', ...college]]);
    expect(check(doc)).toMatchObject([{ code: 'TIMELINE_GAP_WARNING', coordinate: 'Table 1 · R3C2' }]);
  });

  it('不跨过缺失、示例或无效起止，不混用其他表的时间', async () => {
    expect(check(await form('个人简历', [header, school, ['2022.08-至今', '丙校'], college],
      '学习经历', [header, ['例：2019.09—2022.06', '示例'], college],
      '实习情况', [['起止时间', '工作单位'], school, college], [['起止年月', '项目名称'], school, college],
      '学习简历', [header, school], '个人简历', [header, college],
    ))).toEqual([]);
  });
});

const root = 'public/template-library';
const manifest: LibraryManifest = JSON.parse(readFileSync(join(root, 'uniform_9scenarios_manifest.json'), 'utf8'));

describe('90 份原始空表 × 9 套预设直接调用 studentChecks', () => {
  it('回归集合完整', () => {
    expect(new Set(manifest.templates.map((item) => item.arcname)).size).toBe(90);
    expect(SCENARIO_PRESETS).toHaveLength(9);
  });
  it.each(manifest.templates)('$arcname', async ({ arcname, filename }) => {
    const parsed = await parseDocx(readFileSync(join(root, arcname)), filename);
    for (const { pack } of SCENARIO_PRESETS) expect(check(parsed, pack), pack.id).toEqual([]);
  });
});
