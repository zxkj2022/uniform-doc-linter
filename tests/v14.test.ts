import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import {
  DEMO_SAMPLES,
  buildDemoDocx,
  generateAllDemoSamples,
  generateAllV14DemoSamples,
  makeIdCard,
  V14_DEMO_SAMPLES,
} from '../src/core/demoGenerator';
import {
  applyCellEditsLossless,
  applyCellEditsLosslessDetailed,
  cellText,
  parseDocx,
  probePhotoCells,
  verifyPackage,
} from '../src/core/docxEngine';
import { inspectBytes } from '../src/core/pipeline';
import {
  applyCheckboxChoice,
  parseCheckboxOptions,
  parseRulePack,
  stripPlaceholderText,
  validateDocument,
} from '../src/core/ruleEngine';
import { HUMANIZED_CODES, humanizeDiagnostic } from '../src/core/humanize';
import { inspectBatch, type BatchItem } from '../src/core/batch';
import {
  buildMissingReminder,
  buildRosterDiff,
  DEMO_ROSTER_TEXT,
  findDuplicates,
  parseRosterText,
  type RosterEntry,
} from '../src/core/rosterDiff';
import {
  buildRosterCsv,
  buildRosterHeader,
  buildRosterRows,
  buildRosterXlsx,
  columnLetter,
  escapeXml,
  maskIdCard,
  maskPhone,
  ROSTER_COLUMNS,
  DEFAULT_ROSTER_COLUMNS,
  rosterExportFileName,
} from '../src/core/rosterExport';
import { UTF8_BOM } from '../src/core/csvExport';
import { parseXml } from '../src/core/dom';
import { scholarshipRulePack } from '../src/rules/scholarshipRulePack';
import type { CellEditPatch, Diagnostic, RulePack } from '../src/types';

const pack = scholarshipRulePack;
const samples = await generateAllDemoSamples();
const v14Samples = await generateAllV14DemoSamples();

function toArrayBuffer(bytes: Uint8Array): ArrayBuffer {
  const copy = new Uint8Array(bytes.byteLength);
  copy.set(bytes);
  return copy.buffer;
}

const byName = (a: string, b: string): number => a.localeCompare(b, 'zh-Hans-CN');

/** 一份干净样表 + 指定字段覆盖，用于定向构造雷区。 */
async function buildForm(
  values: Partial<(typeof DEMO_SAMPLES)[number]['spec']['values']> = {},
  overrides: Partial<(typeof DEMO_SAMPLES)[number]['spec']> = {},
): Promise<Uint8Array> {
  return buildDemoDocx({
    ...DEMO_SAMPLES[0].spec,
    fileName: '2024010101-林清扬-国家奖学金申请表.docx',
    values: { ...DEMO_SAMPLES[0].spec.values, ...values },
    ...overrides,
  });
}

async function diagnose(bytes: Uint8Array, fileName = '2024010101-林清扬-国家奖学金申请表.docx') {
  return inspectBytes(bytes, fileName, pack);
}

function codesOf(diagnostics: Diagnostic[], severity?: Diagnostic['severity']): string[] {
  return diagnostics
    .filter((d) => (severity ? d.severity === severity : d.severity !== 'pass'))
    .map((d) => d.code);
}

/* ------------------------------------------------------------------ */
/* 一、原地无损编辑裁决                                                */
/* ------------------------------------------------------------------ */

describe('v1.4 · applyCellEditsLossless 原地无损写回', () => {
  it('按坐标精准改写目标单元格，写回后包结构校验通过', async () => {
    const { result } = await diagnose(samples[2].bytes, samples[2].fileName);
    const gender = result.diagnostics.find((d) => d.code === 'CROSS_GENDER_MISMATCH');
    expect(gender?.location).toBeDefined();

    const edits: CellEditPatch[] = [
      {
        tableIndex: gender!.location!.tableIndex,
        row: gender!.location!.row,
        col: gender!.location!.col,
        newValue: '男',
        label: '性别',
        source: '冲突裁决',
      },
    ];

    const buffer = await applyCellEditsLossless(toArrayBuffer(samples[2].bytes), edits);
    expect(await verifyPackage(buffer)).toEqual([]);

    const after = await diagnose(new Uint8Array(buffer), samples[2].fileName);
    expect(after.result.diagnostics.some((d) => d.code === 'CROSS_GENDER_MISMATCH')).toBe(false);
    expect(after.result.fields.gender.value).toBe('男');
  });

  it('未触碰的 OPC 部件与无关单元格保持字节一致', async () => {
    const before = await JSZip.loadAsync(samples[1].bytes);
    const stylesBefore = await before.file('word/styles.xml')!.async('string');
    const settingsBefore = await before.file('word/settings.xml')!.async('string');

    const { result } = await diagnose(samples[1].bytes, samples[1].fileName);
    const ethnic = result.diagnostics.find((d) => d.code === 'ETHNIC_MISSING_SUFFIX');
    const untouched = await parseDocx(samples[1].bytes, samples[1].fileName);
    const awardCell = untouched.tables[0].rows[6][1];
    const awardText = cellText(awardCell.tc);

    const outcome = await applyCellEditsLosslessDetailed(toArrayBuffer(samples[1].bytes), [
      {
        tableIndex: ethnic!.location!.tableIndex,
        row: ethnic!.location!.row,
        col: ethnic!.location!.col,
        newValue: '汉族',
        label: '民族',
        source: '手动补填',
      },
    ]);

    const after = await JSZip.loadAsync(outcome.buffer);
    expect(await after.file('word/styles.xml')!.async('string')).toBe(stylesBefore);
    expect(await after.file('word/settings.xml')!.async('string')).toBe(settingsBefore);

    const reparsed = await parseDocx(outcome.buffer, 'fixed.docx');
    expect(cellText(reparsed.tables[0].rows[6][1].tc)).toBe(awardText);
    expect(outcome.problems).toEqual([]);
  });

  it('记录每一处变更的字段 / 坐标 / 原文 / 新值 / 来源', async () => {
    const { result } = await diagnose(samples[1].bytes, samples[1].fileName);
    const ethnic = result.diagnostics.find((d) => d.code === 'ETHNIC_MISSING_SUFFIX')!;
    const political = result.diagnostics.find((d) => d.code === 'POLITICAL_ALIAS')!;

    const outcome = await applyCellEditsLosslessDetailed(toArrayBuffer(samples[1].bytes), [
      {
        tableIndex: ethnic.location!.tableIndex,
        row: ethnic.location!.row,
        col: ethnic.location!.col,
        newValue: '汉族',
        label: '民族',
        source: '手动补填',
      },
      {
        tableIndex: political.location!.tableIndex,
        row: political.location!.row,
        col: political.location!.col,
        newValue: '共青团员',
        label: '政治面貌',
        source: '自动修复',
      },
    ]);

    expect(outcome.diffs).toHaveLength(2);
    expect(outcome.diffs[0]).toMatchObject({
      field: '民族',
      before: '汉',
      after: '汉族',
      source: '手动补填',
    });
    expect(outcome.diffs[0].coordinate).toBe('Table 1 · R1C8');
    expect(outcome.diffs[1]).toMatchObject({ before: '团员', after: '共青团员', source: '自动修复' });
  });

  it('原地补填必填项（手机号）后该错误码立即消失', async () => {
    const bytes = await buildForm({ phone: '' });
    const { result } = await diagnose(bytes);
    const required = result.diagnostics.find((d) => d.code === 'FIELD_REQUIRED' && d.fieldKey === 'phone');
    expect(required).toBeDefined();

    const buffer = await applyCellEditsLossless(toArrayBuffer(bytes), [
      {
        tableIndex: required!.location!.tableIndex,
        row: required!.location!.row,
        col: required!.location!.col,
        newValue: '13812345678',
        label: '联系电话',
        source: '手动补填',
      },
    ]);

    const after = await diagnose(new Uint8Array(buffer));
    expect(after.result.diagnostics.some((d) => d.code === 'FIELD_REQUIRED')).toBe(false);
    expect(after.result.fields.phone.value).toBe('13812345678');
    expect(after.result.score).toBeGreaterThan(result.score);
  });

  it('□ / ☑ 切换写回后勾选框告警消失且包仍然合法', async () => {
    const sample = v14Samples[0];
    const { result } = await diagnose(sample.bytes, sample.fileName);
    const checkbox = result.diagnostics.find((d) => d.code === 'CHECKBOX_UNSELECTED')!;
    expect(checkbox).toBeDefined();

    const options = parseCheckboxOptions(checkbox.originalValue);
    expect(options).toEqual(['特别困难', '一般困难', '不困难']);

    const next = applyCheckboxChoice(checkbox.originalValue, 1);
    expect(next).toBe('□特别困难 ☑一般困难 □不困难');

    const buffer = await applyCellEditsLossless(toArrayBuffer(sample.bytes), [
      {
        tableIndex: checkbox.location!.tableIndex,
        row: checkbox.location!.row,
        col: checkbox.location!.col,
        newValue: next,
        label: '勾选框',
        source: '勾选点选',
      },
    ]);
    expect(await verifyPackage(buffer)).toEqual([]);

    const after = await diagnose(new Uint8Array(buffer), sample.fileName);
    expect(after.result.diagnostics.some((d) => d.code === 'CHECKBOX_UNSELECTED')).toBe(false);
  });

  it('坐标不存在时安全跳过，不产出任何变更', async () => {
    const outcome = await applyCellEditsLosslessDetailed(toArrayBuffer(samples[0].bytes), [
      { tableIndex: 99, row: 99, col: 99, newValue: 'x', label: '不存在', source: '手动补填' },
    ]);
    expect(outcome.diffs).toEqual([]);
    expect(await verifyPackage(outcome.buffer)).toEqual([]);
  });
});

/* ------------------------------------------------------------------ */
/* 二、4 类校园隐形雷区                                                */
/* ------------------------------------------------------------------ */

describe('v1.4 · 一寸证件照格体检', () => {
  it('照片格内没有图片节点时报 PHOTO_MISSING', async () => {
    const { result } = await diagnose(v14Samples[1].bytes, v14Samples[1].fileName);
    const missing = result.diagnostics.find((d) => d.code === 'PHOTO_MISSING');
    expect(missing?.severity).toBe('warning');
    expect(missing?.coordinate).toBe('Table 1 · R1C9');
    expect(missing?.message).toContain('粘贴一寸免冠近照');
  });

  it('1:1 与 2:1 比例报 PHOTO_ASPECT_DISTORTED', async () => {
    const oneToOne = await diagnose(v14Samples[0].bytes, v14Samples[0].fileName);
    const distorted = oneToOne.result.diagnostics.find((d) => d.code === 'PHOTO_ASPECT_DISTORTED');
    expect(distorted?.severity).toBe('warning');
    expect(distorted?.originalValue).toContain('1.00');

    // 2:1 —— 直接改写 extent 的 EMU 值构造一个更扁的照片
    const zip = await JSZip.loadAsync(v14Samples[0].bytes);
    const xml = await zip.file('word/document.xml')!.async('string');
    const flattened = xml.replace(/cx="1512000" cy="1512000"/, 'cx="3024000" cy="1512000"');
    expect(flattened).not.toBe(xml);
    zip.file('word/document.xml', flattened);
    const twoToOne = await diagnose(await zip.generateAsync({ type: 'uint8array' }), v14Samples[0].fileName);
    expect(twoToOne.result.diagnostics.some((d) => d.code === 'PHOTO_ASPECT_DISTORTED')).toBe(true);
  });

  it('标准 5:7 一寸照零告警放行', async () => {
    for (const sample of samples) {
      const { result } = await diagnose(sample.bytes, sample.fileName);
      expect(codesOf(result.diagnostics), sample.fileName).not.toContain('PHOTO_MISSING');
      expect(codesOf(result.diagnostics), sample.fileName).not.toContain('PHOTO_ASPECT_DISTORTED');
    }
    const probes = probePhotoCells(await parseDocx(samples[0].bytes, samples[0].fileName));
    expect(probes[0].hasImage).toBe(true);
    expect(probes[0].aspect).toBeCloseTo(1080000 / 1512000, 5);
  });
});

describe('签名落款日期手写留白', () => {
  it('落款日期含 tab 时提示检查打印预览，不推断空格不足也不自动修复', async () => {
    const { result } = await diagnose(await buildForm({}, {
      extraRows: [
        { label: '申请人签名', value: '申请人签名：\t年\t月\t日' },
        { label: '推荐人签名', value: '推荐人（辅导员或班主任）签名：\t年\t月\t日' },
        { label: '院系意见', value: '院系意见（公章）：\t年\t月\t日' },
        { label: '学校意见', value: '学校意见（公章）：\t年\t月\t日' },
      ],
    }));
    const notices = result.diagnostics.filter((d) => d.code === 'SIGNATURE_DATE_TAB_REVIEW');

    expect(notices).toHaveLength(4);
    for (const notice of notices) {
      expect(notice.severity).toBe('warning');
      expect(notice.title).toContain('打印预览');
      expect(notice.message).toContain('打印预览');
      expect(notice.message).not.toContain('间隔不足');
      expect(notice.autoFixable).toBe(false);
      expect(notice.fix).toBeUndefined();
    }
  });

  it('只提示未填数字且语境明确、间隔不足的落款日期', async () => {
    const { result } = await diagnose(await buildForm({}, {
      extraRows: [
        { label: '申请人签名', value: '申请人签名：年 月 日' },
        { label: '推荐人签名', value: '推荐人签名：年  月日' },
        { label: '院系意见', value: '院系意见（公章）：年月日' },
        { label: '学校意见', value: '学校意见日期：2026年01月02日' },
        { label: '填表日期', value: '填表日期：年 月 日' },
        { label: '其他', value: '说明：年 月 日' },
      ],
    }));
    const notices = result.diagnostics.filter((d) => d.code === 'SIGNATURE_DATE_SPACE_MISSING');

    expect(notices).toHaveLength(3);
    expect(notices.map((d) => d.severity)).toEqual(['warning', 'warning', 'warning']);
    expect(notices.map((d) => d.originalValue)).toEqual(['年 月 日', '年  月日', '年月日']);
    for (const notice of notices) {
      expect(notice.title).toBe('落款日期未留手写空位');
      expect(notice.autoFixable).toBe(false);
      expect(notice.fix).toBeUndefined();
      expect(notice.originalValue).toMatch(/^年[ ]*月[ ]*日$/);
      expect(notice.originalValue).not.toContain('申请人签名');
    }
    expect(notices.some((d) => d.originalValue === '年月日')).toBe(true);
  });
});

describe('v1.4 · 模板占位废话残留扫描', () => {
  it('命中各类占位废话并给出可自动清理的修复', async () => {
    const { result } = await diagnose(v14Samples[0].bytes, v14Samples[0].fileName);
    const residual = result.diagnostics.find((d) => d.code === 'PLACEHOLDER_RESIDUAL')!;
    expect(residual.severity).toBe('warning');
    expect(residual.autoFixable).toBe(true);
    expect(residual.fix?.type).toBe('cellTextAt');
    expect(residual.originalValue).toContain('此处简述');
  });

  it('纯占位符 XXX 命中且清理后为空时引导原地补填', async () => {
    const { result } = await diagnose(v14Samples[1].bytes, v14Samples[1].fileName);
    const residual = result.diagnostics.find((d) => d.code === 'PLACEHOLDER_RESIDUAL')!;
    expect(residual.originalValue).toBe('XXX');
    expect(stripPlaceholderText('XXX')).toBe('');
    expect(residual.autoFixable).toBe(false);
  });

  it('一键清理后占位告警消失', async () => {
    const { result } = await diagnose(v14Samples[0].bytes, v14Samples[0].fileName);
    const residual = result.diagnostics.find((d) => d.code === 'PLACEHOLDER_RESIDUAL')!;
    const fix = residual.fix;
    expect(fix?.type).toBe('cellTextAt');
    if (fix?.type !== 'cellTextAt') return;

    const buffer = await applyCellEditsLossless(toArrayBuffer(v14Samples[0].bytes), [
      {
        tableIndex: fix.tableIndex,
        row: fix.row,
        col: fix.col,
        newValue: fix.newValue,
        label: '模板占位废话',
        source: '占位清理',
      },
    ]);
    const after = await diagnose(new Uint8Array(buffer), v14Samples[0].fileName);
    expect(after.result.diagnostics.some((d) => d.code === 'PLACEHOLDER_RESIDUAL')).toBe(false);
    expect(await verifyPackage(buffer)).toEqual([]);
  });

  it('stripPlaceholderText 覆盖全部典型占位写法', () => {
    expect(stripPlaceholderText('（此处简述获奖情况）')).toBe('');
    expect(stripPlaceholderText('（不少于 200 字）')).toBe('');
    expect(stripPlaceholderText('（请填写家庭情况）')).toBe('');
    expect(stripPlaceholderText('如：汉族')).toBe('');
    expect(stripPlaceholderText('例：2024 年校级一等奖')).toBe('');
    expect(stripPlaceholderText('XXX')).toBe('');
    expect(stripPlaceholderText('xxx')).toBe('');
    expect(stripPlaceholderText('202_年')).toBe('');
    expect(stripPlaceholderText('____年__月')).toBe('');
    expect(stripPlaceholderText('本人表现优秀（此处简述）')).toBe('本人表现优秀');
    // 真实内容不能被误伤
    expect(stripPlaceholderText('汉族')).toBe('汉族');
    expect(stripPlaceholderText('2024—2025 学年校级一等奖学金')).toBe('2024—2025 学年校级一等奖学金');
  });

  it('表头标签格与签字盖章栏不参与占位扫描', async () => {
    const { result } = await diagnose(samples[0].bytes, samples[0].fileName);
    expect(codesOf(result.diagnostics)).not.toContain('PLACEHOLDER_RESIDUAL');
  });
});

describe('v1.4 · 时间线合理性与跨年旧表', () => {
  it('入学时间早于出生年月 + 14 年报 TIMELINE_INCONSISTENT', async () => {
    const bytes = await buildForm({ birth: '2005.03', enrollment: '2016.09' });
    const { result } = await diagnose(bytes);
    const timeline = result.diagnostics.find((d) => d.code === 'TIMELINE_INCONSISTENT');
    expect(timeline?.severity).toBe('error');
    expect(timeline?.coordinate).toBe('Table 1 · R3C5');
    expect(timeline?.message).toContain('14 年');
  });

  it('入团时间早于出生年月 + 11 年报 TIMELINE_INCONSISTENT', async () => {
    const leaguePack = parseRulePack(JSON.stringify(pack));
    const bytes = await buildForm({ birth: '2005.03', enrollment: '2024.09' });
    // 直接给规则包加一个入团时间字段并构造对应标签行
    const withLeague: RulePack = {
      ...leaguePack,
      fields: [
        ...leaguePack.fields,
        { key: 'leagueJoinDate', label: '入团时间', aliases: ['入团时间'], required: false, kind: 'yearMonth' },
      ],
    };
    const { parsed } = await inspectBytes(bytes, 'x.docx', withLeague);
    const result = validateDocument(parsed, withLeague);
    // 样表里没有「入团时间」栏位，因此不应误报
    expect(result.diagnostics.some((d) => d.code === 'TIMELINE_INCONSISTENT')).toBe(false);
  });

  it('正常的入学时间不误报', async () => {
    const { result } = await diagnose(samples[0].bytes, samples[0].fileName);
    expect(codesOf(result.diagnostics)).not.toContain('TIMELINE_INCONSISTENT');
  });

  it('跨年旧表落款日期报 STALE_APPLICATION_DATE 且可一键更新', async () => {
    const bytes = await buildForm(
      { birth: '2005.03', enrollment: '2024.09' },
      { extraRows: [{ label: '填表日期', value: '2024.09' }] },
    );
    const { result } = await diagnose(bytes);
    const stale = result.diagnostics.find((d) => d.code === 'STALE_APPLICATION_DATE')!;
    expect(stale.severity).toBe('warning');
    expect(stale.autoFixable).toBe(true);
    expect(stale.fix?.type).toBe('cellTextAt');
    expect(stale.expected).toMatch(/^\d{4}\.\d{2}$/);

    const fix = stale.fix;
    if (fix?.type !== 'cellTextAt') return;
    const buffer = await applyCellEditsLossless(toArrayBuffer(bytes), [
      {
        tableIndex: fix.tableIndex,
        row: fix.row,
        col: fix.col,
        newValue: fix.newValue,
        label: '填表日期',
        source: '日期更新',
      },
    ]);
    const after = await diagnose(new Uint8Array(buffer));
    expect(after.result.diagnostics.some((d) => d.code === 'STALE_APPLICATION_DATE')).toBe(false);
  });

  it('今年的落款日期不误报', async () => {
    const now = new Date();
    const current = `${now.getFullYear()}.${String(now.getMonth() + 1).padStart(2, '0')}`;
    const bytes = await buildForm(
      { birth: '2005.03', enrollment: '2024.09' },
      { extraRows: [{ label: '填表日期', value: current }] },
    );
    const { result } = await diagnose(bytes);
    expect(codesOf(result.diagnostics)).not.toContain('STALE_APPLICATION_DATE');
  });
});

describe('v1.4 · 勾选框未勾选检测', () => {
  it('≥ 2 个未勾选方框且无已选符号时报 CHECKBOX_UNSELECTED', async () => {
    const bytes = await buildForm(
      {},
      { extraRows: [{ label: '家庭经济困难类型', value: '□特困 □一般困难 □不困难' }] },
    );
    const { result } = await diagnose(bytes);
    const checkbox = result.diagnostics.find((d) => d.code === 'CHECKBOX_UNSELECTED')!;
    expect(checkbox.severity).toBe('warning');
    expect(checkbox.expected).toContain('特困');
  });

  it('已经勾选过的方框不再报警', async () => {
    const bytes = await buildForm(
      {},
      { extraRows: [{ label: '家庭经济困难类型', value: '□特困 ☑一般困难' }] },
    );
    const { result } = await diagnose(bytes);
    expect(codesOf(result.diagnostics)).not.toContain('CHECKBOX_UNSELECTED');
  });

  it('单个方框不报警', async () => {
    const bytes = await buildForm({}, { extraRows: [{ label: '是否住校', value: '□是' }] });
    const { result } = await diagnose(bytes);
    expect(codesOf(result.diagnostics)).not.toContain('CHECKBOX_UNSELECTED');
  });

  it('applyCheckboxChoice 只勾选目标项，其余复位', () => {
    expect(applyCheckboxChoice('□是 □否', 0)).toBe('☑是 □否');
    expect(applyCheckboxChoice('□是 □否', 1)).toBe('□是 ☑否');
    expect(applyCheckboxChoice('☑是 □否', 1)).toBe('□是 ☑否');
    expect(parseCheckboxOptions('□特困 □一般困难')).toEqual(['特困', '一般困难']);
  });
});

describe('v1.4 · humanize 人话翻译', () => {
  it('6 个新错误码都有专属人话与「怎么改」指引', () => {
    const codes = [
      'PHOTO_MISSING',
      'PHOTO_ASPECT_DISTORTED',
      'PLACEHOLDER_RESIDUAL',
      'CHECKBOX_UNSELECTED',
      'TIMELINE_INCONSISTENT',
      'STALE_APPLICATION_DATE',
    ];
    for (const code of codes) {
      expect(HUMANIZED_CODES).toContain(code);
      const human = humanizeDiagnostic(
        {
          id: `${code}#0`,
          code,
          layer: 'field',
          severity: 'warning',
          title: '测试项',
          coordinate: 'Table 1 · R2C4',
          originalValue: '原值',
          expected: '期望值',
          message: '引擎原文',
          autoFixable: false,
        },
        pack,
      );
      expect(human.headline, code).not.toBe(code);
      expect(human.howToFix.length, code).toBeGreaterThan(0);
      expect(human.tech, code).toContain(code);
    }

    const photo = humanizeDiagnostic(
      {
        id: 'x',
        code: 'PHOTO_MISSING',
        layer: 'layout',
        severity: 'warning',
        title: '证件照',
        coordinate: 'Table 1 · R1C9',
        originalValue: '',
        expected: '',
        message: '',
        autoFixable: false,
      },
      pack,
    );
    expect(photo.explanation).toContain('照片格');
    expect(photo.howToFix).toContain('插入');
  });
});

describe('v1.4 · 演示样表覆盖', () => {
  it('至少 1 份样表同时命中占位废话 + 证件照 + 未勾选方框', async () => {
    expect(V14_DEMO_SAMPLES.length).toBeGreaterThanOrEqual(1);
    const { result } = await diagnose(v14Samples[0].bytes, v14Samples[0].fileName);
    const codes = codesOf(result.diagnostics);
    expect(codes).toContain('PLACEHOLDER_RESIDUAL');
    expect(codes).toContain('PHOTO_ASPECT_DISTORTED');
    expect(codes).toContain('CHECKBOX_UNSELECTED');
  });

  it('v1.4 样表同样是结构合法的 .docx', async () => {
    for (const sample of v14Samples) {
      expect(await verifyPackage(sample.bytes), sample.fileName).toEqual([]);
    }
  });
});

/* ------------------------------------------------------------------ */
/* 三、班委花名册对账                                                  */
/* ------------------------------------------------------------------ */

function makeItem(
  fileName: string,
  fields: Record<string, string>,
  passed: boolean,
): BatchItem {
  const diagnostics: Diagnostic[] = passed
    ? []
    : [
        {
          id: 'd#0',
          code: 'PHONE_INVALID',
          layer: 'field',
          severity: 'error',
          title: '联系电话',
          coordinate: 'Table 1 · R3C2',
          originalValue: '1381234567',
          expected: '11 位手机号',
          message: '手机号格式不对',
          autoFixable: false,
        },
      ];
  return {
    id: fileName,
    fileName,
    bytes: new Uint8Array(),
    parsed: null,
    result: {
      fileName,
      rulePackId: pack.id,
      diagnostics,
      fields: Object.fromEntries(
        Object.entries(fields).map(([key, value]) => [
          key,
          {
            key,
            label: key,
            value,
            coordinate: '',
            tableIndex: 1,
            row: 1,
            col: 1,
            tc: null,
            fonts: [],
          },
        ]),
      ),
      score: passed ? 100 : 88,
      errorCount: passed ? 0 : 1,
      warningCount: 0,
      passCount: passed ? 1 : 0,
      autoFixableCount: 0,
      passed,
      suggestedFileName: fileName,
      durationMs: 1,
    },
    error: null,
    formatIssue: null,
    fixed: null,
  };
}

describe('v1.4 · rosterDiff 花名册解析', () => {
  it('支持学号+姓名 / 姓名+学号 / 逗号 / 纯姓名 / 制表符，并跳过表头与序号', () => {
    const text = [
      '序号\t学号\t姓名',
      '1. 2024010101 林清扬',
      '2024010102\t陆知行',
      '周予安 2024010103',
      '2024010104,陈知夏',
      '5、2024010105 沈砚舟',
      '许听澜',
      '',
      '   ',
    ].join('\n');

    const roster = parseRosterText(text);
    expect(roster).toHaveLength(6);
    expect(roster[0]).toMatchObject({ studentId: '2024010101', name: '林清扬' });
    expect(roster[1]).toMatchObject({ studentId: '2024010102', name: '陆知行' });
    expect(roster[2]).toMatchObject({ studentId: '2024010103', name: '周予安' });
    expect(roster[3]).toMatchObject({ studentId: '2024010104', name: '陈知夏' });
    expect(roster[4]).toMatchObject({ studentId: '2024010105', name: '沈砚舟' });
    expect(roster[5]).toMatchObject({ studentId: '', name: '许听澜' });
  });

  it('重复行只保留一条', () => {
    const roster = parseRosterText('2024010101 林清扬\n2024010101 林清扬');
    expect(roster).toHaveLength(1);
  });
});

describe('v1.4 · rosterDiff 四组分类', () => {
  const items = [
    makeItem('2024010101-林清扬.docx', { studentId: '2024010101', name: '林清扬' }, true),
    makeItem('2024010102-陆知行.docx', { studentId: '2024010102', name: '陆知行' }, false),
    makeItem('2024010102-陆知行-重交.docx', { studentId: '2024010102', name: '陆知行' }, false),
    makeItem('2024010103-周予安.docx', { name: '周予安' }, true),
  ];
  const roster: RosterEntry[] = [
    { studentId: '2024010101', name: '林清扬', raw: '' },
    { studentId: '2024010102', name: '陆知行', raw: '' },
    { studentId: '', name: '周予安', raw: '' },
    { studentId: '2024010104', name: '陈知夏', raw: '' },
    { studentId: '2024010105', name: '沈砚舟', raw: '' },
  ];

  it('准确分出已交通过 / 已交需改 / 缺交 / 重交', () => {
    const diff = buildRosterDiff(items, roster);
    expect(diff.rosterSize).toBe(5);
    expect(diff.submittedPassed.map((x) => x.entry.name).sort(byName)).toEqual(['林清扬', '周予安']);
    expect(diff.submittedNeedsFix.map((x) => x.entry.name)).toEqual(['陆知行']);
    expect(diff.missing.map((x) => x.name)).toEqual(['陈知夏', '沈砚舟']);

    expect(diff.duplicates).toHaveLength(1);
    expect(diff.duplicates[0].studentId).toBe('2024010102');
    expect(diff.duplicates[0].fileNames.sort()).toEqual([
      '2024010102-陆知行-重交.docx',
      '2024010102-陆知行.docx',
    ]);
  });

  it('学号缺失时按姓名匹配', () => {
    const diff = buildRosterDiff(items, [{ studentId: '', name: '周予安', raw: '' }]);
    expect(diff.submittedPassed).toHaveLength(1);
    expect(diff.missing).toHaveLength(0);
  });

  it('findDuplicates 只报 ≥ 2 份的分组', () => {
    expect(findDuplicates([])).toEqual([]);
    expect(
      findDuplicates([
        { fileName: 'a.docx', studentId: '1', name: '甲', passed: true, issueCount: 0 },
        { fileName: 'b.docx', studentId: '2', name: '乙', passed: true, issueCount: 0 },
      ]),
    ).toEqual([]);
  });

  it('生成一键可复制的缺交催交文案', () => {
    const diff = buildRosterDiff(items, roster);
    const message = buildMissingReminder(diff.missing, { formName: '家庭经济困难认定表' });
    expect(message).toContain('【未交提醒】');
    expect(message).toContain('以下 2 位同学尚未提交《家庭经济困难认定表》');
    expect(message).toContain('@陈知夏 @沈砚舟');

    expect(buildMissingReminder([], { formName: '家庭经济困难认定表' })).toContain('已全部提交');
  });

  it('内置演示名单覆盖 2 位未交同学', async () => {
    const batch = await inspectBatch(
      samples.map((sample) => ({ name: sample.fileName, bytes: sample.bytes })),
      pack,
    );
    const diff = buildRosterDiff(batch, parseRosterText(DEMO_ROSTER_TEXT));
    expect(diff.rosterSize).toBe(9);
    expect(diff.missing.map((x) => x.name)).toEqual(['苏念安', '江屿白']);
  });
});

/* ------------------------------------------------------------------ */
/* 四、学工汇总花名册导出                                              */
/* ------------------------------------------------------------------ */

const exportItems = [
  makeItem(
    '2024010101-林清扬-国家奖学金申请表.docx',
    {
      name: '林清扬',
      studentId: '2024010101',
      gender: '女',
      ethnic: '汉族',
      political: '共青团员',
      birthYearMonth: '2005.03',
      enrollmentDate: '2024.09',
      college: '公共管理学院',
      className: '公共管理2401班',
      idCard: makeIdCard('330106', 2005, 3, 15, 42),
      phone: '13905718842',
    },
    true,
  ),
  makeItem(
    '2024010102-陆知行-国家奖学金申请表.docx',
    {
      name: '陆知行',
      studentId: '2024010102',
      idCard: makeIdCard('110108', 2005, 9, 8, 131),
      phone: '13711223344',
    },
    false,
  ),
];

describe('v1.4 · rosterExport 列与脱敏', () => {
  it('可勾选导出字段列，默认导出全部 15 列', () => {
    expect(ROSTER_COLUMNS).toHaveLength(15);
    expect(buildRosterHeader([...DEFAULT_ROSTER_COLUMNS])).toEqual(ROSTER_COLUMNS.map((c) => c.label));
    expect(buildRosterHeader(['name', 'studentId'])).toEqual(['姓名', '学号']);
    expect(buildRosterRows(exportItems, { columns: ['name', 'studentId'] })).toEqual([
      ['林清扬', '2024010101'],
      ['陆知行', '2024010102'],
    ]);
  });

  it('未开启脱敏时导出明文', () => {
    const rows = buildRosterRows(exportItems, { columns: ['idCard', 'phone'] });
    expect(rows[0][0]).toBe(makeIdCard('330106', 2005, 3, 15, 42));
    expect(rows[0][1]).toBe('13905718842');
  });

  it('公示脱敏模式对身份证号与手机号打码', () => {
    const rows = buildRosterRows(exportItems, { columns: ['idCard', 'phone'], mask: true });
    const id = makeIdCard('330106', 2005, 3, 15, 42);
    expect(rows[0][0]).toBe(`330106********${id.slice(-4)}`);
    expect(rows[0][0]).toHaveLength(18);
    expect(rows[0][0]).not.toContain(id.slice(6, 14));
    expect(rows[0][1]).toBe('139****8842');
    // 非敏感列不受影响
    expect(buildRosterRows(exportItems, { columns: ['name'], mask: true })[0][0]).toBe('林清扬');
  });

  it('maskIdCard / maskPhone 边界行为', () => {
    expect(maskIdCard('360102200503151234')).toBe('360102********1234');
    expect(maskIdCard('')).toBe('');
    expect(maskIdCard('12345')).toBe('*****');
    expect(maskPhone('13812345678')).toBe('138****5678');
    expect(maskPhone('')).toBe('');
    expect(maskPhone('1234567')).toBe('*******');
  });

  it('审核状态与未通过原因摘要如实导出', () => {
    const rows = buildRosterRows(exportItems, { columns: ['score', 'status', 'rejectSummary'] });
    expect(rows[0]).toEqual(['100', '通过', '']);
    expect(rows[1][1]).toBe('需退回修改');
    expect(rows[1][2]).toContain('联系电话');
  });

  it('CSV 带 UTF-8 BOM 且表头与选中列一致', () => {
    const csv = buildRosterCsv(exportItems, { columns: ['name', 'studentId'], mask: true });
    expect(csv.startsWith(UTF8_BOM)).toBe(true);
    expect(csv.slice(UTF8_BOM.length).split('\r\n')[0]).toBe('姓名,学号');
    expect(csv).toContain('林清扬,2024010101');
    expect(csv.endsWith('\r\n')).toBe(true);
  });
});

describe('v1.4 · rosterExport 原生 .xlsx', () => {
  it('ZIP 结构完整且每个 XML 部件都合法', async () => {
    const { bytes } = await buildRosterXlsx(exportItems);
    const zip = await JSZip.loadAsync(bytes);

    const required = [
      '[Content_Types].xml',
      '_rels/.rels',
      'xl/workbook.xml',
      'xl/_rels/workbook.xml.rels',
      'xl/styles.xml',
      'xl/worksheets/sheet1.xml',
    ];
    for (const name of required) expect(Object.keys(zip.files), name).toContain(name);

    for (const name of required) {
      const xml = await zip.file(name)!.async('string');
      expect(() => parseXml(xml), name).not.toThrow();
    }

    const contentTypes = await zip.file('[Content_Types].xml')!.async('string');
    expect(contentTypes).toContain('/xl/worksheets/sheet1.xml');
    expect(contentTypes).toContain('/xl/styles.xml');
  });

  it('工作表使用 inlineStr、表头加粗浅底色并给出列宽', async () => {
    const { bytes, sheetXml } = await buildRosterXlsx(exportItems, {
      columns: ['name', 'studentId'],
    });
    expect(sheetXml).toContain('t="inlineStr"');
    expect(sheetXml).toContain('<col min="1" max="1" width="12" customWidth="1"/>');
    expect(sheetXml).toContain('<c r="A1" t="inlineStr" s="1">');
    expect(sheetXml).toContain('<t xml:space="preserve">姓名</t>');
    expect(sheetXml).toContain('<t xml:space="preserve">林清扬</t>');

    const zip = await JSZip.loadAsync(bytes);
    const styles = await zip.file('xl/styles.xml')!.async('string');
    expect(styles).toContain('<b/>');
    expect(styles).toContain('FFF1F5F9');
  });

  it('公示脱敏后的值直接写进单元格', async () => {
    const { sheetXml } = await buildRosterXlsx(exportItems, { columns: ['phone'], mask: true });
    expect(sheetXml).toContain('139****8842');
    expect(sheetXml).not.toContain('13905718842');
  });

  it('XML 转义与列字母换算正确', () => {
    expect(escapeXml('a & b < c > d "e" \'f\'')).toBe('a &amp; b &lt; c &gt; d &quot;e&quot; &apos;f&apos;');
    expect(escapeXml('含\x00控制符')).toBe('含控制符');
    expect(columnLetter(0)).toBe('A');
    expect(columnLetter(25)).toBe('Z');
    expect(columnLetter(26)).toBe('AA');
    expect(columnLetter(27)).toBe('AB');
  });

  it('导出文件名区分脱敏与归档', () => {
    const now = new Date('2026-12-08T00:00:00Z');
    expect(rosterExportFileName(pack, 'xlsx', false, now)).toBe(
      'UniForm-学工汇总花名册-cn-uni-scholarship-v1-20261208.xlsx',
    );
    expect(rosterExportFileName(pack, 'csv', true, now)).toBe(
      'UniForm-学工汇总花名册-cn-uni-scholarship-v1-20261208-公示脱敏.csv',
    );
  });
});
