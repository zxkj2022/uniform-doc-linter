/**
 * v1.5.2 精修升级单元测试.
 *
 * 覆盖：
 *  - `GENERAL_FALLBACK_RULE_PACK` 通过 `validateRulePack`，冷门表格零误报 + 普适雷区正常检出；
 *  - `autoDetectPreset` 9 类精准识别 / 低置信度回退 / 批量众数决策；
 *  - `crossFileAudit` 公共套话降噪、真实抄袭稳定检出并返回重合片段、批审演示集合 1–2 对雷同；
 *  - 分节 `<w:pPr><w:sectPr>` 横向页与 `styles.xml` 表级 `tblCellMar` 继承解析；
 *  - 已通过项规则名摘要格式化；
 *  - 演示集合静态份数契约（按钮文案与实际载入份数严格一致）。
 */
import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';

import {
  applyDiagnosticFixes,
  cellMarginsOf,
  cellText,
  parseDocx,
  readPageGeometry,
  readTableSectionGeometries,
  readTableStyleCellMargins,
} from '../src/core/docxEngine';
import { descendantElements } from '../src/core/dom';
import { validateDocument, validateRulePack } from '../src/core/ruleEngine';
import { inspectBytesDeep } from '../src/core/pipeline';
import {
  detectBatchMajorityPreset,
  detectRecommendedPreset,
  GENERAL_FALLBACK_PACK_ID,
} from '../src/core/autoDetectPreset';
import { GENERAL_FALLBACK_RULE_PACK } from '../src/rules/generalFallbackRulePack';
import { SCENARIO_PRESETS, getPresetById } from '../src/rules/presets';
import {
  auditCrossFiles,
  COMMON_BOILERPLATE_PHRASES,
  denoiseForSimilarity,
  denoisedJaccardSimilarity,
  longestCommonSubstring,
  PLAGIARISM_MIN_LENGTH,
  PLAGIARISM_MIN_SUBSTRING,
  PLAGIARISM_THRESHOLD,
} from '../src/core/crossFileAudit';
import { formatPassSummary, humanizeDiagnostic, passSummaryOf, HUMANIZED_CODES } from '../src/core/humanize';
import { auditBatchCrossFiles } from '../src/core/batch';
import {
  DEMO_SAMPLES,
  generateAllDemoSamples,
  generateV151CrossFileDemoFiles,
} from '../src/core/demoGenerator';
import {
  BATCH_DEMO_FILE_COUNT,
  batchDemoButtonLabel,
  CROSS_FILE_DEMO_FILE_COUNT,
  DEMO_SAMPLE_COUNT,
  V14_DEMO_SAMPLE_COUNT,
  V151_DEMO_SAMPLE_COUNT,
} from '../src/core/demoCatalog';
import { parseXml } from '../src/core/dom';
import type { Diagnostic, ParsedDocx } from '../src/types';

/* ------------------------------------------------------------------ */
/* 测试用最小 .docx 工厂                                                */
/* ------------------------------------------------------------------ */

const W_NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';

function cellXml(text: string): string {
  return `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`;
}

function tableXml(rows: string[][], extraPr = ''): string {
  const body = rows
    .map((row) => `<w:tr>${row.map((cell) => cellXml(cell)).join('')}</w:tr>`)
    .join('');
  return `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/>${extraPr}</w:tblPr>${body}</w:tbl>`;
}

async function buildDocx(documentBody: string, stylesXml?: string): Promise<Uint8Array> {
  const zip = new JSZip();
  zip.file(
    '[Content_Types].xml',
    '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>',
  );
  zip.file(
    'word/document.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${W_NS}><w:body>${documentBody}</w:body></w:document>`,
  );
  if (stylesXml) zip.file('word/styles.xml', stylesXml);
  return zip.generateAsync({ type: 'uint8array' });
}

/** 一张「冷门表」：复学申请表 / 志愿者登记表 / 学术交流表。 */
async function buildColdForm(title: string, rows: string[][]): Promise<ParsedDocx> {
  const bytes = await buildDocx(
    `<w:p><w:r><w:t>${title}</w:t></w:r></w:p>${tableXml(rows)}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr>`,
  );
  return parseDocx(bytes, `${title}.docx`);
}

/* ------------------------------------------------------------------ */
/* 1. 通用公文基础兜底规则包                                            */
/* ------------------------------------------------------------------ */

describe('v1.5.2 · GENERAL_FALLBACK_RULE_PACK', () => {
  it('自身通过 validateRulePack，且不加入 9 套 PRESETS（完全向后兼容）', () => {
    expect(GENERAL_FALLBACK_RULE_PACK.id).toBe('cn-uni-general-v1');
    expect(GENERAL_FALLBACK_PACK_ID).toBe('cn-uni-general-v1');
    expect(() => validateRulePack(GENERAL_FALLBACK_RULE_PACK)).not.toThrow();
    expect(validateRulePack(GENERAL_FALLBACK_RULE_PACK).id).toBe('cn-uni-general-v1');
    expect(SCENARIO_PRESETS).toHaveLength(9);
    expect(
      SCENARIO_PRESETS.some((preset) => preset.id === GENERAL_FALLBACK_RULE_PACK.id),
    ).toBe(false);
    expect(getPresetById('cn-uni-general-v1')).toBeUndefined();
  });

  it('冷门「复学申请表」：零场景专属缺项误报', async () => {
    const doc = await buildColdForm('复学申请表', [
      ['姓名', '陆知行'],
      ['身份证号', ''],
      ['复学原因', '因病休学期满，经校医院复查已康复。'],
      ['家长意见', '同意复学。'],
    ]);
    const result = validateDocument(doc, GENERAL_FALLBACK_RULE_PACK);
    const codes = result.diagnostics.map((item) => item.code);

    // 绝不因为「没有申请理由 / 入团时间 / 生源地 / 实习周数」而报错。
    expect(codes).not.toContain('FIELD_REQUIRED');
    expect(codes).not.toContain('FIELD_LENGTH');
    expect(codes).not.toContain('ID_INVALID');
    expect(result.errorCount).toBe(0);
  });

  it('冷门「志愿者登记表」：零场景专属缺项误报', async () => {
    const doc = await buildColdForm('志愿者登记表', [
      ['姓名', '周予安'],
      ['身份证号', ''],
      ['服务项目', '社区助老'],
    ]);
    const result = validateDocument(doc, GENERAL_FALLBACK_RULE_PACK);
    expect(result.errorCount).toBe(0);
    expect(result.diagnostics.some((item) => item.code === 'FIELD_REQUIRED')).toBe(false);
  });

  it('申请理由半角标点只发人工核对警告，普通正文不触发', async () => {
    const reason = await buildColdForm('奖学金申请表', [
      ['申请理由', `本人学习认真,积极参加活动${'并完成学业'.repeat(35)}.`],
    ]);
    const result = validateDocument(reason, { ...GENERAL_FALLBACK_RULE_PACK, fields: [
      { key: 'reason', label: '申请理由', aliases: ['申请理由'], required: false, kind: 'longText' },
    ] });
    const punctuation = result.diagnostics.find((item) => item.code === 'APPLICATION_REASON_PUNCTUATION');
    expect(punctuation?.severity).toBe('warning');
    expect(punctuation?.autoFixable).toBe(false);
    expect(punctuation?.fix).toBeUndefined();
    expect(humanizeDiagnostic(punctuation!, GENERAL_FALLBACK_RULE_PACK).howToFix).toContain('不会自动替换');

    const body = await parseDocx(await buildDocx(
      `<w:p><w:r><w:t>普通正文：申请注意事项 2024-2025 学年；另一段 2025－2026 学年。</w:t></w:r></w:p>${tableXml([['姓名', '陆知行']])}<w:sectPr/>`,
    ), '正文.docx');
    const bodyResult = validateDocument(body, GENERAL_FALLBACK_RULE_PACK);
    expect(bodyResult.diagnostics.some((item) => item.code === 'APPLICATION_REASON_PUNCTUATION')).toBe(false);
    expect(bodyResult.diagnostics.some((item) => item.code === 'YEAR_RANGE_DASH_MIXED')).toBe(false);
  });

  it('表格可见正文混用年份范围半角与全角连字符时提示', async () => {
    const parsed = await buildColdForm('奖学金申请表', [
      ['学年', '2024-2025 学年'],
      ['说明', '2025－2026 学年'],
    ]);
    const diagnostics = validateDocument(parsed, GENERAL_FALLBACK_RULE_PACK).diagnostics;
    const ranges = diagnostics.filter((item) => item.code === 'YEAR_RANGE_DASH_MIXED');
    expect(ranges).toHaveLength(2);
    expect(ranges.map((item) => item.originalValue)).toEqual(['2024-2025 学年', '2025－2026 学年']);
    expect(ranges.every((item) => item.severity === 'warning' && !item.autoFixable)).toBe(true);
  });

  it('仅展开签字审核落款日期格的年月日标记，普通正文不改', async () => {
    const bytes = await buildDocx(
      `${tableXml([
        ['辅导员签字', '王老师', '日期', '年月日'],
        ['说明', '年月日', '', ''],
      ])}<w:sectPr/>`,
    );
    const parsed = await parseDocx(bytes, '落款日期.docx');
    const result = validateDocument(parsed, GENERAL_FALLBACK_RULE_PACK);
    const closing = result.diagnostics.find((item) => item.code === 'CLOSING_DATE_MARK_SPACING');
    expect(closing?.coordinate).toBe('Table 1 · R1C4');
    expect(closing?.autoFixable).toBe(true);
    expect(closing?.fix?.type).toBe('cellTextAt');
    expect(result.diagnostics.some((item) => item.code === 'CLOSING_DATE_MARK_SPACING' && item.coordinate === 'Table 1 · R2C2')).toBe(false);

    const applied = applyDiagnosticFixes(result.fields, [closing!], parsed);
    expect(applied).toHaveLength(1);
    expect(cellText(parsed.tables[0].rows[0][3].tc)).toBe('年    月    日');
    expect(cellText(parsed.tables[0].rows[1][1].tc)).toBe('年月日');
  });

  it('落款单元格内连写年月日时原位展开；普通正文年月日不触发', async () => {
    const parsed = await buildColdForm('普通表', [
      ['审核意见', '同意。'],
      ['填表日期：年月日', ''],
      ['申请理由', '内容年月日。'],
    ]);
    const result = validateDocument(parsed, GENERAL_FALLBACK_RULE_PACK);
    const closing = result.diagnostics.find((item) => item.code === 'CLOSING_DATE_MARK_SPACING');
    expect(closing?.coordinate).toBe('Table 1 · R2C1');
    expect(closing?.fix?.type).toBe('cellTextAt');
    expect(result.diagnostics.some((item) => item.code === 'CLOSING_DATE_MARK_SPACING' && item.coordinate === 'Table 1 · R3C2')).toBe(false);
  });

  it('新增规则码具备专属人话文案', () => {
    for (const code of ['APPLICATION_REASON_PUNCTUATION', 'YEAR_RANGE_DASH_MIXED', 'CLOSING_DATE_MARK_SPACING']) {
      expect(HUMANIZED_CODES).toContain(code);
      const human = humanizeDiagnostic({
        id: `${code}#0`, code, layer: 'field', severity: 'warning', title: '测试项',
        coordinate: 'Table 1 · R1C1', originalValue: '原值', expected: '期望值',
        message: '诊断说明', autoFixable: false,
      }, GENERAL_FALLBACK_RULE_PACK);
      expect(human.headline).not.toBe(code);
      expect(human.howToFix.length).toBeGreaterThan(0);
    }
  });

  it('身份证号只在表内填写时校验：填错必报、留空不报', async () => {
    const bad = await buildColdForm('学术交流申请表', [
      ['姓名', '沈砚舟'],
      // 正确校验码应为 3，写成 X 必然校验失败。
      ['身份证号', '11010120050901123X'],
    ]);
    const badResult = validateDocument(bad, GENERAL_FALLBACK_RULE_PACK);
    expect(badResult.diagnostics.some((item) => item.code === 'ID_CHECKSUM')).toBe(true);

    const good = await buildColdForm('学术交流申请表', [
      ['姓名', '沈砚舟'],
      ['身份证号', '110101200509011233'],
    ]);
    const goodResult = validateDocument(good, GENERAL_FALLBACK_RULE_PACK);
    expect(goodResult.diagnostics.some((item) => item.code === 'ID_CHECKSUM')).toBe(false);
    expect(goodResult.errorCount).toBe(0);

    const empty = await buildColdForm('学术交流申请表', [
      ['姓名', '沈砚舟'],
      ['身份证号', ''],
    ]);
    const emptyResult = validateDocument(empty, GENERAL_FALLBACK_RULE_PACK);
    expect(emptyResult.diagnostics.some((item) => item.code.startsWith('ID_'))).toBe(false);
  });

  it('普适格式雷区正常检出：日期格式内部一致性', async () => {
    const mismatch = await buildColdForm('复学申请表', [
      ['姓名', '陆知行'],
      ['出生年月', '2005年9月'],
    ]);
    const mismatchResult = validateDocument(mismatch, GENERAL_FALLBACK_RULE_PACK);
    const styleIssue = mismatchResult.diagnostics.find(
      (item) => item.code === 'DATE_STYLE_MISMATCH',
    );
    expect(styleIssue).toBeTruthy();
    expect(styleIssue?.expected).toBe('2005年09月');
    expect(styleIssue?.severity).toBe('warning');
    const standard = await buildColdForm('复学申请表', [['出生年月', '2005年09月']]);
    expect(validateDocument(standard, GENERAL_FALLBACK_RULE_PACK).diagnostics).toContainEqual(
      expect.objectContaining({ code: 'FIELD_OK', originalValue: '2005年09月' }),
    );

    const irregular = await buildColdForm('复学申请表', [
      ['姓名', '陆知行'],
      ['出生年月', '2005.09.01'],
    ]);
    const irregularResult = validateDocument(irregular, GENERAL_FALLBACK_RULE_PACK);
    const irregularIssue = irregularResult.diagnostics.find(
      (item) => item.code === 'DATE_IRREGULAR',
    );
    expect(irregularIssue).toBeTruthy();
    expect(irregularIssue?.severity).toBe('error');
  });

  it('普适格式雷区正常检出：公文字体白名单（仅警告，不判必须改）', async () => {
    const bytes = await buildDocx(
      `<w:p><w:r><w:t>复学申请表</w:t></w:r></w:p>${tableXml([['姓名', '陆知行']])}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr>`
        .replace(
          '<w:r><w:t>陆知行</w:t></w:r>',
          '<w:r><w:rPr><w:rFonts w:ascii="Comic Sans MS" w:eastAsia="Comic Sans MS"/></w:rPr><w:t>陆知行</w:t></w:r>',
        ),
    );
    const doc = await parseDocx(bytes, '复学申请表.docx');
    const result = validateDocument(doc, GENERAL_FALLBACK_RULE_PACK);
    const font = result.diagnostics.find((item) => item.code === 'FONT_NOT_ALLOWED');
    expect(font?.severity).toBe('warning');
    expect(result.errorCount).toBe(0);
  });
});

describe('入学与毕业年份核对', () => {
  const graduate = getPresetById('cn-uni-graduate-v1')!.pack;
  function warnings(doc: ParsedDocx, pack = GENERAL_FALLBACK_RULE_PACK) {
    return validateDocument(doc, pack).diagnostics.filter((item) => item.code.startsWith('STUDY_SPAN_'));
  }

  it('9 套预设和通用包缺少出生年月、身份证、学制时仍只提醒一次，定位毕业栏且不自动改', async () => {
    const doc = await buildColdForm('登记表', [['入学年月', '2024年9月', '预计毕业年月', '2031.06']]);
    for (const pack of [...SCENARIO_PRESETS.map((item) => item.pack), GENERAL_FALLBACK_RULE_PACK]) {
      const issues = warnings(doc, pack);
      expect(issues, pack.id).toHaveLength(1);
      expect(issues[0]).toMatchObject({
        code: 'STUDY_SPAN_OUT_OF_RANGE', layer: 'cross', severity: 'warning', autoFixable: false,
        location: { tableIndex: 1, row: 1, col: 4 }, coordinate: 'Table 1 · R1C4',
        originalValue: '入学 2024年9月 → 毕业 2031.06',
      });
      expect(issues[0].message).toContain('2–6 年');
      expect(issues[0].fix).toBeUndefined();
    }
  });

  it('并列表头只取正下方的值，单格内联日期定位到所在单元格', async () => {
    const stacked = await buildColdForm('登记表', [
      ['入学时间', '毕业年月', '学制'], ['2024.09', '2025.06', '4年'],
    ]);
    expect(warnings(stacked)[0]?.coordinate).toBe('Table 1 · R2C2');
    const inline = await buildColdForm('登记表', [['入学年月：2024年', '预计毕业时间：2031年6月']]);
    expect(warnings(inline)[0]?.coordinate).toBe('Table 1 · R1C2');
  });

  it.each([
    ['入学时间', '2024', '毕业时间', '2024年'],
    ['入学年月', '2024.09', '毕业年月', '2023.06'],
    ['入校时间', '2024年2月29日', '预计毕业时间', '2025-12-31'],
    ['入 学 时 间：', '2024/9/1', '预计毕业年月', '2031年6月'],
  ])('%s %s 到 %s %s 超出范围', async (label, start, other, end) => {
    const doc = await buildColdForm('登记表', [[label, start], [other, end]]);
    expect(warnings(doc)).toHaveLength(1);
  });

  it.each([
    ['2024.12', '2026.01'], ['2024年', '2028'], ['2024-01-01', '2030-12-31'],
  ])('%s 到 %s 按年份差判断，含 2 和 6 两端', async (start, end) => {
    const doc = await buildColdForm('登记表', [['入学时间', start], ['毕业时间', end]]);
    expect(warnings(doc)).toEqual([]);
  });

  it.each<[string, string, string | null]>([
    ['2027年09月', '4年', null], // 恰差 12 个月
    ['2027年08月', '4年', 'STUDY_SPAN_MISMATCH'],
    ['2025年06月', '4年', 'STUDY_SPAN_MISMATCH'], // 两项同时命中
    ['2031年06月', '7年', 'STUDY_SPAN_OUT_OF_RANGE'],
    ['2031年06月', '', 'STUDY_SPAN_OUT_OF_RANGE'],
    ['2028年06月', '如：2年', null],
  ])('毕业登记预设保留按月的学制核对并去重，毕业 %s，学制「%s」', async (end, length, code) => {
    const doc = await buildColdForm('毕业登记表', [
      ['入学时间', '2024年09月'], ['毕业时间', end], ['学制', length],
    ]);
    const issues = warnings(doc, graduate);
    expect(issues.map((issue) => issue.code)).toEqual(code ? [code] : []);
    if (code === 'STUDY_SPAN_MISMATCH') {
      expect(issues[0]).toMatchObject({ expected: '学制 4 年', severity: 'warning', autoFixable: false });
    }
  });

  it.each([
    ['', '2034'], ['2024.09', '____年__月'], ['2024年__月', '2034年'], ['2024', '202_年'],
    ['如：2024年9月', '2034'], ['2024', '请填写2034年毕业时间'], ['2024', '2034年级'],
    ['2024.13', '2034'], ['2024', '2034-02-29'], ['2024', '2034.06 至 2035.07'],
  ])('空白、占位或非明确日期不推断年份「%s」「%s」', async (start, end) => {
    const doc = await buildColdForm('登记表', [['入学年月', start], ['毕业年月', end], ['学制', '4年']]);
    expect(warnings(doc, graduate)).toEqual([]);
  });

  it.each([
    ['入学时间', '高中毕业时间'], ['小学入学年月', '毕业年月'], ['入学时间', '毕业答辩时间'],
    ['出生年月', '预计毕业时间'], ['入学时间', '填表日期'],
  ])('不混用其他日期「%s」「%s」', async (first, second) => {
    const doc = await buildColdForm('登记表', [[first, '2010.09'], [second, '2028.06'], ['学制', '4年']]);
    expect(warnings(doc, graduate)).toEqual([]);
    expect(warnings(doc)).toEqual([]);
  });
});

/* ------------------------------------------------------------------ */
/* 2. 自动识别分类器                                                    */
/* ------------------------------------------------------------------ */

describe('v1.5.2 · autoDetectPreset', () => {
  const NINE_CASES: { title: string; headers: string[]; expectId: string }[] = [
    {
      title: '国家奖学金申请表',
      headers: ['申请理由', '家庭经济情况', '获奖情况', '申请等级'],
      expectId: 'cn-uni-scholarship-v1',
    },
    {
      title: '三好学生评优评先推荐表',
      headers: ['主要事迹', '获奖情况', '班级评议'],
      expectId: 'cn-uni-merit-v1',
    },
    {
      title: '入党积极分子推优考察表',
      headers: ['入团时间', '个人自传', '党支部意见'],
      expectId: 'cn-uni-party-v1',
    },
    {
      title: '家庭经济困难学生认定申请表',
      headers: ['家庭人口', '人均年收入', '认定类型'],
      expectId: 'cn-uni-aid-v1',
    },
    {
      title: '毕业生登记与就业推荐表',
      headers: ['生源地', '就业意向', '学制', '培养方式'],
      expectId: 'cn-uni-graduate-v1',
    },
    {
      title: '毕业实习鉴定表',
      headers: ['实习单位', '实习开始时间', '实习总结'],
      expectId: 'cn-uni-internship-v1',
    },
    {
      title: '毕业论文（设计）开题报告',
      headers: ['论文题目', '开题日期', '研究内容'],
      expectId: 'cn-uni-thesis-v1',
    },
    {
      title: '学位论文盲审表',
      headers: ['学科专业', '研究方向', '内容摘要'],
      expectId: 'cn-uni-blind-review-v1',
    },
    {
      title: '学籍异动申请表',
      headers: ['申请类型', '办理事项', '课程代码'],
      expectId: 'cn-uni-academic-v1',
    },
  ];

  it('9 类特征标题 / 表头全部精准识别为高置信度', async () => {
    for (const item of NINE_CASES) {
      const doc = await buildColdForm(
        item.title,
        item.headers.map((header) => [header, '']),
      );
      const result = detectRecommendedPreset(doc);
      expect(result.confidence, item.title).toBe('high');
      expect(result.presetId, item.title).toBe(item.expectId);
      expect(result.matchedSignals.length).toBeGreaterThan(0);
    }
  });

  it('冷门 / 未知表回退通用兜底（低置信度，presetId 为 null）', async () => {
    const reentry = await buildColdForm('复学申请表', [
      ['姓名', '陆知行'],
      ['复学原因', '休学期满'],
    ]);
    expect(detectRecommendedPreset(reentry)).toMatchObject({
      presetId: null,
      confidence: 'low',
    });

    const volunteer = await buildColdForm('志愿者登记表', [
      ['姓名', '周予安'],
      ['服务项目', '社区助老'],
    ]);
    expect(detectRecommendedPreset(volunteer)).toMatchObject({
      presetId: null,
      confidence: 'low',
    });

    const exchange = await buildColdForm('学术交流申请表', [
      ['姓名', '沈砚舟'],
      ['交流学校', '某某大学'],
    ]);
    expect(detectRecommendedPreset(exchange)).toMatchObject({
      presetId: null,
      confidence: 'low',
    });
  });

  it('识别是确定性的：同一份文档反复判定结果完全一致', async () => {
    const doc = await buildColdForm('国家奖学金申请表', [
      ['申请理由', ''],
      ['获奖情况', ''],
    ]);
    const first = detectRecommendedPreset(doc);
    const second = detectRecommendedPreset(doc);
    expect(second).toEqual(first);
  });

  it('detectBatchMajorityPreset 按众数命中场景统一锁定', async () => {
    const scholarship = await buildColdForm('国家奖学金申请表', [
      ['申请理由', ''],
      ['家庭经济情况', ''],
    ]);
    const cold = await buildColdForm('复学申请表', [['姓名', '陆知行']]);

    const majority = detectBatchMajorityPreset([scholarship, scholarship, cold]);
    expect(majority.presetId).toBe('cn-uni-scholarship-v1');
    expect(majority.majorityCount).toBe(2);
    expect(majority.total).toBe(3);
  });

  it('detectBatchMajorityPreset 无众数共识时返回 null（统一用通用兜底）', async () => {
    const a = await buildColdForm('国家奖学金申请表', [
      ['申请理由', ''],
      ['家庭经济情况', ''],
    ]);
    const b = await buildColdForm('毕业实习鉴定表', [
      ['实习单位', ''],
      ['实习开始时间', ''],
    ]);
    expect(detectBatchMajorityPreset([a, b])).toMatchObject({
      presetId: null,
      majorityCount: 0,
    });

    const cold = await buildColdForm('复学申请表', [['姓名', '陆知行']]);
    expect(detectBatchMajorityPreset([cold, cold])).toMatchObject({
      presetId: null,
      majorityCount: 0,
    });
  });
});

/* ------------------------------------------------------------------ */
/* 3. 跨文件雷同查重去噪                                                */
/* ------------------------------------------------------------------ */

describe('v1.5.2 · crossFileAudit 查重降噪', () => {
  const BOILERPLATE =
    '本人自入校以来思想积极要求进步，严格遵守学校各项规章制度，尊敬师长，团结同学，学习刻苦认真，积极参加社会实践，在今后的学习生活中我会更加努力，特此申请，恳请领导批准。';

  it('内置高校申请表高频公共套话停用短语表', () => {
    expect(COMMON_BOILERPLATE_PHRASES.length).toBeGreaterThan(20);
    expect(COMMON_BOILERPLATE_PHRASES).toContain('特此申请');
    expect(COMMON_BOILERPLATE_PHRASES).toContain('恳请领导批准');
    // 长句优先排序，避免短句先被吃掉。
    expect(COMMON_BOILERPLATE_PHRASES[0].length).toBeGreaterThanOrEqual(
      COMMON_BOILERPLATE_PHRASES[COMMON_BOILERPLATE_PHRASES.length - 1].length,
    );
  });

  it('仅含公共套话的两份文档不误报雷同', () => {
    // 纯套话在降噪后不足以参与比对（有效文本 < 60 字）。
    expect(denoiseForSimilarity(BOILERPLATE).length).toBeLessThan(PLAGIARISM_MIN_LENGTH);
    expect(denoisedJaccardSimilarity(BOILERPLATE, BOILERPLATE)).toBeGreaterThan(0);

    const result = auditCrossFiles([
      {
        id: 'a',
        fileName: 'a.docx',
        name: '甲',
        idCard: '',
        phone: '',
        studentId: '',
        reasonText: BOILERPLATE,
      },
      {
        id: 'b',
        fileName: 'b.docx',
        name: '乙',
        idCard: '',
        phone: '',
        studentId: '',
        reasonText: BOILERPLATE,
      },
    ]);
    expect(result.plagiarism).toHaveLength(0);
  });

  it('真实抄袭稳定检出并返回重合片段', () => {
    const shared =
      '连续两学年学业成绩排名专业前百分之五，先后通过大学英语六级与全国计算机等级考试三级，并在管理科学学报本科生专栏发表论文一篇。';
    const a = `${BOILERPLATE}${shared}`;
    const b = `${BOILERPLATE}${shared}此外我还利用寒暑假参与了家乡街道办事处的便民服务志愿引导工作。`;

    const result = auditCrossFiles([
      { id: 'a', fileName: 'a.docx', name: '甲', idCard: '', phone: '', studentId: '', reasonText: a },
      { id: 'b', fileName: 'b.docx', name: '乙', idCard: '', phone: '', studentId: '', reasonText: b },
    ]);
    expect(result.plagiarism).toHaveLength(1);
    // 触发口径是「Jaccard ≥ 70%」或「最长连续重合子串 ≥ 35 字」，二者满足其一即可。
    const pair = result.plagiarism[0];
    const triggered =
      pair.similarity >= PLAGIARISM_THRESHOLD ||
      pair.matchedSnippet.length >= PLAGIARISM_MIN_SUBSTRING;
    expect(triggered).toBe(true);
    expect(pair.matchedSnippet.length).toBeGreaterThanOrEqual(PLAGIARISM_MIN_SUBSTRING);
  });

  it('两份各有独立表述的正常同学文档不误报', () => {
    const a =
      '进入大学后我把重心放在算法与系统能力的训练上，程序设计课程设计获评优秀，独立完成了基于 Spark 的校园一卡通消费数据清洗与可视化分析系统。';
    const b =
      '我的专业方向是新闻传播学，三年来累计在省级以上媒体发表深度报道十一篇，其中两篇获中国高校校报好新闻奖，另有三篇被地方党报转载。';
    const result = auditCrossFiles([
      { id: 'a', fileName: 'a.docx', name: '甲', idCard: '', phone: '', studentId: '', reasonText: a },
      { id: 'b', fileName: 'b.docx', name: '乙', idCard: '', phone: '', studentId: '', reasonText: b },
    ]);
    expect(result.plagiarism).toHaveLength(0);
  });

  it('最长连续重合子串返回真实重合片段', () => {
    const common = longestCommonSubstring(
      '前缀甲某某连续两学年学业成绩排名专业前五',
      '前缀乙某某连续两学年学业成绩排名专业前五后缀',
    );
    expect(common.length).toBeGreaterThanOrEqual(14);
    expect(common.snippet).toContain('连续两学年学业成绩排名专业前五');
  });

  it('批审演示集合只产出 1–2 对清晰雷同（不再误报 17 对）', async () => {
    const [samples, crossFile] = await Promise.all([
      generateAllDemoSamples(),
      generateV151CrossFileDemoFiles(),
    ]);
    const SCHOLARSHIP = getPresetById('cn-uni-scholarship-v1')!.pack;
    const all: { name: string; bytes: Uint8Array }[] = [
      ...samples.map((sample) => ({ name: sample.fileName, bytes: sample.bytes })),
      ...crossFile.map((file) => ({ name: file.name, bytes: file.bytes })),
    ];
    expect(all).toHaveLength(BATCH_DEMO_FILE_COUNT);

    const items = await Promise.all(
      all.map(async (file, index) => {
        const inspection = await inspectBytesDeep(file.bytes, file.name, SCHOLARSHIP);
        return {
          id: `demo-${index}`,
          fileName: file.name,
          bytes: file.bytes,
          parsed: inspection.parsed,
          result: inspection.result,
          error: null,
          formatIssue: null,
          fixed: null,
        };
      }),
    );

    const audit = auditBatchCrossFiles(items as never);
    expect(audit.plagiarism.length).toBeGreaterThanOrEqual(1);
    expect(audit.plagiarism.length).toBeLessThanOrEqual(2);
    for (const pair of audit.plagiarism) {
      expect(pair.matchedSnippet.length).toBeGreaterThan(0);
    }
  });
});

/* ------------------------------------------------------------------ */
/* 4. 分节横向页边界与表级边距继承链                                    */
/* ------------------------------------------------------------------ */

describe('v1.5.2 · 分节页几何与 tblCellMar 继承', () => {
  it('段落级 <w:pPr><w:sectPr> 横向页：表格归属到真实所在节', async () => {
    const landscapeSect =
      '<w:p><w:pPr><w:sectPr><w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/><w:pgMar w:top="720" w:right="720" w:bottom="720" w:left="720"/></w:sectPr></w:pPr></w:p>';
    const bytes = await buildDocx(
      `${tableXml([['第一张表', '横向节']])}${landscapeSect}${tableXml([['第二张表', '纵向节']])}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr>`,
    );
    const doc = await parseDocx(bytes, '分节.docx');

    // 段落级分节符结束的是「它之前的那一节」：第一张表在横向节，第二张表在纵向节。
    expect(doc.tables[0].pageGeometry.orientation).toBe('landscape');
    expect(doc.tables[0].pageGeometry.widthTwips).toBe(16838);
    expect(doc.tables[0].pageGeometry.heightTwips).toBe(11906);
    expect(doc.tables[0].pageGeometry.marginLeft).toBe(720);
    expect(doc.tables[1].pageGeometry.orientation).toBe('portrait');

    // 文档级默认几何保持向后兼容（取最后一节）。
    expect(readPageGeometry(doc.document).orientation).toBe('portrait');
  });

  it('readTableSectionGeometries 按文档流顺序结算每一节', async () => {
    const bytes = await buildDocx(
      `${tableXml([['A', '1']])}<w:p><w:pPr><w:sectPr><w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/></w:sectPr></w:pPr></w:p>${tableXml([['B', '2']])}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr>`,
    );
    const doc = await parseDocx(bytes, '分节.docx');
    const body = descendantElements(doc.document.documentElement, 'body')[0];
    const map = readTableSectionGeometries(body);
    const geometries = [...map.values()].map((geometry) => geometry.orientation);
    expect(geometries).toEqual(['landscape', 'portrait']);
  });

  it('styles.xml 中 tblStyle 定义的 tblCellMar 进入继承链', async () => {
    const styles = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles ${W_NS}><w:style w:type="table" w:styleId="UniGrid"><w:tblPr><w:tblCellMar><w:top w:w="40" w:type="dxa"/><w:left w:w="320" w:type="dxa"/><w:bottom w:w="40" w:type="dxa"/><w:right w:w="320" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style></w:styles>`;
    const bytes = await buildDocx(
      `${tableXml([['姓名', '陆知行']], '<w:tblStyle w:val="UniGrid"/>')}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr>`,
      styles,
    );
    const doc = await parseDocx(bytes, '样式.docx');

    const margins = readTableStyleCellMargins(
      await doc.zip.file('word/styles.xml')!.async('string'),
    );
    expect(margins.has('UniGrid')).toBe(true);

    const tbl = doc.tables[0].tbl;
    const tc = doc.tables[0].rows[0][0].tc;
    const inherited = cellMarginsOf(tc, tbl, margins.get('UniGrid') ?? null);
    expect(inherited.left).toBe(320);
    expect(inherited.right).toBe(320);
    expect(inherited.top).toBe(40);

    // 表格自带 tblCellMar 时优先级更高。
    const own = cellMarginsOf(
      tc,
      parseXml(
        `<w:tbl ${W_NS}><w:tblPr><w:tblCellMar><w:left w:w="108" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr></w:tbl>`,
      ).documentElement,
      margins.get('UniGrid') ?? null,
    );
    expect(own.left).toBe(108);
  });

  it('没有 tblStyle 时回退到默认 108 twips', async () => {
    const bytes = await buildDocx(
      `${tableXml([['姓名', '陆知行']])}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr>`,
    );
    const doc = await parseDocx(bytes, '默认.docx');
    const margins = cellMarginsOf(doc.tables[0].rows[0][0].tc, doc.tables[0].tbl);
    expect(margins.left).toBe(108);
    expect(margins.right).toBe(108);
  });
});

/* ------------------------------------------------------------------ */
/* 5. 已通过项规则名摘要                                                */
/* ------------------------------------------------------------------ */

describe('v1.5.2 · 已通过项规则名摘要', () => {
  const SCHOLARSHIP = getPresetById('cn-uni-scholarship-v1')!.pack;

  const base: Omit<Diagnostic, 'code' | 'title' | 'fieldKey' | 'originalValue'> = {
    id: 'x',
    layer: 'field',
    severity: 'pass',
    coordinate: 'T1 · R1C1',
    message: '这一项没问题',
    expected: '',
    autoFixable: false,
  };

  it('民族 / 政治面貌 / 身份证 / 字体 输出具体规则名与精简结果', () => {
    expect(
      formatPassSummary(
        { ...base, code: 'FIELD_OK', title: '民族', fieldKey: 'ethnic', originalValue: '汉族' },
        SCHOLARSHIP,
      ),
    ).toBe('民族规范 · 汉族');

    expect(
      formatPassSummary(
        {
          ...base,
          code: 'FIELD_OK',
          title: '政治面貌',
          fieldKey: 'political',
          originalValue: '共青团员',
        },
        SCHOLARSHIP,
      ),
    ).toBe('政治面貌全称 · 共青团员');

    expect(
      formatPassSummary(
        {
          ...base,
          code: 'FIELD_OK',
          title: '身份证号',
          fieldKey: 'idCard',
          originalValue: '110101200509011234',
        },
        SCHOLARSHIP,
      ),
    ).toBe('身份证校验码 · 18 位校验通过');

    expect(
      formatPassSummary(
        { ...base, code: 'FONT_OK', title: '字体', originalValue: '宋体' },
        SCHOLARSHIP,
      ),
    ).toBe('公文字体规范 · 宋体');
  });

  it('不再输出千篇一律的「这一项没问题」', () => {
    const summary = passSummaryOf(
      {
        ...base,
        code: 'FIELD_OK',
        title: '学号',
        fieldKey: 'studentId',
        originalValue: '2024010101',
      },
      SCHOLARSHIP,
    );
    expect(summary.rule).not.toContain('没问题');
    expect(summary.result).toBe('10 位纯数字');
  });

  it('分页与交叉核验给出可读结论', () => {
    expect(
      formatPassSummary(
        {
          ...base,
          code: 'PAGINATION_OK',
          title: '分页',
          originalValue: '',
        },
        SCHOLARSHIP,
      ),
    ).toBe('分页与串页 · 整表未跨页');

    expect(
      formatPassSummary(
        {
          ...base,
          code: 'CROSS_OK',
          title: '交叉核验',
          originalValue: '',
          expected: '男',
        },
        SCHOLARSHIP,
      ),
    ).toBe('身份证交叉核验 · 男');
  });
});

/* ------------------------------------------------------------------ */
/* 6. 演示集合静态份数契约                                              */
/* ------------------------------------------------------------------ */

describe('v1.5.2 · 演示份数文案校准', () => {
  it('静态契约与真实演示集合长度严格一致（按钮文案不再穿帮）', async () => {
    const [samples, crossFile] = await Promise.all([
      generateAllDemoSamples(),
      generateV151CrossFileDemoFiles(),
    ]);
    expect(samples).toHaveLength(DEMO_SAMPLE_COUNT);
    expect(DEMO_SAMPLES).toHaveLength(DEMO_SAMPLE_COUNT);
    expect(crossFile).toHaveLength(CROSS_FILE_DEMO_FILE_COUNT);
    expect(samples.length + crossFile.length).toBe(BATCH_DEMO_FILE_COUNT);
    expect(batchDemoButtonLabel()).toBe(`一键载入全班 ${BATCH_DEMO_FILE_COUNT} 份演示样表`);
  });

  it('按钮文案里的份数等于实际载入后的「总份数」', async () => {
    const [samples, crossFile] = await Promise.all([
      generateAllDemoSamples(),
      generateV151CrossFileDemoFiles(),
    ]);
    const total = samples.length + crossFile.length;
    expect(batchDemoButtonLabel()).toContain(String(total));
    expect(V14_DEMO_SAMPLE_COUNT).toBeGreaterThan(0);
    expect(V151_DEMO_SAMPLE_COUNT).toBeGreaterThan(0);
  });
});
