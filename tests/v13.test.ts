import { describe, expect, it } from 'vitest';
import {
  aidPack,
  graduatePack,
  internshipPack,
  SCENARIO_MATRIX,
  SCENARIO_PRESETS,
} from '../src/rules/presets';
import { scholarshipRulePack } from '../src/rules/scholarshipRulePack';
import { DEMO_NOTICES } from '../src/rules/demoNotices';
import { validateDocument, validateRulePack } from '../src/core/ruleEngine';
import { applyRuleChanges, compileNoticeLocally } from '../src/core/noticeCompiler';
import {
  applyRuleOverrides,
  buildRuleOverrides,
  buildRuleShareUrl,
  decodeRuleShare,
  encodeRuleShare,
  parseRuleShareHash,
  RULE_HASH_KEY,
} from '../src/core/ruleShare';
import {
  AUDIT_CSV_HEADERS,
  buildAuditCsv,
  buildAuditRow,
  escapeCsvCell,
  UTF8_BOM,
} from '../src/core/csvExport';
import {
  HUMANIZED_CODES,
  humanizeCoordinate,
  humanizeDiagnostic,
  humanizeSummary,
} from '../src/core/humanize';
import { inspectBatch, type BatchItem } from '../src/core/batch';
import { DEMO_SAMPLES, buildDemoDocx, generateAllDemoSamples } from '../src/core/demoGenerator';
import { inspectBytes } from '../src/core/pipeline';
import type { Diagnostic, RulePack } from '../src/types';

const pack = scholarshipRulePack;

/* ------------------------------------------------------------------ */
/* 6 套校园表格预设                                                    */
/* ------------------------------------------------------------------ */

describe('v1.3 · 大一到大四 9 套场景预设', () => {
  it('共 9 套预设，全部通过 validateRulePack', () => {
    expect(SCENARIO_PRESETS).toHaveLength(9);
    for (const preset of SCENARIO_PRESETS) {
      const roundTrip = validateRulePack(JSON.parse(JSON.stringify(preset.pack)));
      expect(roundTrip.id, preset.id).toBe(preset.id);
      expect(roundTrip.fields.length, preset.id).toBeGreaterThan(0);
    }
  });

  it('新增 3 套预设的命名模板、日期写法与关键字段符合场景定义', () => {
    expect(aidPack.id).toBe('cn-uni-aid-v1');
    expect(aidPack.fileName.defaultFormName).toBe('家庭经济困难认定表');
    expect(aidPack.fileName.patternDescription).toBe('学号-姓名-表名.docx');
    expect(aidPack.fields.find((f) => f.key === 'familySize')?.required).toBe(true);
    expect(aidPack.fields.find((f) => f.key === 'perCapitaIncome')?.required).toBe(true);
    expect(aidPack.fields.find((f) => f.key === 'aidReason')?.minLength).toBe(100);

    expect(graduatePack.id).toBe('cn-uni-graduate-v1');
    expect(graduatePack.fileName.defaultFormName).toBe('毕业生登记表');
    expect(graduatePack.layout.pageBreakSeverity).toBe('error');
    expect(graduatePack.fields.find((f) => f.key === 'hometown')?.aliases).toContain('生源所在地');
    expect(graduatePack.fields.find((f) => f.key === 'hometown')?.aliases).toContain('籍贯');
    expect(graduatePack.fields.find((f) => f.key === 'major')?.required).toBe(true);
    expect(graduatePack.fields.find((f) => f.key === 'graduationDate')?.kind).toBe('yearMonth');
    expect(graduatePack.fields.find((f) => f.key === 'selfEvaluation')?.minLength).toBe(150);

    expect(internshipPack.id).toBe('cn-uni-internship-v1');
    expect(internshipPack.fileName.defaultFormName).toBe('实习鉴定表');
    expect(internshipPack.fileName.templateTokens).toEqual([
      'className',
      'studentId',
      'name',
      'docTitle',
    ]);
    expect(internshipPack.fields.find((f) => f.key === 'organization')?.required).toBe(true);
    expect(internshipPack.fields.find((f) => f.key === 'supervisor')?.required).toBe(true);
    expect(internshipPack.fields.find((f) => f.key === 'summary')?.minLength).toBe(150);
  });

  it('场景矩阵覆盖 9 张表且都能映射到真实预设', () => {
    expect(SCENARIO_MATRIX).toHaveLength(9);
    const presetIds = new Set(SCENARIO_PRESETS.map((preset) => preset.id));
    for (const entry of SCENARIO_MATRIX) {
      expect(presetIds.has(entry.presetId), entry.presetId).toBe(true);
      expect(entry.pitfall.length).toBeGreaterThan(0);
      expect(entry.grade.length).toBeGreaterThan(0);
    }
    expect(new Set(SCENARIO_MATRIX.map((entry) => entry.presetId)).size).toBe(9);
  });
});

/* ------------------------------------------------------------------ */
/* ruleShare · 专属规则链接                                            */
/* ------------------------------------------------------------------ */

function customizedPack(): RulePack {
  const compiled = compileNoticeLocally(DEMO_NOTICES[0].text, pack);
  return applyRuleChanges(pack, compiled.changes);
}

function encodeRaw(payload: unknown): string {
  const json = JSON.stringify(payload);
  let binary = '';
  for (const byte of new TextEncoder().encode(json)) binary += String.fromCharCode(byte);
  return btoa(binary).replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '');
}

describe('v1.3 · ruleShare 专属规则链接', () => {
  it('未定制时编码为空差异，链接仍将预设日期作为显式标准应用', () => {
    const token = encodeRuleShare({ pack, presetId: pack.id });
    const decoded = decodeRuleShare(token);
    expect(decoded.presetId).toBe(pack.id);
    expect(decoded.label).toBeNull();
    expect(decoded.overrides).toEqual({});
    expect(decoded.pack).toEqual({ ...pack, dates: { ...pack.dates, enforceFormat: true } });
    expect(pack.dates.enforceFormat).toBeUndefined();
  });

  it('定制规则包编码 → 解码后与发布方规则包逐字段一致', () => {
    const current = customizedPack();
    const token = encodeRuleShare({ pack: current, presetId: pack.id, label: '机电学院学工办' });
    const decoded = decodeRuleShare(token);

    expect(decoded.label).toBe('机电学院学工办');
    expect(decoded.presetId).toBe(pack.id);
    expect(decoded.overrides.naming?.tokens).toEqual([
      'className',
      'studentId',
      'name',
      'docTitle',
    ]);
    expect(decoded.overrides.dateFormat).toBe('YYYY年MM月');
    expect(decoded.overrides.pageBreakSeverity).toBe('error');
    expect(decoded.overrides.studentId).toEqual({ min: 12, max: 12 });
    expect(JSON.stringify(decoded.pack)).toBe(JSON.stringify(current));
  });

  it('同值手动日期仍编码成显式差异，apply 和 decode 均覆盖文档说明', async () => {
    const manual = { ...pack, dates: { ...pack.dates, enforceFormat: true } };
    const overrides = buildRuleOverrides(pack, manual);
    expect(overrides.dateFormat).toBe('YYYY.MM');
    expect(applyRuleOverrides(pack, overrides).dates.enforceFormat).toBe(true);
    const decoded = decodeRuleShare(encodeRuleShare({ pack: manual, presetId: pack.id }));
    expect(decoded.pack.dates.enforceFormat).toBe(true);
    const sample = DEMO_SAMPLES[0];
    const { parsed } = await inspectBytes(await buildDemoDocx(sample.spec), sample.fileName, pack);
    parsed.paragraphs = ['日期格式统一使用 YYYY年MM月'];
    expect(validateDocument(parsed, pack).diagnostics.some((diagnostic) => diagnostic.code === 'DATE_STYLE_MISMATCH')).toBe(true);
    expect(validateDocument(parsed, decoded.pack).diagnostics.filter((diagnostic) => diagnostic.code.startsWith('DATE_'))).toEqual([]);
  });

  it('差异计算只包含真正改动过的维度', () => {
    const current = customizedPack();
    const overrides = buildRuleOverrides(pack, current);
    expect(Object.keys(overrides).sort()).toEqual([
      'dateFormat',
      'longText',
      'naming',
      'pageBreakSeverity',
      'studentId',
    ]);
    expect(buildRuleOverrides(pack, pack)).toEqual({});
  });

  it('完整链接形如 #rule=…，且可被 parseRuleShareHash 还原', () => {
    const url = buildRuleShareUrl(
      { pack: customizedPack(), presetId: pack.id, label: '机电学院学工办' },
      'https://example.com/app?from=group#stale',
    );
    expect(url.startsWith('https://example.com/app?from=group#')).toBe(true);
    const hash = url.slice(url.indexOf('#'));
    const parsed = parseRuleShareHash(hash);
    expect(parsed.status).toBe('ok');
    if (parsed.status !== 'ok') return;
    expect(parsed.rule.label).toBe('机电学院学工办');
    expect(parsed.rule.pack.dates.targetFormat).toBe('YYYY年MM月');
    expect(hash.startsWith(`#${RULE_HASH_KEY}=`)).toBe(true);
  });

  it('无 #rule= 时返回 none', () => {
    expect(parseRuleShareHash('')).toEqual({ status: 'none' });
    expect(parseRuleShareHash('#other=1')).toEqual({ status: 'none' });
  });

  it('畸形与被篡改的 Hash 一律安全兜底，绝不产出规则包', () => {
    const invalid: string[] = [
      'not-base64!!',
      encodeRaw('这不是 JSON'),
      encodeRaw(null),
      encodeRaw({ v: 1, p: pack.id }), // 缺少差异对象
      encodeRaw({ v: 2, p: pack.id, o: {} }), // 版本不符
      encodeRaw({ v: 1, p: 'cn-uni-nope-v9', o: {} }), // 预设不存在
      encodeRaw({ v: 1, p: pack.id, o: {}, evil: 1 }), // 未知字段
      encodeRaw({ v: 1, p: pack.id, o: { naming: { tokens: ['studentId', 'hacker'], separator: '-' } } }),
      encodeRaw({ v: 1, p: pack.id, o: { naming: { tokens: ['studentId', 'studentId'], separator: '-' } } }),
      encodeRaw({ v: 1, p: pack.id, o: { naming: { tokens: ['studentId'], separator: '~' } } }),
      encodeRaw({ v: 1, p: pack.id, o: { dateFormat: 'YYYY/MM' } }),
      encodeRaw({ v: 1, p: pack.id, o: { pageBreakSeverity: 'fatal' } }),
      encodeRaw({ v: 1, p: pack.id, o: { studentId: { min: 2, max: 99 } } }),
      encodeRaw({ v: 1, p: pack.id, o: { studentId: { min: 12, max: 8 } } }),
      encodeRaw({
        v: 1,
        p: pack.id,
        o: { longText: [{ key: 'reason', label: '申请理由', aliases: ['申请理由'], minLength: 99999 }] },
      }),
      encodeRaw({ v: 1, p: pack.id, o: { fonts: { add: [''], remove: [] } } }),
      encodeRaw({ v: 1, p: pack.id, o: { deleteEverything: true } }),
      'a'.repeat(5000),
    ];

    for (const token of invalid) {
      expect(() => decodeRuleShare(token), token.slice(0, 40)).toThrow();
      const parsed = parseRuleShareHash(`#${RULE_HASH_KEY}=${token}`);
      expect(parsed.status, token.slice(0, 40)).toBe('invalid');
    }
  });

  it('发布方标签中的控制字符被剔除，长度被截断', () => {
    const token = encodeRaw({ v: 1, p: pack.id, o: {}, n: `机\u0007电学院${'学工办'.repeat(30)}` });
    const decoded = decodeRuleShare(token);
    expect(decoded.label).not.toContain('\u0007');
    expect((decoded.label ?? '').length).toBeLessThanOrEqual(40);
  });
});

/* ------------------------------------------------------------------ */
/* csvExport · 审核台账                                                */
/* ------------------------------------------------------------------ */

describe('v1.3 · csvExport 审核台账', () => {
  it('单元格按 RFC 4180 转义', () => {
    expect(escapeCsvCell('普通文本')).toBe('普通文本');
    expect(escapeCsvCell('含,逗号')).toBe('"含,逗号"');
    expect(escapeCsvCell('含"引号"')).toBe('"含""引号"""');
    expect(escapeCsvCell('第一行\n第二行')).toBe('"第一行\n第二行"');
    expect(escapeCsvCell(' 首尾空格 ')).toBe('" 首尾空格 "');
  });

  it('CSV 以 UTF-8 BOM 开头且表头符合归档要求', async () => {
    const samples = await generateAllDemoSamples();
    const items = await inspectBatch(
      samples.map((sample) => ({ name: sample.fileName, bytes: sample.bytes })),
      pack,
    );
    const csv = buildAuditCsv(items);

    expect(csv.startsWith(UTF8_BOM)).toBe(true);
    expect(csv.charCodeAt(0)).toBe(0xfeff);
    expect(csv.slice(UTF8_BOM.length).split('\r\n')[0]).toBe(AUDIT_CSV_HEADERS.join(','));
    expect(AUDIT_CSV_HEADERS).toEqual([
      '文件名',
      '姓名',
      '学号',
      '班级',
      '合规评分',
      '审核结论',
      '需修改项数',
      '核心问题摘要',
    ]);
    expect(csv).toContain('2024010102-陆知行-国家奖学金申请表.docx');
    expect(csv).toContain('陆知行');
    expect(csv).toContain('需退回修改');
    expect(csv).toContain('通过');
    expect(csv.endsWith('\r\n')).toBe(true);
  });

  it('文件名与摘要含逗号 / 引号时整格被正确包裹', () => {
    const item: BatchItem = {
      id: 'x',
      fileName: '张三,材料"最终".docx',
      bytes: new Uint8Array(),
      parsed: null,
      result: null,
      error: '文件无法解析，含,逗号与"引号"',
      formatIssue: null,
      fixed: null,
    };
    const row = buildAuditRow(item);
    expect(row[0]).toBe('张三,材料"最终".docx');
    expect(row[5]).toBe('无法解析');

    const csv = buildAuditCsv([item]);
    expect(csv).toContain('"张三,材料""最终"".docx"');
    expect(csv).toContain('"文件无法解析，含,逗号与""引号"""');
  });
});

/* ------------------------------------------------------------------ */
/* humanize · 人话翻译                                                 */
/* ------------------------------------------------------------------ */

function makeDiagnostic(overrides: Partial<Diagnostic> = {}): Diagnostic {
  return {
    id: 'd#0',
    code: 'FIELD_OK',
    layer: 'field',
    severity: 'warning',
    title: '民族',
    coordinate: 'Table 1 · R2C4',
    originalValue: '汉',
    expected: '汉族',
    message: '引擎原文',
    autoFixable: false,
    ...overrides,
  };
}

describe('v1.3 · humanize 人话翻译', () => {
  it('单元格坐标翻译为清晰定位词', () => {
    expect(humanizeCoordinate('Table 1 · R2C4', '民族')).toBe('第 2 行 ·「民族」格');
    expect(humanizeCoordinate('Table 1 · R2C4')).toBe('第 2 行 · 第 4 列');
    expect(humanizeCoordinate('Table 2')).toBe('第 2 个表格');
    expect(humanizeCoordinate('')).toBe('整个文件');
  });

  it('交叉核验标题取字段名作为定位词', () => {
    const human = humanizeDiagnostic(
      makeDiagnostic({
        code: 'CROSS_GENDER_MISMATCH',
        layer: 'cross',
        title: '性别 · 身份证交叉核验',
        fieldKey: 'gender',
        coordinate: 'Table 1 · R1C4',
      }),
      pack,
    );
    expect(human.location).toBe('第 1 行 ·「性别」格');
    expect(human.explanation).toContain('按身份证号推算');
  });

  it('核心错误码的人话映射与需求一致', () => {
    const clip = humanizeDiagnostic(
      makeDiagnostic({
        code: 'ROW_HEIGHT_CLIP_RISK',
        layer: 'layout',
        title: '固定行高裁切风险',
        coordinate: 'Table 1 · R5C2',
      }),
      pack,
    );
    expect(clip.explanation).toBe('这格行高被锁死了，字可能被切掉半截，打印会缺字');

    for (const code of ['LEGACY_DOC_FORMAT', 'FAKE_DOCX_FORMAT']) {
      const legacy = humanizeDiagnostic(
        makeDiagnostic({ code, layer: 'file', title: '格式问题', coordinate: '' }),
        pack,
      );
      expect(legacy.explanation).toBe(
        '这是老版 .doc（或硬改后缀的伪 .docx），请在 WPS/Word 里点“另存为 .docx”再交',
      );
      expect(legacy.howToFix).toContain('另存为');
    }

    const dateStyle = humanizeDiagnostic(
      makeDiagnostic({
        code: 'DATE_STYLE_MISMATCH',
        title: '出生年月',
        fieldKey: 'birthYearMonth',
        expected: '2005.09',
      }),
      pack,
    );
    expect(dateStyle.explanation).toBe(
      '格式和学院要求不统一（当前要求如 2005.04），点一键修复即可统一',
    );
    expect(dateStyle.howToFix).toContain('2005.09');

    const outlier = humanizeDiagnostic(
      makeDiagnostic({
        code: 'STUDENT_ID_LENGTH_OUTLIER',
        title: '学号位数异常',
        fieldKey: 'studentId',
      }),
      pack,
    );
    expect(outlier.explanation).toBe(
      '这个学号位数和班里大多数同学不一样，快核对一下是不是多敲/漏敲了数字',
    );
  });

  it('日期人话文案跟随规则包的日期写法实时变化', () => {
    const cnPack: RulePack = { ...pack, dates: { targetFormat: 'YYYY年MM月', enforceFormat: true } };
    const human = humanizeDiagnostic(makeDiagnostic({ code: 'DATE_STYLE_MISMATCH' }), cnPack);
    expect(human.explanation).toContain('2005年04月');
  });

  it('所有核心错误码都有专属人话，不会把错误码直接抛给学生', () => {
    for (const code of HUMANIZED_CODES) {
      const human = humanizeDiagnostic(makeDiagnostic({ code }), pack);
      expect(human.headline, code).not.toBe(code);
      expect(human.headline.length, code).toBeGreaterThan(0);
      expect(human.explanation.length, code).toBeGreaterThan(0);
      expect(human.howToFix.length, code).toBeGreaterThan(0);
      expect(human.tech, code).toContain(code);
    }
  });

  it('摘要文案可直接用于班级群与台账', () => {
    const summary = humanizeSummary(
      makeDiagnostic({ code: 'ETHNIC_MISSING_SUFFIX', title: '民族', fieldKey: 'ethnic' }),
      pack,
    );
    expect(summary).toBe('民族少写了一个「族」字（第 2 行 ·「民族」格）');
  });
});
