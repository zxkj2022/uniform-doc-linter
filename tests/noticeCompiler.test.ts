import { describe, expect, it } from 'vitest';
import {
  applyRuleChanges,
  compileNoticeLocally,
  DIMENSION_LABEL,
} from '../src/core/noticeCompiler';
import {
  compileNoticeWithLlm,
  extractJsonText,
  parseLlmResponse,
  type LlmConfig,
} from '../src/core/llmNoticeCompiler';
import { inspectBytes } from '../src/core/pipeline';
import { withNamingTemplate } from '../src/core/fileNaming';
import { validateDocument, validateRulePack } from '../src/core/ruleEngine';
import { DEMO_NOTICES } from '../src/rules/demoNotices';
import { SCENARIO_PRESETS, meritPack, partyPack } from '../src/rules/presets';
import { scholarshipRulePack } from '../src/rules/scholarshipRulePack';
import { DEMO_SAMPLES, buildDemoDocx } from '../src/core/demoGenerator';
import type { RuleChangeItem, RulePack } from '../src/types';

const pack = scholarshipRulePack;
const [scholarshipNotice, partyNotice] = DEMO_NOTICES;

function findChange(changes: RuleChangeItem[], dimension: string): RuleChangeItem | undefined {
  return changes.find((change) => change.dimension === dimension);
}

/** Every change must be traceable back to a verbatim notice fragment. */
function expectTraceable(changes: RuleChangeItem[], notice: string): void {
  for (const change of changes) {
    expect(change.matchedSnippet.length, change.id).toBeGreaterThan(0);
    expect(notice.includes(change.matchedSnippet), change.id).toBe(true);
    expect(change.label).toBe(DIMENSION_LABEL[change.dimension]);
    expect(change.beforeValue).not.toBe('');
    expect(change.afterValue).not.toBe('');
    expect(change.enabled).toBe(true);
  }
}

describe('noticeCompiler · 演示通知 1（学工办助学金）', () => {
  const result = compileNoticeLocally(scholarshipNotice.text, pack);

  it('解析出命名模板、日期格式、字数下限、跨页升级与学号位数', () => {
    expect(result.changes.map((change) => change.dimension).sort()).toEqual(
      [
        'dateFormat',
        'fileNameTemplate',
        'longTextMinLength',
        'pageBreakSeverity',
        'studentIdDigits',
      ].sort(),
    );
  });

  it('命名模板解析为 班级-学号-姓名-表名，分隔符为 -', () => {
    const change = findChange(result.changes, 'fileNameTemplate');
    expect(change?.patch).toEqual({
      kind: 'fileNameTemplate',
      tokens: ['className', 'studentId', 'name', 'docTitle'],
      separator: '-',
    });
    expect(change?.beforeValue).toBe('学号-姓名-表名.docx');
    expect(change?.afterValue).toBe('班级-学号-姓名-表名.docx');
  });

  it('日期格式映射为 YYYY年MM月', () => {
    const change = findChange(result.changes, 'dateFormat');
    expect(change?.patch).toEqual({ kind: 'dateFormat', targetFormat: 'YYYY年MM月' });
    expect(change?.beforeValue).toContain('YYYY.MM');
    expect(change?.afterValue).toContain('2005年04月');
  });

  it('申请理由字数下限更新为 200 字', () => {
    const change = findChange(result.changes, 'longTextMinLength');
    expect(change?.patch).toMatchObject({ fieldKey: 'reason', minLength: 200 });
    expect(change?.beforeValue).toBe('不少于 120 字');
    expect(change?.afterValue).toBe('不少于 200 字');
  });

  it('严禁跨页升级为 error', () => {
    const change = findChange(result.changes, 'pageBreakSeverity');
    expect(change?.patch).toEqual({ kind: 'pageBreakSeverity', severity: 'error' });
    expect(change?.beforeValue).toBe('Warning');
    expect(change?.afterValue).toContain('Error');
  });

  it('12 位学号收紧 min/max 位数', () => {
    const change = findChange(result.changes, 'studentIdDigits');
    expect(change?.patch).toEqual({ kind: 'studentIdDigits', digits: 12 });
    expect(change?.beforeValue).toBe('8–16 位');
    expect(change?.afterValue).toBe('12 位');
  });

  it('每条变更都可溯源到通知原文', () => {
    expectTraceable(result.changes, scholarshipNotice.text);
  });

  it('自动识别为国奖/助学金场景', () => {
    expect(result.suggestedPresetId).toBe('cn-uni-scholarship-v1');
    expect(result.suggestedPresetLabel).toBe('国奖/助学金');
  });

  it('已满足的字体要求不产生空变更', () => {
    expect(findChange(result.changes, 'fonts')).toBeUndefined();
    expect(result.notes.some((note) => note.startsWith('已满足，无需变更'))).toBe(true);
  });
});

describe('noticeCompiler · 演示通知 2（团委入党推优）', () => {
  const result = compileNoticeLocally(partyNotice.text, pack);

  it('命名模板解析为 学号_姓名_推优表，分隔符为 _', () => {
    const change = findChange(result.changes, 'fileNameTemplate');
    expect(change?.patch).toEqual({
      kind: 'fileNameTemplate',
      tokens: ['studentId', 'name', 'docTitle'],
      separator: '_',
    });
    expect(change?.afterValue).toBe('学号_姓名_表名.docx');
  });

  it('日期取最先声明的 2005-04，而非后文反例 2005.4', () => {
    const change = findChange(result.changes, 'dateFormat');
    expect(change?.patch).toEqual({ kind: 'dateFormat', targetFormat: 'YYYY-MM' });
    expect(change?.matchedSnippet).toContain('2005-04');
  });

  it('个人自传字数下限为 300 字，字段不存在时如实标注', () => {
    const change = findChange(result.changes, 'longTextMinLength');
    expect(change?.patch).toMatchObject({ fieldKey: 'autobiography', minLength: 300 });
    expect(change?.beforeValue).toContain('当前规则包无');
    expect(change?.afterValue).toBe('不少于 300 字');
  });

  it('控制在一页纸内升级为 error', () => {
    expect(findChange(result.changes, 'pageBreakSeverity')?.patch).toEqual({
      kind: 'pageBreakSeverity',
      severity: 'error',
    });
  });

  it('仿宋_GB2312 加入白名单、黑体被禁令移出', () => {
    const change = findChange(result.changes, 'fonts');
    expect(change?.patch).toEqual({
      kind: 'fonts',
      add: ['仿宋_GB2312'],
      remove: ['黑体'],
    });
  });

  it('每条变更都可溯源到通知原文', () => {
    expectTraceable(result.changes, partyNotice.text);
  });

  it('自动识别为入党推优场景', () => {
    expect(result.suggestedPresetId).toBe('cn-uni-party-v1');
  });
});

describe('noticeCompiler · 应用后实时改变校验与修复结果', () => {
  const fileName = '2024010101-林清扬-国家奖学金申请表.docx';

  async function buildForm(): Promise<Uint8Array> {
    return buildDemoDocx({ ...DEMO_SAMPLES[0].spec, fileName });
  }

  it('应用助学金通知后：命名违规、日期格式与跨页严重度同时改变', async () => {
    const bytes = await buildForm();
    const before = await inspectBytes(bytes, fileName, pack);
    expect(before.result.passed).toBe(true);
    expect(before.result.diagnostics.some((d) => d.code === 'FILE_NAME_INVALID')).toBe(false);

    const compiled = compileNoticeLocally(scholarshipNotice.text, pack);
    const next = applyRuleChanges(pack, compiled.changes);

    const after = await inspectBytes(bytes, fileName, next);
    // 命名模板改为 班级-学号-姓名-表名 → 原文件名不再合规，且可无损重命名
    const naming = after.result.diagnostics.find((d) => d.code === 'FILE_NAME_INVALID');
    expect(naming).toBeDefined();
    expect(naming?.autoFixable).toBe(true);
    expect(after.result.suggestedFileName).toBe(
      '公共管理2401班-2024010101-林清扬-国家奖学金申请表.docx',
    );
    // 12 位学号收紧后，10 位学号立即成为 Error
    expect(
      after.result.diagnostics.some((d) => d.code === 'STUDENT_ID_INVALID'),
    ).toBe(true);
    // 日期统一为 YYYY年MM月 → 2005.03 变为可自动修复的风格差异
    const date = after.result.diagnostics.find((d) => d.code === 'DATE_STYLE_MISMATCH');
    expect(date?.expected).toBe('2005年03月');
    expect(after.result.passed).toBe(false);
  });

  it('跨页升级为 error 后，串页样表的分页标记由 Warning 变 Error', async () => {
    const sample = DEMO_SAMPLES.find((item) => item.id === 'pagination-font')!;
    const bytes = await buildDemoDocx(sample.spec);

    const before = await inspectBytes(bytes, sample.fileName, pack);
    expect(
      before.result.diagnostics.find((d) => d.code === 'PAGE_BREAK_IN_TABLE')?.severity,
    ).toBe('warning');

    const compiled = compileNoticeLocally(scholarshipNotice.text, pack);
    const strict = applyRuleChanges(pack, compiled.changes);
    const after = await inspectBytes(bytes, sample.fileName, strict);
    expect(
      after.result.diagnostics.find((d) => d.code === 'PAGE_BREAK_IN_TABLE')?.severity,
    ).toBe('error');
  });

  it('同值 YYYY.MM 通知仍保留显式来源，应用后覆盖文档中文说明', async () => {
    const compiled = compileNoticeLocally('日期格式统一使用 YYYY.MM。', pack);
    expect(findChange(compiled.changes, 'dateFormat')?.patch).toEqual({ kind: 'dateFormat', targetFormat: 'YYYY.MM' });
    const explicit = applyRuleChanges(pack, compiled.changes);
    expect(explicit.dates.enforceFormat).toBe(true);
    expect(pack.dates.enforceFormat).toBeUndefined();
    expect(findChange(compileNoticeLocally('日期格式统一使用 YYYY.MM。', explicit).changes, 'dateFormat')).toBeUndefined();

    const inspected = await inspectBytes(await buildForm(), fileName, pack);
    inspected.parsed.paragraphs = ['日期格式统一使用 YYYY年MM月'];
    const before = validateDocument(inspected.parsed, pack);
    const after = validateDocument(inspected.parsed, explicit);
    expect(before.diagnostics.find((diagnostic) => diagnostic.code === 'DATE_STYLE_MISMATCH')?.expected).toContain('年');
    expect(after.diagnostics.filter((diagnostic) => diagnostic.code.startsWith('DATE_'))).toEqual([]);
  });

  it('取消勾选的变更不会生效', () => {
    const compiled = compileNoticeLocally(scholarshipNotice.text, pack);
    const onlyNaming = compiled.changes.map((change) => ({
      ...change,
      enabled: change.dimension === 'fileNameTemplate',
    }));
    const next = applyRuleChanges(pack, onlyNaming);
    expect(next.fileName.templateTokens).toEqual(['className', 'studentId', 'name', 'docTitle']);
    expect(next.dates.targetFormat).toBe('YYYY.MM');
    expect(next.dates.enforceFormat).toBeUndefined();
    expect(next.layout.pageBreakSeverity).toBe('warning');
  });

  it('编译结果始终是合法规则包', () => {
    for (const notice of DEMO_NOTICES) {
      const compiled = compileNoticeLocally(notice.text, pack);
      const next = applyRuleChanges(pack, compiled.changes);
      expect(() => validateRulePack(JSON.parse(JSON.stringify(next)))).not.toThrow();
    }
  });
});

describe('noticeCompiler · 字体白名单与禁令', () => {
  it('要求的字体加入白名单，禁令字体移出白名单', () => {
    const notice = '正文统一使用黑体，严禁使用宋体。';
    const result = compileNoticeLocally(notice, pack);
    const change = findChange(result.changes, 'fonts');
    expect(change?.patch).toEqual({ kind: 'fonts', add: ['黑体'], remove: ['宋体'] });

    const next = applyRuleChanges(pack, result.changes);
    expect(next.fonts.whitelist).toContain('黑体');
    expect(next.fonts.whitelist).not.toContain('宋体');
  });
});

describe('llmNoticeCompiler · 严格 Schema 校验', () => {
  it('合法响应被接受并产出同结构变更', () => {
    const raw = {
      changes: [
        {
          dimension: 'fileNameTemplate',
          matchedSnippet: '命名为 班级-学号-姓名',
          tokens: ['className', 'studentId', 'name'],
          separator: '-',
        },
        { dimension: 'dateFormat', matchedSnippet: '日期用 2005-04', targetFormat: 'YYYY-MM' },
      ],
    };
    const { changes, rejected } = parseLlmResponse(raw, '命名为 班级-学号-姓名，日期用 2005-04', pack);
    expect(rejected).toBe(0);
    expect(changes).toHaveLength(2);
    expect(changes[0].dimension).toBe('fileNameTemplate');
    expect(changes[0].label).toBe('文件命名模板');
    expect(changes[1].patch).toEqual({ kind: 'dateFormat', targetFormat: 'YYYY-MM' });
  });

  it('幻觉片段（原文不存在）被丢弃', () => {
    const raw = {
      changes: [
        {
          dimension: 'dateFormat',
          matchedSnippet: '通知里根本没有这句话',
          targetFormat: 'YYYY-MM',
        },
      ],
    };
    const { changes, rejected } = parseLlmResponse(raw, '日期用 2005-04', pack);
    expect(changes).toHaveLength(0);
    expect(rejected).toBe(1);
  });

  it('白名单外的维度与取值被丢弃', () => {
    const raw = {
      changes: [
        { dimension: 'deleteEverything', matchedSnippet: '日期用 2005-04' },
        { dimension: 'dateFormat', matchedSnippet: '日期用 2005-04', targetFormat: 'YYYY/MM' },
        {
          dimension: 'studentIdDigits',
          matchedSnippet: '日期用 2005-04',
          digits: 99,
        },
        {
          dimension: 'fileNameTemplate',
          matchedSnippet: '日期用 2005-04',
          tokens: ['studentId', 'hackerField'],
          separator: '-',
        },
      ],
    };
    const { changes, rejected } = parseLlmResponse(raw, '日期用 2005-04', pack);
    expect(changes).toHaveLength(0);
    expect(rejected).toBe(4);
  });

  it('信封结构非法时抛错', () => {
    expect(() => parseLlmResponse('not an object', '', pack)).toThrow();
    expect(() => parseLlmResponse({ foo: 1 }, '', pack)).toThrow();
  });

  it('剥离 Markdown 代码块', () => {
    expect(extractJsonText('```json\n{"changes":[]}\n```')).toBe('{"changes":[]}');
    expect(extractJsonText('  {"changes":[]}  ')).toBe('{"changes":[]}');
  });
});

describe('llmNoticeCompiler · 异常回退本地解析', () => {
  const config: LlmConfig = {
    baseUrl: 'https://api.example.com/v1',
    apiKey: 'sk-test',
    model: 'deepseek-chat',
  };

  it('HTTP 错误时回退本地结果', async () => {
    const outcome = await compileNoticeWithLlm(
      scholarshipNotice.text,
      pack,
      config,
      async () => new Response('boom', { status: 500 }),
    );
    expect(outcome.fallback).toBe(true);
    expect(outcome.error).toContain('HTTP 500');
    expect(outcome.changes.length).toBeGreaterThan(0);
  });

  it('网络异常时回退本地结果', async () => {
    const outcome = await compileNoticeWithLlm(scholarshipNotice.text, pack, config, async () => {
      throw new Error('Failed to fetch');
    });
    expect(outcome.fallback).toBe(true);
    expect(outcome.error).toContain('Failed to fetch');
    expect(outcome.changes).toEqual(compileNoticeLocally(scholarshipNotice.text, pack).changes);
  });

  it('模型返回非法 JSON 时回退本地结果', async () => {
    const outcome = await compileNoticeWithLlm(scholarshipNotice.text, pack, config, async () =>
      Response.json({ choices: [{ message: { content: '我觉得应该这样写' } }] }),
    );
    expect(outcome.fallback).toBe(true);
    expect(outcome.error).toContain('不是合法 JSON');
  });

  it('模型结果全部未通过校验时回退本地结果', async () => {
    const outcome = await compileNoticeWithLlm(scholarshipNotice.text, pack, config, async () =>
      Response.json({
        choices: [{ message: { content: JSON.stringify({ changes: [{ dimension: 'x' }] }) } }],
      }),
    );
    expect(outcome.fallback).toBe(true);
    expect(outcome.changes.length).toBeGreaterThan(0);
  });

  it('未填写 API Key 时不发请求', async () => {
    let called = false;
    const outcome = await compileNoticeWithLlm(
      scholarshipNotice.text,
      pack,
      { ...config, apiKey: '  ' },
      async () => {
        called = true;
        return new Response('');
      },
    );
    expect(called).toBe(false);
    expect(outcome.fallback).toBe(true);
  });

  it('请求体只包含群通知与 Schema，不含任何学生文档内容', async () => {
    let body = '';
    await compileNoticeWithLlm(scholarshipNotice.text, pack, config, async (_url, init) => {
      body = String(init.body);
      return Response.json({ choices: [{ message: { content: '{"changes":[]}' } }] });
    });
    expect(body).toContain('群通知');
    // 学生文档里的身份证号、手机号与 OOXML 部件名绝不能出现在请求中
    expect(body).not.toContain('330106');
    expect(body).not.toContain('13905718842');
    expect(body).not.toContain('word/document.xml');
    expect(body).not.toContain('公共管理学院');
  });

  it('合法模型响应被采用且不回退', async () => {
    const outcome = await compileNoticeWithLlm(scholarshipNotice.text, pack, config, async () =>
      Response.json({
        choices: [
          {
            message: {
              content: JSON.stringify({
                changes: [
                  {
                    dimension: 'pageBreakSeverity',
                    matchedSnippet: '表格严禁跨页',
                    severity: 'error',
                  },
                ],
              }),
            },
          },
        ],
      }),
    );
    expect(outcome.fallback).toBe(false);
    expect(outcome.error).toBeNull();
    expect(outcome.changes).toHaveLength(1);
    expect(outcome.changes[0].dimension).toBe('pageBreakSeverity');
  });
});

describe('场景预设 · 全部通过 validateRulePack', () => {
  it('9 套预设均为合法规则包', () => {
    expect(SCENARIO_PRESETS).toHaveLength(9);
    for (const preset of SCENARIO_PRESETS) {
      const roundTrip = validateRulePack(JSON.parse(JSON.stringify(preset.pack)));
      expect(roundTrip.id, preset.id).toBe(preset.id);
      expect(roundTrip.layout.pageBreakSeverity, preset.id).toBe(
        preset.pack.layout.pageBreakSeverity,
      );
      expect(roundTrip.fileName.templateTokens, preset.id).toEqual(
        preset.pack.fileName.templateTokens,
      );
    }
  });

  it('预设命名模板与日期格式符合场景定义', () => {
    expect(pack.fileName.templateTokens).toEqual(['studentId', 'name', 'docTitle']);
    expect(pack.dates.targetFormat).toBe('YYYY.MM');

    expect(meritPack.fileName.templateTokens).toEqual([
      'className',
      'studentId',
      'name',
      'docTitle',
    ]);
    expect(meritPack.dates.targetFormat).toBe('YYYY.MM');
    expect(meritPack.fields.find((f) => f.key === 'deeds')?.minLength).toBe(150);
    expect(meritPack.fields.find((f) => f.key === 'className')?.required).toBe(true);

    expect(partyPack.fileName.templateTokens).toEqual(['studentId', 'name', 'docTitle']);
    expect(partyPack.fileName.defaultFormName).toBe('入党推优考察表');
    expect(partyPack.dates.targetFormat).toBe('YYYY年MM月');
    expect(partyPack.layout.pageBreakSeverity).toBe('error');
    expect(partyPack.fields.find((f) => f.key === 'leagueJoinDate')?.kind).toBe('yearMonth');
    expect(partyPack.fields.find((f) => f.key === 'autobiography')?.minLength).toBe(200);
  });

  it('预设正则由模板与学号位数派生', () => {
    const tightened = applyRuleChanges(pack, [
      {
        id: 'x',
        dimension: 'studentIdDigits',
        label: '学号位数',
        matchedSnippet: '12 位学号',
        beforeValue: '',
        afterValue: '',
        enabled: true,
        patch: { kind: 'studentIdDigits', digits: 12 },
      },
    ]);
    expect(tightened.fileName.pattern).toBe('^\\d{12}-[^-\\s]{2,10}-.+\\.docx$');
  });

  it('自定义模板可任意组合 token 与分隔符', () => {
    const custom = withNamingTemplate(pack, ['college', 'studentId', 'name'], '_');
    expect(custom.fileName.pattern).toBe('^[^_\\s]{2,24}_\\d{8,16}_[^_\\s]{2,10}\\.docx$');
    expect(custom.fileName.patternDescription).toBe('学院_学号_姓名.docx');
    expect(custom.fileName.renameTemplate).toBe('{学院}_{学号}_{姓名}.docx');
  });
});

describe('动态命名模板 · 校验与无损重命名闭环', () => {
  async function buildForm(): Promise<Uint8Array> {
    return buildDemoDocx({
      ...DEMO_SAMPLES[0].spec,
      fileName: '新建 Word 文档.docx',
    });
  }

  it('班级-学号-姓名 模板：违规命名可一次性重命名到位', async () => {
    const templatePack = withNamingTemplate(
      pack,
      ['className', 'studentId', 'name', 'docTitle'],
      '-',
    );
    const bytes = await buildForm();
    const { parsed, result } = await inspectBytes(bytes, '新建 Word 文档.docx', templatePack);

    const invalid = result.diagnostics.find((d) => d.code === 'FILE_NAME_INVALID');
    expect(invalid?.autoFixable).toBe(true);
    expect(result.suggestedFileName).toBe(
      '公共管理2401班-2024010101-林清扬-国家奖学金申请表.docx',
    );

    const { fixDocument } = await import('../src/core/pipeline');
    const outcome = await fixDocument(parsed, result);
    expect(outcome.fileName).toBe('公共管理2401班-2024010101-林清扬-国家奖学金申请表.docx');

    const after = await inspectBytes(outcome.bytes, outcome.fileName, templatePack);
    expect(after.result.diagnostics.some((d) => d.code === 'FILE_NAME_INVALID')).toBe(false);
  });

  it('学号_姓名_表名 模板：下划线分隔同样闭环', async () => {
    const templatePack = withNamingTemplate(pack, ['studentId', 'name', 'docTitle'], '_');
    const bytes = await buildForm();
    const { result } = await inspectBytes(bytes, '新建 Word 文档.docx', templatePack);
    expect(result.suggestedFileName).toBe('2024010101_林清扬_国家奖学金申请表.docx');
  });

  it('模板需要 className 但表内缺失时，精准指出缺少的字段', async () => {
    const templatePack = withNamingTemplate(
      pack,
      ['className', 'studentId', 'name', 'docTitle'],
      '-',
    );
    // 构造一份没有「班级」表头的表单
    const spec = { ...DEMO_SAMPLES[0].spec, values: { ...DEMO_SAMPLES[0].spec.values, className: '' } };
    const bytes = await buildDemoDocx(spec);
    const { result } = await inspectBytes(bytes, '新建 Word 文档.docx', templatePack);

    const invalid = result.diagnostics.find((d) => d.code === 'FILE_NAME_INVALID');
    expect(invalid?.autoFixable).toBe(false);
    expect(invalid?.message).toContain('表内缺少「班级」字段');
    expect(invalid?.message).toContain('班级-学号-姓名-表名.docx');
  });

  it('模板需要 college 时同样精准报错', async () => {
    const templatePack = withNamingTemplate(pack, ['college', 'studentId', 'name'], '-');
    const spec = { ...DEMO_SAMPLES[0].spec, values: { ...DEMO_SAMPLES[0].spec.values, college: '' } };
    const bytes = await buildDemoDocx(spec);
    const { result } = await inspectBytes(bytes, '新建 Word 文档.docx', templatePack);
    const invalid = result.diagnostics.find((d) => d.code === 'FILE_NAME_INVALID');
    expect(invalid?.message).toContain('表内缺少「学院」字段');
  });
});

describe('规则包结构升级', () => {
  it('旧版规则包（无 templateTokens / layout）仍可导入并自动补全', () => {
    const legacy = JSON.parse(JSON.stringify(pack)) as Record<string, unknown>;
    delete (legacy.fileName as Record<string, unknown>).templateTokens;
    delete (legacy.fileName as Record<string, unknown>).separator;
    delete legacy.layout;

    const restored = validateRulePack(legacy) as RulePack;
    expect(restored.fileName.templateTokens).toEqual(['studentId', 'name', 'docTitle']);
    expect(restored.fileName.separator).toBe('-');
    expect(restored.layout.pageBreakSeverity).toBe('warning');
  });

  it('非法 layout.pageBreakSeverity 被拒绝', () => {
    const broken = JSON.parse(JSON.stringify(pack)) as Record<string, unknown>;
    broken.layout = { pageBreakSeverity: 'fatal' };
    expect(() => validateRulePack(broken)).toThrow('layout.pageBreakSeverity');
  });

  it('非法 templateTokens 被拒绝', () => {
    const broken = JSON.parse(JSON.stringify(pack)) as Record<string, unknown>;
    (broken.fileName as Record<string, unknown>).templateTokens = ['studentId', 'nope'];
    expect(() => validateRulePack(broken)).toThrow('templateTokens');
  });
});
