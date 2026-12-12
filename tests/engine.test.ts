import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import {
  DEMO_SAMPLES,
  buildDemoDocx,
  generateAllDemoSamples,
  makeIdCard,
} from '../src/core/demoGenerator';
import {
  applyDiagnosticFixes,
  cellText,
  inspectBinaryFormat,
  parseDocx,
  rebuildDocx,
  setCellText,
  verifyPackage,
  BinaryFormatError,
} from '../src/core/docxEngine';
import {
  checkIdCard,
  countMeaningfulChars,
  parseRulePack,
  parseYearMonth,
  validateDocument,
  validateRulePack,
} from '../src/core/ruleEngine';
import { scholarshipRulePack } from '../src/rules/scholarshipRulePack';
import { SCENARIO_PRESETS } from '../src/rules/presets';
import { fixDocument, inspectBytes } from '../src/core/pipeline';
import {
  batchFixToZip,
  buildRejectMessage,
  computeStats,
  expandZip,
  extractNameFromFileName,
  inspectBatch,
  STUDENT_ID_OUTLIER_CODE,
} from '../src/core/batch';
import type { RulePack } from '../src/types';

const pack = scholarshipRulePack;

/** Expected error codes per demo sample — the contract the engine must meet. */
const EXPECTED_ERRORS: Record<string, string[]> = {
  compliant: [],
  'naming-ethnic': ['FILE_NAME_INVALID', 'ETHNIC_MISSING_SUFFIX', 'POLITICAL_ALIAS'],
  'gender-conflict': ['DATE_IRREGULAR', 'PHONE_INVALID', 'CROSS_GENDER_MISMATCH'],
  'birth-conflict': ['CROSS_BIRTH_MISMATCH', 'ETHNIC_MISSING_SUFFIX'],
  'pagination-font': ['POLITICAL_ALIAS'],
  'manual-break': ['MANUAL_BREAK_IN_TABLE', 'PHONE_INVALID', 'ETHNIC_MISSING_SUFFIX'],
  'enrollment-clip': ['DATE_IRREGULAR'],
};

const EXPECTED_WARNINGS: Record<string, string[]> = {
  compliant: [],
  'naming-ethnic': ['DATE_STYLE_MISMATCH'],
  'gender-conflict': [],
  'birth-conflict': ['LONG_TEXT_TOO_SHORT'],
  'pagination-font': ['PAGE_BREAK_IN_TABLE', 'FONT_NOT_ALLOWED'],
  'manual-break': ['DATE_STYLE_MISMATCH'],
  'enrollment-clip': ['ROW_HEIGHT_CLIP_RISK'],
};

const samples = await generateAllDemoSamples();

/** A clean form with the given overrides, for targeted rule tests. */
async function buildForm(
  values: Partial<(typeof DEMO_SAMPLES)[number]['spec']['values']> = {},
  fileName = '2024010101-林清扬-国家奖学金申请表.docx',
): Promise<Uint8Array> {
  return buildDemoDocx({
    ...DEMO_SAMPLES[0].spec,
    fileName,
    values: { ...DEMO_SAMPLES[0].spec.values, ...values },
  });
}

function withDateFormat(targetFormat: RulePack['dates']['targetFormat']): RulePack {
  return { ...pack, dates: { targetFormat, enforceFormat: true } };
}

describe('demoGenerator · 合法 .docx 产出', () => {
  it('生成 7 份演示样表', () => {
    expect(samples).toHaveLength(7);
    expect(DEMO_SAMPLES).toHaveLength(7);
  });

  it('每份样表都通过 OOXML 结构审计（docx-ooxml-engine §6）', async () => {
    for (const sample of samples) {
      const problems = await verifyPackage(sample.bytes);
      expect(problems, sample.fileName).toEqual([]);
    }
  });

  it('身份证号生成器产出合法校验码', () => {
    const id = makeIdCard('330106', 2005, 3, 15, 42);
    expect(id).toHaveLength(18);
    expect(checkIdCard(id, pack).valid).toBe(true);
    expect(checkIdCard(id, pack).gender).toBe('女');
  });
});

describe('docxEngine · 解析与矩阵还原', () => {
  it('合并被拆分的 <w:r><w:t> 文本碎片', async () => {
    const { parsed } = await inspectBytes(samples[0].bytes, samples[0].fileName, pack);
    const idField = parsed.tables[0].rows[1].find((cell) => cell.col === 6);
    expect(idField?.text).toBe(samples[0].meta.spec.values.idCard);
    const nameField = parsed.tables[0].rows[0].find((cell) => cell.col === 2);
    expect(nameField?.text).toBe('林清扬');
  });

  it('还原 gridSpan / vMerge 逻辑矩阵', async () => {
    const { parsed } = await inspectBytes(samples[0].bytes, samples[0].fileName, pack);
    const table = parsed.tables[0];
    expect(table.columnCount).toBe(9);
    // 身份证号值单元格横向合并 3 列
    const idCell = table.matrix[1][5];
    expect(idCell?.colSpan).toBe(3);
    // 照片单元格纵向合并 3 行
    const photo = table.matrix[0][8];
    expect(photo?.rowSpan).toBe(3);
    expect(table.matrix[1][8]).toBe(photo);
    expect(table.matrix[2][8]).toBe(photo);
  });

  it('采集字体与分页标记', async () => {
    const { parsed } = await inspectBytes(samples[4].bytes, samples[4].fileName, pack);
    expect(parsed.fonts).toContain('微软雅黑');
    expect(parsed.pageBreaks.some((mark) => mark.kind === 'rendered' && mark.inTable)).toBe(true);

    const manual = await inspectBytes(samples[5].bytes, samples[5].fileName, pack);
    expect(manual.parsed.pageBreaks.some((m) => m.kind === 'manual' && m.inTable)).toBe(true);
  });
});

describe('ruleEngine · 检出全部预设问题', () => {
  it('每份样表的错误码与预期完全一致', async () => {
    for (const sample of samples) {
      const { result } = await inspectBytes(sample.bytes, sample.fileName, pack);
      const expected = EXPECTED_ERRORS[sample.meta.id] ?? [];
      const actual = result.diagnostics
        .filter((d) => d.severity === 'error')
        .map((d) => d.code)
        .sort();
      expect(actual, sample.fileName).toEqual([...expected].sort());
    }
  });

  it('警告码与预期一致', async () => {
    for (const sample of samples) {
      const { result } = await inspectBytes(sample.bytes, sample.fileName, pack);
      const expected = EXPECTED_WARNINGS[sample.meta.id] ?? [];
      const actual = result.diagnostics
        .filter((d) => d.severity === 'warning')
        .map((d) => d.code)
        .sort();
      expect(actual, sample.fileName).toEqual([...expected].sort());
    }
  });

  it('合规样表一次通过且评分为 100', async () => {
    const { result } = await inspectBytes(samples[0].bytes, samples[0].fileName, pack);
    expect(result.passed).toBe(true);
    expect(result.errorCount).toBe(0);
    expect(result.score).toBe(100);
    expect(result.autoFixableCount).toBe(0);
  });

  it('定位坐标与原文值精确可追溯', async () => {
    const { result } = await inspectBytes(samples[1].bytes, samples[1].fileName, pack);
    const ethnic = result.diagnostics.find((d) => d.code === 'ETHNIC_MISSING_SUFFIX');
    expect(ethnic?.coordinate).toBe('Table 1 · R1C8');
    expect(ethnic?.originalValue).toBe('汉');
    expect(ethnic?.expected).toBe('汉族');
    expect(ethnic?.autoFixable).toBe(true);

    const birth = result.diagnostics.find((d) => d.code === 'DATE_STYLE_MISMATCH');
    expect(birth?.coordinate).toBe('Table 1 · R1C6');
    expect(birth?.severity).toBe('warning');
    expect(birth?.expected).toBe('2005.09');
    expect(birth?.message).toContain('当前规则包要求 YYYY.MM 格式');
    expect(birth?.message).toContain('可在右上角「规则包」切换为 YYYY年MM月');

    const fileName = result.diagnostics.find((d) => d.code === 'FILE_NAME_INVALID');
    expect(fileName?.fix?.type).toBe('rename');
    expect(result.suggestedFileName).toBe('2024010102-陆知行-国家奖学金申请表.docx');
  });

  it('身份证交叉核验给出推算证据', async () => {
    const gender = await inspectBytes(samples[2].bytes, samples[2].fileName, pack);
    const mismatch = gender.result.diagnostics.find((d) => d.code === 'CROSS_GENDER_MISMATCH');
    expect(mismatch?.expected).toBe('男');
    expect(mismatch?.originalValue).toBe('女');

    const birth = await inspectBytes(samples[3].bytes, samples[3].fileName, pack);
    const birthMismatch = birth.result.diagnostics.find((d) => d.code === 'CROSS_BIRTH_MISMATCH');
    expect(birthMismatch?.expected).toBe('2004.11');
    expect(birthMismatch?.originalValue).toBe('2005.03');
  });

  it('字数不足给出警告', async () => {
    const { result } = await inspectBytes(samples[3].bytes, samples[3].fileName, pack);
    const short = result.diagnostics.find((d) => d.code === 'LONG_TEXT_TOO_SHORT');
    expect(short?.severity).toBe('warning');
    expect(countMeaningfulChars(result.fields.reason.value)).toBeLessThan(30);
  });
});

describe('ruleEngine · 纯函数校验器', () => {
  it('GB 11643-1999 身份证严格校验', () => {
    const valid = makeIdCard('330106', 2005, 3, 15, 42);
    expect(checkIdCard(valid, pack).valid).toBe(true);
    expect(checkIdCard(valid.slice(0, 17) + '0', pack).failure).toBe('ID_CHECKSUM');
    expect(checkIdCard(valid.slice(0, 17), pack).failure).toBe('ID_LENGTH');
    expect(checkIdCard(`990106${valid.slice(6)}`, pack).failure).toBe('ID_REGION');
    expect(checkIdCard(`33010620051315${valid.slice(14)}`, pack).failure).toBe('ID_DATE');
  });

  it('年月多写法归一为目标格式', () => {
    expect(parseYearMonth('2005年3月', 'YYYY.MM').canonical).toBe('2005.03');
    expect(parseYearMonth('2005/3', 'YYYY.MM').canonical).toBe('2005.03');
    expect(parseYearMonth('2005-03-12', 'YYYY.MM').canonical).toBe('2005.03');
    expect(parseYearMonth('2005.3', 'YYYY.MM').canonical).toBe('2005.03');
    expect(parseYearMonth('200503', 'YYYY.MM').canonical).toBe('2005.03');
    expect(parseYearMonth('2005.03', 'YYYY.MM').canonical).toBe('2005.03');
    expect(parseYearMonth('2005.03', 'YYYY年MM月').canonical).toBe('2005年03月');
    expect(parseYearMonth('2005.03', 'YYYY-MM').canonical).toBe('2005-03');
    expect(parseYearMonth('2005年13月', 'YYYY.MM').ok).toBe(false);
    expect(parseYearMonth('2005年13月', 'YYYY.MM').irregular).toBe('outOfRange');
    expect(parseYearMonth('待补充', 'YYYY.MM').ok).toBe(false);
  });

  it('民族字典覆盖 56 个民族', () => {
    expect(pack.ethnicGroups).toHaveLength(56);
    expect(pack.ethnicGroups).toContain('维吾尔族');
    expect(pack.ethnicGroups).toContain('基诺族');
  });

  it('规则包 JSON 可导出并重新导入', () => {
    const json = JSON.stringify(pack, null, 2);
    const roundTrip = parseRulePack(json);
    expect(roundTrip.id).toBe(pack.id);
    expect(roundTrip.fields).toHaveLength(pack.fields.length);
    expect(roundTrip.dates.targetFormat).toBe('YYYY.MM');
    expect(() => parseRulePack('{}')).toThrow();
    expect(() => parseRulePack('not json')).toThrow();
  });
});

describe('日期规则来源、自适应与无损修复', () => {
  const fileName = DEMO_SAMPLES[0].fileName;

  async function dateForm(
    values: Parameters<typeof buildForm>[0] = {},
    instruction = '',
    headerInstruction = false,
  ): Promise<Uint8Array> {
    const parsed = await parseDocx(await buildForm(values), fileName);
    for (const paragraph of parsed.paragraphNodes) {
      if ((paragraph.textContent ?? '').includes('YYYY.MM')) paragraph.parentNode!.removeChild(paragraph);
    }
    if (instruction) {
      if (headerInstruction) {
        const label = parsed.tables[0].rows[0].find((cell) => cell.text === '出生年月')!;
        setCellText(label.tc, `出生年月（${instruction}）`);
      } else {
        const paragraph = parsed.paragraphNodes.find((node) => node.parentNode &&
          (node.textContent ?? '').includes('国家奖学金申请表'))!;
        const text = paragraph.getElementsByTagName('w:t').item(0)!;
        text.textContent = `${text.textContent}；${instruction}`;
      }
    }
    return rebuildDocx(parsed);
  }

  async function assertUnchangedParts(before: Uint8Array, after: Uint8Array): Promise<void> {
    const original = await JSZip.loadAsync(before);
    const fixed = await JSZip.loadAsync(after);
    expect(Object.keys(fixed.files).sort()).toEqual(Object.keys(original.files).sort());
    for (const [name, entry] of Object.entries(original.files)) {
      if (entry.dir || name === 'word/document.xml') continue;
      expect(await fixed.file(name)!.async('uint8array'), name).toEqual(await entry.async('uint8array'));
    }
    expect(await verifyPackage(after)).toEqual([]);
  }

  it('无说明时规范中文年月不产生日期告警，且原规则包不变', async () => {
    const snapshot = JSON.stringify(pack);
    const { result } = await inspectBytes(await dateForm({ birth: '2005年03月', enrollment: '2024年09月' }), fileName, pack);
    expect(result.diagnostics.filter((diagnostic) => diagnostic.code.startsWith('DATE_'))).toEqual([]);
    expect(JSON.stringify(pack)).toBe(snapshot);
  });

  it('无说明且全表点号年月规范补零时保留点号预设', async () => {
    const { result } = await inspectBytes(await dateForm(), fileName, pack);
    expect(result.diagnostics.filter((diagnostic) => diagnostic.code.startsWith('DATE_'))).toEqual([]);
  });

  it('点号与中文混用提示表内格式不统一，一次修成中文且保留所有未改部件', async () => {
    const bytes = await dateForm({ birth: '2005年03月', enrollment: '2024.09' });
    const { parsed, result } = await inspectBytes(bytes, fileName, pack);
    const date = result.diagnostics.find((diagnostic) => diagnostic.code === 'DATE_STYLE_MISMATCH');
    expect(date).toMatchObject({ fieldKey: 'enrollmentDate', severity: 'warning', expected: '2024年09月', autoFixable: true });
    expect(date?.message).toContain('表内年月格式不统一');
    const fixed = await fixDocument(parsed, result);
    const after = await inspectBytes(fixed.bytes, fixed.fileName, pack);
    expect(after.result.fields.enrollmentDate.value).toBe('2024年09月');
    expect(after.result.diagnostics.filter((diagnostic) => diagnostic.code.startsWith('DATE_'))).toEqual([]);
    await assertUnchangedParts(bytes, fixed.bytes);
  });

  it.each([
    ['日期格式统一使用 YYYY.MM', '2024.09'],
    ['年月格式统一使用 YYYY-MM', '2024-09'],
    ['日期格式统一使用 YYYY年MM月', '2024年09月'],
    ['日期填写示例：2024.09', '2024.09'],
    ['日期填写示例：2024-09', '2024-09'],
    ['日期填写示例：2024年09月', '2024年09月'],
  ])('正文说明优先：%s', async (instruction, expected) => {
    const bytes = await dateForm({ enrollment: '2024/9/1' }, instruction);
    const { result } = await inspectBytes(bytes, fileName, pack);
    expect(result.diagnostics.find((diagnostic) => diagnostic.fieldKey === 'enrollmentDate' && diagnostic.code === 'DATE_IRREGULAR')?.expected).toBe(expected);
  });

  it('表头年月格式说明可识别，不改字段坐标和提取方式', async () => {
    const { result } = await inspectBytes(await dateForm({ enrollment: '2024.09' }, '格式 YYYY-MM', true), fileName, pack);
    expect(result.diagnostics.find((diagnostic) => diagnostic.fieldKey === 'enrollmentDate' && diagnostic.code.startsWith('DATE_'))?.expected).toBe('2024-09');
    expect(result.fields.enrollmentDate).toMatchObject({ tableIndex: 1, row: 3, col: 5 });
  });

  it('无关数据格中的年月、模板和伪日期说明不会被当作文档说明', async () => {
    const { result } = await inspectBytes(await dateForm({
      birth: '2005年03月', enrollment: '2024年09月',
      reason: ['日期格式统一使用 YYYY-MM；例如 2024-09，但这段是申请理由里的普通数据。'],
      award: '2024.09',
    }), fileName, pack);
    expect(result.diagnostics.filter((diagnostic) => diagnostic.code.startsWith('DATE_'))).toEqual([]);
  });

  it('无效月份的说明样例不能设定格式', async () => {
    const { result } = await inspectBytes(await dateForm({ birth: '2005年03月', enrollment: '2024年09月' }, '日期填写示例：2024.13'), fileName, pack);
    expect(result.diagnostics.filter((diagnostic) => diagnostic.code.startsWith('DATE_'))).toEqual([]);
  });

  it.each(['2006年7月', '2006.7', '2006年7月8日', '2006.7.8', '2006-7-8', '2006/7/8'])(
    '可识别并无损修复 %s 到各显式目标格式', async (raw) => {
      for (const targetFormat of ['YYYY.MM', 'YYYY-MM', 'YYYY年MM月'] as const) {
        const explicit = withDateFormat(targetFormat);
        const bytes = await dateForm({ birth: raw, idCard: makeIdCard('330106', 2006, 7, 15, 42) });
        const { parsed, result } = await inspectBytes(bytes, fileName, explicit);
        const diagnostic = result.diagnostics.find((item) => item.fieldKey === 'birthYearMonth' && item.code.startsWith('DATE_'));
        const expected = parseYearMonth(raw, targetFormat).canonical;
        expect(diagnostic?.expected).toBe(expected);
        expect(diagnostic?.autoFixable).toBe(true);
        if (raw === '2006年7月' || raw === '2006.7') expect(diagnostic?.severity).toBe('warning');
        const fixed = await fixDocument(parsed, result);
        const after = await inspectBytes(fixed.bytes, fixed.fileName, explicit);
        expect(after.result.fields.birthYearMonth.value).toBe(expected);
        expect(after.result.diagnostics.filter((item) => item.code.startsWith('DATE_'))).toEqual([]);
        await assertUnchangedParts(bytes, fixed.bytes);
      }
    },
  );

  it('自适应模式缺零仍为 warning，修复到默认中文补零', async () => {
    const { parsed, result } = await inspectBytes(await dateForm({ birth: '2005年3月', enrollment: '2024年09月' }), fileName, pack);
    expect(result.diagnostics.find((diagnostic) => diagnostic.fieldKey === 'birthYearMonth' && diagnostic.code.startsWith('DATE_'))).toMatchObject({
      severity: 'warning', expected: '2005年03月', autoFixable: true,
    });
    const fixed = await fixDocument(parsed, result);
    expect((await inspectBytes(fixed.bytes, fixed.fileName, pack)).result.fields.birthYearMonth.value).toBe('2005年03月');
  });

  it.each(['2006年13月', '2006.13', '2006/13/8', '2006-13-08'])('非法月份 %s 必须阻断且不能自动编造修复', async (birth) => {
    const { parsed, result } = await inspectBytes(await dateForm({ birth }), fileName, pack);
    const invalid = result.diagnostics.find((diagnostic) => diagnostic.fieldKey === 'birthYearMonth' && diagnostic.code === 'DATE_OUT_OF_RANGE');
    expect(invalid).toMatchObject({ severity: 'error', autoFixable: false });
    expect(invalid?.fix).toBeUndefined();
    expect(result.passed).toBe(false);
    const fixed = await fixDocument(parsed, result);
    const after = await inspectBytes(fixed.bytes, fixed.fileName, pack);
    expect(after.result.fields.birthYearMonth.value).toBe(birth);
    expect(after.result.diagnostics.some((diagnostic) => diagnostic.code === 'DATE_OUT_OF_RANGE')).toBe(true);
  });

  it('显式日期规则覆盖文档说明，交叉核验和时间轴共用有效格式', async () => {
    const document = await parseDocx(await dateForm({ birth: '2006年07月', enrollment: '2010.09' }, '日期格式统一 YYYY年MM月'), fileName);
    const row = document.tables[0].rows.find((cells) => cells[0].text === '获奖情况')!;
    setCellText(row[0].tc, '填表日期');
    setCellText(row[1].tc, '2007.01');
    const bytes = await rebuildDocx(document);
    const explicit = withDateFormat('YYYY-MM');
    const { result } = await inspectBytes(bytes, fileName, explicit);
    expect(result.diagnostics.find((diagnostic) => diagnostic.code === 'DATE_STYLE_MISMATCH')?.expected).toBe('2006-07');
    expect(result.diagnostics.find((diagnostic) => diagnostic.code === 'CROSS_BIRTH_MISMATCH')?.expected).toBe('2005-03');
    expect(result.diagnostics.some((diagnostic) => diagnostic.code === 'TIMELINE_INCONSISTENT')).toBe(true);
    expect(result.diagnostics.find((diagnostic) => diagnostic.code === 'STALE_APPLICATION_DATE')?.expected).toBe(parseYearMonth(`${new Date().getFullYear()}年${new Date().getMonth() + 1}月`, 'YYYY-MM').canonical);

    const adaptive = await inspectBytes(bytes, fileName, pack);
    expect(adaptive.result.diagnostics.find((diagnostic) => diagnostic.code === 'CROSS_BIRTH_MISMATCH')?.expected).toBe('2005年03月');
    expect(adaptive.result.diagnostics.some((diagnostic) => diagnostic.code === 'TIMELINE_INCONSISTENT')).toBe(true);
    expect(adaptive.result.diagnostics.find((diagnostic) => diagnostic.code === 'STALE_APPLICATION_DATE')?.expected).toBe(parseYearMonth(`${new Date().getFullYear()}年${new Date().getMonth() + 1}月`, 'YYYY年MM月').canonical);
  });

  it('Hero 60 分示例保留日期 warning，修复后 100 分且 ZIP 结构与未改部件完整', async () => {
    const sample = samples.find((item) => item.meta.id === 'naming-ethnic')!;
    const { parsed, result } = await inspectBytes(sample.bytes, sample.fileName, pack);
    expect(result.score).toBe(60);
    expect(result.errorCount).toBe(3);
    expect(result.warningCount).toBe(1);
    expect(result.diagnostics.find((diagnostic) => diagnostic.fieldKey === 'birthYearMonth' && diagnostic.code === 'DATE_STYLE_MISMATCH')).toMatchObject({
      severity: 'warning', expected: '2005.09',
    });
    const fixed = await fixDocument(parsed, result);
    const after = await inspectBytes(fixed.bytes, fixed.fileName, pack);
    expect(after.result.score).toBe(100);
    expect(after.result.passed).toBe(true);
    expect(after.result.errorCount).toBe(0);
    expect(after.result.warningCount).toBe(0);
    await assertUnchangedParts(sample.bytes, fixed.bytes);
  });

  it('enforceFormat 仅接受可选布尔值', () => {
    for (const enforceFormat of [undefined, false, true]) {
      expect(() => validateRulePack({ ...pack, dates: { ...pack.dates, enforceFormat } })).not.toThrow();
    }
    for (const enforceFormat of [null, 'true', 'false', 0, 1, {}, []]) {
      expect(() => validateRulePack({ ...pack, dates: { ...pack.dates, enforceFormat } })).toThrow('enforceFormat');
    }
    const { dates: _dates, ...missingDates } = pack;
    expect(() => validateRulePack(missingDates)).toThrow();
  });
});

describe('14 位学号 · 命名校验与重命名闭环', () => {
  const studentId = '20240101019999';

  it('14 位学号符合文件命名正则并直接通过', async () => {
    const fileName = `${studentId}-林清扬-国家奖学金申请表.docx`;
    const { result } = await inspectBytes(await buildForm({ studentId }, fileName), fileName, pack);
    expect(result.diagnostics.some((d) => d.code === 'FILE_NAME_INVALID')).toBe(false);
    expect(result.diagnostics.some((d) => d.code === 'STUDENT_ID_INVALID')).toBe(false);
    expect(result.passed).toBe(true);
  });

  it('命名违规时一次性重命名到位，不产生死循环', async () => {
    const { parsed, result } = await inspectBytes(
      await buildForm({ studentId }, '新建 Word 文档.docx'),
      '新建 Word 文档.docx',
      pack,
    );
    const invalid = result.diagnostics.find((d) => d.code === 'FILE_NAME_INVALID');
    expect(invalid?.autoFixable).toBe(true);
    expect(invalid?.message).toContain('表内学号与姓名均已提取，可按模板自动重命名');

    const outcome = await fixDocument(parsed, result);
    expect(outcome.fileName).toBe(`${studentId}-林清扬-国家奖学金申请表.docx`);

    const after = await inspectBytes(outcome.bytes, outcome.fileName, pack);
    expect(after.result.diagnostics.some((d) => d.code === 'FILE_NAME_INVALID')).toBe(false);
    expect(after.result.passed).toBe(true);
  });

  it('学号位数越界时给出明确原因而非兜底文案', async () => {
    const { result } = await inspectBytes(
      await buildForm({ studentId: '20240101019999123' }, '新建 Word 文档.docx'),
      '新建 Word 文档.docx',
      pack,
    );
    const invalid = result.diagnostics.find((d) => d.code === 'FILE_NAME_INVALID');
    expect(invalid?.message).toContain('表内学号格式不符合命名规范');
    expect(invalid?.message).not.toContain('表内缺少学号或姓名');
  });
});

describe('日期格式分级与切换', () => {
  it('默认 YYYY.MM：工整异风格记 Warning，多写日期与夹杂空格记 Error', async () => {
    const cases: { raw: string; code: string; severity: string }[] = [
      { raw: '2005年04月', code: 'DATE_STYLE_MISMATCH', severity: 'warning' },
      { raw: '2005年4月', code: 'DATE_STYLE_MISMATCH', severity: 'warning' },
      { raw: '2005-04', code: 'DATE_STYLE_MISMATCH', severity: 'warning' },
      { raw: '2024年9月1日', code: 'DATE_IRREGULAR', severity: 'error' },
      { raw: '2005 年 9 月', code: 'DATE_IRREGULAR', severity: 'error' },
      { raw: '2005/3', code: 'DATE_IRREGULAR', severity: 'error' },
    ];

    for (const item of cases) {
      const { result } = await inspectBytes(
        await buildForm({ enrollment: item.raw }),
        '2024010101-林清扬-国家奖学金申请表.docx',
        pack,
      );
      const found = result.diagnostics.find(
        (d) => d.fieldKey === 'enrollmentDate' && d.code !== 'FIELD_OK',
      );
      expect(found?.code, item.raw).toBe(item.code);
      expect(found?.severity, item.raw).toBe(item.severity);
      expect(found?.autoFixable, item.raw).toBe(true);
    }
  });

  it('切换为 YYYY年MM月 后，2005年04月 零告警通过且修复输出为该格式', async () => {
    const cnPack = withDateFormat('YYYY年MM月');
    const fileName = '2024010101-林清扬-国家奖学金申请表.docx';
    const bytes = await buildForm({
      birth: '2005年04月',
      idCard: makeIdCard('330106', 2005, 4, 15, 42),
      enrollment: '2024年9月1日',
    });

    const { parsed, result } = await inspectBytes(bytes, fileName, cnPack);
    expect(
      result.diagnostics.filter((d) => d.fieldKey === 'birthYearMonth' && d.severity !== 'pass'),
    ).toEqual([]);

    const irregular = result.diagnostics.find((d) => d.code === 'DATE_IRREGULAR');
    expect(irregular?.severity).toBe('error');
    expect(irregular?.expected).toBe('2024年09月');

    const outcome = await fixDocument(parsed, result);
    const after = await inspectBytes(outcome.bytes, outcome.fileName, cnPack);
    expect(after.result.fields.enrollmentDate.value).toBe('2024年09月');
    expect(after.result.fields.birthYearMonth.value).toBe('2005年04月');
    expect(after.result.warningCount).toBe(0);
    expect(after.result.passed).toBe(true);
  });

  it('切换为 YYYY-MM 后修复输出为短横线格式', async () => {
    const dashPack = withDateFormat('YYYY-MM');
    const fileName = '2024010101-林清扬-国家奖学金申请表.docx';
    const { parsed, result } = await inspectBytes(
      await buildForm({ enrollment: '2024年9月1日' }),
      fileName,
      dashPack,
    );
    const outcome = await fixDocument(parsed, result);
    const after = await inspectBytes(outcome.bytes, outcome.fileName, dashPack);
    expect(after.result.fields.enrollmentDate.value).toBe('2024-09');
  });
});

describe('公文字体白名单', () => {
  const fileName = '2024010101-林清扬-国家奖学金申请表.docx';

  it('方正小标宋简体与华文中宋通过白名单校验', async () => {
    for (const font of ['方正小标宋简体', '华文中宋']) {
      const bytes = await buildDemoDocx({ ...DEMO_SAMPLES[0].spec, offenderFont: font });
      const { result } = await inspectBytes(bytes, fileName, pack);
      expect(result.diagnostics.some((d) => d.code === 'FONT_NOT_ALLOWED'), font).toBe(false);
    }
  });

  it('微软雅黑依然被拦截', async () => {
    const bytes = await buildDemoDocx({ ...DEMO_SAMPLES[0].spec, offenderFont: '微软雅黑' });
    const { result } = await inspectBytes(bytes, fileName, pack);
    const offender = result.diagnostics.find((d) => d.code === 'FONT_NOT_ALLOWED');
    expect(offender?.severity).toBe('warning');
    expect(offender?.originalValue).toBe('微软雅黑');
  });
});

describe('固定行高裁切风险', () => {
  it('w:trHeight w:hRule="exact" 过小时准确检出', async () => {
    const { parsed, result } = await inspectBytes(
      samples[6].bytes,
      samples[6].fileName,
      pack,
    );
    const risk = result.diagnostics.find((d) => d.code === 'ROW_HEIGHT_CLIP_RISK');
    expect(risk?.severity).toBe('warning');
    expect(risk?.coordinate).toBe('Table 1 · R5C2');
    expect(risk?.message).toContain('w:hRule="exact"');
    expect(risk?.message).toContain('24.0 pt');
    expect(parsed.tables[0].rowHeightRisks).toHaveLength(1);
  });

  it('未锁定固定行高的样表不产生误报', async () => {
    for (const sample of samples.slice(0, 6)) {
      const { parsed, result } = await inspectBytes(sample.bytes, sample.fileName, pack);
      expect(parsed.tables.flatMap((t) => t.rowHeightRisks), sample.fileName).toEqual([]);
      expect(result.diagnostics.some((d) => d.code === 'ROW_HEIGHT_CLIP_RISK')).toBe(false);
    }
  });
});

describe('无损修复闭环', () => {
  it('仅改写目标单元格，其余部件保持字节一致', async () => {
    const { parsed, result } = await inspectBytes(samples[1].bytes, samples[1].fileName, pack);
    const before = await parsed.zip.file('word/styles.xml')!.async('string');
    const untouchedCell = parsed.tables[0].rows[5][1];
    const untouchedText = cellText(untouchedCell.tc);

    applyDiagnosticFixes(result.fields, result.diagnostics);
    const bytes = await rebuildDocx(parsed);

    const afterZip = await JSZip.loadAsync(bytes);
    expect(await afterZip.file('word/styles.xml')!.async('string')).toBe(before);
    const reparsed = await parseDocx(bytes, 'fixed.docx');
    expect(cellText(reparsed.tables[0].rows[5][1].tc)).toBe(untouchedText);
  });

  it('保留 <w:rPr> 字体与字号样式', async () => {
    const { result } = await inspectBytes(samples[1].bytes, samples[1].fileName, pack);
    const ethnicCell = result.fields.ethnic.tc!;
    const fontsBefore = JSON.stringify(
      Array.from(ethnicCell.getElementsByTagName('*'))
        .filter((el) => el.nodeName === 'w:rFonts')
        .map((el) => el.getAttribute('w:eastAsia')),
    );
    setCellText(ethnicCell, '汉族');
    const fontsAfter = JSON.stringify(
      Array.from(ethnicCell.getElementsByTagName('*'))
        .filter((el) => el.nodeName === 'w:rFonts')
        .map((el) => el.getAttribute('w:eastAsia')),
    );
    expect(fontsAfter).toBe(fontsBefore);
    expect(cellText(ethnicCell)).toBe('汉族');
  });

  it('修复后所有 autoFixable 问题清零且包结构仍然合法', async () => {
    for (const sample of samples) {
      const { parsed, result } = await inspectBytes(sample.bytes, sample.fileName, pack);
      if (result.autoFixableCount === 0) continue;

      const outcome = await fixDocument(parsed, result);
      const problems = await verifyPackage(outcome.bytes);
      expect(problems, `${sample.fileName} 修复后`).toEqual([]);

      const after = await inspectBytes(outcome.bytes, outcome.fileName, pack);
      const remaining = after.result.diagnostics.filter((d) => d.autoFixable);
      expect(remaining, `${sample.fileName} 仍有可自动修复项`).toEqual([]);
      expect(after.result.autoFixableCount).toBe(0);
      expect(after.parsed.tables).toHaveLength(2);
    }
  });

  it('命名违规样表修复后文件名规范且内容错误清零', async () => {
    const { parsed, result } = await inspectBytes(samples[1].bytes, samples[1].fileName, pack);
    const outcome = await fixDocument(parsed, result);
    expect(outcome.fileName).toBe('2024010102-陆知行-国家奖学金申请表.docx');

    const after = await inspectBytes(outcome.bytes, outcome.fileName, pack);
    expect(after.result.errorCount).toBe(0);
    expect(after.result.passed).toBe(true);
    expect(after.result.fields.ethnic.value).toBe('汉族');
    expect(after.result.fields.political.value).toBe('共青团员');
    expect(after.result.fields.birthYearMonth.value).toBe('2005.09');
  });

  it('不可自动修复的问题保留并如实报告', async () => {
    const { parsed, result } = await inspectBytes(samples[2].bytes, samples[2].fileName, pack);
    const outcome = await fixDocument(parsed, result);
    const after = await inspectBytes(outcome.bytes, outcome.fileName, pack);
    expect(after.result.passed).toBe(false);
    expect(after.result.diagnostics.some((d) => d.code === 'CROSS_GENDER_MISMATCH')).toBe(true);
    expect(after.result.diagnostics.some((d) => d.code === 'PHONE_INVALID')).toBe(true);
    expect(after.result.fields.birthYearMonth.value).toBe('2005.03');
  });
});

describe('结构审计的检出能力', () => {
  it('空单元格写回时安全插入 run 并继承字体', async () => {
    const { parsed } = await inspectBytes(samples[0].bytes, samples[0].fileName, pack);
    const blank = parsed.tables[1].rows[1][1]; // 辅导员签字（空）
    expect(blank.text).toBe('');
    setCellText(blank.tc, '李岚');
    expect(cellText(blank.tc)).toBe('李岚');

    const rFonts = blank.tc.getElementsByTagName('w:rFonts')[0];
    expect(rFonts?.getAttribute('w:eastAsia')).toBe('宋体');

    const bytes = await rebuildDocx(parsed);
    expect(await verifyPackage(bytes)).toEqual([]);
  });

  it('结构审计能发现被破坏的表格', async () => {
    const zip = await JSZip.loadAsync(samples[0].bytes);
    const xml = await zip.file('word/document.xml')!.async('string');
    // 删除「身份证号」值单元格的 gridSpan，使行宽与 tblGrid 不一致
    const broken = xml.replace('<w:gridSpan w:val="3"/>', '');
    zip.file('word/document.xml', broken);
    const problems = await verifyPackage(await zip.generateAsync({ type: 'uint8array' }));
    expect(problems.some((p) => p.includes('tblGrid'))).toBe(true);
  });
});

describe('班委批审', () => {
  it('统计大盘与高频错误', async () => {
    const items = [];
    for (const sample of samples) {
      const { parsed, result } = await inspectBytes(sample.bytes, sample.fileName, pack);
      items.push({
        id: sample.fileName,
        fileName: sample.fileName,
        bytes: sample.bytes,
        parsed,
        result,
        error: null,
        formatIssue: null,
        fixed: null,
      });
    }
    const stats = computeStats(items);
    expect(stats.total).toBe(7);
    expect(stats.passed).toBe(1);
    expect(stats.rejected).toBe(6);
    expect(stats.complianceRate).toBe(14);
    expect(stats.topErrors).toHaveLength(3);
    expect(stats.topErrors[0].count).toBeGreaterThanOrEqual(2);
  });

  it('退回清单可直接粘贴到班级群', async () => {
    const items = [];
    for (const sample of samples) {
      const { parsed, result } = await inspectBytes(sample.bytes, sample.fileName, pack);
      items.push({
        id: sample.fileName,
        fileName: sample.fileName,
        bytes: sample.bytes,
        parsed,
        result,
        error: null,
        formatIssue: null,
        fixed: null,
      });
    }
    const message = buildRejectMessage(items);
    expect(message).toContain('@陆知行：');
    expect(message).toContain('民族缺少“族”字（Table 1 · R1C8，当前为“汉”，应为“汉族”）');
    expect(message).toContain('文件命名不符合「学号-姓名-表名.docx」规范');
    expect(message).toContain('@顾星野：');
    expect(message).toContain('「入学时间」书写不规范（Table 1 · R3C5，当前为“2024年9月1日”，应为“2024.09”）');
    expect(message).not.toContain('@林清扬');
  });

  it('12 位主流中夹杂 1 份 14 位学号时检出众数异常 Warning', async () => {
    const mainstream = '202401010101';
    const files = [
      { name: '林清扬', studentId: mainstream },
      { name: '陆知行', studentId: mainstream },
      { name: '周予安', studentId: mainstream },
      { name: '陈知夏', studentId: `${mainstream}99` },
    ];

    const raw = [];
    for (const file of files) {
      const fileName = `${file.studentId}-${file.name}-国家奖学金申请表.docx`;
      raw.push({
        name: fileName,
        bytes: await buildForm({ name: file.name, studentId: file.studentId }, fileName),
      });
    }

    const items = await inspectBatch(raw, pack);
    const outliers = items.filter((item) =>
      item.result?.diagnostics.some((d) => d.code === STUDENT_ID_OUTLIER_CODE),
    );
    expect(outliers).toHaveLength(1);
    expect(outliers[0].fileName).toBe(`${mainstream}99-陈知夏-国家奖学金申请表.docx`);

    const warning = outliers[0].result!.diagnostics.find(
      (d) => d.code === STUDENT_ID_OUTLIER_CODE,
    );
    expect(warning?.severity).toBe('warning');
    expect(warning?.message).toBe('学号为 14 位，与全班主流 12 位不一致，请核对是否误输');

    // 同步体现在退回清单中
    const message = buildRejectMessage(items);
    expect(message).toContain('@陈知夏：');
    expect(message).toContain('学号为 14 位，与全班主流 12 位不一致，请核对是否误输');
    expect(computeStats(items).rejected).toBe(1);
  });

  it('批量修复并导出 ZIP', async () => {
    const items = [];
    for (const sample of samples) {
      const { parsed, result } = await inspectBytes(sample.bytes, sample.fileName, pack);
      items.push({
        id: sample.fileName,
        fileName: sample.fileName,
        bytes: sample.bytes,
        parsed,
        result,
        error: null,
        formatIssue: null,
        fixed: null,
      });
    }
    const { zipBytes, fixedItems } = await batchFixToZip(items);
    expect(fixedItems).toHaveLength(6); // 6 份存在可自动修复项

    const zip = await JSZip.loadAsync(zipBytes);
    const names = Object.keys(zip.files);
    expect(names).toContain('2024010102-陆知行-国家奖学金申请表.docx');
    for (const name of names) {
      const bytes = await zip.file(name)!.async('uint8array');
      expect(await verifyPackage(bytes), name).toEqual([]);
    }
  });

  it('ZIP 压缩包内多份 docx 可被展开', async () => {
    const zip = new JSZip();
    zip.file('班级材料/2024010101-林清扬-国家奖学金申请表.docx', samples[0].bytes);
    zip.file('班级材料/新建 Word 文档.docx', samples[1].bytes);
    zip.file('班级材料/说明.txt', 'ignore me');
    const bytes = await zip.generateAsync({ type: 'uint8array' });
    const files = await expandZip(bytes);
    expect(files).toHaveLength(2);
    expect(files.map((f) => f.name).sort()).toEqual([
      '2024010101-林清扬-国家奖学金申请表.docx',
      '新建 Word 文档.docx',
    ]);
  });
});

describe('validateDocument · 规则解耦', () => {
  it('自定义规则包可改变判定结果', async () => {
    const relaxed = {
      ...pack,
      id: 'relaxed',
      fonts: { ...pack.fonts, severity: 'off' as const },
      pagination: {
        renderedPageBreakSeverity: 'off' as const,
        manualBreakInTableSeverity: 'off' as const,
        manualBreakInBodySeverity: 'off' as const,
      },
    };
    const { parsed } = await inspectBytes(samples[4].bytes, samples[4].fileName, relaxed);
    const result = validateDocument(parsed, relaxed);
    expect(result.warningCount).toBe(0);
    expect(result.diagnostics.some((d) => d.code === 'FONT_NOT_ALLOWED')).toBe(false);
  });
});

/* ------------------------------------------------------------------ */
/* v1.2 · 魔数级格式防呆                                                */
/* ------------------------------------------------------------------ */

/** Word 97–2003 OLE2 compound file header, padded with zeroes. */
const OLE2_BYTES = new Uint8Array([
  0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1, 0x00, 0x00, 0x00, 0x00,
]);

/** A plausible but non-ZIP payload, e.g. a truncated or foreign file. */
const GARBAGE_BYTES = new Uint8Array([0x25, 0x50, 0x44, 0x46, 0x2d, 0x31, 0x2e, 0x37]);

describe('格式防呆 · 魔数级识别', () => {
  it('OLE2 魔数 + .doc 后缀判定为 LEGACY_DOC_FORMAT', () => {
    const inspection = inspectBinaryFormat(OLE2_BYTES, '张三-国家奖学金申请表.doc');
    expect(inspection.code).toBe('LEGACY_DOC_FORMAT');
    expect(inspection.ok).toBe(false);
    expect(inspection.magic).toBe('ole2');
    expect(inspection.extension).toBe('.doc');
    expect(inspection.title).toContain('旧版 .doc');
    expect(inspection.steps.join(' ')).toContain('另存为');
    expect(inspection.steps.join(' ')).toContain('Word 文档 (*.docx)');
  });

  it('OLE2 魔数 + .docx 后缀判定为 FAKE_DOCX_FORMAT（仅改后缀的伪 .docx）', () => {
    const inspection = inspectBinaryFormat(OLE2_BYTES, '张三-国家奖学金申请表.docx');
    expect(inspection.code).toBe('FAKE_DOCX_FORMAT');
    expect(inspection.ok).toBe(false);
    expect(inspection.magic).toBe('ole2');
    expect(inspection.title).toContain('伪 .docx');
  });

  it('非 ZIP 且非 OLE2 的文件头判定为 INVALID_OOXML_ARCHIVE', () => {
    const inspection = inspectBinaryFormat(GARBAGE_BYTES, '材料.docx');
    expect(inspection.code).toBe('INVALID_OOXML_ARCHIVE');
    expect(inspection.ok).toBe(false);
    expect(inspection.magic).toBe('unknown');
  });

  it('真正的 .docx（ZIP 魔数）通过预检', () => {
    const inspection = inspectBinaryFormat(samples[0].bytes, samples[0].fileName);
    expect(inspection.code).toBe('OK');
    expect(inspection.ok).toBe(true);
    expect(inspection.magic).toBe('zip');
  });

  it('单人自查：解析前即抛出携带结构化信息的 BinaryFormatError', async () => {
    await expect(parseDocx(OLE2_BYTES, '张三.doc')).rejects.toBeInstanceOf(BinaryFormatError);
    await expect(parseDocx(OLE2_BYTES, '张三.docx')).rejects.toBeInstanceOf(BinaryFormatError);

    try {
      await parseDocx(OLE2_BYTES, '张三.docx');
      expect.unreachable('应当抛出格式错误');
    } catch (error) {
      expect(error).toBeInstanceOf(BinaryFormatError);
      expect((error as BinaryFormatError).inspection.code).toBe('FAKE_DOCX_FORMAT');
    }
  });
});

describe('格式防呆 · 班委批审退回闭环', () => {
  const rawFiles = [
    { name: '2024010102-陆知行-国家奖学金申请表.doc', bytes: OLE2_BYTES },
    { name: '2024010103-周予安-国家奖学金申请表.docx', bytes: OLE2_BYTES },
    { name: '2024010104-陈知夏-国家奖学金申请表.docx', bytes: GARBAGE_BYTES },
  ];

  it('混入 .doc 与伪 .docx 时绝不跳过或阻塞批审', async () => {
    const items = await inspectBatch(rawFiles, pack);
    expect(items).toHaveLength(3);

    const codes = items.map((item) => item.formatIssue?.code);
    expect(codes).toEqual(['LEGACY_DOC_FORMAT', 'FAKE_DOCX_FORMAT', 'INVALID_OOXML_ARCHIVE']);

    for (const item of items) {
      expect(item.parsed).toBeNull();
      expect(item.error).toBeNull();
      expect(item.result).not.toBeNull();
      expect(item.result!.score).toBe(0);
      expect(item.result!.passed).toBe(false);
      expect(item.result!.errorCount).toBe(1);
      expect(item.result!.autoFixableCount).toBe(0);
    }
  });

  it('自动写入班级群退回修改清单，并从文件名兜底提取姓名', async () => {
    const items = await inspectBatch(rawFiles, pack);
    const message = buildRejectMessage(items);

    expect(message).toContain('共 3 人');
    expect(message).toContain('@陆知行：');
    expect(message).toContain('文件为旧版 .doc 格式，请用 Word/WPS「另存为 .docx」后重新提交');
    expect(message).toContain('@周予安：');
    expect(message).toContain('仅修改了后缀的伪 .docx');
    expect(message).toContain('@陈知夏：');
    expect(message).toContain('不是合法的 .docx');
  });

  it('统计大盘把格式问题计入未通过', async () => {
    const items = await inspectBatch(rawFiles, pack);
    const stats = computeStats(items);
    expect(stats.total).toBe(3);
    expect(stats.passed).toBe(0);
    expect(stats.rejected).toBe(3);
    expect(stats.complianceRate).toBe(0);
  });

  it('批量修复导出 ZIP 时安全跳过不可写回文件并给出跳过数量', async () => {
    const good = {
      name: '新建 Word 文档.docx',
      bytes: samples[1].bytes,
    };
    const items = await inspectBatch([...rawFiles, good], pack);
    const outcome = await batchFixToZip(items);

    expect(outcome.skipped).toHaveLength(3);
    expect(outcome.skipped.map((entry) => entry.fileName)).toEqual([
      '2024010102-陆知行-国家奖学金申请表.doc',
      '2024010103-周予安-国家奖学金申请表.docx',
      '2024010104-陈知夏-国家奖学金申请表.docx',
    ]);
    expect(outcome.fixedItems).toHaveLength(1);

    const zip = await JSZip.loadAsync(outcome.zipBytes);
    const names = Object.keys(zip.files);
    expect(names).toEqual(['2024010102-陆知行-国家奖学金申请表.docx']);
    expect(names.some((name) => name.endsWith('.doc'))).toBe(false);
  });

  it('.zip 压缩包内的 .doc 不再被静默跳过', async () => {
    const zip = new JSZip();
    zip.file('班级材料/2024010101-林清扬-国家奖学金申请表.docx', samples[0].bytes);
    zip.file('班级材料/2024010102-陆知行-国家奖学金申请表.doc', OLE2_BYTES);
    zip.file('班级材料/说明.txt', 'ignore me');

    const files = await expandZip(await zip.generateAsync({ type: 'uint8array' }));
    expect(files).toHaveLength(2);
    expect(files.map((file) => file.name).sort()).toEqual([
      '2024010101-林清扬-国家奖学金申请表.docx',
      '2024010102-陆知行-国家奖学金申请表.doc',
    ]);
  });

  it('文件名姓名兜底提取', () => {
    expect(extractNameFromFileName('2024010102-陆知行-国家奖学金申请表.docx')).toBe('陆知行');
    expect(extractNameFromFileName('公共管理2401班-2024010102-陆知行-表名.doc')).toBe('陆知行');
    expect(extractNameFromFileName('张三_申请理由.doc')).toBe('张三');
    expect(extractNameFromFileName('新建 Word 文档.docx')).toBe('');
    expect(extractNameFromFileName('2024010102.docx')).toBe('');
  });
});

describe('场景预设 · 校验与切换', () => {
  it('9 套内置预设全部通过 validateRulePack', () => {
    expect(SCENARIO_PRESETS).toHaveLength(9);
    for (const preset of SCENARIO_PRESETS) {
      expect(() => validateRulePack(JSON.parse(JSON.stringify(preset.pack))), preset.id).not.toThrow();
    }
  });

  it('切换预设后同一文档立即得到不同判定', async () => {
    const bytes = samples[4].bytes; // 含表格内分页标记
    const fileName = samples[4].fileName;

    const scholarship = await inspectBytes(bytes, fileName, SCENARIO_PRESETS[0].pack);
    const party = await inspectBytes(bytes, fileName, SCENARIO_PRESETS[2].pack);

    expect(
      scholarship.result.diagnostics.find((d) => d.code === 'PAGE_BREAK_IN_TABLE')?.severity,
    ).toBe('warning');
    // 入党推优预设严禁跨页 → 同一处串页升级为 Error
    expect(
      party.result.diagnostics.find((d) => d.code === 'PAGE_BREAK_IN_TABLE')?.severity,
    ).toBe('error');
    expect(party.result.score).toBeLessThan(scholarship.result.score);
  });
});
