import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { DEMO_SAMPLES, generateAllDemoSamples, makeIdCard } from '../src/core/demoGenerator';
import {
  applyDiagnosticFixes,
  cellText,
  parseDocx,
  rebuildDocx,
  setCellText,
  verifyPackage,
} from '../src/core/docxEngine';
import {
  checkIdCard,
  countMeaningfulChars,
  parseBirthYearMonth,
  parseRulePack,
  validateDocument,
} from '../src/core/ruleEngine';
import { scholarshipRulePack } from '../src/rules/scholarshipRulePack';
import { fixDocument, inspectBytes } from '../src/core/pipeline';
import { batchFixToZip, buildRejectMessage, computeStats, expandZip } from '../src/core/batch';

const pack = scholarshipRulePack;

/** Expected error codes per demo sample — the contract the engine must meet. */
const EXPECTED_ERRORS: Record<string, string[]> = {
  compliant: [],
  'naming-ethnic': ['FILE_NAME_INVALID', 'ETHNIC_MISSING_SUFFIX', 'POLITICAL_ALIAS', 'BIRTH_FORMAT'],
  'gender-conflict': ['CROSS_GENDER_MISMATCH', 'PHONE_INVALID', 'BIRTH_FORMAT'],
  'birth-conflict': ['CROSS_BIRTH_MISMATCH', 'ETHNIC_MISSING_SUFFIX'],
  'pagination-font': ['POLITICAL_ALIAS'],
  'manual-break': ['MANUAL_BREAK_IN_TABLE', 'PHONE_INVALID', 'ETHNIC_MISSING_SUFFIX', 'BIRTH_FORMAT'],
};

const EXPECTED_WARNINGS: Record<string, string[]> = {
  compliant: [],
  'naming-ethnic': [],
  'gender-conflict': [],
  'birth-conflict': ['LONG_TEXT_TOO_SHORT'],
  'pagination-font': ['PAGE_BREAK_IN_TABLE', 'FONT_NOT_ALLOWED'],
  'manual-break': [],
};

const samples = await generateAllDemoSamples();

describe('demoGenerator · 合法 .docx 产出', () => {
  it('生成 6 份演示样表', () => {
    expect(samples).toHaveLength(6);
    expect(DEMO_SAMPLES).toHaveLength(6);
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
    expect(parsed.fonts).toContain('黑体');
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

    const birth = result.diagnostics.find((d) => d.code === 'BIRTH_FORMAT');
    expect(birth?.coordinate).toBe('Table 1 · R1C6');
    expect(birth?.expected).toBe('2005.09');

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

  it('出生年月多写法归一为 YYYY.MM', () => {
    expect(parseBirthYearMonth('2005年3月').canonical).toBe('2005.03');
    expect(parseBirthYearMonth('2005/3').canonical).toBe('2005.03');
    expect(parseBirthYearMonth('2005-03-12').canonical).toBe('2005.03');
    expect(parseBirthYearMonth('2005.3').canonical).toBe('2005.03');
    expect(parseBirthYearMonth('200503').canonical).toBe('2005.03');
    expect(parseBirthYearMonth('2005.03').canonical).toBe('2005.03');
    expect(parseBirthYearMonth('2005年13月').ok).toBe(false);
    expect(parseBirthYearMonth('待补充').ok).toBe(false);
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
    expect(() => parseRulePack('{}')).toThrow();
    expect(() => parseRulePack('not json')).toThrow();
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
        fixed: null,
      });
    }
    const stats = computeStats(items);
    expect(stats.total).toBe(6);
    expect(stats.passed).toBe(1);
    expect(stats.rejected).toBe(5);
    expect(stats.complianceRate).toBe(17);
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
        fixed: null,
      });
    }
    const message = buildRejectMessage(items);
    expect(message).toContain('@陆知行：');
    expect(message).toContain('民族缺少“族”字（Table 1 · R1C8，当前为“汉”，应为“汉族”）');
    expect(message).toContain('出生年月格式不规范（Table 1 · R1C6，当前为“2005年9月”，应为“2005.09”）');
    expect(message).toContain('文件命名不符合「学号-姓名-表名.docx」规范');
    expect(message).not.toContain('@林清扬');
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
        fixed: null,
      });
    }
    const { zipBytes, fixedItems } = await batchFixToZip(items);
    expect(fixedItems.length).toBe(5); // 5 份存在可自动修复项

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
