import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { buildClassSummaryCsv } from '../src/core/classSummary';
import { parseRosterFromOcrText } from '../src/core/rosterOcr';
import { batchFixToZip, buildPostFixRejectMessage } from '../src/core/batch';
import { DEMO_SAMPLES, buildDemoDocx } from '../src/core/demoGenerator';
import { inspectBytes, inspectBytesDeep } from '../src/core/pipeline';
import { scholarshipRulePack } from '../src/rules/scholarshipRulePack';
import { verifyPackage } from '../src/core/docxEngine';
import { auditCrossFiles } from '../src/core/crossFileAudit';

const blankRow = {
  序号: 1,
  原文件名: '',
  归档文件名: '',
  姓名: '',
  学号: '',
  性别: '',
  民族: '',
  政治面貌: '',
  出生年月: '',
  入学时间: '',
  身份证号: '',
  联系电话: '',
  所属学院: '',
  班级: '',
  代修前评分: 60,
  代修后评分: 100,
  自动代修项数: 4,
  核验状态: '通过',
  剩余需处理项: '',
} as const;

describe('全班汇总 CSV', () => {
  it('含 BOM、长数字按 Excel 文本表达式输出、危险文本前缀转义', () => {
    const csv = buildClassSummaryCsv([{
      ...blankRow,
      学号: '000123456789012345',
      身份证号: '430626200509010397',
      联系电话: '13800138000',
      原文件名: '=HYPERLINK("https://bad.example")',
      姓名: '+SUM(1,1)',
      班级: '-1+2',
      所属学院: '@cmd',
    }]);
    expect(csv.startsWith('\uFEFF')).toBe(true);
    expect(csv).toContain('"=""000123456789012345"""');
    expect(csv).toContain('"=""430626200509010397"""');
    expect(csv).toContain('"=""13800138000"""');
    expect(csv).toContain("'=HYPERLINK");
    expect(csv).toContain("'+SUM(1,1)");
    expect(csv).toContain("'-1+2");
    expect(csv).toContain("'@cmd");
  });
});

describe('花名册 OCR 文本提取', () => {
  it('支持多列、纯姓名、错行学号与表头噪点', () => {
    expect(parseRosterFromOcrText('序号 学号 姓名 班级\n1 2024010001 张三 计科一班\n2024010002 李四 计算机学院\n王五\n学号 姓名\n')).toEqual([
      { studentId: '2024010001', name: '张三' },
      { studentId: '2024010002', name: '李四' },
      { studentId: '', name: '王五' },
    ]);
  });
});

describe('一键代修归档', () => {
  it('归档重名追加后缀，附汇总 CSV，代修文档可二次无损解析', async () => {
    const sample = DEMO_SAMPLES.find((item) => item.id === 'naming-ethnic')!;
    const bytes = await buildDemoDocx(sample.spec);
    const first = await inspectBytes(bytes, sample.fileName, scholarshipRulePack);
    const second = await inspectBytes(bytes, sample.fileName, scholarshipRulePack);
    const items = [first, second].map((result, index) => ({
      ...result,
      id: `id-${index}`,
      fileName: sample.fileName,
      bytes,
      error: null,
      formatIssue: null,
      fixed: null,
    }));
    const outcome = await batchFixToZip(items, '\uFEFFsummary', true);
    expect(outcome.fixedItems).toHaveLength(2);
    expect(outcome.fixedItems[0].fixed?.fileName).toBe(outcome.fixedItems[1].fixed?.fileName.replace(/_重复2/, ''));
    expect(outcome.fixedItems[1].fixed?.conflict).toBe(true);
    const archive = await JSZip.loadAsync(outcome.zipBytes);
    expect(await archive.file('全班审核与上报汇总表.csv')!.async('string')).toBe('\uFEFFsummary');
    expect(Object.keys(archive.files).filter((name) => name.endsWith('.docx'))).toHaveLength(2);
    for (const item of outcome.fixedItems) {
      const fixed = item.fixed!;
      expect(await verifyPackage(fixed.bytes)).toEqual([]);
      const checked = await inspectBytesDeep(fixed.bytes, fixed.fileName, scholarshipRulePack);
      expect(checked.parsed).toBeTruthy();
      expect(checked.result.autoFixableCount).toBe(0);
    }
  });

  it('保留 60→100 分示例语义，并在代修后清单移除已修问题、补入缺交同学', async () => {
    const sample = DEMO_SAMPLES.find((item) => item.id === 'naming-ethnic')!;
    const bytes = await buildDemoDocx(sample.spec);
    const item = await inspectBytes(bytes, sample.fileName, scholarshipRulePack);
    expect(item.result?.score).toBe(60);
    const outcome = await batchFixToZip([{ ...item, id: 'demo', bytes, fileName: sample.fileName, error: null, formatIssue: null, fixed: null }], undefined, true);
    const fixed = outcome.fixedItems[0].fixed!;
    const postFix = await inspectBytes(fixed.bytes, fixed.fileName, scholarshipRulePack);
    expect(postFix.result?.score).toBe(100);
    expect(postFix.result?.errorCount).toBe(0);
    const reminder = buildPostFixRejectMessage(
      [{ ...item, id: 'demo', error: null, formatIssue: null, fileName: fixed.fileName, bytes: fixed.bytes, result: postFix.result, fixed }],
      auditCrossFiles([]),
      [{ name: '缺交同学', studentId: '2024010999' }],
    );
    expect(reminder).toContain('@缺交同学');
    expect(reminder).not.toContain('民族缺少');
    expect(reminder).not.toContain('政治面貌应使用');
  });
});
