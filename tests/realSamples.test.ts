import { existsSync, readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { detectTableStructureOutliers } from '../src/core/classPerspective';
import { inspectBatch } from '../src/core/batch';
import { fixDocument, inspectBytesDeep } from '../src/core/pipeline';
import { scholarshipRulePack } from '../src/rules/scholarshipRulePack';

const SAMPLE_PATH = '/workspace/.uploads/996b96fb-8420-4697-93b9-02fbcf6b6106_杨渊博国家助学金申请表(1)(1).zip';

describe.skipIf(process.env.RUN_REAL_SAMPLE !== '1' || !existsSync(SAMPLE_PATH))('只读真实材料本机集成回归', () => {
  it('以隐私安全的聚合结果核验真实 ZIP，并只在内存验证民族修复闭环', async () => {
    const archive = await JSZip.loadAsync(readFileSync(SAMPLE_PATH));
    const files = await Promise.all(Object.entries(archive.files)
      .filter(([name, entry]) => !entry.dir && /\.docx$/i.test(name))
      .map(async ([name, entry]) => ({
        name: name.split(/[\\/]/).pop()!,
        bytes: await entry.async('uint8array'),
      })));
    const items = await inspectBatch(files, scholarshipRulePack);
    const diagnostics = items.flatMap(item => item.result?.diagnostics ?? []);
    const count = (code: string) => diagnostics.filter(issue => issue.code === code).length;
    const autoFixable = (code: string) => diagnostics.filter(issue =>
      issue.code === code && issue.autoFixable && issue.fix).length;

    expect(files.length).toBe(3);
    expect(items.length).toBe(3);
    expect(items.every(item => item.parsed && item.result)).toBe(true);

    const idLengthHistogram = items.reduce<Record<number, number>>((histogram, item) => {
      const length = item.result?.fields.studentId?.value.trim().length;
      if (length) histogram[length] = (histogram[length] ?? 0) + 1;
      return histogram;
    }, {});
    expect(idLengthHistogram).toEqual({ 12: 2, 14: 1 });
    expect(count('STUDENT_ID_LENGTH_OUTLIER')).toBe(1);
    expect(diagnostics.find(issue => issue.code === 'STUDENT_ID_LENGTH_OUTLIER')).toMatchObject({
      severity: 'warning', autoFixable: false,
    });

    const structures = detectTableStructureOutliers(items);
    expect(structures).toHaveLength(1);
    expect(structures[0]).toMatchObject({ majoritySignature: '9×7', majorityCount: 2, sampleCount: 3 });
    expect(structures[0].outliers).toHaveLength(1);
    expect(structures[0].outliers[0].signature).toBe('9×9');
    expect(structures[0].outliers[0].clues.some(clue => clue.includes('拆格'))).toBe(true);

    expect(count('FILE_NAME_INVALID')).toBe(3);
    expect(diagnostics.filter(issue => issue.code === 'FILE_NAME_INVALID' && issue.fix?.type === 'rename'))
      .toHaveLength(3);
    expect(count('DATE_IRREGULAR')).toBe(3);
    expect(autoFixable('DATE_IRREGULAR')).toBe(2);
    expect(count('DATE_STYLE_MISMATCH')).toBe(3);
    expect(count('ETHNIC_MISSING_SUFFIX')).toBe(1);

    const commaIssues = diagnostics.filter(issue => issue.code === 'LONG_TEXT_PUNCTUATION_STYLE');
    expect(commaIssues).toHaveLength(1);
    expect(commaIssues[0]).toMatchObject({ fieldKey: 'reason', punctuationCounts: { comma: 3, exclamation: 0 } });
    expect(commaIssues[0].autoFixable).toBe(false);

    const signatureTabIssues = diagnostics.filter(issue => issue.code === 'SIGNATURE_DATE_TAB_REVIEW');
    expect(signatureTabIssues).toHaveLength(4);
    expect(signatureTabIssues.every(issue => issue.severity === 'warning' && !issue.autoFixable)).toBe(true);
    expect(signatureTabIssues.reduce((sum, issue) => sum + (issue.originalValue.match(/\t/g)?.length ?? 0), 0))
      .toBe(8);

    const authorIssues = diagnostics.filter(issue => issue.code === 'AUTHOR_METADATA_RESIDUAL');
    expect(authorIssues).toHaveLength(3);
    const metadataMarker = authorIssues.filter(issue => issue.message.includes('疑似包含手机号'));
    expect(metadataMarker).toHaveLength(1);
    expect(metadataMarker[0].originalValue).toMatch(/疑似手机号，\d+ 位/);
    expect(items.every(item => Boolean(item.result?.fields.name?.value.trim()))).toBe(true);
    expect(items.every(item => /^\d{17}[\dX]$/i.test(item.result?.fields.idCard?.value.trim() ?? ''))).toBe(true);

    const ethnicItem = items.find(item => item.result?.diagnostics.some(issue => issue.code === 'ETHNIC_MISSING_SUFFIX'))!;
    const ethnicIssue = ethnicItem.result!.diagnostics.find(issue => issue.code === 'ETHNIC_MISSING_SUFFIX')!;
    const dateFingerprint = (result: NonNullable<typeof ethnicItem.result>) => result.diagnostics
      .filter(issue => issue.code === 'DATE_IRREGULAR' || issue.code === 'DATE_STYLE_MISMATCH')
      .map(issue => [issue.code, issue.location?.tableIndex, issue.location?.row, issue.location?.col,
        issue.fieldKey, issue.originalValue].join(':'))
      .sort();
    const beforeDates = dateFingerprint(ethnicItem.result!);
    const fixed = await fixDocument(ethnicItem.parsed!, {
      ...ethnicItem.result!, diagnostics: [ethnicIssue], autoFixableCount: 1,
    });
    const checked = await inspectBytesDeep(fixed.bytes, fixed.fileName, scholarshipRulePack);
    expect(checked.result.fields.ethnic?.value.trim() === '汉族').toBe(true);
    expect(JSON.stringify(dateFingerprint(checked.result)) === JSON.stringify(beforeDates)).toBe(true);
    expect(fixed.applied.some(fix => fix.code === 'ETHNIC_MISSING_SUFFIX')).toBe(true);
  });
});
