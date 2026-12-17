import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { classPerspective, expandZip, inspectBatch } from '../src/core/batch';
import { scholarshipRulePack } from '../src/rules/scholarshipRulePack';

const realSampleEnabled = process.env.RUN_REAL_SAMPLE === '1';
const realSampleSuite = realSampleEnabled ? describe : describe.skip;

realSampleSuite('真实样本聚合回归', () => {
  it('保留批审解析、诊断与同类表格结构统计', async () => {
    const archivePath = process.env.REAL_SAMPLE_ZIP;
    expect(Boolean(archivePath), 'REAL_SAMPLE_ZIP must be set when the regression is enabled').toBe(true);

    let archiveBytes: Uint8Array;
    try {
      archiveBytes = new Uint8Array(readFileSync(archivePath!));
    } catch {
      throw new Error('Could not read the configured real-sample archive');
    }

    const files = await expandZip(archiveBytes);
    const docxFiles = files.filter(file => /\.docx$/i.test(file.name));
    const items = await inspectBatch(docxFiles, scholarshipRulePack);
    expect({
      docxEntries: docxFiles.length,
      parsedEntries: items.filter(item => item.parsed && !item.error && !item.formatIssue).length,
    }).toEqual({ docxEntries: 3, parsedEntries: 3 });

    const tableShapes = new Map<string, number>();
    for (const item of items) {
      for (const table of item.parsed?.tables ?? []) {
        const shape = `${table.rows.length}x${table.columnCount}`;
        tableShapes.set(shape, (tableShapes.get(shape) ?? 0) + 1);
      }
    }
    expect(Object.fromEntries(tableShapes)).toEqual({ '9x7': 2, '9x9': 1 });

    const studentIdLengths = new Map<number, number>();
    for (const item of items) {
      const value = item.result?.fields.studentId?.value ?? '';
      const length = value.replace(/\D/g, '').length;
      if (length) studentIdLengths.set(length, (studentIdLengths.get(length) ?? 0) + 1);
    }
    expect(Object.fromEntries(studentIdLengths)).toEqual({ '12': 2, '14': 1 });

    const diagnosticCounts: Record<string, number> = {};
    for (const item of items) {
      for (const diagnostic of item.result?.diagnostics ?? []) {
        diagnosticCounts[diagnostic.code] = (diagnosticCounts[diagnostic.code] ?? 0) + 1;
      }
    }
    expect(diagnosticCounts).toMatchObject({
      FILE_NAME_INVALID: 3,
      DATE_STYLE_MISMATCH: 3,
      DATE_IRREGULAR: 3,
      ETHNIC_MISSING_SUFFIX: 1,
      AUTHOR_METADATA_RESIDUAL: 3,
      STUDENT_ID_LENGTH_OUTLIER: 1,
    });

    const perspective = classPerspective(items);
    const studentIdOutliers = perspective.calibers
      .filter(group => group.key === 'studentId.length')
      .map(group => ({
        majorityCount: group.majorityCount,
        sampleCount: group.sampleCount,
        outlierCount: group.outliers.reduce((count, outlier) => count + outlier.students.length, 0),
      }));
    expect(studentIdOutliers).toEqual([{ majorityCount: 2, sampleCount: 3, outlierCount: 1 }]);

    const tableStructureOutliers = perspective.tableStructures.map(group => ({
      majorityShape: group.majorityShape,
      majorityCount: group.majorityCount,
      sampleCount: group.sampleCount,
      outliers: group.outliers.map(({ rowCount, columnCount, students }) => ({
        rowCount,
        columnCount,
        count: students.length,
      })),
    }));
    expect(tableStructureOutliers).toEqual([{
      majorityShape: { rowCount: 9, columnCount: 7 },
      majorityCount: 2,
      sampleCount: 3,
      outliers: [{ rowCount: 9, columnCount: 9, count: 1 }],
    }]);
  });
});
