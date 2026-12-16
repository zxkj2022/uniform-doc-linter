import { createHash } from 'node:crypto';
import { existsSync, readdirSync, readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import JSZip from 'jszip';
import { expect, it } from 'vitest';
import { classPerspective, inspectBatch, type BatchItem } from '../src/core/batch';
import { probeCoreAuthors, probeWpsSaveRecord } from '../src/core/docxEngine';
import { pageStatus } from '../src/core/pageChecks';
import { auditDocumentDeep, parseYearMonth } from '../src/core/ruleEngine';
import { scholarshipRulePack as pack } from '../src/rules/scholarshipRulePack';

// 用完整 basename 的摘要精确匹配，避免把含姓名的文件名写进仓库或测试报告。
const uploads = resolve(process.cwd(), '.uploads');
const names = existsSync(uploads) ? readdirSync(uploads) : [];
const byHash = (hash: string) => names.find(name => createHash('sha256').update(name).digest('base64url') === hash);
const docxName = byHash('QhsjtuUKq5Usxd70mXGhkD_Sxe1_8h0t_Ilh0M4FNpA');
const zipName = byHash('jVu-tK8_2k-xwcC1L7TN9dmEU8VwviDUhJN-fO-WsAU');

function readUpload(basename: string) {
  try {
    return readFileSync(resolve(process.cwd(), '.uploads', basename));
  } catch {
    throw new Error('无法读取本地样本');
  }
}

// 断言只接收布尔值、计数和规则标识，失败时也不打印原件、诊断正文或学生对象。
async function checkSample({ parsed, result }: BatchItem) {
  if (!parsed || !result) throw new Error('本地 DOCX 解析失败');
  const { fields, diagnostics } = result;
  const id = fields.studentId?.value ?? '';
  expect(/^\d{8,16}$/.test(id)).toBe(true);
  expect(diagnostics.some(d => d.fieldKey === 'studentId' && d.code === 'FIELD_OK')).toBe(true);
  const dates = ['birthYearMonth', 'enrollmentDate'].map(key => {
    const date = parseYearMonth(fields[key]?.value ?? '', pack.dates.targetFormat);
    expect(date.ok && date.style === 'cn').toBe(true);
    return diagnostics.find(d => d.layer === 'field' && d.fieldKey === key)?.code;
  });
  expect(parsed.tables.length).toBe(1);
  const [table] = parsed.tables;
  expect(pageStatus(table)).toEqual({ label: 'A4 · 版心正常', abnormal: false });
  const codes = diagnostics.filter(d => d.severity !== 'pass').map(d => d.code);
  expect(codes.some(code => ['STUDENT_ID_INVALID', 'PAGE_NOT_A4', 'TABLE_WIDTH_OVERFLOW'].includes(code))).toBe(false);

  const creator = (await probeCoreAuthors(parsed.zip)).some(node => node.localName === 'creator');
  const wps = (await probeWpsSaveRecord(parsed.zip)).length > 0;
  const deep = await auditDocumentDeep(parsed, pack);
  expect(/\d{6,}/.test(JSON.stringify(deep))).toBe(false);
  const metadata = ['AUTHOR_METADATA_RESIDUAL'];
  if (wps) metadata.push('WPS_SAVE_RECORD_RESIDUAL');
  expect(deep.map(d => d.code).sort()).toEqual(metadata);
  expect(codes).toEqual(expect.arrayContaining(metadata));
  return { digits: id.length, size: `${table.rows.length}x${table.columnCount}`, dates, creator, wps, codes };
}

it.skipIf(!docxName)('本地单表的学号、日期、版心和隐藏属性', async () => {
  const items = await inspectBatch([{ name: 'single.docx', bytes: readUpload(docxName!) }], pack);
  expect(items.length).toBe(1);
  expect(await checkSample(items[0])).toEqual({
    digits: 12, size: '12x9', dates: ['FIELD_OK', 'FIELD_OK'], creator: true, wps: true,
    codes: expect.arrayContaining(['ROW_HEIGHT_CLIP_RISK', 'ACADEMIC_YEAR_DASH', 'ROW_CANT_SPLIT_MISSING']),
  });
});

it.skipIf(!zipName)('本地 ZIP 三份同标题申请表的批审和班委透视', async () => {
  const zip = await JSZip.loadAsync(readUpload(zipName!), {
    decodeFileName(bytes) {
      const data = Array.isArray(bytes) ? Uint8Array.from(bytes, Number) : bytes;
      try { return new TextDecoder('utf-8', { fatal: true }).decode(data); }
      catch { return new TextDecoder('gb18030').decode(data); }
    },
  });
  const files = await Promise.all(zip.file(/\.docx$/i).map(async (entry, i) => ({
    name: `sample-${i}.docx`, bytes: await entry.async('uint8array'),
  })));
  expect(files.length).toBe(3);
  const items = await inspectBatch(files, pack);
  expect(items.length).toBe(3);
  expect(await Promise.all(items.map(checkSample))).toEqual(expect.arrayContaining([
    { digits: 14, size: '9x7', dates: ['DATE_STYLE_MISMATCH', 'DATE_STYLE_MISMATCH'], creator: true, wps: true,
      codes: expect.arrayContaining(['STUDENT_ID_LENGTH_OUTLIER', 'ROW_HEIGHT_CLIP_RISK', 'LONG_TEXT_TOO_SHORT']) },
    { digits: 12, size: '9x7', dates: ['DATE_STYLE_MISMATCH', 'DATE_IRREGULAR'], creator: true, wps: true,
      codes: expect.arrayContaining(['ETHNIC_MISSING_SUFFIX', 'ROW_HEIGHT_CLIP_RISK', 'LONG_TEXT_TOO_SHORT']) },
    { digits: 12, size: '9x9', dates: ['DATE_IRREGULAR', 'DATE_IRREGULAR'], creator: false, wps: false,
      codes: expect.arrayContaining(['FONT_NOT_ALLOWED', 'LONG_TEXT_TOO_SHORT']) },
  ]));

  const { studentIds, structures } = classPerspective(items);
  expect(studentIds.map(g => [g.kind, g.majorityLength, g.majorityCount, g.sampleCount, g.students.length]))
    .toEqual([['length', 12, 2, 3, 1]]);
  expect(studentIds.map(g => g.kind)).toEqual(['length']);
  expect(structures.map(g => [g.majoritySignature, g.majorityCount, g.sampleCount]))
    .toEqual([['9x7', 2, 3]]);
  const { outliers } = structures[0];
  expect(outliers.map(g => [g.signature, g.students.length])).toEqual([['9x9', 1]]);
  const { clues } = outliers[0];
  expect(clues.length).toBe(2);
  expect(clues.some(c => /第3行.*年级.*拆格/.test(c))).toBe(true);
  expect(clues.some(c => /第5行.*学院学院.*粘连/.test(c))).toBe(true);
});
