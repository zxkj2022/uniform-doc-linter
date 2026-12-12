import JSZip from 'jszip';
import { createElement } from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import { describe, expect, it, vi } from 'vitest';
import { BatchWorkspace } from '../src/components/BatchWorkspace';
import {
  auditBatchCrossFiles,
  batchFixToZip,
  buildRejectMessage,
  extractNameFromFileName,
  type BatchItem,
} from '../src/core/batch';
import { generateDemoSample } from '../src/core/demoGenerator';
import {
  applyCellEditsLosslessDetailed,
  parseDocx,
  rebuildDocx,
  serializeDocumentXml,
  setCellText,
  verifyPackage,
} from '../src/core/docxEngine';
import { childElements, descendantElements, firstElement } from '../src/core/dom';
import {
  collectSensitiveNames,
  maskDisplayText,
  maskIdCard,
  maskName,
  maskPhone,
  maskStudentId,
  maskValidationResult,
} from '../src/core/privacyMask';
import { buildMissingReminder, buildRosterDiff, parseRosterText } from '../src/core/rosterDiff';
import { validateDocument } from '../src/core/ruleEngine';
import { scholarshipRulePack } from '../src/rules/scholarshipRulePack';
import type { CellEditPatch, Diagnostic, RulePack, ValidationResult } from '../src/types';

const workspace = vi.hoisted(() => ({ items: [] as BatchItem[], masked: true }));
vi.mock('../src/hooks/useBatch', () => ({ useBatch: () => ({ items: workspace.items, busy: false }) }));
vi.mock('../src/hooks/usePrivacyMask', () => ({
  usePrivacyMask: () => ({ masked: workspace.masked, toggle: () => undefined }),
}));
vi.mock('../src/components/Toast', () => ({ useToast: () => ({ toast: () => undefined }) }));

const STUDENT_ID = '202401010101';
const PHONE = '13905718842';
const PACK: RulePack = {
  ...scholarshipRulePack,
  fields: [
    ...scholarshipRulePack.fields.map((field) =>
      field.key === 'reason' ? { ...field, aliases: ['申请理由'] } : field,
    ),
    ...[
      ['deeds', '主要事迹'],
      ['recommendation', '推荐理由'],
      ['departmentOpinion', '院系意见'],
      ['schoolOpinion', '学校意见'],
    ].map(([key, label]) => ({ key, label, aliases: [label], required: true, kind: 'longText' as const })),
  ],
};

function toBuffer(bytes: Uint8Array): ArrayBuffer {
  return Uint8Array.from(bytes).buffer;
}

function resultSnapshot(result: ValidationResult): string {
  return JSON.stringify(result, (key, value) => (key === 'tc' ? undefined : value));
}

function freezeResult(result: ValidationResult): void {
  for (const field of Object.values(result.fields)) Object.freeze(field);
  for (const diagnostic of result.diagnostics) {
    if (diagnostic.location) Object.freeze(diagnostic.location);
    if (diagnostic.fix) Object.freeze(diagnostic.fix);
    Object.freeze(diagnostic);
  }
  Object.freeze(result.fields);
  Object.freeze(result.diagnostics);
  Object.freeze(result);
}

async function packageParts(zip: JSZip): Promise<Record<string, Uint8Array>> {
  const entries = await Promise.all(
    Object.values(zip.files)
      .filter((part) => !part.dir)
      .map(async (part) => [part.name, await part.async('uint8array')] as const),
  );
  return Object.fromEntries(entries);
}

async function makeDocument(name = '朱平', studentId = STUDENT_ID, phone = PHONE) {
  const sample = await generateDemoSample(0);
  const seed = await parseDocx(sample.bytes, sample.fileName);
  const initial = validateDocument(seed, PACK);
  const idCard = initial.fields.idCard.value;
  const reason =
    `朱平与朱  平共同完成湖岸湿地物种调查，身份证${idCard}，联系电话${PHONE}，学号${STUDENT_ID}。` +
    '团队持续记录迁徙候鸟活动路线，整理雨水花园植物样本，逐站核对水位观测资料，并将季度调查记录提交给生态保护站，开展社区生态课堂和自然教育课程。';
  const compactName = name.replace(/\s/g, '');
  const opinion = `${compactName}（${[...compactName].join('  ')}）完成独立调研，联系电话${phone}，学号${studentId}，身份证${idCard}，同意推荐。`;
  const edits: CellEditPatch[] = Object.entries({ name, studentId, phone, reason, deeds: '', ethnic: '汉' }).map(
    ([key, newValue]) => ({
      tableIndex: initial.fields[key].tableIndex,
      row: initial.fields[key].row,
      col: initial.fields[key].col,
      newValue,
      label: initial.fields[key].label,
      source: '手动补填',
    }),
  );
  const opinionCells = seed.tables[1].rows[0];
  edits.push(
    { tableIndex: 2, row: 1, col: opinionCells[0].col, newValue: '推荐理由', label: '意见标签', source: '手动补填' },
    { tableIndex: 2, row: 1, col: opinionCells[1].col, newValue: opinion, label: '推荐理由', source: '手动补填' },
  );
  const edited = await applyCellEditsLosslessDetailed(toBuffer(sample.bytes), edits);
  expect(edited.problems).toEqual([]);
  expect(edited.diffs.some((diff) => diff.field === '姓名' && diff.after === name)).toBe(true);

  const fileName = `${studentId}-${compactName}-国家奖学金申请表.docx`;
  const draft = await parseDocx(edited.buffer, fileName);
  const opinionTable = draft.tables[1].tbl;
  const opinionRow = childElements(opinionTable, 'tr')[0];
  for (const label of ['院系意见', '学校意见']) {
    const row = opinionRow.cloneNode(true) as Element;
    const cells = childElements(row, 'tc');
    setCellText(cells[0], label);
    setCellText(cells[1], `${label}：${opinion}`);
    opinionTable.appendChild(row);
  }
  const body = descendantElements(draft.document, 'body')[0];
  const paragraph = draft.paragraphNodes[0].cloneNode(true) as Element;
  descendantElements(paragraph, 't')[0].textContent = `外部段落：${opinion}`;
  body.insertBefore(paragraph, firstElement(body, 'sectPr'));
  const bytes = await rebuildDocx(draft);
  expect(await verifyPackage(bytes)).toEqual([]);

  const parsed = await parseDocx(bytes, fileName);
  const checked = validateDocument(parsed, PACK);
  const newValue = `同意推荐${[...compactName].join('  ')}，学号${studentId}，电话${phone}，身份证${idCard}。`;
  const diagnostic: Diagnostic = {
    id: 'recommendation-review',
    code: 'RECOMMENDATION_REVIEW',
    layer: 'field',
    severity: 'warning',
    title: `${compactName}的推荐理由需确认`,
    fieldKey: 'recommendation',
    coordinate: checked.fields.recommendation.coordinate,
    location: { tableIndex: 2, row: 1, col: opinionCells[1].col },
    originalValue: checked.fields.recommendation.value,
    expected: newValue,
    message: `请核对${[...compactName].join('  ')}的推荐内容：${opinion}`,
    autoFixable: true,
    fix: { type: 'cellText', fieldKey: 'recommendation', newValue },
  };
  const result: ValidationResult = {
    ...checked,
    diagnostics: [...checked.diagnostics, diagnostic],
    warningCount: checked.warningCount + 1,
    autoFixableCount: checked.autoFixableCount + 1,
  };
  const item: BatchItem = {
    id: `document-${studentId}`,
    fileName,
    bytes,
    parsed,
    result,
    error: null,
    formatIssue: null,
    fixed: null,
  };
  return { bytes, parsed, result, diagnostic, item, idCard, opinion, newValue };
}

function renderBatch(items: BatchItem[], masked = true): string {
  workspace.items = items;
  workspace.masked = masked;
  return renderToStaticMarkup(
    createElement(BatchWorkspace, {
      files: items.map((item) => ({ name: item.fileName, bytes: item.bytes })),
      pack: PACK,
      onFilesChange: () => undefined,
      onInspect: () => undefined,
      onReset: () => undefined,
    }),
  );
}

describe('展示层姓名实体与号码保护', () => {
  it('过滤占位符、表头及无效候选；同一实体去全部空白并去重', () => {
    const placeholders = ['姓名', '学生姓名', '张三', '示例', '暂无', '学号', '院系意见', '推荐理由', '学校意见'];
    const names = collectSensitiveNames(
      null, undefined, '', ' \n\t ', ...placeholders,
      '朱平', ' 朱  平 ', '朱\t\n平', '欧 阳知行', '王', '一二三四五六七', '朱平1', 'Alice',
    );
    expect(new Set(names)).toEqual(new Set(['朱平', '欧阳知行']));
    const labels = '姓名 / 学号 / 院系意见 / 推荐理由 / 学校意见；张三为示例，暂无资料。';
    expect(maskDisplayText(labels, [...names, ...placeholders])).toBe(labels);
    expect(maskDisplayText('推荐理由：朱  平；院系意见：朱\t平；学校意见：朱\n平。', names))
      .toBe('推荐理由：朱*；院系意见：朱*；学校意见：朱*。');
    expect(maskName(' \n朱\t\u3000平 ')).toBe('朱*');
  });

  it('长文本同时保护跨空格姓名、身份证、手机号与学号，保留日期金额且重复调用不变', () => {
    const names = Object.freeze(collectSensitiveNames('朱  平'));
    const value =
      `${'调研记录。'.repeat(100)}朱\u3000 \t平的身份证33010620050315004X、电话${PHONE}、学号${STUDENT_ID}；` +
      '2026.12，金额1234元，共3页。';
    const displayed = maskDisplayText(value, names);
    expect(displayed).toContain('朱*的身份证330106********004X、电话139****8842、学号2024******01');
    expect(displayed).toContain('2026.12，金额1234元，共3页。');
    expect(displayed).not.toMatch(/朱\s*平|33010620050315004X|13905718842|202401010101/);
    expect(maskDisplayText(displayed, names)).toBe(displayed);
    expect(maskDisplayText(`电话${PHONE}`)).toBe('电话139****8842');
    expect(names).toEqual(['朱平']);
    expect(value).toContain('朱\u3000 \t平');
  });
});

describe('真实 DOCX 展示脱敏与原始数据不变性', () => {
  it.each(['朱平', '朱  平'])('姓名为“%s”时所有意见及诊断脱敏，DOM、包内容和修复引用保持原样', async (name) => {
    const fixture = await makeDocument(name);
    const { result, parsed, bytes, diagnostic, idCard } = fixture;
    const beforeResult = resultSnapshot(result);
    const beforeXml = serializeDocumentXml(parsed.document);
    const beforeParts = await packageParts(parsed.zip);
    const beforeBytes = Uint8Array.from(bytes);
    freezeResult(result);
    const display = maskValidationResult(result);
    for (const key of ['recommendation', 'departmentOpinion', 'schoolOpinion', 'reason']) {
      expect(display.fields[key].value, key).toContain('朱*');
      expect(display.fields[key].value, key).not.toMatch(/朱\s*平/);
      expect(display.fields[key].value, key).not.toContain(idCard);
      expect(display.fields[key].value, key).not.toContain(PHONE);
      expect(display.fields[key].value, key).not.toContain(STUDENT_ID);
    }
    expect(display.fields.name.value).toBe('朱*');
    expect(display.fields.idCard.value).toBe(maskIdCard(idCard));
    expect(display.fields.phone.value).toBe(maskPhone(PHONE));
    expect(display.fields.studentId.value).toBe(maskStudentId(STUDENT_ID));
    expect(display.fileName).toBe('2024******01-朱*-国家奖学金申请表.docx');
    expect(display.suggestedFileName).toContain('朱*');
    expect(display.suggestedFileName).not.toContain(STUDENT_ID);
    const outside = parsed.paragraphs.find((value) => value.startsWith('外部段落：'))!;
    expect(outside).toContain('朱平');
    const displayedOutside = maskDisplayText(outside, collectSensitiveNames(result.fields.name.value));
    expect(displayedOutside).toContain('朱*');
    expect(displayedOutside).not.toMatch(/朱\s*平/);
    expect(displayedOutside).not.toContain(idCard);
    expect(displayedOutside).not.toContain(PHONE);
    expect(displayedOutside).not.toContain(STUDENT_ID);

    const displayedDiagnostic = display.diagnostics.find((entry) => entry.id === diagnostic.id)!;
    for (const value of [displayedDiagnostic.title, displayedDiagnostic.message, displayedDiagnostic.originalValue, displayedDiagnostic.expected]) {
      expect(value).toContain('朱*');
      expect(value).not.toMatch(/朱\s*平/);
      expect(value).not.toContain(idCard);
      expect(value).not.toContain(PHONE);
      expect(value).not.toContain(STUDENT_ID);
    }
    expect(displayedDiagnostic.fix).toBe(diagnostic.fix);
    expect(displayedDiagnostic.location).toBe(diagnostic.location);
    if (displayedDiagnostic.fix?.type !== 'cellText') throw new Error('缺少真实推荐理由写回补丁');
    expect(displayedDiagnostic.fix.newValue).toBe(fixture.newValue);
    const displayedNewValue = maskDisplayText(displayedDiagnostic.fix.newValue, ['朱平']);
    expect(displayedNewValue).toContain('朱*');
    expect(displayedNewValue).not.toMatch(/朱\s*平/);
    expect(displayedNewValue).not.toContain(PHONE);
    expect(displayedNewValue).not.toContain(STUDENT_ID);
    expect(displayedNewValue).not.toContain(idCard);
    display.diagnostics.forEach((entry, index) => expect(entry.fix).toBe(result.diagnostics[index].fix));
    expect(display.score).toBe(result.score);
    expect(display.passed).toBe(result.passed);
    expect(display.errorCount).toBe(result.errorCount);
    expect(display.autoFixableCount).toBe(result.autoFixableCount);
    expect(resultSnapshot(result)).toBe(beforeResult);
    expect(serializeDocumentXml(parsed.document)).toBe(beforeXml);
    expect(await packageParts(parsed.zip)).toEqual(beforeParts);
    expect(bytes).toEqual(beforeBytes);
    expect(result.fields.name.value).toBe(name);
    expect(result.fields.recommendation.value).toBe(fixture.opinion);

    const rebuilt = await rebuildDocx(parsed);
    expect(await verifyPackage(rebuilt)).toEqual([]);
    const reopened = await parseDocx(rebuilt, result.fileName);
    const roundTrip = validateDocument(reopened, PACK);
    expect(roundTrip.fields.name.value).toBe(name);
    expect(roundTrip.fields.phone.value).toBe(PHONE);
    expect(roundTrip.fields.studentId.value).toBe(STUDENT_ID);
    expect(roundTrip.fields.idCard.value).toBe(idCard);
    expect(roundTrip.fields.recommendation.value).toBe(fixture.opinion);
    expect(reopened.paragraphs).toContain(outside);
    expect(serializeDocumentXml(reopened.document)).not.toContain('朱*');
    const afterParts = await packageParts(reopened.zip);
    for (const [path, part] of Object.entries(beforeParts)) {
      if (path !== 'word/document.xml') expect(afterParts[path], path).toEqual(part);
    }
  });

  it('表头和占位姓名不扩散打码；其他文件或花名册的有效姓名可作为实体补充', async () => {
    const { result } = await makeDocument();
    for (const name of ['姓名', '张三', '示例', '暂无']) {
      const recommendation = '姓名栏暂无资料，张三为示例。朱  平需补充院系意见和学校意见。';
      const placeholderResult = {
        ...result,
        fileName: '待提交.docx',
        fields: {
          ...result.fields,
          name: { ...result.fields.name, value: name },
          recommendation: { ...result.fields.recommendation, value: recommendation },
        },
      };
      expect(maskValidationResult(placeholderResult).fields.recommendation.value).toBe(recommendation);
      const display = maskValidationResult(placeholderResult, collectSensitiveNames('朱平', name));
      expect(display.fields.name.value).toBe(name);
      expect(display.fields.recommendation.value)
        .toBe('姓名栏暂无资料，张三为示例。朱*需补充院系意见和学校意见。');
      expect(placeholderResult.fields.recommendation.value).toBe(recommendation);
    }
  });

  it('展示后批量修复 ZIP 仍写回真实姓名、号码和原始补丁，其他部件逐字节不变', async () => {
    const { item, result, parsed, idCard, newValue } = await makeDocument('朱  平');
    const beforeParts = await packageParts(parsed.zip);
    const snapshot = resultSnapshot(result);
    freezeResult(result);
    const displayed = maskValidationResult(result, ['朱平']);
    expect(displayed.fields.recommendation.value).toContain('朱*');
    const exported = await batchFixToZip([item]);
    expect(exported.skipped).toEqual([]);
    expect(exported.fixedItems).toHaveLength(1);
    const archive = await JSZip.loadAsync(exported.zipBytes);
    const documents = Object.values(archive.files).filter((part) => !part.dir);
    expect(documents).toHaveLength(1);
    expect(documents[0].name).toBe(item.fileName);
    expect(documents[0].name).not.toContain('*');
    const exportedBytes = await documents[0].async('uint8array');
    expect(await verifyPackage(exportedBytes)).toEqual([]);
    const reopened = await parseDocx(exportedBytes, documents[0].name);
    const checked = validateDocument(reopened, PACK);
    expect(checked.fields.name.value).toBe('朱  平');
    expect(checked.fields.phone.value).toBe(PHONE);
    expect(checked.fields.studentId.value).toBe(STUDENT_ID);
    expect(checked.fields.idCard.value).toBe(idCard);
    expect(checked.fields.ethnic.value).toBe('汉族');
    expect(checked.fields.recommendation.value).toBe(newValue);
    expect(checked.fields.departmentOpinion.value).toContain('朱平（朱  平）');
    expect(checked.fields.schoolOpinion.value).toContain('朱平（朱  平）');
    expect(reopened.paragraphs.some((value) => value.startsWith('外部段落：朱平（朱  平）'))).toBe(true);
    const xml = await reopened.zip.file('word/document.xml')!.async('string');
    expect(xml).toContain('朱  平');
    expect(xml).toContain(PHONE);
    expect(xml).toContain(STUDENT_ID);
    expect(xml).toContain(idCard);
    expect(xml).not.toContain('朱*');
    expect(xml).not.toContain(maskPhone(PHONE));
    const afterParts = await packageParts(reopened.zip);
    for (const [path, part] of Object.entries(beforeParts)) {
      if (path !== 'word/document.xml') expect(afterParts[path], path).toEqual(part);
    }
    expect(resultSnapshot(result)).toBe(snapshot);
    expect(result.fields.recommendation.value).not.toBe(newValue);
  });
});

describe('班委批审按真实数据分析，仅在展示入口脱敏', () => {
  it('同姓同学打码后相同仍保留真实撞号和雷同结论，学号打码碰撞不产生假预警', async () => {
    const a = await makeDocument('朱平', '202411111101');
    const b = await makeDocument('朱明', '202422222201');
    const c = await makeDocument('陈安', '202433333301', '13900118842');
    const items = [a.item, b.item, c.item];
    const audit = auditBatchCrossFiles(items);
    expect(audit.collisions.filter((group) => group.kind === 'phone')).toHaveLength(1);
    expect(audit.collisions.find((group) => group.kind === 'phone')!.members).toHaveLength(2);
    expect(audit.collisions.some((group) => group.kind === 'studentId')).toBe(false);
    expect(audit.plagiarism).toHaveLength(3);
    const snapshots = items.map((item) => resultSnapshot(item.result!));
    const maskedHtml = renderBatch(items);
    expect(maskedHtml).toContain('撞号预警 · 手机号');
    expect(maskedHtml).not.toContain('撞号预警 · 学号');
    expect(maskedHtml.match(/雷同预警 · 去噪后相似度/g)).toHaveLength(3);
    expect(maskedHtml).toContain('重合片段：朱*与朱*');
    expect(maskedHtml).toContain('2024******01-朱*-国家奖学金申请表.docx');
    expect(maskedHtml).not.toMatch(/朱平|朱明|陈安|13905718842|13900118842|202411111101|202422222201|202433333301/);
    const plainHtml = renderBatch(items, false);
    expect(plainHtml).toContain(a.item.fileName);
    expect(plainHtml).toContain(PHONE);
    expect(plainHtml.match(/雷同预警 · 去噪后相似度/g)).toHaveLength(3);
    expect(auditBatchCrossFiles(items)).toEqual(audit);
    expect(items.map((item) => resultSnapshot(item.result!))).toEqual(snapshots);
  });

  it('全批及花名册实体保护错误、退回和催交文案，原名单匹配、复制数据不变', async () => {
    const { item, result } = await makeDocument();
    const failed: BatchItem = {
      ...item,
      id: 'failed-file',
      fileName: '202422222201-陈安-附件.docx',
      parsed: null,
      result: null,
      error: `朱  平与陈安的附件无法打开，电话${PHONE}，学号${STUDENT_ID}`,
    };
    const roster = parseRosterText(`学号 姓名\n${STUDENT_ID} 朱平\n202499999901 朱明\n202488888801 苏念安`);
    const names = collectSensitiveNames(
      ...[item, failed].flatMap((entry) => [entry.result?.fields.name?.value, extractNameFromFileName(entry.fileName)]),
      ...roster.map((entry) => entry.name),
    );
    const diff = buildRosterDiff([item], roster);
    expect(diff.missing.map((entry) => entry.name)).toEqual(['朱明', '苏念安']);
    expect(diff.submittedNeedsFix).toHaveLength(1);
    expect(diff.duplicates).toEqual([]);
    const before = JSON.stringify(diff);
    const rawReject = buildRejectMessage([item], auditBatchCrossFiles([item]));
    const rawReminder = buildMissingReminder(diff.missing, { formName: PACK.fileName.defaultFormName });
    expect(rawReject).toContain('@朱平');
    expect(rawReminder).toContain('@朱明 @苏念安');
    expect(maskDisplayText(rawReject, names)).toContain('@朱*');
    expect(maskDisplayText(rawReminder, names)).toContain('@朱* @苏*安');
    expect(rawReminder).toContain('@朱明 @苏念安');
    expect(JSON.stringify(diff)).toBe(before);
    expect(buildRosterDiff([item], roster)).toEqual(diff);
    const html = renderBatch([item, failed]);
    expect(html).toContain('朱*与陈*的附件无法打开，电话139****8842，学号2024******01');
    expect(html).toContain('2024******01-陈*-附件.docx');
    expect(html).not.toMatch(/朱\s*平|陈安|13905718842|202401010101|202422222201/);
    expect(failed.error).toContain('朱  平与陈安');
    expect(result.fields.name.value).toBe('朱平');
    expect(result.fields.phone.value).toBe(PHONE);
  });
});
