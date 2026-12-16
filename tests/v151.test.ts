/**
 * v1.5.1 全量硬核升级单元测试.
 *
 * 覆盖：三轨勾选框解析与无损写回、动态页面几何与 tcMar / 横向页宽行高估算、
 * 证件照 5:7 嵌表（verifyPackage / 占位清理 / 安全 EMU 边界）、净表黑科技
 * （文末空行压缩 / 接受修订 / 剥离批注 / 清理红字）、表外抬头与内联键值、
 * 嵌套表、简历断档与预算加总一键修正、9 套预设与 9 份空表、盲审泄露检出与
 * 一键全文档脱敏、跨文件撞号与 3-gram 雷同、撤销重做栈与本地暂存。
 */
import { describe, expect, it } from 'vitest';
import {
  applyCellEditsLosslessDetailed,
  applyDocxOperations,
  cellMarginsOf,
  cellNetBoxTwips,
  collectCheckboxItems,
  findDetailTables,
  parseDocx,
  probeRedTemplateHints,
  probeRevisions,
  probeTrailingEmptyParagraphs,
  readPageGeometry,
  scanBlindLeaks,
  scanCellCheckboxes,
  scanOuterHeaderSlots,
  verifyPackage,
} from '../src/core/docxEngine';
import { generateAllV151DemoSamples, generateV151DemoSample } from '../src/core/demoGenerator';
import { computePhotoEmu, embedPhotoLossless, MAX_PHOTO_EMU } from '../src/core/photoEmbedder';
import { auditDocumentDeep, parseRulePack, validateDocument } from '../src/core/ruleEngine';
import { inspectBytesDeep } from '../src/core/pipeline';
import { auditCrossFiles, jaccardSimilarity } from '../src/core/crossFileAudit';
import { DocumentHistory } from '../src/core/history';
import { createMemoryDraftStore, setDraftStoreForTesting } from '../src/core/draftStorage';
import { auditBatchCrossFiles } from '../src/core/batch';
import { HUMANIZED_CODES, humanizeDiagnostic } from '../src/core/humanize';
import type { Diagnostic } from '../src/types';
import { descendantElements } from '../src/core/dom';
import { generateAllBlankTemplates } from '../src/core/templateGenerator';
import { SCENARIO_GUIDES } from '../src/data/scenarioGuides';
import { SCENARIO_PRESETS, getPresetById } from '../src/rules/presets';

const MERIT = getPresetById('cn-uni-merit-v1')!.pack;
const BLIND = getPresetById('cn-uni-blind-review-v1')!.pack;
const THESIS = getPresetById('cn-uni-thesis-v1')!.pack;
const ACADEMIC = getPresetById('cn-uni-academic-v1')!.pack;
const INTERNSHIP = getPresetById('cn-uni-internship-v1')!.pack;
const GRADUATE = getPresetById('cn-uni-graduate-v1')!.pack;

function toBuffer(bytes: Uint8Array): ArrayBuffer {
  const copy = new Uint8Array(bytes.byteLength);
  copy.set(bytes);
  return copy.buffer;
}

/** 一张合法的 1×1 PNG，嵌表只关心字节与 EMU 尺寸。 */
const TINY_PNG = new Uint8Array([
  0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0x00, 0x00, 0x00, 0x0d, 0x49, 0x48, 0x44, 0x52,
  0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x01, 0x08, 0x06, 0x00, 0x00, 0x00, 0x1f, 0x15, 0xc4,
  0x89, 0x00, 0x00, 0x00, 0x0a, 0x49, 0x44, 0x41, 0x54, 0x78, 0x9c, 0x63, 0x00, 0x01, 0x00, 0x00,
  0x05, 0x00, 0x01, 0x0d, 0x0a, 0x2d, 0xb4, 0x00, 0x00, 0x00, 0x00, 0x49, 0x45, 0x4e, 0x44, 0xae,
  0x42, 0x60, 0x82,
]);

describe('v1.5.1 · 三轨勾选框', () => {
  it('Wingdings 2 符号勾选框被识别为可读 □ / ☑，并保留写回锚点', async () => {
    const sample = await generateV151DemoSample(0);
    const parsed = await parseDocx(sample.bytes, sample.fileName);
    const items = collectCheckboxItems(parsed);

    const symItems = items.filter((item) => item.track === 'sym');
    expect(symItems.length).toBeGreaterThanOrEqual(2);
    expect(symItems.every((item) => item.font.toLowerCase() === 'wingdings 2')).toBe(true);
    expect(symItems.every((item) => item.glyph === '□' && !item.checked)).toBe(true);
    expect(symItems.map((item) => item.label)).toEqual(['博士', '硕士']);
    expect(symItems[0].node).toBeTruthy();
  });

  it('符号勾选框定点无损写回：只翻第 index 个 <w:sym>，字体与排版不变', async () => {
    const sample = await generateV151DemoSample(0);
    const parsed = await parseDocx(sample.bytes, sample.fileName);
    const cell = scanCellCheckboxes(parsed.tables[0].rows[3][1].tc);
    const target = cell[0];
    expect(target.track).toBe('sym');

    const outcome = await applyCellEditsLosslessDetailed(toBuffer(sample.bytes), [
      {
        tableIndex: 1,
        row: 4,
        col: 2,
        newValue: '',
        label: '申请类型',
        source: '勾选点选',
        checkbox: { index: 0, checked: true },
      },
    ]);

    expect(outcome.diffs).toHaveLength(1);
    expect(outcome.diffs[0].after).toContain('☑');
    expect(await verifyPackage(outcome.buffer)).toEqual([]);

    const reparsed = await parseDocx(outcome.buffer, sample.fileName);
    const items = scanCellCheckboxes(reparsed.tables[0].rows[3][1].tc);
    expect(items[0].checked).toBe(true);
    expect(items[0].char).toBe('0052');
    expect(items[0].font.toLowerCase()).toBe('wingdings 2');
    // 第二个框保持未选，标签文字原样保留。
    expect(items[1].checked).toBe(false);
    expect(items[1].char).toBe('00A3');
    expect(items[1].label).toBe('硕士');
  });

  it('Unicode 轨与符号轨混排时按文档顺序编号', async () => {
    const sample = await generateV151DemoSample(0);
    const parsed = await parseDocx(sample.bytes, sample.fileName);
    const items = collectCheckboxItems(parsed);
    const indexes = items.map((item) => item.index);
    expect(indexes).toEqual([...indexes].sort((a, b) => a - b));
  });
});

describe('v1.5.1 · 动态页面几何与行高估算', () => {
  it('默认 A4 纵向页面的可用宽度按 sectPr 计算', async () => {
    const sample = await generateV151DemoSample(0);
    const parsed = await parseDocx(sample.bytes, sample.fileName);
    const page = readPageGeometry(parsed.document);
    expect(page.orientation).toBe('portrait');
    expect(page.widthTwips).toBe(11906);
    expect(page.usableWidthTwips).toBe(11906 - 1440 - 1440);
  });

  it('单元格边距按 tcMar → tblCellMar → 默认 108 的继承顺序读取', async () => {
    const sample = await generateV151DemoSample(0);
    const parsed = await parseDocx(sample.bytes, sample.fileName);
    const table = parsed.tables[0];
    const margins = cellMarginsOf(table.rows[0][0].tc, table.tbl);
    // 样表在 tblPr/tblCellMar 里声明了左右 60。
    expect(margins.left).toBe(60);
    expect(margins.right).toBe(60);
  });

  it('纵向多行表与横向页不产生误报：样表没有任何 exact 行高风险', async () => {
    const sample = await generateV151DemoSample(0);
    const result = validateDocument(await parseDocx(sample.bytes, sample.fileName), MERIT);
    expect(result.diagnostics.some((d) => d.code === 'ROW_HEIGHT_CLIP_RISK')).toBe(false);
  });
});

describe('v1.5.1 · 证件照 5:7 无损嵌表', () => {
  it('EMU 尺寸等比锁死 5:7 并不超过安全上限', () => {
    const wide = computePhotoEmu({ widthTwips: 5000, heightTwips: null, margins: { left: 0, right: 0, top: 0, bottom: 0 } });
    expect(wide.cx).toBeLessThanOrEqual(MAX_PHOTO_EMU.cx);
    expect(wide.cy).toBeLessThanOrEqual(MAX_PHOTO_EMU.cy);
    expect(Math.abs(wide.cx / wide.cy - 5 / 7)).toBeLessThan(0.02);

    const capped = computePhotoEmu({ widthTwips: 100000, heightTwips: null, margins: { left: 0, right: 0, top: 0, bottom: 0 } });
    expect(capped.cx).toBe(MAX_PHOTO_EMU.cx);
    expect(capped.cy).toBe(MAX_PHOTO_EMU.cy);

    const narrow = computePhotoEmu({ widthTwips: 300, heightTwips: 400, margins: { left: 0, right: 0, top: 0, bottom: 0 } });
    expect(narrow.cx).toBeLessThanOrEqual(300 * 635);
  });

  it('贴入后包结构校验通过、占位文字被清空、关系与媒体部件齐备', async () => {
    const sample = await generateV151DemoSample(0);
    const parsed = await parseDocx(sample.bytes, sample.fileName);
    const table = parsed.tables[0];
    const outcome = await embedPhotoLossless(toBuffer(sample.bytes), {
      tableIndex: table.index,
      row: 1,
      col: 1,
      png: TINY_PNG,
      pixelWidth: 295,
      pixelHeight: 413,
    });

    expect(await verifyPackage(outcome.buffer)).toEqual([]);
    expect(outcome.mediaPart).toMatch(/^word\/media\/uniform_photo_\d+\.png$/);
    expect(outcome.relationshipId).toMatch(/^rId\d+$/);
    expect(outcome.applied.length).toBeGreaterThan(0);

    const reparsed = await parseDocx(outcome.buffer, sample.fileName);
    expect(reparsed.relationships[outcome.relationshipId]).toBe(outcome.mediaPart);
    expect(reparsed.zip.file(outcome.mediaPart)).toBeTruthy();
  });

  it('照片格净尺寸可被读取，供防撑爆计算使用', async () => {
    const sample = await generateV151DemoSample(0);
    const parsed = await parseDocx(sample.bytes, sample.fileName);
    const box = cellNetBoxTwips(parsed, 1, 1, 1);
    expect(box).not.toBeNull();
    expect(box!.widthTwips).toBeGreaterThan(0);
  });
});

describe('v1.5.1 · 净表黑科技', () => {
  it('文末隐藏空行被检出，一键压缩后只保留一个压扁到 1pt 的段落', async () => {
    const sample = await generateV151DemoSample(0);
    const parsed = await parseDocx(sample.bytes, sample.fileName);
    const body = parsed.document.documentElement.getElementsByTagName('w:body')[0] as unknown as Element;
    const before = probeTrailingEmptyParagraphs(body);
    expect(before.paragraphs.length).toBeGreaterThanOrEqual(2);
    expect(before.pageBreaks).toBeGreaterThanOrEqual(1);

    const outcome = await applyDocxOperations(toBuffer(sample.bytes), [
      { kind: 'compressTrailingEmptyParagraphs' },
    ]);
    expect(outcome.applied).toHaveLength(1);
    expect(await verifyPackage(outcome.buffer)).toEqual([]);

    const reparsed = await parseDocx(outcome.buffer, sample.fileName);
    const nextBody = reparsed.document.documentElement.getElementsByTagName('w:body')[0] as unknown as Element;
    const after = probeTrailingEmptyParagraphs(nextBody);
    expect(after.paragraphs).toHaveLength(1);
    expect(after.pageBreaks).toBe(0);
    const spacing = descendantElements(after.paragraphs[0], 'spacing')[0];
    expect(spacing.getAttribute('w:line')).toBe('20');
    expect(spacing.getAttribute('w:lineRule')).toBe('exact');
    expect(spacing.getAttribute('w:before')).toBe('0');
    expect(spacing.getAttribute('w:after')).toBe('0');
    const sz = descendantElements(after.paragraphs[0], 'sz')[0];
    expect(sz.getAttribute('w:val')).toBe('2');
  });

  it('未接受修订被检出，一键接受后 <w:ins> 保留内容、<w:del> 彻底消失', async () => {
    const sample = await generateV151DemoSample(0);
    const parsed = await parseDocx(sample.bytes, sample.fileName);
    const body = parsed.document.documentElement.getElementsByTagName('w:body')[0] as unknown as Element;
    const before = probeRevisions(body);
    expect(before.insertions).toBeGreaterThan(0);
    expect(before.deletions).toBeGreaterThan(0);

    const outcome = await applyDocxOperations(toBuffer(sample.bytes), [{ kind: 'acceptRevisions' }]);
    const reparsed = await parseDocx(outcome.buffer, sample.fileName);
    const nextBody = reparsed.document.documentElement.getElementsByTagName('w:body')[0] as unknown as Element;
    const after = probeRevisions(nextBody);
    expect(after.insertions).toBe(0);
    expect(after.deletions).toBe(0);
    expect(reparsed.paragraphs.join('\n')).toContain('以上情况属实');
    expect(reparsed.paragraphs.join('\n')).not.toContain('旧的承诺内容');
  });

  it('残留批注被彻底剥离：正文引用、comments.xml、关系项与 Content_Type 全部清零', async () => {
    const sample = await generateV151DemoSample(0);
    const parsed = await parseDocx(sample.bytes, sample.fileName);
    expect(parsed.zip.file('word/comments.xml')).toBeTruthy();

    const outcome = await applyDocxOperations(toBuffer(sample.bytes), [{ kind: 'stripComments' }]);
    expect(await verifyPackage(outcome.buffer)).toEqual([]);

    const reparsed = await parseDocx(outcome.buffer, sample.fileName);
    expect(reparsed.zip.file('word/comments.xml')).toBeNull();
    const xml = await reparsed.zip.file('word/document.xml')!.async('string');
    expect(xml).not.toContain('commentReference');
    expect(xml).not.toContain('commentRangeStart');
    const rels = await reparsed.zip.file('word/_rels/document.xml.rels')!.async('string');
    expect(rels).not.toContain('comments');
    const types = await reparsed.zip.file('[Content_Types].xml')!.async('string');
    expect(types).not.toContain('/word/comments.xml');
  });

  it('模板红字填表说明被检出并可一键无损清理', async () => {
    const sample = await generateV151DemoSample(0);
    const parsed = await parseDocx(sample.bytes, sample.fileName);
    const body = parsed.document.documentElement.getElementsByTagName('w:body')[0] as unknown as Element;
    expect(probeRedTemplateHints(body).length).toBeGreaterThan(0);

    const outcome = await applyDocxOperations(toBuffer(sample.bytes), [
      { kind: 'clearRedTemplateHints' },
    ]);
    const reparsed = await parseDocx(outcome.buffer, sample.fileName);
    const nextBody = reparsed.document.documentElement.getElementsByTagName('w:body')[0] as unknown as Element;
    expect(probeRedTemplateHints(nextBody)).toHaveLength(0);
    expect(reparsed.paragraphs.join('\n')).not.toContain('填表说明');
  });
});

describe('v1.5.1 · 复杂结构与明细子表', () => {
  it('表外抬头段落与内联冒号键值被识别', async () => {
    const sample = await generateV151DemoSample(0);
    const parsed = await parseDocx(sample.bytes, sample.fileName);
    const slots = scanOuterHeaderSlots(parsed);
    expect(slots.length).toBeGreaterThan(0);
    expect(slots.some((slot) => slot.kind === 'paragraph')).toBe(true);
  });

  it('简历断档、半截记录与预算加总不符被检出，合计可一键无损修正', async () => {
    const sample = await generateV151DemoSample(0);
    const parsed = await parseDocx(sample.bytes, sample.fileName);
    const details = findDetailTables(parsed);
    expect(details.some((detail) => detail.kind === 'resume')).toBe(true);
    expect(details.some((detail) => detail.kind === 'budget')).toBe(true);

    const result = validateDocument(parsed, MERIT);
    const codes = result.diagnostics.map((d) => d.code);
    expect(codes).toContain('TIMELINE_GAP_WARNING');
    expect(codes).toContain('SUBTABLE_ROW_INCOMPLETE');

    const budget = result.diagnostics.find((d) => d.code === 'BUDGET_SUM_MISMATCH');
    if (!budget || budget.fix?.type !== 'cellTextAt') throw new Error('缺少经费合计诊断');
    expect(budget.expected).toBe('3300');

    const fix = budget.fix;
    const outcome = await applyCellEditsLosslessDetailed(toBuffer(sample.bytes), [
      {
        tableIndex: fix.tableIndex,
        row: fix.row,
        col: fix.col,
        newValue: fix.newValue,
        label: '经费合计',
        source: '自动修复',
      },
    ]);
    expect(outcome.diffs).toHaveLength(1);
    const reparsed = await parseDocx(outcome.buffer, sample.fileName);
    const next = validateDocument(reparsed, MERIT);
    expect(next.diagnostics.some((d) => d.code === 'BUDGET_SUM_MISMATCH')).toBe(false);
  });
});

describe('v1.5.1 · 9 套预设与 9 份标准空表', () => {
  it('9 套预设全部通过 validateRulePack', () => {
    expect(SCENARIO_PRESETS).toHaveLength(9);
    for (const preset of SCENARIO_PRESETS) {
      const roundTrip = parseRulePack(JSON.stringify(preset.pack));
      expect(roundTrip.id).toBe(preset.id);
      expect(roundTrip.fields.length).toBe(preset.pack.fields.length);
    }
  });

  it('9 份空表逐份过 verifyPackage 且被对应预设识别', async () => {
    const templates = await generateAllBlankTemplates();
    expect(templates).toHaveLength(9);
    for (const template of templates) {
      expect(await verifyPackage(template.bytes)).toEqual([]);
      const preset = getPresetById(template.meta.presetId)!;
      const parsed = await parseDocx(template.bytes, template.fileName);
      const result = validateDocument(parsed, preset.pack);
      expect(result.diagnostics.some((d) => d.code === 'FIELD_NOT_FOUND')).toBe(false);
    }
  });

  it('论文 / 盲审 / 教务三套新预设开启对应深度校验', () => {
    expect(THESIS.features?.thesis).toBe(true);
    expect(BLIND.features?.blindReview).toBe(true);
    expect(ACADEMIC.features?.academic).toBe(true);
    expect(INTERNSHIP.features?.internshipRange).toBe(true);
    expect(GRADUATE.features?.graduateDeep).toBe(true);
  });

  it('9 大场景避坑图鉴齐全', () => {
    expect(SCENARIO_GUIDES).toHaveLength(9);
    for (const guide of SCENARIO_GUIDES) {
      expect(guide.pitfalls).toHaveLength(5);
      expect(guide.skeletons.length).toBeGreaterThanOrEqual(2);
    }
  });

  it('本轮新增错误码全部有人话映射', () => {
    const required = [
      'TRAILING_EMPTY_PARAGRAPHS',
      'TRACK_CHANGES_UNACCEPTED',
      'COMMENTS_RESIDUAL',
      'RED_TEMPLATE_HINT_RESIDUAL',
      'OUTER_HEADER_UNFILLED',
      'SUBTABLE_ROW_INCOMPLETE',
      'TIMELINE_GAP_WARNING',
      'BUDGET_SUM_MISMATCH',
      'BLIND_REVIEW_LEAK',
      'APPROVAL_SECTION_MISFILLED',
      'THESIS_TITLE_MISMATCH',
      'THESIS_DATE_ORDER',
      'INTERNSHIP_RANGE_INVALID',
      'INTERNSHIP_TOO_SHORT',
      'HOMETOWN_PRECISION',
      'STUDY_SPAN_MISMATCH',
      'PARTY_JOIN_DATE_MISSING',
      'CROSS_FILE_ID_COLLISION',
      'TEXT_PLAGIARISM_RISK',
    ];
    for (const code of required) expect(HUMANIZED_CODES).toContain(code);
  });
});

describe('v1.5.1 · 盲审脱敏闭环', () => {
  it('正文 / 页眉 / core.xml 的泄露点全部检出', async () => {
    const sample = await generateV151DemoSample(1);
    const leaks = await scanBlindLeaks(sample.bytes, ['林清扬', '2024010101', '王思远']);
    const wheres = new Set(leaks.map((leak) => leak.where));
    expect(wheres.has('body')).toBe(true);
    expect(wheres.has('header')).toBe(true);
    expect(wheres.has('core')).toBe(true);
  });

  it('一键脱敏后正文 / 页眉 / 元数据全部清零，且过 verifyPackage', async () => {
    const sample = await generateV151DemoSample(1);
    const terms = ['林清扬', '2024010101', '王思远'];

    const outcome = await applyDocxOperations(toBuffer(sample.bytes), [
      { kind: 'blindDesensitize', terms },
    ]);
    expect(outcome.applied).toHaveLength(1);
    expect(await verifyPackage(outcome.buffer)).toEqual([]);

    const remaining = await scanBlindLeaks(outcome.buffer, terms);
    expect(remaining).toHaveLength(0);

    const parsed = await parseDocx(outcome.buffer, sample.fileName);
    const core = await parsed.zip.file('docProps/core.xml')!.async('string');
    expect(core).not.toContain('林清扬');
    expect(core).not.toContain('王思远');
  });

  it('盲审预设的深度审计会报出泄露诊断', async () => {
    const sample = await generateV151DemoSample(1);
    const parsed = await parseDocx(sample.bytes, sample.fileName);
    const extra = await auditDocumentDeep(parsed, BLIND, { blindTerms: ['林清扬'] });
    expect(extra.some((d) => d.code === 'BLIND_REVIEW_LEAK')).toBe(true);
  });

  it('非盲审预设不会触发盲审泄露诊断', async () => {
    const sample = await generateV151DemoSample(1);
    const inspection = await inspectBytesDeep(sample.bytes, sample.fileName, MERIT, {
      blindTerms: ['林清扬'],
    });
    expect(inspection.result.diagnostics.some((d) => d.code === 'BLIND_REVIEW_LEAK')).toBe(false);
  });
});

describe('v1.5.1 · 跨文件撞号与 3-gram 雷同', () => {
  it('不同姓名出现相同手机号被判撞号，同一人重复提交不算', () => {
    const result = auditCrossFiles([
      {
        id: 'a',
        fileName: 'a.docx',
        name: '唐予安',
        idCard: '',
        phone: '13905718842',
        studentId: '2024010111',
        reasonText: '',
      },
      {
        id: 'b',
        fileName: 'b.docx',
        name: '苏砚白',
        idCard: '',
        phone: '13905718842',
        studentId: '2024010112',
        reasonText: '',
      },
      {
        id: 'c',
        fileName: 'c.docx',
        name: '唐予安',
        idCard: '',
        phone: '13905718842',
        studentId: '2024010111',
        reasonText: '',
      },
    ]);
    expect(result.collisions).toHaveLength(1);
    expect(result.collisions[0].kind).toBe('phone');
    expect(result.collisions[0].members.map((m) => m.id).sort()).toEqual(['a', 'b', 'c']);
  });

  it('3-gram Jaccard 对高度雷同的长文本给出 ≥ 70% 预警', () => {
    const base =
      '本人自入学以来始终把专业学习放在首位，连续两学年学业成绩排名专业前 5%，先后通过大学英语六级与全国计算机等级考试三级，并在《管理科学学报》本科生专栏发表论文一篇。';
    const same =
      '本人自入学以来始终把专业学习放在首位，连续两学年学业成绩排名专业前 5%，先后通过大学英语六级与全国计算机等级考试三级，并在《管理科学学报》本科生专栏发表论文一篇，附成绩单。';
    expect(jaccardSimilarity(base, same)).toBeGreaterThanOrEqual(0.7);

    const different =
      '在校期间积极参加志愿服务，累计服务时长 120 小时，协助社区完成老年人智能手机培训三期。';
    expect(jaccardSimilarity(base, different)).toBeLessThan(0.2);

    const result = auditCrossFiles([
      { id: 'a', fileName: 'a.docx', name: '甲', idCard: '', phone: '', studentId: '', reasonText: base },
      { id: 'b', fileName: 'b.docx', name: '乙', idCard: '', phone: '', studentId: '', reasonText: same },
    ]);
    expect(result.plagiarism).toHaveLength(1);
    expect(result.plagiarism[0].similarity).toBeGreaterThanOrEqual(0.7);
    expect(result.plagiarism[0].matchedSnippet.length).toBeGreaterThan(0);
  });

  it('批审演示数据可触发撞号与雷同风控', async () => {
    const samples = await generateAllV151DemoSamples();
    expect(samples).toHaveLength(2);
    const { generateV151CrossFileDemoFiles } = await import('../src/core/demoGenerator');
    const files = await generateV151CrossFileDemoFiles();
    const items = await Promise.all(
      files.map(async (file, index) => {
        const inspection = await inspectBytesDeep(file.bytes, file.name, MERIT);
        return {
          id: `f${index}`,
          fileName: file.name,
          bytes: file.bytes,
          result: inspection.result,
          issue: null,
          pdf: null,
          summary: '',
        };
      }),
    );
    const audit = auditBatchCrossFiles(items as never);
    expect(audit.collisions.length).toBeGreaterThan(0);
    expect(audit.plagiarism.length).toBeGreaterThan(0);
  });
});

describe('v1.5.1 · 撤销重做栈与本地暂存', () => {
  it('历史栈上限 20 步，撤销与重做互相抵消', () => {
    const history = new DocumentHistory();
    expect(history.canUndo).toBe(false);

    for (let i = 0; i < 25; i += 1) {
      history.record({ fileName: `f${i}.docx`, bytes: new Uint8Array([i]) });
    }
    expect(history.undoDepth).toBe(20);

    const current = { fileName: 'current.docx', bytes: new Uint8Array([99]) };
    const previous = history.undo(current);
    expect(previous?.fileName).toBe('f24.docx');
    expect(history.canRedo).toBe(true);

    const next = history.redo(previous!);
    expect(next?.fileName).toBe('current.docx');
    expect(history.canRedo).toBe(false);
  });

  it('任何新操作都会清空重做栈', () => {
    const history = new DocumentHistory();
    history.record({ fileName: 'a.docx', bytes: new Uint8Array([1]) });
    const undone = history.undo({ fileName: 'b.docx', bytes: new Uint8Array([2]) });
    expect(undone).not.toBeNull();
    expect(history.canRedo).toBe(true);
    history.record({ fileName: 'c.docx', bytes: new Uint8Array([3]) });
    expect(history.canRedo).toBe(false);
  });

  it('本地暂存读写清空闭环（内存降级实现）', async () => {
    const store = createMemoryDraftStore();
    setDraftStoreForTesting(store);
    try {
      expect(await store.load()).toBeNull();
      await store.save({
        fileName: 'x.docx',
        bytes: new Uint8Array([1, 2, 3]),
        savedAt: 1,
        label: '一键无损修复',
      });
      const loaded = await store.load();
      expect(loaded?.fileName).toBe('x.docx');
      expect(loaded?.bytes).toEqual(new Uint8Array([1, 2, 3]));
      await store.clear();
      expect(await store.load()).toBeNull();
    } finally {
      setDraftStoreForTesting(null);
    }
  });
});

describe('v1.5.1 · 人话映射', () => {
  it('净表与脱敏类诊断都能翻译成「哪一格 · 错在哪 · 怎么改」', async () => {
    const sample = await generateV151DemoSample(0);
    const result = validateDocument(await parseDocx(sample.bytes, sample.fileName), MERIT);
    const target = result.diagnostics.find((d) => d.code === 'TRAILING_EMPTY_PARAGRAPHS');
    expect(target).toBeTruthy();
    const human = humanizeDiagnostic(target!, MERIT);
    expect(human.headline.length).toBeGreaterThan(0);
    expect(human.howToFix.length).toBeGreaterThan(0);
    expect(human.tech).toContain('TRAILING_EMPTY_PARAGRAPHS');
  });

  it('作者元数据证据确认明文手机号时给出高危但不泄露号码的告警', () => {
    const diagnostic: Diagnostic = {
      id: 'author-phone', code: 'AUTHOR_METADATA_RESIDUAL', layer: 'file', severity: 'error',
      title: '文档作者信息含手机号（高危）', coordinate: '', originalValue: '作者（creator，高危：含手机号）',
      expected: '文档属性中的作者和最后修改者为空',
      message: '高危：docProps/core.xml 中的作者或最后修改者含明文手机号，查看文件属性即可获取',
      evidence: { type: 'layer', layer: 'core', text: 'core.xml · 高危：明文手机号' },
      autoFixable: true,
    };
    const human = humanizeDiagnostic(diagnostic, MERIT);
    expect(human.headline).toBe('文件属性含高危联系方式');
    expect(human.explanation).toContain('未脱敏的手机号');
    expect(`${human.location} ${human.headline} ${human.explanation} ${human.howToFix} ${human.tech}`).not.toMatch(/作者（|最后修改者（|13\d{9}|手机号是/);
  });

  it('作者元数据未带高危手机号证据时仍使用通用提示', () => {
    const diagnostic: Diagnostic = {
      id: 'author', code: 'AUTHOR_METADATA_RESIDUAL', layer: 'file', severity: 'warning',
      title: '文档作者信息未清空', coordinate: '', originalValue: '作者（creator）',
      expected: '文档属性中的作者和最后修改者为空', message: '文档属性仍有作者信息', autoFixable: true,
    };
    expect(humanizeDiagnostic(diagnostic, MERIT).headline).toBe('文档属性里还留着作者信息');
  });

  it('人话映射覆盖全部新增错误码', () => {
    for (const code of HUMANIZED_CODES) {
      expect(typeof code).toBe('string');
    }
    expect(HUMANIZED_CODES).toContain('BLIND_REVIEW_LEAK');
  });
});
