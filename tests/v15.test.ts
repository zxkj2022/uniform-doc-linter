/**
 * v1.5 收官升级单元测试.
 *
 * 覆盖：6 大场景标准空表、填表避坑图鉴与写作骨架、真实 SVG 二维码、
 * 隐私打码引擎、PDF 终稿只读复核（纯 JS 构造最小合法 PDF，不依赖外部二进制）。
 */
import { describe, expect, it } from 'vitest';
import { extractFields, parseDocx, verifyPackage } from '../src/core/docxEngine';
import { inspectBinaryFormat } from '../src/core/docxEngine';
import { inspectPdf, isPdfBytes, isPdfDocument } from '../src/core/pdfInspector';
import {
  maskFileName,
  maskFreeText,
  maskIdCard,
  maskName,
  maskPhone,
  maskStudentId,
  maskValidationResult,
} from '../src/core/privacyMask';
import { generateQrSvg, isValidQrSvg } from '../src/core/qrCode';
import {
  BLANK_TEMPLATES,
  generateAllBlankTemplates,
  generateBlankTemplate,
} from '../src/core/templateGenerator';
import { SCENARIO_GUIDES, getScenarioGuide, skeletonToText } from '../src/data/scenarioGuides';
import { getPresetById } from '../src/rules/presets';
import type { RulePack } from '../src/types';

/* ------------------------------------------------------------------ */
/* 测试用最小合法 PDF（纯 JS 构造）                                     */
/* ------------------------------------------------------------------ */

/**
 * 测试用最小合法 PDF（纯 JS 构造，不依赖任何外部二进制文件）。
 *
 * 为了让 pdf.js 的文本抽取能还原中文，字体做成 Type0 / Identity-H 并挂一张自建
 * 的 `ToUnicode` CMap：内容流里用双字节码位写字，抽取时再映射回真实 Unicode。
 * MediaBox 故意放宽，避免超出页宽的字符被 pdf.js 裁掉。
 */
function buildMinimalPdf(pageTexts: string[]): Uint8Array {
  const charset = new Map<string, number>();
  let nextCode = 1;
  for (const page of pageTexts) {
    for (const char of page) {
      if (!charset.has(char)) charset.set(char, nextCode++);
    }
  }

  const encode = (text: string): string =>
    [...text].map((char) => charset.get(char)!.toString(16).padStart(4, '0')).join('');

  let cmap =
    '/CIDInit /ProcSet findresource begin\n12 dict begin\nbegincmap\n' +
    '/CIDSystemInfo << /Registry (Adobe) /Ordering (UCS) /Supplement 0 >> def\n' +
    '/CMapName /Adobe-Identity-UCS def\n/CMapType 2 def\n' +
    '1 begincodespacerange\n<0000> <FFFF>\nendcodespacerange\n';
  const entries = [...charset.entries()];
  for (let i = 0; i < entries.length; i += 100) {
    const chunk = entries.slice(i, i + 100);
    cmap += `${chunk.length} beginbfchar\n`;
    for (const [char, code] of chunk) {
      const utf16 = [...char]
        .map((item) => item.codePointAt(0)!.toString(16).padStart(4, '0'))
        .join('');
      cmap += `<${code.toString(16).padStart(4, '0')}> <${utf16}>\n`;
    }
    cmap += 'endbfchar\n';
  }
  cmap += 'endcmap\nCMapName currentdict /CMap defineresource pop\nend\nend\n';

  const objects: string[] = [];
  const add = (body: string): number => {
    objects.push(body);
    return objects.length;
  };

  const catalogNo = add('');
  const pagesNo = add('');
  const cmapNo = add(`<< /Length ${cmap.length} >>\nstream\n${cmap}\nendstream`);
  const descriptorNo = add(
    '<< /Type /FontDescriptor /FontName /STSong-Light /Flags 4 /FontBBox [0 -200 1000 800] /ItalicAngle 0 /Ascent 800 /Descent -200 /CapHeight 700 /StemV 80 >>',
  );
  const descendantNo = add(
    `<< /Type /Font /Subtype /CIDFontType2 /BaseFont /STSong-Light /CIDSystemInfo << /Registry (Adobe) /Ordering (GB1) /Supplement 4 >> /DW 1000 /FontDescriptor ${descriptorNo} 0 R >>`,
  );
  const fontNo = add(
    `<< /Type /Font /Subtype /Type0 /BaseFont /STSong-Light /Encoding /Identity-H /DescendantFonts [${descendantNo} 0 R] /ToUnicode ${cmapNo} 0 R >>`,
  );

  const kids: string[] = [];
  pageTexts.forEach((text) => {
    const content = `BT /F1 12 Tf 72 720 Td <${encode(text)}> Tj ET`;
    const streamNo = add(`<< /Length ${content.length} >>\nstream\n${content}\nendstream`);
    const pageNo = add(
      `<< /Type /Page /Parent ${pagesNo} 0 R /MediaBox [0 0 4000 842] /Contents ${streamNo} 0 R /Resources << /Font << /F1 ${fontNo} 0 R >> >> >>`,
    );
    kids.push(`${pageNo} 0 R`);
  });

  objects[catalogNo - 1] = `<< /Type /Catalog /Pages ${pagesNo} 0 R >>`;
  objects[pagesNo - 1] = `<< /Type /Pages /Kids [${kids.join(' ')}] /Count ${kids.length} >>`;

  let pdf = '%PDF-1.4\n';
  const offsets: number[] = [0];
  objects.forEach((body, index) => {
    offsets.push(pdf.length);
    pdf += `${index + 1} 0 obj\n${body}\nendobj\n`;
  });

  const xrefStart = pdf.length;
  pdf += `xref\n0 ${objects.length + 1}\n0000000000 65535 f \n`;
  for (let i = 1; i <= objects.length; i += 1) {
    pdf += `${String(offsets[i]).padStart(10, '0')} 00000 n \n`;
  }
  pdf += `trailer\n<< /Size ${objects.length + 1} /Root ${catalogNo} 0 R >>\nstartxref\n${xrefStart}\n%%EOF\n`;

  return new TextEncoder().encode(pdf);
}

/* ------------------------------------------------------------------ */
/* 一、6 大场景标准干净空表                                             */
/* ------------------------------------------------------------------ */

const templates = await generateAllBlankTemplates();

describe('v1.5 · 9 大场景标准干净空表', () => {
  it('恰好覆盖 9 大高校场景', () => {
    expect(BLANK_TEMPLATES).toHaveLength(9);
    expect(templates).toHaveLength(9);
    expect(BLANK_TEMPLATES.map((meta) => meta.scenario)).toEqual([
      '奖助学金申请表',
      '家庭经济困难认定表',
      '评优评先申报表',
      '入党 / 推优考察表',
      '毕业生登记与就业推荐表',
      '毕业实习与大创申报表',
      '毕业论文（设计）全流程表',
      '盲审表强制脱敏专检',
      '教务与学籍异动申请表',
    ]);
  });

  it('每份空表都通过 verifyPackage() 结构审计', async () => {
    for (const template of templates) {
      const issues = await verifyPackage(template.bytes);
      expect(issues, `${template.meta.scenario} 结构问题：${issues.join('；')}`).toEqual([]);
    }
  });

  it('每份空表都能被 parseDocx() 完整解析且无 exact 行高裁切风险', async () => {
    for (const template of templates) {
      const parsed = await parseDocx(template.bytes, template.fileName);
      expect(parsed.tables.length, template.meta.scenario).toBeGreaterThan(0);
      expect(parsed.pageBreaks.length, template.meta.scenario).toBe(0);
      for (const table of parsed.tables) {
        expect(table.rowHeightRisks, `${template.meta.scenario} 出现 exact 行高`).toEqual([]);
      }
    }
  });

  it('空表 document.xml 里不含任何 w:hRule="exact"', async () => {
    for (const template of templates) {
      const text = new TextDecoder().decode(template.bytes);
      expect(text.includes('w:hRule="exact"'), template.meta.scenario).toBe(false);
    }
  });

  it('空表只使用规范公文字体（宋体 / 仿宋 / 黑体）', async () => {
    for (const template of templates) {
      const parsed = await parseDocx(template.bytes, template.fileName);
      expect(parsed.fonts.length, template.meta.scenario).toBeGreaterThan(0);
      for (const font of parsed.fonts) {
        expect(
          ['宋体', '仿宋', '黑体'],
          `${template.meta.scenario} 出现非公文字体 ${font}`,
        ).toContain(font);
      }
    }
  });

  it('每份空表都能被对应规则包 100% 识别全部必填字段', async () => {
    for (const template of templates) {
      const preset = getPresetById(template.meta.presetId);
      expect(preset, `缺少预设 ${template.meta.presetId}`).toBeTruthy();
      const pack: RulePack = preset!.pack;
      const parsed = await parseDocx(template.bytes, template.fileName);
      const fields = extractFields(parsed, pack.fields);
      const missing = pack.fields
        .filter((field) => field.required)
        .map((field) => field.key)
        .filter((key) => fields[key] === undefined);
      expect(missing, `${template.meta.scenario} 未识别的必填字段`).toEqual([]);
    }
  });

  it('每份空表都能通过字段定位（label 单元格坐标非空）', async () => {
    for (const template of templates) {
      const preset = getPresetById(template.meta.presetId);
      const parsed = await parseDocx(template.bytes, template.fileName);
      const fields = extractFields(parsed, preset!.pack.fields);
      // 盲审表刻意不含姓名 / 学号，改为校验该场景的首个必填字段。
      const key = preset!.pack.fields.find((field) => field.required)?.key ?? 'name';
      const first = fields[key];
      expect(first, template.meta.scenario).toBeTruthy();
      expect(first.coordinate.length).toBeGreaterThan(0);
    }
  });

  it('单个场景生成器与批量生成器产出一致', async () => {
    const single = await generateBlankTemplate('scholarship');
    const batch = templates.find((item) => item.meta.id === 'scholarship');
    expect(single.fileName).toBe(batch!.fileName);
    expect(single.bytes.length).toBe(batch!.bytes.length);
  });
});

/* ------------------------------------------------------------------ */
/* 二、填表避坑图鉴 + 非套话写作骨架                                    */
/* ------------------------------------------------------------------ */

describe('v1.5 · 填表避坑图鉴与写作骨架', () => {
  it('9 大场景各有 5 个避坑点与 2 套写作骨架', () => {
    expect(SCENARIO_GUIDES).toHaveLength(9);
    for (const guide of SCENARIO_GUIDES) {
      expect(guide.pitfalls, guide.scenario).toHaveLength(5);
      expect(guide.skeletons, guide.scenario).toHaveLength(2);
    }
  });

  it('避坑点文案完整（标题 / 详情 / 退回意见）', () => {
    for (const guide of SCENARIO_GUIDES) {
      for (const pitfall of guide.pitfalls) {
        expect(pitfall.title.length).toBeGreaterThan(4);
        expect(pitfall.detail.length).toBeGreaterThan(20);
        expect(pitfall.consequence.length).toBeGreaterThan(4);
      }
    }
  });

  it('写作骨架每段都有要点与字数，且段字数之和等于总字数', () => {
    for (const guide of SCENARIO_GUIDES) {
      for (const skeleton of guide.skeletons) {
        expect(skeleton.paragraphs.length, skeleton.name).toBeGreaterThanOrEqual(3);
        const sum = skeleton.paragraphs.reduce((total, item) => total + item.words, 0);
        expect(sum, skeleton.name).toBe(skeleton.totalWords);
        for (const paragraph of skeleton.paragraphs) {
          expect(paragraph.points.length).toBeGreaterThan(0);
          expect(paragraph.words).toBeGreaterThan(0);
        }
      }
    }
  });

  it('骨架场景 ID 与空表库一一对应', () => {
    const templateIds = BLANK_TEMPLATES.map((meta) => meta.id).sort();
    const guideIds = SCENARIO_GUIDES.map((guide) => guide.templateId).sort();
    expect(guideIds).toEqual(templateIds);
  });

  it('骨架复制文本只给结构，不含任何虚构经历', () => {
    const guide = getScenarioGuide('scholarship');
    const text = skeletonToText(guide, guide.skeletons[0]);
    expect(text).toContain(guide.skeletons[0].name);
    expect(text).toContain('约 90 字');
    expect(text).toContain('［请填入你自己的真实情况］');
    expect(text).toContain('不要套用他人经历');
  });
});

/* ------------------------------------------------------------------ */
/* 三、真实可扫 SVG 二维码                                              */
/* ------------------------------------------------------------------ */

describe('v1.5 · 真实可扫 SVG 二维码', () => {
  const longHashUrl =
    'https://uniform.pages.dev/?from=affairs#rule=eyJwcmVzZXRJZCI6ImNuLXVuaS1zY2hvbGFyc2hpcC12MSIsImxhYmVsIjoi5py65ZyX5a2m5bel5Y2z5YWsIiwib3ZlcnJpZGVzIjp7ImRhdGVzIjp7InRhcmdldEZvcm1hdCI6IlxZWVl5fS1NTSIn0sImxheW91dCI6eyJwYWdlQnJlYWtTZXZlcml0eSI6ImVycm9yIn0sImZpZWxkcyI6W3sia2V5IjoicmVhc29uIiwibWluTGVuZ3RoIjoyMDB9XX19';

  it('对长 #rule= 链接生成合法 SVG 二维码', async () => {
    const svg = await generateQrSvg(longHashUrl, { errorCorrectionLevel: 'M' });
    expect(svg.startsWith('<?xml') || svg.startsWith('<svg')).toBe(true);
    expect(isValidQrSvg(svg)).toBe(true);
  });

  it('SVG 里包含有效模块路径（不是装饰性假二维码）', async () => {
    const svg = await generateQrSvg(longHashUrl);
    const paths = [...svg.matchAll(/<path[^>]*\sd="([^"]+)"/g)].map((match) => match[1]);
    expect(paths.length).toBeGreaterThanOrEqual(2);
    const longest = paths.reduce((best, path) => (path.length > best.length ? path : best), '');
    // 真实模块路径由大量横竖笔画组成，长度远超任何装饰性图形。
    expect(longest.length).toBeGreaterThan(500);
    expect(/[hH]\d/.test(longest)).toBe(true);
  });

  it('自动降级：超长内容在 M 级失败时回落到 L 级', async () => {
    const huge = `${'https://uniform.pages.dev/#rule='}${'a'.repeat(1200)}`;
    const svg = await generateQrSvg(huge);
    expect(isValidQrSvg(svg)).toBe(true);
  });

  it('空内容直接报错', async () => {
    await expect(generateQrSvg('   ')).rejects.toThrow();
  });

  it('isValidQrSvg 能识别伪造 SVG', () => {
    expect(isValidQrSvg('<svg viewBox="0 0 10 10"></svg>')).toBe(false);
  });
});

/* ------------------------------------------------------------------ */
/* 四、隐私打码引擎                                                     */
/* ------------------------------------------------------------------ */

describe('v1.5 · 隐私打码引擎', () => {
  it('姓名：三字保留首尾，两字只留首字', () => {
    expect(maskName('陆知行')).toBe('陆*行');
    expect(maskName('张三')).toBe('张*');
    expect(maskName('欧阳知行')).toBe('欧**行');
    expect(maskName('')).toBe('');
  });

  it('18 位身份证号保留前 6 后 4', () => {
    expect(maskIdCard('330106200503150042')).toBe('330106********0042');
    expect(maskIdCard('33010620050315004X')).toBe('330106********004X');
  });

  it('11 位手机号保留前 3 后 4', () => {
    expect(maskPhone('13905718842')).toBe('139****8842');
  });

  it('12–14 位学号保留前 4 后 2', () => {
    expect(maskStudentId('202401010101')).toBe('2024******01');
    expect(maskStudentId('202401010102')).toBe('2024******02');
    expect(maskStudentId('20240101010203')).toBe('2024********03');
  });

  it('文本内嵌号码自动脱敏（身份证 > 手机号 > 学号）', () => {
    expect(maskFreeText('身份证 330106200503150042')).toBe('身份证 330106********0042');
    expect(maskFreeText('联系电话：13905718842')).toBe('联系电话：139****8842');
    expect(maskFreeText('学号202401010101，姓名陆知行')).toBe('学号2024******01，姓名陆知行');
  });

  it('混合文本一次扫描全部命中且互不截断', () => {
    const mixed = '姓名陆知行 学号202401010101 手机13905718842 身份证33010620050315004X';
    const masked = maskFreeText(mixed);
    expect(masked).toContain('2024******01');
    expect(masked).toContain('139****8842');
    expect(masked).toContain('330106********004X');
    expect(masked).not.toContain('202401010101');
    expect(masked).not.toContain('13905718842');
    expect(masked).not.toContain('33010620050315004X');
  });

  it('不会误伤普通数字（金额、日期、页码）', () => {
    expect(maskFreeText('2025.09')).toBe('2025.09');
    expect(maskFreeText('共 3 页')).toBe('共 3 页');
    expect(maskFreeText('金额 1234 元')).toBe('金额 1234 元');
  });

  it('文件名里的学号与姓名一起打码', () => {
    expect(maskFileName('2024010101-陆知行-国家奖学金申请表.docx', '陆知行')).toBe(
      '2024****01-陆*行-国家奖学金申请表.docx',
    );
  });

  it('展示层脱敏不改动诊断定位与修复补丁', () => {
    const pack = getPresetById('cn-uni-scholarship-v1')!.pack;
    const result = {
      fileName: '2024010101-陆知行-国家奖学金申请表.docx',
      rulePackId: pack.id,
      diagnostics: [
        {
          id: 'd1',
          code: 'FIELD_OK',
          layer: 'field' as const,
          severity: 'pass' as const,
          title: '姓名',
          fieldKey: 'name',
          coordinate: 'T0.R0.C1',
          originalValue: '陆知行',
          expected: '已填写',
          message: '已填写',
          autoFixable: false,
          location: { tableIndex: 0, row: 0, col: 1 },
        },
      ],
      fields: {
        name: {
          key: 'name',
          label: '姓名',
          value: '陆知行',
          coordinate: 'T0.R0.C1',
          tableIndex: 0,
          row: 0,
          col: 1,
          tc: null,
          fonts: [],
        },
        studentId: {
          key: 'studentId',
          label: '学号',
          value: '202401010101',
          coordinate: 'T0.R1.C1',
          tableIndex: 0,
          row: 1,
          col: 1,
          tc: null,
          fonts: [],
        },
      },
      score: 100,
      errorCount: 0,
      warningCount: 0,
      passCount: 1,
      autoFixableCount: 0,
      passed: true,
      suggestedFileName: '202401010101-陆知行-国家奖学金申请表.docx',
      durationMs: 1,
    };

    const masked = maskValidationResult(result);
    expect(masked.fields.name.value).toBe('陆*行');
    expect(masked.fields.studentId.value).toBe('2024******01');
    expect(masked.diagnostics[0].originalValue).toBe('陆*行');
    expect(masked.diagnostics[0].location).toEqual({ tableIndex: 0, row: 0, col: 1 });
    // 原始对象一个字节都没被改。
    expect(result.fields.name.value).toBe('陆知行');
    expect(result.diagnostics[0].originalValue).toBe('陆知行');
  });
});

/* ------------------------------------------------------------------ */
/* 五、PDF 终稿只读复核                                                 */
/* ------------------------------------------------------------------ */

describe('v1.5 · PDF 终稿只读复核', () => {
  const pack = getPresetById('cn-uni-scholarship-v1')!.pack;

  it('魔数识别：%PDF- 判定为 PDF，OLE2 / ZIP 不受影响', () => {
    const pdf = buildMinimalPdf(['hello']);
    expect(isPdfBytes(pdf)).toBe(true);
    expect(isPdfBytes(new Uint8Array([0x50, 0x4b, 0x03, 0x04]))).toBe(false);
    expect(isPdfBytes(new Uint8Array([0xd0, 0xcf, 0x11, 0xe0]))).toBe(false);

    expect(isPdfDocument(pdf, '终稿.pdf')).toBe(true);
    // 把 PDF 改名为 .docx 的材料仍然是非法 OOXML 包，必须留在退回清单里。
    expect(isPdfDocument(pdf, '伪装的材料.docx')).toBe(false);
  });

  it('inspectBinaryFormat 对 .pdf 报 PDF_FORMAT，对 .docx 仍报非法包', () => {
    const pdf = buildMinimalPdf(['hello']);
    expect(inspectBinaryFormat(pdf, '2024010101-陆知行-国家奖学金申请表.pdf').code).toBe(
      'PDF_FORMAT',
    );
    expect(inspectBinaryFormat(pdf, '材料.docx').code).toBe('INVALID_OOXML_ARCHIVE');
  });

  it('1 页 PDF：真实页数精确且不报超页', async () => {
    const bytes = buildMinimalPdf(['2024010101-陆知行 13905718842']);
    const inspection = await inspectPdf(
      bytes,
      '2024010101-陆知行-国家奖学金申请表.pdf',
      pack,
    );
    expect(inspection.pageCount).toBe(1);
    expect(inspection.pageTexts).toHaveLength(1);
    const codes = inspection.result.diagnostics.map((item) => item.code);
    expect(codes).toContain('PDF_PAGE_COUNT_OK');
    expect(codes).not.toContain('PDF_PAGE_OVERFLOW');
  });

  it('2 页 PDF：精确检出 PDF_PAGE_OVERFLOW 并给出真实页数', async () => {
    const bytes = buildMinimalPdf(['page one', 'page two']);
    const inspection = await inspectPdf(bytes, '终稿.pdf', pack);
    expect(inspection.pageCount).toBe(2);
    const overflow = inspection.result.diagnostics.find(
      (item) => item.code === 'PDF_PAGE_OVERFLOW',
    );
    expect(overflow).toBeTruthy();
    expect(overflow!.originalValue).toBe('2 页');
    expect(overflow!.message).toContain('当前 PDF 实际共 2 页');
    expect(overflow!.message).toContain('超出 1 页限制');
    expect(overflow!.severity).toBe(pack.layout.pageBreakSeverity === 'error' ? 'error' : 'warning');
  });

  it('文本层核心规则：身份证校验码与手机号可被抽出', async () => {
    const bytes = buildMinimalPdf(['ID 330106200503150042 PHONE 13905718842']);
    const inspection = await inspectPdf(bytes, '终稿.pdf', pack);
    const idDiagnostic = inspection.result.diagnostics.find(
      (item) => item.fieldKey === 'idCard',
    );
    expect(idDiagnostic).toBeTruthy();
    expect(idDiagnostic!.originalValue).toBe('330106200503150042');
  });

  it('文本层核心规则：非法身份证校验码被检出', async () => {
    const bytes = buildMinimalPdf(['ID 330106200503150043']);
    const inspection = await inspectPdf(bytes, '终稿.pdf', pack);
    const errors = inspection.result.diagnostics.filter(
      (item) => item.fieldKey === 'idCard' && item.severity === 'error',
    );
    expect(errors.length).toBeGreaterThan(0);
  });

  it('文本层核心规则：民族漏写“族”字被检出', async () => {
    const bytes = buildMinimalPdf(['民族 汉']);
    const inspection = await inspectPdf(bytes, '终稿.pdf', pack);
    expect(
      inspection.result.diagnostics.some((item) => item.code === 'ETHNIC_MISSING_SUFFIX'),
    ).toBe(true);
  });

  it('文本层核心规则：政治面貌简称被检出', async () => {
    const bytes = buildMinimalPdf(['政治面貌 团员']);
    const inspection = await inspectPdf(bytes, '终稿.pdf', pack);
    const hit = inspection.result.diagnostics.find((item) => item.code === 'POLITICAL_ALIAS');
    expect(hit).toBeTruthy();
    expect(hit!.expected).toBe('共青团员');
  });

  it('文本层核心规则：占位废话残留与正文总字数估算', async () => {
    const bytes = buildMinimalPdf(['申请理由 请填写不少于 120 字']);
    const inspection = await inspectPdf(bytes, '终稿.pdf', pack);
    expect(
      inspection.result.diagnostics.some((item) => item.code === 'PLACEHOLDER_RESIDUAL'),
    ).toBe(true);
    expect(
      inspection.result.diagnostics.some(
        (item) => item.code === 'PDF_TEXT_LENGTH' || item.code === 'PDF_TEXT_TOO_SHORT',
      ),
    ).toBe(true);
  });

  it('文本层核心规则：文件命名不符被检出', async () => {
    const bytes = buildMinimalPdf(['content']);
    const inspection = await inspectPdf(bytes, '新建 Word 文档.pdf', pack);
    expect(
      inspection.result.diagnostics.some((item) => item.code === 'FILE_NAME_INVALID'),
    ).toBe(true);
  });

  it('尽力提取姓名与学号，供批审汇总使用', async () => {
    const bytes = buildMinimalPdf(['姓名 陆知行  学号 202401010101']);
    const inspection = await inspectPdf(bytes, '终稿.pdf', pack);
    expect(inspection.name).toBe('陆知行');
    expect(inspection.studentId).toBe('202401010101');
    expect(inspection.result.fields.name?.value).toBe('陆知行');
    expect(inspection.result.fields.studentId?.value).toBe('202401010101');
  });

  it('同一次复核的诊断 id 稳定可复现', async () => {
    const bytes = buildMinimalPdf(['page one', 'page two']);
    const first = await inspectPdf(bytes, '终稿.pdf', pack);
    const second = await inspectPdf(bytes, '终稿.pdf', pack);
    expect(first.result.diagnostics.map((item) => item.id)).toEqual(
      second.result.diagnostics.map((item) => item.id),
    );
  });
});
