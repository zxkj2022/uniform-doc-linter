import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { applyDiagnosticFixes, parseDocx } from '../src/core/docxEngine';
import { W_NS } from '../src/core/dom';
import { validateDocument } from '../src/core/ruleEngine';
import { scholarshipRulePack } from '../src/rules/scholarshipRulePack';

const cell = (value: string) => `<w:tc><w:p><w:r><w:t>${value}</w:t></w:r></w:p></w:tc>`;
const row = (...values: string[]) => `<w:tr>${values.map(cell).join('')}</w:tr>`;
const table = (...rows: string[]) => `<w:tbl><w:tblGrid>${'<w:gridCol w:w="1800"/>'.repeat(8)}</w:tblGrid>${rows.join('')}</w:tbl>`;

async function parse(body: string, fileName = '2024010101-林清扬-国家奖学金申请表.docx') {
  const zip = new JSZip();
  zip.file('word/document.xml', `<w:document xmlns:w="${W_NS}"><w:body>${body}</w:body></w:document>`);
  zip.file('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>');
  zip.file('_rels/.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>');
  return parseDocx(await zip.generateAsync({ type: 'uint8array' }), fileName);
}

describe('低误报文本规则', () => {
  it('仅对无日期数字的签字落款上下文扩展手签日期间隔', async () => {
    const parsed = await parse(table(row('本人签名：', '签名日期：年 月 日')));
    const issues = validateDocument(parsed, scholarshipRulePack).diagnostics.filter((item) => item.code === 'SIGNATURE_DATE_SPACING');
    expect(issues).toHaveLength(1);
    expect(issues[0].expected).toBe('签名日期：年    月    日');
    expect(applyDiagnosticFixes({}, issues, parsed)).toHaveLength(1);
    expect(parsed.tables[0].rows[0][1].tc.textContent).toContain('年    月    日');

    const existing = await parse(table(row('填写日期：', '年 月 日'), row('本人签名：', '签名日期：年  月  日'), row('盖章：年   月   日')));
    expect(validateDocument(existing, scholarshipRulePack).diagnostics.some((item) => item.code === 'SIGNATURE_DATE_SPACING')).toBe(false);

    const populated = await parse(table(row('本人签名：', '2005年09月')));
    expect(validateDocument(populated, scholarshipRulePack).diagnostics.some((item) => item.code === 'SIGNATURE_DATE_SPACING')).toBe(false);
  });

  it('标点与间隔号只修复稳定的中文单元格内容', async () => {
    const parsed = await parse(table(row('说明', '请填写内容,谢谢!'), row('邮箱', 'student@example.edu.cn'), row('英文', 'Hello, world!'), row('姓名', '张•三'), row('专业', '计算机科学·技术')));
    const diagnostics = validateDocument(parsed, scholarshipRulePack).diagnostics;
    expect(diagnostics.map((item) => item.code)).toContain('TEXT_PUNCTUATION');
    expect(diagnostics.some((item) => item.code === 'TEXT_INTERPUNCT')).toBe(false);
    expect(diagnostics.find((item) => item.code === 'TEXT_PUNCTUATION')?.expected).toBe('请填写内容，谢谢！');
  });

  it('只对符合学年标题形态的正文段落给出建议，并保留原文不自动改写', async () => {
    const parsed = await parse('<w:p><w:r><w:t>2024－2025学年国家奖学金申请表</w:t></w:r></w:p><w:p><w:r><w:t>2005—2006年度材料</w:t></w:r></w:p>');
    const diagnostics = validateDocument(parsed, scholarshipRulePack).diagnostics.filter((item) => item.code === 'ACADEMIC_YEAR_DASH');
    expect(diagnostics).toHaveLength(1);
    expect(diagnostics[0].expected).toBe('2024-2025学年国家奖学金申请表');
    expect(applyDiagnosticFixes({}, diagnostics, parsed)).toHaveLength(0);
    expect(parsed.paragraphNodes[0].textContent).toContain('2024－2025');
    expect(applyDiagnosticFixes({}, [{ ...diagnostics[0], autoFixable: true }], parsed)).toHaveLength(1);
    expect(parsed.paragraphNodes[0].textContent).toContain('2024-2025学年国家奖学金申请表');
    expect(parsed.paragraphNodes[0].textContent).not.toContain('－');
    expect(parsed.paragraphNodes[1].textContent).toContain('2005—2006年度材料');
  });

  it('已有的日期和民族字段规则保持原诊断与规范值行为', async () => {
    const parsed = await parse(table(row('出生年月', '2005/9'), row('民族', '汉')));
    const diagnostics = validateDocument(parsed, scholarshipRulePack).diagnostics;
    expect(diagnostics.some((item) => item.code === 'DATE_IRREGULAR')).toBe(true);
    expect(diagnostics.some((item) => item.code === 'ETHNIC_MISSING_SUFFIX')).toBe(true);
    const proper = await parse(table(row('出生年月', '2005/9'), row('民族', '汉族')));
    const properDiagnostics = validateDocument(proper, scholarshipRulePack).diagnostics;
    expect(properDiagnostics.some((item) => item.code === 'ETHNIC_MISSING_SUFFIX')).toBe(false);
  });
});
