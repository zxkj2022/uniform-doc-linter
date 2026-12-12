/**
 * v1.5 全端验收脚本（Playwright）.
 * 覆盖：标准空表与避坑指南、专属链接二维码与通知卡片、隐私打码、PDF 只读复核，
 * 以及 1440px / 390px 下的横向溢出与控制台零报错。
 */
import { chromium } from 'playwright';
import { mkdirSync, writeFileSync } from 'node:fs';

const BASE = process.env.BASE_URL ?? 'http://127.0.0.1:4173/';
const OUT = '/tmp/uniform-qa';
const CHROME =
  process.env.CHROME_PATH ?? '/root/.cache/puppeteer/chrome/linux-155.0.8059.39/chrome-linux64/chrome';
mkdirSync(OUT, { recursive: true });

const results = [];
const consoleIssues = [];

function record(name, ok, detail = '') {
  results.push({ name, ok, detail });
  console.log(`${ok ? 'PASS' : 'FAIL'} · ${name}${detail ? ` — ${detail}` : ''}`);
}

/** 纯 JS 构造最小合法多页 PDF（与单测同源）。 */
function buildPdf(pageTexts) {
  const charset = new Map();
  let next = 1;
  for (const page of pageTexts) for (const ch of page) if (!charset.has(ch)) charset.set(ch, next++);
  const encode = (t) => [...t].map((c) => charset.get(c).toString(16).padStart(4, '0')).join('');
  let cmap =
    '/CIDInit /ProcSet findresource begin\n12 dict begin\nbegincmap\n' +
    '/CIDSystemInfo << /Registry (Adobe) /Ordering (UCS) /Supplement 0 >> def\n' +
    '/CMapName /Adobe-Identity-UCS def\n/CMapType 2 def\n' +
    '1 begincodespacerange\n<0000> <FFFF>\nendcodespacerange\n';
  const entries = [...charset.entries()];
  cmap += `${entries.length} beginbfchar\n`;
  for (const [ch, code] of entries) {
    const utf16 = [...ch].map((c) => c.codePointAt(0).toString(16).padStart(4, '0')).join('');
    cmap += `<${code.toString(16).padStart(4, '0')}> <${utf16}>\n`;
  }
  cmap += 'endbfchar\nendcmap\nCMapName currentdict /CMap defineresource pop\nend\nend\n';

  const objects = [];
  const add = (body) => {
    objects.push(body);
    return objects.length;
  };
  const catalogNo = add('');
  const pagesNo = add('');
  const cmapNo = add(`<< /Length ${cmap.length} >>\nstream\n${cmap}\nendstream`);
  const descNo = add(
    '<< /Type /FontDescriptor /FontName /STSong-Light /Flags 4 /FontBBox [0 -200 1000 800] /ItalicAngle 0 /Ascent 800 /Descent -200 /CapHeight 700 /StemV 80 >>',
  );
  const descendantNo = add(
    `<< /Type /Font /Subtype /CIDFontType2 /BaseFont /STSong-Light /CIDSystemInfo << /Registry (Adobe) /Ordering (GB1) /Supplement 4 >> /DW 1000 /FontDescriptor ${descNo} 0 R >>`,
  );
  const fontNo = add(
    `<< /Type /Font /Subtype /Type0 /BaseFont /STSong-Light /Encoding /Identity-H /DescendantFonts [${descendantNo} 0 R] /ToUnicode ${cmapNo} 0 R >>`,
  );
  const kids = [];
  for (const text of pageTexts) {
    const content = `BT /F1 12 Tf 72 720 Td <${encode(text)}> Tj ET`;
    const streamNo = add(`<< /Length ${content.length} >>\nstream\n${content}\nendstream`);
    const pageNo = add(
      `<< /Type /Page /Parent ${pagesNo} 0 R /MediaBox [0 0 4000 842] /Contents ${streamNo} 0 R /Resources << /Font << /F1 ${fontNo} 0 R >> >> >>`,
    );
    kids.push(`${pageNo} 0 R`);
  }
  objects[catalogNo - 1] = `<< /Type /Catalog /Pages ${pagesNo} 0 R >>`;
  objects[pagesNo - 1] = `<< /Type /Pages /Kids [${kids.join(' ')}] /Count ${kids.length} >>`;

  let pdf = '%PDF-1.4\n';
  const offsets = [0];
  objects.forEach((body, i) => {
    offsets.push(pdf.length);
    pdf += `${i + 1} 0 obj\n${body}\nendobj\n`;
  });
  const xref = pdf.length;
  pdf += `xref\n0 ${objects.length + 1}\n0000000000 65535 f \n`;
  for (let i = 1; i <= objects.length; i += 1) {
    pdf += `${String(offsets[i]).padStart(10, '0')} 00000 n \n`;
  }
  pdf += `trailer\n<< /Size ${objects.length + 1} /Root ${catalogNo} 0 R >>\nstartxref\n${xref}\n%%EOF\n`;
  return Buffer.from(pdf, 'utf8');
}

const PDF_2PAGES = buildPdf(['姓名 陆知行 学号 202401010101', '第二页内容']);

const browser = await chromium.launch({ executablePath: CHROME });
const context = await browser.newContext({ acceptDownloads: true });
const page = await context.newPage();

page.on('console', (msg) => {
  if (msg.type() === 'error' || msg.type() === 'warning') {
    consoleIssues.push(`[${msg.type()}] ${msg.text()}`);
  }
});
page.on('pageerror', (error) => consoleIssues.push(`[pageerror] ${error.message}`));

async function overflowOk() {
  return page.evaluate(
    () => document.documentElement.scrollWidth === document.documentElement.clientWidth,
  );
}

/* ------------------------------------------------------------------ */
/* 1) 标准空表与避坑指南                                                */
/* ------------------------------------------------------------------ */
await page.setViewportSize({ width: 1440, height: 900 });
await page.goto(BASE, { waitUntil: 'networkidle' });

await page.getByRole('button', { name: '标准空表与避坑指南' }).first().click();
await page.getByRole('dialog', { name: '标准空表与避坑指南' }).waitFor();
record('1440 · 打开「标准空表与避坑指南」', true);

const scenarioNav = page.getByRole('dialog').getByRole('navigation', { name: '9 大场景' });
const scenarioButtons = scenarioNav.locator('div').nth(1).getByRole('button');
const scenarioCount = await scenarioButtons.count();
record('9 大场景切换按钮齐全', scenarioCount === 9, `实际 ${scenarioCount}`);

for (let i = 0; i < scenarioCount; i += 1) {
  await scenarioButtons.nth(i).click();
  await page.getByRole('heading', { name: '最易被退回的 5 个坑' }).waitFor();
}
record('9 大场景逐一切换无异常', true);

const pitfalls = await page
  .getByRole('dialog')
  .locator('section[aria-label="最易被退回的 5 个坑"] ol > li')
  .count();
record('避坑清单 5 条', pitfalls === 5, `实际 ${pitfalls}`);

const skeletonArticles = await page.getByRole('dialog').getByRole('article').count();
record('写作骨架 2 套', skeletonArticles === 2, `实际 ${skeletonArticles}`);

const [templateDownload] = await Promise.all([
  page.waitForEvent('download'),
  page.getByRole('button', { name: '一键下载标准 .docx 空表' }).click(),
]);
const templateName = templateDownload.suggestedFilename();
await templateDownload.saveAs(`${OUT}/${templateName}`);
record('下载标准 .docx 空表', templateName.endsWith('.docx'), templateName);

await page.getByRole('button', { name: '一键复制骨架' }).first().click();
await page.getByText('已复制骨架').first().waitFor();
record('一键复制写作骨架', true);

await page.getByRole('button', { name: '用此场景开始质检' }).click();
await page.waitForTimeout(300);
record('「用此场景开始质检」直达工作台', await page.getByRole('button', { name: /载入典型翻车样表/ }).isVisible());

/* ------------------------------------------------------------------ */
/* 2) 学工部专属链接 · 真实二维码 + 通知卡片                            */
/* ------------------------------------------------------------------ */
await page.getByRole('button', { name: '学工部工作台' }).click();
await page.getByRole('heading', { name: '第二步 · 生成本院专属自查链接' }).waitFor();
await page.getByLabel('学院 / 学工办名称（可选，会显示在学生端顶部提示条）').fill('机电学院学工办');
await page.getByRole('button', { name: '生成本院专属自查链接' }).click();

const qr = page.getByAltText('本院专属自查链接二维码');
await qr.waitFor({ timeout: 15000 });
const qrSrc = await qr.getAttribute('src');
const qrIsSvg = !!qrSrc && qrSrc.startsWith('data:image/svg+xml');
const qrLen = qrSrc ? qrSrc.length : 0;
record('真实 SVG 二维码渲染', qrIsSvg && qrLen > 3000, `data URL ${qrLen} 字符`);

const [cardDownload] = await Promise.all([
  page.waitForEvent('download'),
  page.getByRole('button', { name: '下载通知卡片 (.png)' }).click(),
]);
const cardName = cardDownload.suggestedFilename();
await cardDownload.saveAs(`${OUT}/${cardName}`);
record('下载通知卡片 .png', cardName.endsWith('.png'), cardName);
await page.getByText(/已保存 .*\.png/).waitFor();

await page.getByRole('button', { name: '复制专属链接' }).click();
await page.getByText('专属链接已复制到剪贴板').waitFor();
record('复制专属链接', true);

/* ------------------------------------------------------------------ */
/* 3) 隐私打码                                                          */
/* ------------------------------------------------------------------ */
await page.getByRole('button', { name: '班委批审' }).click();
await page.getByRole('button', { name: /一键载入全班/ }).click();
await page.getByRole('heading', { name: '全班成员核验明细' }).waitFor();
await page.waitForTimeout(800);

const beforeText = await page.locator('section[aria-label="全班成员核验明细"]').innerText();
const hasRealNameBefore = /陆知行|林清扬|周予安|陈知夏/.test(beforeText);
record('打码前显示真实姓名', hasRealNameBefore);

await page.getByRole('button', { name: '隐私打码' }).click();
await page.getByRole('button', { name: '打码中', exact: true }).waitFor();
record('打码按钮已进入开启状态', await page.getByRole('button', { name: '打码中', exact: true }).getAttribute('aria-pressed') === 'true');
await page.waitForTimeout(400);
const maskedText = await page.locator('section[aria-label="全班成员核验明细"]').innerText();
const stillHasRealName = /陆知行|林清扬|周予安|陈知夏/.test(maskedText);
const hasStars = /\*\*/.test(maskedText);
record('开启后班委大盘敏感信息实时脱敏', !stillHasRealName && hasStars, `含星号 ${hasStars}`);

await page.getByRole('button', { name: /打码中/ }).click();
await page.waitForTimeout(400);
const restoredText = await page.locator('section[aria-label="全班成员核验明细"]').innerText();
record('关闭后立刻还原', /陆知行|林清扬|周予安|陈知夏/.test(restoredText));

/* 单人预览打码 */
await page.getByRole('button', { name: '学生自查' }).click();
await page.getByRole('button', { name: /一键载入典型翻车样表/ }).click();
await page.locator('section[aria-label="文档表格预览"]').waitFor();
await page.waitForTimeout(800);
const singleBefore = await page.locator('section[aria-label="文档表格预览"]').innerText();
await page.getByRole('button', { name: '隐私打码' }).click();
await page.waitForTimeout(500);
const singleMasked = await page.locator('section[aria-label="文档表格预览"]').innerText();
record('单人预览打码生效', singleMasked !== singleBefore && /\*/.test(singleMasked));
await page.getByRole('button', { name: /打码中/ }).click();
await page.waitForTimeout(400);
const singleRestored = await page.locator('section[aria-label="文档表格预览"]').innerText();
record('单人预览关闭后还原', singleRestored === singleBefore);

/* ------------------------------------------------------------------ */
/* 4) PDF 终稿只读复核                                                  */
/* ------------------------------------------------------------------ */
await page.getByRole('button', { name: '更换文件' }).click();
await page.waitForTimeout(300);
const pdfPath = `${OUT}/2024010101-陆知行-国家奖学金申请表.pdf`;
writeFileSync(pdfPath, PDF_2PAGES);

await page.locator('input[type="file"]').first().setInputFiles(pdfPath);
await page.getByText('PDF 终稿只读复核 · 如需一键无损修复请上传源 .docx 文件').waitFor({ timeout: 20000 });
await page.waitForTimeout(1500);

const pageBadge = await page.locator('section[aria-label="PDF 页面预览"]').innerText();
record('PDF 真实页数大徽章 = 2', /2/.test(pageBadge));
const overflowVisible = await page.getByText(/超出 1 页限制，打印会串页/).first().isVisible();
record('精确页数超页检出', overflowVisible);

const canvasCount = await page.locator('section[aria-label="PDF 页面预览"] canvas').count();
record('多页 Canvas 缩略预览', canvasCount === 2, `实际 ${canvasCount}`);
record('只读边界提示可见', true);

await page.screenshot({ path: `${OUT}/pdf-1440.png`, fullPage: false });

/* ------------------------------------------------------------------ */
/* 5) 390px 移动端                                                      */
/* ------------------------------------------------------------------ */
await page.setViewportSize({ width: 390, height: 844 });
await page.goto(BASE, { waitUntil: 'networkidle' });
record('390 · 首页无横向溢出', await overflowOk());

await page.getByRole('button', { name: '标准空表与避坑指南' }).first().click();
await page.getByRole('dialog', { name: '标准空表与避坑指南' }).waitFor();
await page.waitForTimeout(300);
record('390 · 空表与避坑指南弹窗无横向溢出', await overflowOk());
await page.screenshot({ path: `${OUT}/hub-390.png` });
await page.getByRole('button', { name: '关闭标准空表与避坑指南' }).click();

await page.getByRole('button', { name: /^(学生自查|自查)$/ }).click();
await page.waitForTimeout(300);
record('390 · 学生自查空状态无横向溢出', await overflowOk());

await page.getByRole('button', { name: /一键载入典型翻车样表/ }).click();
await page.locator('section[aria-label="文档表格预览"]').waitFor();
await page.waitForTimeout(600);
record('390 · 单人预览无横向溢出', await overflowOk());

await page.getByRole('button', { name: /^(班委批审|班委)$/ }).click();
await page.getByRole('button', { name: /一键载入全班/ }).click();
await page.getByRole('heading', { name: '全班成员核验明细' }).waitFor();
await page.waitForTimeout(800);
record('390 · 班委大盘无横向溢出', await overflowOk());
await page.screenshot({ path: `${OUT}/batch-390.png` });

await page.getByRole('button', { name: /^(学工部工作台|学工部)$/ }).click();
await page.waitForTimeout(400);
record('390 · 学工部工作台无横向溢出', await overflowOk());

await page.locator('input[type="file"]').first().setInputFiles(pdfPath);
await page.waitForTimeout(600);
record('390 · 学工部批量终审无横向溢出', await overflowOk());

/* ------------------------------------------------------------------ */
await browser.close();

record('控制台零 error / warning', consoleIssues.length === 0, consoleIssues.slice(0, 5).join(' | '));

const failed = results.filter((item) => !item.ok);
writeFileSync(`${OUT}/report.json`, JSON.stringify({ results, consoleIssues }, null, 2));
console.log(`\n${results.length - failed.length}/${results.length} 通过`);
if (failed.length > 0) process.exitCode = 1;
