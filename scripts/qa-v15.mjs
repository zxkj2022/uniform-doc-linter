/**
 * v1.5 全端验收脚本（Playwright）.
 * 覆盖：标准空表与避坑指南、专属链接二维码与通知卡片、隐私打码、PDF 只读复核，
 * 以及 1440px / 390px 下的横向溢出与控制台零报错。
 */
import { chromium } from 'playwright';
import { tsImport } from 'tsx/esm/api';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';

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
const noticeRequests = [];
const unexpectedRequests = [];
context.on('request', (request) => {
  const url = new URL(request.url());
  if (url.pathname.includes('/notice-library/')) noticeRequests.push(decodeURIComponent(url.pathname));
  if (url.protocol.startsWith('http') && (url.origin !== new URL(BASE).origin || request.method() !== 'GET')) unexpectedRequests.push(url.pathname);
});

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
const studentDemo = page.getByRole('button', { name: '载入 60→100 演示样表', exact: true });
await studentDemo.waitFor();
record('「用此场景开始质检」直达工作台', await studentDemo.isVisible());
const cards = await page.getByRole('list', { name: '推荐演示样表' }).getByRole('button').allInnerTexts();
const cardDetails = [
  ['典型翻车', '4 类问题', '命名 / 民族 / 面貌 / 出生年月', '新建 Word 文档.docx', '载入 60→100 演示样表'],
  ['隐形雷区', '3 类问题', '占位废话 / 证件照 / 勾选框', '2024010108-苏念安-家庭经济困难认定表.docx'],
  ['净表综合', '7 类问题', '修订批注清理', '2024010110-裴知微-评优评先申请表.docx'],
  ['盲审脱敏', '3 类问题', '论文盲审脱敏', '毕业论文盲审表-送审版.docx'],
];
record('4 张推荐样表卡保留标题、问题数、说明和文件名', cards.length === 4 &&
  cardDetails.every((details, i) => details.every((text) => cards[i].includes(text))));

/* ------------------------------------------------------------------ */
/* 2) 学工部专属链接 · 真实二维码 + 通知卡片                            */
/* ------------------------------------------------------------------ */
await page.getByRole('button', { name: '学工部工作台' }).click();
await page.getByRole('heading', { name: '第二步 · 生成本院专属自查链接' }).waitFor();
const desktopSize = page.viewportSize();
await page.setViewportSize({ width: 390, height: 844 });
const finalReview = page.getByRole('region', { name: '院级批量终审' });
const actions = finalReview.getByRole('button', { name: '选择材料 / .zip' }).locator('..').getByRole('button');
const actionRects = await actions.evaluateAll(nodes => nodes.map(el => el.getBoundingClientRect().toJSON()));
record('390px 步骤三按钮等宽且高度达标，页面无横向溢出', actionRects.length === 4 &&
  actionRects.every(rect => rect.height >= 42 && rect.width === actionRects[0].width && rect.left >= 0 && rect.right <= 390) &&
  await page.evaluate(() => document.documentElement.scrollWidth <= innerWidth), actionRects.map(rect => `${rect.width}×${rect.height}`).join(' '));
await page.setViewportSize(desktopSize);
const shareActions = page.getByRole('group', { name: '分享专属链接' });
const generate = shareActions.getByRole('button', { name: '生成本院专属自查链接', exact: true });
const regenerate = shareActions.getByRole('button', { name: '重新生成', exact: true });
const copyLink = shareActions.getByRole('button', { name: '复制专属链接', exact: true });
await page.getByLabel('学院 / 学工办名称（可选，会显示在学生端顶部提示条）').fill('机电学院学工办');
await generate.click();

const qr = page.getByAltText('本院专属自查链接二维码');
await qr.waitFor({ timeout: 15000 });
const qrSrc = await qr.getAttribute('src');
const qrIsSvg = !!qrSrc && qrSrc.startsWith('data:image/svg+xml');
const qrLen = qrSrc ? qrSrc.length : 0;
record('真实 SVG 二维码渲染', qrIsSvg && qrLen > 3000, `data URL ${qrLen} 字符`);

record('生成后显示重新生成和复制专属链接', await generate.isHidden() && await regenerate.isVisible() && await copyLink.isVisible());
await regenerate.click();
const [cardDownload] = await Promise.all([
  page.waitForEvent('download'),
  shareActions.getByRole('button', { name: '下载通知卡片 (.png)' }).click(),
]);
const cardName = cardDownload.suggestedFilename();
await cardDownload.saveAs(`${OUT}/${cardName}`);
record('下载通知卡片 .png', cardName.endsWith('.png'), cardName);
await page.getByText(/已保存 .*\.png/).waitFor();

await copyLink.click();
await page.getByText('专属链接已复制到剪贴板').waitFor();
record('复制专属链接', true);

/* 2b) 通知原件、截图降级、教师确认、官方通知库和两端透传 */
const notices = JSON.parse(readFileSync('public/notice-library/notices_manifest.json', 'utf8')).notices;
const noticeTabs = page.getByRole('tablist', { name: '通知输入方式' });
const fileTab = noticeTabs.getByRole('tab', { name: '粘贴 / 上传通知', exact: true });
const ocrTab = noticeTabs.getByRole('tab', { name: '截图离线 OCR', exact: true });
const samplesTab = noticeTabs.getByRole('tab', { name: '26 份官方样例库', exact: true });
const official = page.locator('#official-sample');
const noticeText = page.locator('#affairs-notice');
const input = page.locator('#notice-file');
const selected = page.locator('[aria-label="通知要点确认"]');
const reminders = (group) => selected.locator(`section[aria-label="${group}"] textarea`).evaluateAll((nodes) => nodes.map((n) => n.value));
const imagePreview = page.getByAltText('通知截图预览');
const fallback = page.getByText(/微信.*提取文字/);
record('学工部 3 个通知输入标签，默认粘贴 / 上传通知', await noticeTabs.getByRole('tab').count() === 3 &&
  await fileTab.getAttribute('aria-selected') === 'true' && await ocrTab.isVisible() && await samplesTab.isVisible());
await samplesTab.click();
await official.locator('optgroup option').first().waitFor({ state: 'attached' });
record('9 场景、26 份官方通知初始只请求目录', (await official.locator('optgroup').count()) === 9 &&
  (await official.locator('optgroup option').count()) === 26 && noticeRequests.length === 1 && noticeRequests[0].endsWith('/notices_manifest.json'));
await fileTab.click();
await input.setInputFiles({ name: '文本.txt', mimeType: 'text/plain', buffer: Buffer.from('申请时间：10月8日。出生年月统一用YYYY年MM月。') });
await selected.getByText(/校对提醒/).waitFor();
record('本地 TXT 导入并编译', (await reminders('关键时间节点')).includes('申请时间：10月8日') && (await noticeText.inputValue()).includes('YYYY年MM月'));
const jiangsu = notices.findIndex((entry) => entry.filename.startsWith('江苏省教育厅_'));
await input.setInputFiles('tests/fixtures/official-notices/' + notices[jiangsu].arcname);
await page.waitForFunction(() => document.querySelector('#affairs-notice')?.value.includes('国家奖学金'));
record('浏览器本地 PDF 原件触发编译', (await reminders('关键时间节点')).some((v) => v.includes('10月26日')));
await input.setInputFiles('tests/fixtures/机电评选通知.docx');
await page.waitForFunction(() => document.querySelector('#affairs-notice')?.value.includes('班级评审情况表'));
record('本地 DOCX 还原两组装袋顺序', (await reminders('纸质材料与装袋顺序')).length === 10);
const image = await page.getByTestId('notice-dropzone').screenshot();
await ocrTab.click();
await page.locator('#notice-image').setInputFiles({ name: '通知.png', mimeType: 'image/png', buffer: image });
await imagePreview.waitFor();
const visionToggle = page.locator('[aria-controls="notice-vision-config"]');
const localAction = page.locator('#notice-local-ocr');
record('截图默认本地 OCR，外部视觉接口折叠', await localAction.isEnabled() && await page.locator('#notice-vision-send').isHidden());
await visionToggle.click();
await fallback.waitFor();
await page.locator('#notice-vision-send').click();
record('未配置识图时只预览并提示改用本地识别', await fallback.isVisible() && unexpectedRequests.length === 0);
await page.getByRole('button', { name: '移除截图' }).click();
await context.grantPermissions(['clipboard-read', 'clipboard-write'], { origin: new URL(BASE).origin });
await fileTab.click();
await noticeText.focus();
await page.evaluate(async (bytes) => {
  const blob = new Blob([Uint8Array.from(bytes)], { type: 'image/png' });
  await navigator.clipboard.write([new ClipboardItem({ 'image/png': blob })]);
}, [...image]);
await page.keyboard.press('Control+v');
await imagePreview.waitFor();
const localPreview = await ocrTab.getAttribute('aria-selected') === 'true' && await localAction.isEnabled() && await fallback.isHidden();
await fileTab.click();
record('Ctrl+V 截图保留原文且仍然仅本地预览', localPreview && (await noticeText.inputValue()).includes('班级评审情况表'));
await ocrTab.click();
await visionToggle.click();
await page.locator('#notice-vision-apiKey').fill('session-only-example');
record('识图配置仅保存在当前会话，未点发送无外部请求', await page.evaluate(() =>
  sessionStorage.getItem('uniform.notice.vision')?.includes('session-only-example') && !localStorage.getItem('uniform.notice.vision')) && !unexpectedRequests.length);
await page.locator('#notice-vision-apiKey').fill('');
await page.getByRole('button', { name: '移除截图' }).click();

async function checkSharedNotice(label, scenario, expected, omitted) {
  await generate.click();
  await regenerate.waitFor();
  await copyLink.waitFor();
  const url = await page.locator('#affairs-share-url').inputValue();
  const student = await context.newPage();
  student.setDefaultTimeout(10000);
  student.on('pageerror', (e) => consoleIssues.push(e.message));
  await student.setViewportSize({ width: 390, height: 844 });
  await student.goto(url);
  const toggle = student.locator('[aria-controls="notice-checklist"]');
  const list = student.locator('#notice-checklist');
  await student.getByText(`已自动应用「${label}」发布的专属检查标准`).waitFor();
  const standard = await student.locator('[aria-controls="scenario-pick-list"]').innerText();
  record(`${label} · 学生端专属横幅、场景预设、链接长度与默认收起`, url.includes('#rule=') && Buffer.byteLength(url) <= 1850 &&
    standard.includes(scenario) && await toggle.isVisible() && await list.isHidden(), standard);
  await toggle.click();
  const text = await list.innerText();
  const first = list.getByRole('checkbox').first();
  await first.check();
  await toggle.click();
  await toggle.click();
  record(`${label} · 展开后逐项打钩、保留勾选且无横向溢出`, expected.every((term) => text.includes(term)) &&
    (!omitted || !text.includes(omitted)) && await first.isChecked() && await student.evaluate(() => document.documentElement.scrollWidth <= innerWidth));
  await student.locator('header').getByRole('button', { name: /^班委/ }).click();
  if (await list.isHidden()) await toggle.click();
  record(`${label} · 班委端清单一致`, await list.isVisible() && await list.innerText() === text);
  await student.close();
  await page.bringToFront();
}

await samplesTab.click();
await page.getByRole('button', { name: '载入真实评选通知样例（励志/助学金）' }).click();
await selected.getByText(/校对提醒/).waitFor();
record('载入评选通知后仍停在样例库', await samplesTab.getAttribute('aria-selected') === 'true' && await official.isVisible());
const dates = (await reminders('关键时间节点')).join();
const paper = await reminders('纸质材料与装袋顺序');
record('脱敏评选通知 · 四维编译、申请签名与两套交付要求', await page.getByRole('heading', { name: '格式规范' }).isVisible() &&
  ['10月16日', '10月17日', '10月22日', '10月23日'].every((date) => dates.includes(date)) &&
  (await reminders('申报资格红线')).join().includes('前30%') && paper.length === 10 && paper[1].includes('一式两份') &&
  paper[5].startsWith('励志 6.') && paper[6].startsWith('助学金 1.') && (await reminders('电子版材料')).join().includes('以班级名称命名'));
await selected.getByLabel('关键时间节点第 1 项', { exact: true }).fill('申请时间：10月16日中午');
await selected.getByLabel('分享申报资格红线第 2 项').uncheck();
await checkSharedNotice('机电学院', '奖助学金申请表', ['申请时间：10月16日中午', '10月22日', '10月23日', '前30%', '一式两份', '励志 6.', '助学金 4.', '以班级名称命名'], '无挂科');
await samplesTab.click();
await official.selectOption(String(jiangsu));
await page.waitForFunction(() => document.querySelector('#affairs-college')?.value === '江苏省教育厅');
record('选中江苏省教育厅通知后仍停在样例库', await samplesTab.getAttribute('aria-selected') === 'true' &&
  await official.isVisible() && await official.inputValue() === String(jiangsu));
await fileTab.click();
const originalText = readFileSync('public/notice-library/' + notices[jiangsu].txt_arcname, 'utf8');
record('官方通知按需加载仅一份 TXT、自动填入并编译', noticeRequests.length === 2 && noticeRequests[1].endsWith(notices[jiangsu].txt_arcname) &&
  (await noticeText.inputValue()) === originalText.replace(/\r\n?/g, '\n') && (await reminders('关键时间节点')).join().includes('10月26日') &&
  (await reminders('申报资格红线')).length > 0 && (await reminders('电子版材料')).length > 0 && await page.locator('#affairs-share-url').isHidden());
await checkSharedNotice('江苏省教育厅', '奖助学金申请表', ['10月26日', '二年级及以上', '纸质材料与装袋顺序', '电子版材料']);
const clearSample = page.getByRole('button', { name: '清除当前样例' });
const firstDate = selected.getByLabel('关键时间节点第 1 项', { exact: true });
const shareFirst = selected.getByLabel('分享关键时间节点第 1 项', { exact: true });
await firstDate.fill('申请时间：10月26日上午');
await shareFirst.uncheck();
await page.getByRole('button', { name: '学生自查' }).click();
await noticeTabs.waitFor({ state: 'detached' });
await official.waitFor({ state: 'detached' });
await page.getByRole('button', { name: '学工部工作台' }).click();
await samplesTab.click();
await clearSample.waitFor();
const sampleRestored = await official.inputValue() === String(jiangsu) && (await clearSample.locator('..').innerText()).includes('江苏省教育厅');
await fileTab.click();
record('返回工作台保留官方样例、原文、编辑和勾选，并取消拉伸手柄', sampleRestored &&
  await noticeText.inputValue() === originalText.replace(/\r\n?/g, '\n') && await firstDate.inputValue() === '申请时间：10月26日上午' &&
  !(await shareFirst.isChecked()) && await firstDate.evaluate(el => getComputedStyle(el).resize === 'none'));
await samplesTab.click();
await clearSample.click();
const sampleCleared = await official.inputValue() === '' && await clearSample.isHidden();
await fileTab.click();
record('清除样例同步清空原文、选择和提醒', sampleCleared && await noticeText.inputValue() === '' && await selected.isHidden());
await noticeText.fill('出生日期统一使用 YYYY.MM 格式。申请理由不少于 327 字。表格严禁跨页。申请时间：10月8日。');
const formatChecks = page.getByRole('list', { name: '格式变更' }).getByRole('checkbox');
record('格式规范排除相同日期，仅展示两条真实变更', await formatChecks.count() === 2 &&
  await page.getByRole('list', { name: '格式变更' }).getByText('日期格式').count() === 0);
await formatChecks.last().uncheck();
await page.getByRole('button', { name: '学生自查' }).click();
await noticeTabs.waitFor({ state: 'detached' });
await official.waitFor({ state: 'detached' });
await page.getByRole('button', { name: '学工部工作台' }).click();
await formatChecks.first().waitFor();
record('切换工作台保留编译结果和规则勾选', await formatChecks.count() === 2 && await formatChecks.first().isChecked() && !(await formatChecks.last().isChecked()));
await page.getByRole('button', { name: /写入本院标准/ }).click();
record('确认计数与勾选的真实格式变更一致', await page.getByText(/已确认 1 条格式规则和/).isVisible());
const sjtu = notices.findIndex((entry) => entry.filename.startsWith('上海交通大学计算机学院_'));
await samplesTab.click();
await official.selectOption(String(sjtu));
await page.waitForFunction(() => document.querySelector('#affairs-college')?.value === '上海交通大学计算机学院');
record('切换官方通知后下拉框与胶囊同步', await samplesTab.getAttribute('aria-selected') === 'true' && await official.isVisible() &&
  await official.inputValue() === String(sjtu) && (await clearSample.locator('..').innerText()).includes('上海交通大学计算机学院'));
await checkSharedNotice('上海交通大学计算机学院', '评优评先申报表', ['班会时间：10月20日至10月23日', '无挂科']);
const fetched = await Promise.all(notices.map(async ({ txt_arcname }) => {
  const path = 'notice-library/' + txt_arcname.split('/').map(encodeURIComponent).join('/');
  const response = await context.request.get(new URL(path, BASE).href);
  return response.status() === 200 && (await response.body()).equals(readFileSync('public/notice-library/' + txt_arcname));
}));
record('26 个通知中文 URL 均返回 200 且逐字节相同，导入和分享无上传', fetched.every(Boolean) && unexpectedRequests.length === 0, unexpectedRequests.join(', '));

/* ------------------------------------------------------------------ */
/* 3) 隐私打码                                                          */
/* ------------------------------------------------------------------ */
await page.getByRole('button', { name: '班委批审' }).click();
// 与 App.tsx 的 buildDemoRawFiles 同源，旧 9 份样本走真实多文件上传。
const { generateAllDemoSamples, generateV151CrossFileDemoFiles, CLASS_DEMO_ROSTER } =
  await tsImport('../src/core/demoGenerator.ts', import.meta.url);
const [samples, crossFile] = await Promise.all([generateAllDemoSamples(), generateV151CrossFileDemoFiles()]);
const batchUploads = [...samples.map(({ fileName, bytes }) => ({ name: fileName, bytes })), ...crossFile]
  .map(({ name, bytes }) => ({
    name, mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document', buffer: Buffer.from(bytes),
  }));
await page.locator('input[type="file"][aria-label="选择批审材料"][multiple]').setInputFiles(batchUploads);
const batchBoard = page.getByRole('region', { name: '全班质检大盘' });
const members = page.getByRole('region', { name: '全班成员核验明细' });
const memberRows = members.getByRole('listitem');
await members.getByRole('heading', { name: '全班成员核验明细' }).waitFor();
await page.waitForTimeout(800);
await memberRows.first().waitFor();

const beforeText = await members.innerText();
record('批审多选上传 7 份基础样表和 2 份跨文件样表', samples.length === 7 && crossFile.length === 2 &&
  await memberRows.count() === 9 && batchUploads.every(({ name }) => beforeText.includes(name)));
const hasRealNameBefore = /陆知行|林清扬|周予安|陈知夏/.test(beforeText);
record('打码前显示真实姓名', hasRealNameBefore);

await batchBoard.getByRole('button', { name: '隐私打码', exact: true }).click();
const batchMasked = batchBoard.getByRole('button', { name: '打码中', exact: true });
await batchMasked.waitFor();
record('打码按钮已进入开启状态', await batchMasked.getAttribute('aria-pressed') === 'true');
await page.waitForTimeout(400);
const maskedText = await members.innerText();
const stillHasRealName = /陆知行|林清扬|周予安|陈知夏/.test(maskedText);
const hasStars = /\*\*/.test(maskedText);
record('开启后班委大盘敏感信息实时脱敏', !stillHasRealName && hasStars, `含星号 ${hasStars}`);

await batchMasked.click();
await page.waitForTimeout(400);
const restoredText = await members.innerText();
record('关闭后立刻还原', /陆知行|林清扬|周予安|陈知夏/.test(restoredText));

/* 单人预览打码 */
await page.getByRole('button', { name: '学生自查' }).click();
await studentDemo.click();
await page.locator('section[aria-label="文档表格预览"]').waitFor();
await page.waitForTimeout(800);
const singleBefore = await page.locator('section[aria-label="文档表格预览"]').innerText();
const toolbar = page.getByRole('group', { name: '文档工具栏' });
const documentTools = toolbar.locator('#document-tools');
const singleMask = documentTools.getByRole('button', { name: '隐私打码', exact: true });
await singleMask.click();
await page.waitForTimeout(500);
const singleMasked = await page.locator('section[aria-label="文档表格预览"]').innerText();
record('单人预览打码生效', singleMasked !== singleBefore && /\*/.test(singleMasked));
await documentTools.getByRole('button', { name: '打码中', exact: true }).click();
await page.waitForTimeout(400);
const singleRestored = await page.locator('section[aria-label="文档表格预览"]').innerText();
record('单人预览关闭后还原', singleRestored === singleBefore);

/* ------------------------------------------------------------------ */
/* 4) PDF 终稿只读复核                                                  */
/* ------------------------------------------------------------------ */
await toolbar.getByRole('button', { name: '更换文件', exact: true }).click();
await page.waitForTimeout(300);
const pdfPath = `${OUT}/2024010101-陆知行-国家奖学金申请表.pdf`;
writeFileSync(pdfPath, PDF_2PAGES);

await page.getByLabel('选择自查文件', { exact: true }).setInputFiles(pdfPath);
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

const mobileNav = page.getByRole('navigation', { name: '主导航' });
await mobileNav.getByRole('button', { name: /^(学生自查|自查)$/ }).click();
await page.waitForTimeout(300);
record('390 · 学生自查空状态无横向溢出', await overflowOk());

await studentDemo.click();
await page.locator('section[aria-label="文档表格预览"]').waitFor();
await page.waitForTimeout(600);
record('390 · 单人预览无横向溢出', await overflowOk());

const moreTools = toolbar.getByRole('button', { name: '更多工具', exact: true });
record('390 · 次要工具默认收起，修复和导出可见', await moreTools.getAttribute('aria-expanded') === 'false' &&
  await documentTools.isHidden() && await toolbar.getByRole('button', { name: '一键无损修复' }).isVisible() &&
  await toolbar.getByRole('button', { name: '导出 .docx' }).isVisible());
await moreTools.click();
record('390 · 更多工具内可见隐私打码和撤销、重做，无横向溢出', await moreTools.getAttribute('aria-expanded') === 'true' &&
  await singleMask.isVisible() && await documentTools.getByRole('button', { name: /^撤销上一步/ }).isVisible() &&
  await documentTools.getByRole('button', { name: /^重做上一步/ }).isVisible() && await overflowOk());
await moreTools.click();

await mobileNav.getByRole('button', { name: /^(班委批审|班委)$/ }).click();
const classDemo = page.getByRole('button', { name: '载入模拟全班样表包（7 份材料含花名册）', exact: true });
await classDemo.waitFor();
record('390 · 班委仅保留全班样表包入口', await page.getByRole('button', { name: /载入.*样表/ }).count() === 1 &&
  await page.getByRole('list', { name: '推荐演示样表' }).count() === 0);
await classDemo.click();
await members.getByRole('heading', { name: '全班成员核验明细' }).waitFor();
await page.waitForTimeout(800);
await memberRows.first().waitFor();
const roster = page.locator('#roster-paste');
record('390 · 7 份材料默认打开花名册对账，8 人名单中仅赵文博缺交', await memberRows.count() === 7 &&
  await page.getByRole('tab', { name: /^花名册对账/, selected: true }).isVisible() && await roster.isVisible() &&
  await roster.inputValue() === CLASS_DEMO_ROSTER && await batchBoard.getByText('已交 7 / 8 人 · 缺交 1 人').isVisible() &&
  await page.getByRole('region', { name: '批审工具箱' }).getByRole('listitem').filter({ hasText: '赵文博' }).isVisible());
record('390 · 班委大盘无横向溢出', await overflowOk());
await page.screenshot({ path: `${OUT}/batch-390.png` });

await mobileNav.getByRole('button', { name: /^(学工部工作台|学工部)$/ }).click();
await page.waitForTimeout(400);
record('390 · 学工部工作台无横向溢出', await overflowOk());

await finalReview.locator('input[type="file"][multiple]').setInputFiles(pdfPath);
await page.waitForTimeout(600);
await finalReview.getByRole('heading', { name: '终审明细' }).waitFor();
record('390 · 学工部批量终审无横向溢出', await overflowOk());

/* ------------------------------------------------------------------ */
await browser.close();

record('控制台零 error / warning', consoleIssues.length === 0, consoleIssues.slice(0, 5).join(' | '));

const failed = results.filter((item) => !item.ok);
writeFileSync(`${OUT}/report.json`, JSON.stringify({ results, consoleIssues }, null, 2));
console.log(`\n${results.length - failed.length}/${results.length} 通过`);
if (failed.length > 0) process.exitCode = 1;
