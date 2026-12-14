// node --import tsx scripts/qa-lifecycle.mjs （先启动生产预览）
import assert from 'node:assert/strict';
import { mkdir, readFile, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import JSZip from 'jszip';
import { chromium } from 'playwright';
import { CLASS_DEMO_ROSTER, generateDemoSample } from '../src/core/demoGenerator.ts';

const base = process.env.BASE_URL ?? 'http://127.0.0.1:4173/';
const output = process.env.QA_OUTPUT;
if (output) await mkdir(output, { recursive: true });
const browser = await chromium.launch({ executablePath: process.env.CHROME });
const context = await browser.newContext({ viewport: { width: 1440, height: 900 }, permissions: ['clipboard-read', 'clipboard-write'] });
const unexpected = [];
const ocrWorkers = [];
let rosterOcr = false;
context.on('request', request => {
  const url = new URL(request.url());
  if (!url.protocol.startsWith('http')) return;
  if (request.method() !== 'GET' || url.origin !== new URL(base).origin || request.postData() ||
    /叶清禾|001234567890|430626200509010397|唐小禾/.test(decodeURIComponent(url.href)) ||
    (!rosterOcr && /localocr|ocr[./-]|ocrworker|\.onnx|\.wasm|\/ort[-.]/i.test(url.href))) {
    unexpected.push(request.url());
  }
});
const page = await context.newPage();
page.setDefaultTimeout(12000);
page.on('pageerror', e => unexpected.push(e.message));
page.on('worker', worker => {
  if (rosterOcr && /ocr\.worker/.test(worker.url())) ocrWorkers.push(worker.url());
  else unexpected.push(worker.url());
});
const button = name => page.getByRole('button', { name, exact: typeof name === 'string' });
async function download(label, expected) {
  const ready = page.waitForEvent('download');
  await button(label).click();
  const item = await ready;
  if (expected) assert.equal(item.suggestedFilename(), expected);
  return readFile(await item.path());
}
async function open(role) {
  await page.goto(base);
  await page.getByRole('navigation', { name: '主导航' }).getByText(role, { exact: true }).click();
}
async function fits() {
  assert(await page.evaluate(() => document.documentElement.scrollWidth <= innerWidth + 1));
}

try {
  await open('班委批审');
  const demoPack = button('载入模拟全班样表包（7 份材料含花名册）');
  await page.setViewportSize({ width: 390, height: 844 });
  await demoPack.waitFor();
  await fits();
  await demoPack.click();
  const members = page.getByRole('region', { name: '全班成员核验明细' });
  const rows = members.getByRole('listitem');
  await members.getByText(/林清扬/).first().waitFor();
  await page.getByRole('listitem').filter({ hasText: '赵文博' }).first().waitFor();
  assert.equal(await page.locator('#roster-paste').inputValue(), CLASS_DEMO_ROSTER);
  assert.equal(await rows.count(), 7);
  const flagged = rows.filter({ hasText: '已通过 · 需复核' });
  assert.equal(await flagged.count(), 2);
  for (const name of ['林清扬', '周予安']) {
    const summary = await flagged.filter({ hasText: name }).innerText();
    assert.match(summary, /长文与其他同学有重合，请核对/);
    assert.doesNotMatch(summary, /文件名符合命名规范/);
  }
  const damaged = rows.filter({ hasText: '李明轩' });
  await damaged.getByText('2024010107', { exact: true }).waitFor();
  assert.match(await damaged.innerText(), /文件格式损坏/);
  assert.doesNotMatch(await members.innerText(), /INVALID_OOXML_ARCHIVE|FAKE_DOCX_FORMAT/);
  const skipped = button('已静默过滤 1 个临时/系统文件');
  await skipped.focus();
  const tooltip = page.getByRole('tooltip');
  assert.equal(await tooltip.innerText(), '~$陆知行-奖学金申请表.docx');
  await skipped.click();
  await page.mouse.move(1, 1);
  assert(await tooltip.isVisible());
  await page.keyboard.press('Escape');
  await tooltip.waitFor({ state: 'hidden' });
  await page.locator('#roster-paste').fill(`${CLASS_DEMO_ROSTER}\n2024010109 林清扬\n2024010110 林清扬`);
  await button('一键复制催交文案').click();
  await button('已复制').waitFor();
  const mentions = await page.evaluate(() => navigator.clipboard.readText());
  assert.match(mentions, /@林清扬（学号尾号 0109） @林清扬（学号尾号 0110）/);
  assert.equal(await page.getByText(/已复制/).count(), 1);
  await button('一键复制催交文案').waitFor({ timeout: 3500 });
  await page.locator('#roster-paste').fill(CLASS_DEMO_ROSTER);
  const caliber = button('学院全称 · 1 份偏离主流「机电工程学院」');
  const similar = button(/林清扬 ↔ 周予安 · 相似度 (?:8[1-9]|9\d|100)%/);
  const drawer = page.getByRole('dialog', { name: '长文雷同对比' });
  await caliber.click();
  assert.equal(await caliber.getAttribute('aria-pressed'), 'true');
  assert.equal(await rows.count(), 1);
  assert.match(await rows.innerText(), /陆知行[\s\S]*学院全称待核对 · 机电学院/);
  await fits();
  await similar.press('Enter');
  await drawer.waitFor();
  await fits();
  const [upper, lower] = await drawer.getByRole('article').evaluateAll(nodes => nodes.map(n => n.getBoundingClientRect().toJSON()));
  assert(upper.width >= 345 && upper.width === lower.width && upper.bottom <= lower.top + 1);
  assert(await drawer.evaluate(el => el.scrollWidth <= el.clientWidth));
  assert.match(await drawer.innerText(), /学号尾号 \d{4}[\s\S]*\.docx/);
  const close = await button('关闭对比').boundingBox();
  assert.equal(close.width, 32);
  assert.equal(close.height, 32);
  await drawer.getByText('Esc').waitFor();
  await button('复制雷同核实提醒').click();
  assert.match(await page.evaluate(() => navigator.clipboard.readText()), /长文雷同[\s\S]*林清扬[\s\S]*周予安/);
  await page.keyboard.press('Escape');
  await drawer.waitFor({ state: 'hidden' });
  await page.setViewportSize({ width: 1440, height: 900 });
  await skipped.hover();
  await tooltip.waitFor();
  await button('复制学院全称纠偏提醒').click();
  const desktopToast = page.getByText('已复制口径纠偏提醒');
  await desktopToast.waitFor();
  assert(await desktopToast.evaluate(el => {
    const stack = el.closest('[role="status"]').getBoundingClientRect();
    return stack.top === document.querySelector('#app-header').getBoundingClientRect().bottom + 16 &&
      el.parentElement.getBoundingClientRect().right === innerWidth - 16;
  }));
  assert.match(await page.evaluate(() => navigator.clipboard.readText()), /@陆知行.*机电学院.*机电工程学院/);
  await similar.click();
  await drawer.waitFor();
  const columns = drawer.getByRole('article');
  assert.equal(await columns.count(), 2);
  assert.deepEqual(await columns.getByRole('heading').allInnerTexts(), ['林清扬', '周予安']);
  const [left, right] = await columns.evaluateAll(nodes => nodes.map(n => n.getBoundingClientRect().toJSON()));
  assert(left.right <= right.left + 1 && left.top === right.top);
  for (const column of await columns.all()) {
    assert.match(await column.innerText(), /申请理由/);
    assert((await column.locator('mark').allTextContents()).some(text => text.length > 30));
  }
  await button('关闭对比').click();
  await drawer.waitFor({ state: 'hidden' });
  assert(await similar.evaluate(node => node === document.activeElement));
  await button('隐私打码').click();
  await skipped.focus();
  assert.doesNotMatch(await tooltip.innerText(), /陆知行/);
  const perspective = page.locator('details[aria-label="班级横向透视"]');
  assert.doesNotMatch(await perspective.innerText(), /林清扬|周予安/);
  await perspective.getByRole('button', { name: /相似度/ }).click();
  await drawer.waitFor();
  assert.doesNotMatch(await drawer.innerText(), /林清扬|周予安/);
  await page.keyboard.press('Escape');
  await drawer.waitFor({ state: 'hidden' });
  await button('打码中').click();
  await perspective.locator('summary').click();
  assert(!await similar.isVisible());
  await perspective.locator('summary').click();
  await similar.waitFor();
  await fits();
  console.log('PASS 静默过滤清单、口径筛选与复制、移动端键盘关闭、桌面左右原文高亮');
  const rosterCount = label => page.getByText(label, { exact: true }).locator('..').locator('p').innerText();
  assert.equal(await rosterCount('已交且通过'), '2');
  assert.equal(await rosterCount('已交需修改'), '5');
  assert.equal(await rosterCount('未提交（缺交）'), '1');
  const archive = await JSZip.loadAsync(await download('一键代修打包 .zip', '规范归档.zip'));
  const docsInArchive = Object.keys(archive.files).filter(name => name.endsWith('.docx'));
  assert.equal(docsInArchive.length, 6);
  for (const [name, ethnic, birth] of [['2024010102-陆知行', '汉族', '2005.09'], ['2024010104-陈思远', '回族', '2004.11']]) {
    const doc = await JSZip.loadAsync(await archive.file(`${name}-国家奖学金申请表.docx`).async('nodebuffer'));
    const xml = await doc.file('word/document.xml').async('string');
    assert(xml.includes(ethnic) && xml.includes(birth));
  }
  await page.getByText('已无损代修并归档 6 份，仅剩 4 人需本人补填或补交').waitFor();
  await page.getByText('花名册对账', { exact: true }).click();
  assert.equal(await rosterCount('已交且通过'), '4');
  const summary = await download('导出汇总 .csv', '全班审核与上报汇总表.csv');
  assert.deepEqual(summary, await archive.file('全班审核与上报汇总表.csv').async('nodebuffer'));
  assert.equal(summary.toString('hex', 0, 3), 'efbbbf');
  assert.equal(summary.toString().trimEnd().split('\r\n').length, 8);
  assert.match(summary.toString(), /"=""110108200509151310"""/);
  assert.equal(summary.toString().match(/,64,100,3,通过,/g)?.length, 2);
  assert(!summary.toString().includes('~$'));
  assert.equal(await rows.count(), 1);
  await members.getByText(/当前筛选：/).waitFor();
  await members.getByRole('button', { name: '清除筛选' }).click();
  assert.equal(await members.getByText(/当前筛选：/).count(), 0);
  assert.equal(await rows.count(), 7);
  await page.getByText('群催改清单', { exact: true }).click();
  const preview = page.getByRole('region', { name: '批审工具箱' }).locator('pre');
  const required = await preview.innerText();
  assert.doesNotMatch(required, /口径校准|长文雷同|~\$/);
  await page.getByLabel('附上口径校准提醒').check();
  assert.match(await preview.innerText(), /【口径校准 · 请核对】/);
  assert.doesNotMatch(await preview.innerText(), /长文雷同/);
  await page.getByLabel('附上长文雷同提醒').check();
  await desktopToast.waitFor({ state: 'hidden' });
  await button('一键复制催改清单').click();
  await button('已复制').waitFor();
  assert.equal(await page.getByText(/已复制/).count(), 1);
  const combined = await page.evaluate(() => navigator.clipboard.readText());
  assert(combined.startsWith(required));
  assert.match(combined, /【口径校准 · 请核对】[\s\S]*【长文雷同 · 请核对】[\s\S]*统一模板内容可忽略/);
  assert.deepEqual(unexpected, []);
  console.log('PASS 模拟全班包 8 人 7 交，2 → 4 通过，复核代修 ZIP、7 行 CSV 和 18 位身份证文本保护');

  await open('班委批审');
  const testPack = new JSZip();
  const sample = await generateDemoSample(1);
  const conflict = await generateDemoSample(2);
  testPack.file(sample.fileName, sample.bytes).file(conflict.fileName, conflict.bytes).file('王小明.docx', 'bad');
  testPack.file('__MACOSX/._王小明.docx', 'junk').file('全班/~$未保存.docx', 'lock').file('全班/Thumbs.db', 'junk');
  await page.locator('input[accept=".docx,.doc,.pdf,.zip"]').setInputFiles({ name: '班级.zip', mimeType: 'application/zip', buffer: await testPack.generateAsync({ type: 'nodebuffer' }) });
  const csvName = '全班审核与上报汇总表.csv';
  const csvLabel = '导出汇总 .csv';
  const initial = await download(csvLabel, csvName);
  await page.getByText('已静默过滤 3 个临时/系统文件').waitFor();
  assert.equal(await rows.count(), 3);
  assert.doesNotMatch(initial.toString(), /__MACOSX|~\$|Thumbs\.db/);
  assert.equal(initial.toString('hex', 0, 3), 'efbbbf');
  assert.match(initial.toString(), /陆知行/);
  assert.match(initial.toString(), /"=""13711223344"""/);
  await page.getByText('花名册对账', { exact: true }).click();
  await button('截图导入').waitFor();
  await page.locator('#roster-paste').fill('2024010102 陆知行\n2024010103 周予安\n2024010105 唐小禾');
  const result = await JSZip.loadAsync(await download('一键代修打包 .zip', '规范归档.zip'));
  const csv = await result.file(csvName).async('nodebuffer');
  assert.match(csv.toString(), /,60,100,/);
  assert.match(csv.toString(), /,经济学院,经济学2401班,/);
  assert.deepEqual(await download(csvLabel, csvName), csv);
  const docs = Object.keys(result.files).filter(name => name.endsWith('.docx'));
  assert.equal(docs.length, 2);
  const repaired = await result.file(docs.find(name => name.includes('陆知行'))).async('nodebuffer');
  assert.match(await (await JSZip.loadAsync(repaired)).file('word/document.xml').async('string'), /汉族/);
  if (output) await writeFile(join(output, 'committee.docx'), repaired);
  await page.getByText('已无损代修并归档 2 份，仅剩 3 人需本人补填或补交').waitFor();
  await button('一键复制催改清单').click();
  await button('已复制').waitFor();
  assert.equal(await page.getByText(/已复制/).count(), 1);
  const reminder = await page.evaluate(() => navigator.clipboard.readText());
  for (const name of ['周予安', '王小明', '唐小禾']) assert(reminder.includes(name));
  assert(!reminder.includes('陆知行'));
  assert.deepEqual(unexpected, []);
  console.log('PASS 班委 ZIP、独立 CSV、修后汇总、战报及精简剪贴板，花名册未触发 OCR');

  await open('学生自查');
  await page.setViewportSize({ width: 390, height: 844 });
  await page.getByTitle('切换表格场景或查看本表检查标准').click();
  const rules = page.getByRole('dialog', { name: '本表检查标准' });
  const dates = rules.getByRole('tablist', { name: '日期写法' });
  await dates.scrollIntoViewIfNeeded();
  await fits();
  assert.equal(await dates.getByRole('tab').count(), 3);
  assert(await rules.locator('.thin-scroll').first().evaluate(node => node.scrollWidth <= node.clientWidth));
  assert(await dates.evaluate(node => node.scrollWidth <= node.clientWidth));
  await dates.getByRole('tab', { name: /YYYY-MM/ }).click();
  await button('关闭检查标准抽屉').click();
  await button('个人档案卡').click();
  const card = page.getByRole('dialog', { name: '个人档案卡' });
  await card.getByText('仅存本机浏览器，零上传').waitFor();
  assert.equal(await card.getByRole('textbox').count(), 11);
  assert.equal(await card.getByPlaceholder('YYYY-MM', { exact: true }).count(), 2);
  assert(await card.evaluate(node => {
    const box = node.getBoundingClientRect();
    const fields = [...node.querySelectorAll('input')].map(el => el.getBoundingClientRect());
    return box.bottom === innerHeight && box.width === innerWidth && fields.every((rect, i) =>
      rect.width > 340 && (!i || rect.top >= fields[i - 1].bottom));
  }));
  await fits();
  for (const [label, value] of Object.entries({ 姓名: '叶清禾', 学号: '001234567890', 身份证号: '430626200509010397', 学院: '外语学院', 性别: '女' })) {
    await card.getByLabel(label, { exact: true }).fill(value);
  }
  await button('保存本机档案').click();
  await card.waitFor({ state: 'hidden' });
  const mobileToast = page.getByText(/已保存 5 项基础信息到本机档案卡/);
  await mobileToast.waitFor();
  assert(await mobileToast.evaluate(el => {
    const box = el.closest('[role="status"]').getBoundingClientRect();
    return box.top === document.querySelector('#app-header').getBoundingClientRect().bottom + 16 && box.bottom < innerHeight / 2;
  }));
  await page.setViewportSize({ width: 1440, height: 900 });
  await open('学生自查');
  await button('个人档案卡').click();
  await card.waitFor();
  assert(await card.evaluate(node => {
    const [identity, academic] = [...node.querySelectorAll('fieldset')].map(group =>
      [...group.querySelectorAll('input')].map(input => input.getBoundingClientRect()));
    const paired = fields => fields.every((rect, i) => !(i % 2) || (rect.top === fields[i - 1].top && rect.left > fields[i - 1].right));
    return identity.length === 5 && academic.length === 6 && paired(identity) && paired(academic) && identity[4].width >= 2 * identity[0].width;
  }));
  await card.getByLabel('姓名', { exact: true }).fill('未保存');
  await card.getByRole('button', { name: '取消' }).click();
  await card.waitFor({ state: 'hidden' });
  await button(/标准空表与避坑指南/).click();
  await button('高校 / 省级标准空表').click();
  await page.getByRole('searchbox').fill('东华理工大学');
  await page.getByRole('listitem').filter({ hasText: '毕业实习鉴定表' }).getByRole('button', { name: '载入自查' }).click();
  const prefill = button('一键无损预填基础信息（可撤销）');
  const cell = page.locator('td[data-prefilled]').filter({ hasText: '叶清禾' });
  await prefill.click();
  await cell.first().waitFor();
  await button(/撤销上一步/).click();
  await prefill.waitFor();
  assert.equal(await cell.count(), 0);
  await button(/重做上一步/).click();
  await cell.first().waitFor();
  await button('个人档案卡').click();
  await button('提取基础信息存为本机档案卡').click();
  const filled = await download('导出 .docx');
  const xml = await (await JSZip.loadAsync(filled)).file('word/document.xml').async('string');
  assert.match(xml, /叶清禾/);
  assert.match(xml, /001234567890/);
  const draftCount = await page.evaluate(() => new Promise((resolve, reject) => {
    const request = indexedDB.open('uniform-grid-local-drafts');
    request.onsuccess = () => {
      const db = request.result;
      const count = db.transaction('drafts').objectStore('drafts').count();
      count.onsuccess = () => { db.close(); resolve(count.result); };
      count.onerror = () => reject(count.error);
    };
    request.onerror = () => reject(request.error);
  }));
  assert.equal(draftCount, 0);
  if (output) await writeFile(join(output, 'student.docx'), filled);
  console.log('PASS 390px 本机档案、刷新载入、真实空表、预填标记、撤销、重做与下载');

  await page.getByTitle('切换表格场景或查看本表检查标准').click();
  const importNotice = button('导入通知生成标准');
  const fonts = rules.locator('section').filter({ hasText: '允许的字体' });
  await fonts.waitFor();
  assert.equal(await fonts.locator('span').count(), 5);
  await button('+ 更多字体').click();
  assert.ok(await fonts.locator('span').count() > 5);
  const compiler = page.getByRole('dialog', { name: '导入通知生成标准' });
  for (const dismiss of [
    () => page.keyboard.press('Escape'),
    () => button('关闭群通知规则编译器').click(),
    () => page.mouse.click(10, 10),
  ]) {
    await importNotice.click();
    await compiler.waitFor();
    await dismiss();
    await compiler.waitFor({ state: 'hidden' });
    await rules.waitFor();
    assert(await button('收起字体').isVisible());
  }
  await button('收起字体').click();
  assert.equal(await fonts.locator('span').count(), 5);
  await importNotice.click();
  const notice = '外语学院评选通知\n文件命名：学号-姓名。出生年月统一写成 YYYY.MM。\n10月19日17:00前提交。专业排名前10%，无挂科。\n纸质材料：申请表、成绩单。\n电子版材料：申请表、汇总表。';
  await page.locator('#notice-file').setInputFiles({ name: '通知.txt', mimeType: 'text/plain', buffer: Buffer.from(notice) });
  await page.getByRole('region', { name: '编译结果' }).locator('li').filter({ hasText: /日期格式.*YYYY\.MM/ }).first().waitFor();
  await button('应用本院标准与清单').click();
  await page.getByText(/已自动应用「外语学院」/).waitFor();
  await button('查看本院通知要点与装袋清单').click();
  const list = page.locator('#notice-checklist');
  for (const title of ['关键时间节点', '申报资格红线', '纸质材料与装袋顺序', '电子版材料']) {
    await list.getByRole('heading', { name: title }).waitFor();
  }
  await list.getByText('无挂科').click();
  assert.equal(await list.locator('input:checked').count(), 1);
  await fits();
  await open('学生自查');
  await page.locator('input[accept=".docx,.doc,.pdf"]').setInputFiles('public/template-library/04_入党推优/苏州大学_团组织推优审核表.docx');
  await prefill.click();
  await cell.first().waitFor();
  await button('个人档案卡').click();
  await button('清空本机档案').click();
  await card.waitFor({ state: 'hidden' });
  assert.equal(await page.evaluate(() => localStorage.getItem('uniform.student-profile.v1')), null);
  assert.deepEqual(unexpected, []);
  console.log('PASS 通知导入、规则横幅与四维清单、自备表预填、清空档案，零 OCR 请求和上传');

  await open('学生自查');
  await button('个人档案卡').click();
  await button('填入演示档案（陆知行）').click();
  assert.equal(await card.getByRole('textbox').evaluateAll(inputs => inputs.filter(input => input.value.trim()).length), 11);
  assert.equal(await card.getByLabel('姓名', { exact: true }).inputValue(), '陆知行');
  assert.equal(await page.evaluate(() => localStorage.getItem('uniform.student-profile.v1')), null);
  await button('保存本机档案').click();
  await card.waitFor({ state: 'hidden' });
  await page.locator('input[accept=".docx,.doc,.pdf"]').setInputFiles('public/template-library/06_毕业实习与大创/东华理工大学_毕业实习鉴定表.docx');
  await prefill.click();
  const details = button('查看本次逐格改动明细（2 处）');
  const changedCells = page.locator('#edit-diff-body li');
  await details.waitFor();
  assert.equal(await details.getAttribute('aria-expanded'), 'false');
  await details.click();
  const changes = await changedCells.allTextContents();
  assert.equal(changes.length, 2);
  assert.match(changes[0], /档案预填.*姓名.*原文：（空）→写回：陆知行/);
  assert.match(changes[1], /学号.*原文：（空）→写回：2024010102/);
  await page.setViewportSize({ width: 390, height: 844 });
  await fits();
  await page.setViewportSize({ width: 1440, height: 900 });
  await button(/撤销上一步/).click();
  await prefill.waitFor();
  assert.equal(await details.count(), 0);
  assert.equal(await page.locator('td[data-prefilled]').count(), 0);
  await button(/重做上一步/).click();
  await details.click();
  assert.deepEqual(await changedCells.allTextContents(), changes);
  await page.locator('td[data-prefilled]').filter({ hasText: '陆知行' }).first().waitFor();
  assert.deepEqual(unexpected, []);
  console.log('PASS 演示档案仅保存后生效，真实空表逐格明细展开、撤销和重做');

  await open('班委批审');
  await page.locator('input[accept=".docx,.doc,.pdf,.zip"]').setInputFiles({ name: sample.fileName, mimeType: 'application/octet-stream', buffer: Buffer.from(sample.bytes) });
  await page.getByText('花名册对账', { exact: true }).click();
  const roster = page.locator('#roster-paste');
  await roster.waitFor();
  const png = await page.evaluate(() => {
    const canvas = document.createElement('canvas');
    canvas.width = 900;
    canvas.height = 280;
    const ctx = canvas.getContext('2d');
    ctx.fillStyle = 'white';
    ctx.fillRect(0, 0, canvas.width, canvas.height);
    ctx.fillStyle = 'black';
    ctx.font = '34px "Noto Sans CJK SC", sans-serif';
    const lines = [['序号', '学号', '姓名', '性别'], ['1', '2024010102', '陆知行', '男'], ['2', '2024010105', '唐小禾', '女']];
    lines.forEach((row, i) => row.forEach((value, j) => ctx.fillText(value, [50, 220, 510, 740][j], 65 + 78 * i)));
    return canvas.toDataURL().split(',')[1];
  });
  assert.deepEqual(unexpected, []);
  rosterOcr = true;
  await page.getByLabel('花名册截图').setInputFiles({ name: '名单.png', mimeType: 'image/png', buffer: Buffer.from(png, 'base64') });
  const done = page.getByText(/已本地识别并比对/);
  await done.waitFor({ timeout: 120000 });
  const text = await roster.inputValue();
  assert.equal(text, '2024010102 陆知行\n2024010105 唐小禾');
  await page.getByRole('listitem').filter({ hasText: '唐小禾' }).first().waitFor();
  await context.setOffline(true);
  await roster.fill('');
  await page.evaluate(async png => {
    const blob = await (await fetch(`data:image/png;base64,${png}`)).blob();
    await navigator.clipboard.write([new ClipboardItem({ 'image/png': blob })]);
  }, png);
  await page.keyboard.press('Control+v');
  await page.waitForFunction(() => document.querySelector('#roster-paste').value.length > 0, null, { timeout: 120000 });
  assert.equal(await roster.inputValue(), text);
  assert.equal(ocrWorkers.length, 1);
  assert.deepEqual(unexpected, []);
  console.log('PASS 名单截图导入、断网 Ctrl+V、花名册缺交与单个 Worker 复用');
  await roster.fill('');
  await button('用内置脱敏截图试用离线 OCR').click();
  await done.waitFor({ timeout: 120000 });
  assert.equal(await roster.inputValue(), CLASS_DEMO_ROSTER);
  assert.equal(ocrWorkers.length, 1);
  assert.deepEqual(unexpected, []);
  console.log('PASS 断网试用 Canvas 名单截图，真实 OCR 回填 8 人学号和姓名');
} finally {
  await browser.close();
}
