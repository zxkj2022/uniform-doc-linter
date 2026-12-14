// node --import tsx scripts/qa-lifecycle.mjs （先启动生产预览）
import assert from 'node:assert/strict';
import { mkdir, readFile, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import JSZip from 'jszip';
import { chromium } from 'playwright';
import { generateDemoSample } from '../src/core/demoGenerator.ts';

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
  const testPack = new JSZip();
  const sample = await generateDemoSample(1);
  const conflict = await generateDemoSample(2);
  testPack.file(sample.fileName, sample.bytes).file(conflict.fileName, conflict.bytes).file('王小明.docx', 'bad');
  await page.locator('input[accept=".docx,.doc,.pdf,.zip"]').setInputFiles({ name: '班级.zip', mimeType: 'application/zip', buffer: await testPack.generateAsync({ type: 'nodebuffer' }) });
  const csvName = '全班审核与上报汇总表.csv';
  const csvLabel = '导出全班上报汇总表（.csv）';
  const initial = await download(csvLabel, csvName);
  assert.equal(initial.toString('hex', 0, 3), 'efbbbf');
  assert.match(initial.toString(), /陆知行/);
  assert.match(initial.toString(), /"=""13711223344"""/);
  await page.getByText('花名册对账', { exact: true }).click();
  await button('截图导入').waitFor();
  await page.locator('#roster-paste').fill('2024010102 陆知行\n2024010103 周予安\n2024010105 唐小禾');
  const result = await JSZip.loadAsync(await download('一键无损代修并打包（.zip）', '规范归档.zip'));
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
  await page.getByText(/已复制群清单/).waitFor();
  const reminder = await page.evaluate(() => navigator.clipboard.readText());
  for (const name of ['周予安', '王小明', '唐小禾']) assert(reminder.includes(name));
  assert(!reminder.includes('陆知行'));
  assert.deepEqual(unexpected, []);
  console.log('PASS 班委 ZIP、独立 CSV、修后汇总、战报及精简剪贴板，花名册未触发 OCR');

  await open('学生自查');
  await page.setViewportSize({ width: 390, height: 844 });
  await button('个人档案卡').click();
  const card = page.getByRole('dialog', { name: '个人档案卡' });
  await card.getByText('仅存本机浏览器，零上传').waitFor();
  assert.equal(await card.getByRole('textbox').count(), 11);
  await fits();
  for (const [label, value] of Object.entries({ 姓名: '叶清禾', 学号: '001234567890', 身份证号: '430626200509010397', 学院: '外语学院', 性别: '女' })) {
    await card.getByLabel(label, { exact: true }).fill(value);
  }
  await button('保存本机档案').click();
  await card.waitFor({ state: 'hidden' });
  await page.setViewportSize({ width: 1440, height: 900 });
  await open('学生自查');
  await button(/标准空表与避坑指南/).click();
  await button('高校 / 省级标准空表').click();
  await page.getByRole('searchbox').fill('东华理工大学');
  await page.getByRole('listitem').filter({ hasText: '毕业实习鉴定表' }).getByRole('button', { name: '载入自查并填写' }).click();
  const prefill = button('一键无损预填基础信息（可撤销）');
  const cell = page.locator('td[data-prefilled]').filter({ hasText: '叶清禾' });
  await prefill.click();
  await cell.first().waitFor();
  await button(/撤销上一步/).click();
  await prefill.waitFor();
  assert.equal(await cell.count(), 0);
  await button(/重做上一步/).click();
  await cell.first().waitFor();
  await button('提取基础信息存为本机档案卡').click();
  const filled = await download('下载规范 .docx');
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
  await page.getByText('从学院通知文件或截图导入本院标准').click();
  const notice = '外语学院评选通知\n文件命名：学号-姓名。出生年月统一写成 YYYY.MM。\n10月19日17:00前提交。专业排名前10%，无挂科。\n纸质材料：申请表、成绩单。\n电子版材料：申请表、汇总表。';
  await page.locator('#notice-file').setInputFiles({ name: '通知.txt', mimeType: 'text/plain', buffer: Buffer.from(notice) });
  await page.getByText(/日期格式 · YYYY.MM/).waitFor();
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
} finally {
  await browser.close();
}
