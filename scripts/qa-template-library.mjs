import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import { join } from 'node:path';
import { chromium } from 'playwright';
import JSZip from 'jszip';

const base = process.env.BASE_URL ?? 'http://127.0.0.1:4173/';
const browser = await chromium.launch({ executablePath: process.env.CHROME });
const page = await browser.newPage({ viewport: { width: 1440, height: 900 }, acceptDownloads: true });
page.setDefaultTimeout(8000);
const requests = [];
const errors = [];
page.on('pageerror', (e) => errors.push(e.message));
page.on('console', (msg) => { if (['error', 'warning'].includes(msg.type())) errors.push(msg.text()); });
page.on('request', (req) => {
  const path = decodeURIComponent(new URL(req.url()).pathname);
  if (/\.docx$/i.test(path)) requests.push(path);
});
const button = (name) => page.getByRole('button', { name });
const modal = page.getByRole('dialog', { name: '标准空表与避坑指南' });
const list = modal.getByRole('list', { name: '原表列表' });
const search = modal.getByRole('searchbox');
const index = JSON.parse(await readFile('public/template-library/uniform_9scenarios_manifest.json', 'utf8'));
async function download(trigger) {
  const [file] = await Promise.all([page.waitForEvent('download'), trigger.click()]);
  return { name: file.suggestedFilename(), bytes: await readFile(await file.path()) };
}
async function noOverflow() {
  assert(await modal.evaluate((el) => el.scrollWidth <= el.clientWidth && el.scrollHeight <= el.clientHeight));
  assert(await page.evaluate(() => document.documentElement.scrollWidth <= innerWidth));
}
async function checkScore(score) {
  await page.getByRole('img', { name: `合规总分 ${score} / 100` }).waitFor();
}

try {
  await page.goto(base, { waitUntil: 'networkidle' });
  assert.deepEqual(requests, []);
  const entry = page.locator('[aria-label="大一到大四表格索引"]').getByRole('button', { name: /标准空表与避坑指南/ });
  await entry.scrollIntoViewIfNeeded();
  const badge = entry.getByText(String(index.total_files), { exact: true });
  assert(await badge.isVisible() && await badge.evaluate((el) => getComputedStyle(el).fontVariantNumeric === 'tabular-nums'));
  assert(await entry.evaluate((el) => getComputedStyle(el).backgroundColor === 'rgb(255, 255, 255)' && getComputedStyle(el).borderWidth === '1px'));
  await page.getByRole('button', { name: new RegExp(`标准空表与避坑指南.*${Object.keys(index.scenario_counts).length} 大场景 · ${index.total_files} 份全国真实高校/省级标准空表`) }).waitFor();
  await entry.click();
  await button(/一键下载标准/).waitFor();
  assert.match(await modal.innerText(), /常见退回意见：/);
  assert.doesNotMatch(await modal.innerText(), /常见退回意见：\s*常见退回意见：/);
  await button('高校 / 省级标准空表').click();
  await list.waitFor();
  assert.equal(await list.locator('li').count(), 90);
  const categories = modal.getByRole('navigation', { name: '按场景筛选' });
  const rect = await search.boundingBox();
  const grid = await categories.boundingBox();
  assert(Math.abs(rect.x + rect.width - grid.x - grid.width) <= 1);
  const actions = list.getByRole('group', { name: '空表操作' }).first();
  const singleLine = async () => {
    assert.equal(await actions.getByRole('button').count(), 3);
    const centers = await actions.getByRole('button').evaluateAll(nodes => nodes.map(node => {
      const { y, height } = node.getBoundingClientRect();
      return y + height / 2;
    }));
    assert(Math.max(...centers) - Math.min(...centers) < 1);
  };
  await singleLine();
  await actions.getByRole('button', { name: '更多操作' }).click();
  await button('预览结构').waitFor();
  await page.keyboard.press('Escape');
  await singleLine();
  await noOverflow();
  for (const [category, count] of Object.entries(index.scenario_counts)) {
    await modal.getByRole('navigation', { name: '按场景筛选' }).getByRole('button', { name: new RegExp(category.slice(3)) }).click();
    assert.equal(await list.locator('li').count(), count);
  }
  await search.fill('台州');
  await button('清除筛选').click();
  await button(/^奖助学金/).click();
  await search.fill('浙江省 励志');
  assert.equal(await list.locator('li').count(), 1);
  assert.match(await list.innerText(), /台州科技职业学院/);
  assert.match(await list.innerText(), /[\d.]+ KB/);
  assert.deepEqual(requests, [], '首页、目录和检索阶段不应加载任何 DOCX');
  const first = await download(list.getByRole('button', { name: '下载空表' }));
  const taizhou = index.templates.find((item) => item.source === '台州科技职业学院');
  assert.equal(first.name, taizhou.filename);
  assert(first.bytes.equals(await readFile(join('public/template-library', taizhou.arcname))));
  assert.equal(requests.length, 1);
  await button(/^全部场景/).click();
  await search.fill('中国美术学院');
  await button('更多操作').click();
  await button('设为校准空表').waitFor();
  await button('预览结构').click();
  await modal.getByText(/China Academy of Art/).first().waitFor();
  assert.equal(await modal.locator('table').count(), 1);
  assert.equal(await modal.locator('table tr').count(), 10);
  assert.equal(await modal.locator('td[tabindex]').count(), 0);
  await button('返回列表').click();
  assert.equal(await search.inputValue(), '中国美术学院');
  await search.fill('西北农林科技大学 开题报告');
  assert.equal(requests.length, 2);
  assert(!requests.some((path) => path.includes('西北农林科技大学')));
  await button('更多操作').click();
  await button('设为校准空表').waitFor();
  await button('预览结构').click();
  await modal.getByText('只读结构预览').waitFor();
  assert.equal(requests.length, 3);
  assert.match(requests[2], /西北农林科技大学_本科生毕业论文开题报告/);
  const large = await download(modal.getByRole('button', { name: '下载空表' }));
  assert.equal(large.bytes.length, 1135870);
  assert.equal(requests.length, 3, '从预览下载使用原始字节');
  console.log('PASS 桌面双视图、九场景、关键词、清空筛选、下载原件、双语预览、大文件按需加载');
  await button('返回列表').click();
  await page.setViewportSize({ width: 390, height: 844 });
  await search.fill('');
  await modal.getByRole('combobox').selectOption('08_盲审脱敏与送审');
  assert.equal(await list.locator('li').count(), 3);
  await singleLine();
  await noOverflow();
  assert(await list.evaluate((el) => el.scrollWidth <= el.clientWidth));
  await search.fill('苏州大学');
  await button('更多操作').click();
  await button('设为校准空表').waitFor();
  await button('预览结构').click();
  await modal.getByText('10 个表格').waitFor();
  assert.equal(await modal.locator('table').count(), 10);
  await noOverflow();
  await page.keyboard.press('Escape');
  await modal.waitFor({ state: 'hidden' });
  await button(/^(学生自查|自查)$/).click();
  const practice = button(/真实制式实战样表/);
  await practice.waitFor();
  assert.equal(await practice.getAttribute('aria-expanded'), 'false');
  await practice.click();
  assert.equal(await page.locator('#practice-list button:visible').count(), 4);
  assert(await page.evaluate(() => document.documentElement.scrollWidth <= innerWidth));
  assert.equal(requests.length, 4);
  console.log('PASS 390px 盲审筛选、10 表预览、键盘关闭、实战区默认折叠及展开无预取');

  await page.setViewportSize({ width: 1280, height: 800 });
  const demos = [
    ['山东大学 · 国奖', 68, 96, ['汉族', '2005年07月']],
    ['北京 · 省标', 80, 96, ['中共党员', '2023年09月']],
    ['湖北 · 2026 选调', 80, 96, ['2004年08月']],
    ['苏州大学 · 盲审', 40, 80, []],
  ];
  for (const [source, before, after, terms] of demos) {
    if (await practice.getAttribute('aria-expanded') === 'false') await practice.click();
    const start = requests.length;
    await button(source).click();
    await checkScore(before);
    assert.equal(requests.length, start + 1);
    assert.match(requests.at(-1), /\/real-demos\//);
    await button(/^一键无损修复/).click();
    await checkScore(after);
    await button(/撤销上一步/).click();
    await checkScore(before);
    await button(/重做上一步/).click();
    await checkScore(after);
    const file = await download(button('导出 .docx'));
    if (process.env.DOCX_OUT) {
      const { writeFile } = await import('node:fs/promises');
      await writeFile(join(process.env.DOCX_OUT, file.name), file.bytes);
    }
    const zip = await JSZip.loadAsync(file.bytes);
    const xml = await zip.file('word/document.xml').async('string');
    for (const term of terms) assert(xml.includes(term), `缺少修复值 ${term}`);
    const originalName = requests.at(-1).split('/').at(-1);
    assert.equal(file.name, source.startsWith('山东') ? '陆知行-国家奖学金申请审批表.docx' : originalName);
    if (source.startsWith('苏州')) {
      for (const part of zip.file(/\.xml$/)) assert.doesNotMatch(await part.async('string'), /陆知行|沈砚舟|2026000099/);
    }
    console.log(`PASS ${source} ${before} → ${after}，撤销、重做、下载及 XML 校验`);
    await button('更换文件').click();
    await practice.waitFor();
  }
  assert.deepEqual(errors, []);
  // Probe the static server separately so these requests are never mistaken for browser preloads.
  for (const item of index.templates) {
    const path = item.arcname.split('/').map(encodeURIComponent).join('/');
    const response = await page.request.get(new URL(`template-library/${path}`, base).href);
    assert.equal(response.status(), 200, item.arcname);
    assert((await response.body()).equals(await readFile(join('public/template-library', item.arcname))), item.arcname);
    await response.dispose();
  }
  console.log(`PASS ${index.total_files} 个中文 URL 均返回 200，逐字节相同，页面零错误与警告`);
} finally {
  await browser.close();
}
