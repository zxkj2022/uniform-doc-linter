import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { chromium } from 'playwright';

const base = process.env.BASE_URL ?? 'http://127.0.0.1:4173/';
const origin = new URL(base).origin;
const fixture = 'tests/fixtures/机电评选通知截图.png';
const browser = await chromium.launch({ executablePath: process.env.CHROME ?? process.env.CHROME_PATH });
const context = await browser.newContext({ viewport: { width: 1440, height: 900 } });
const requests = [];
const errors = [];
const workers = [];
context.on('request', (req) => {
  const url = new URL(req.url());
  if (!url.protocol.startsWith('http')) return;
  requests.push(url.pathname);
  if (req.method() !== 'GET' || url.origin !== origin) errors.push(req.method() + ' ' + url.href);
});
context.on('console', (msg) => {
  if (['warning', 'error'].includes(msg.type())) console.log(msg.type(), msg.text().slice(0, 300));
  if (msg.type() === 'error') errors.push(msg.text());
});
context.on('page', (page) => {
  page.on('pageerror', (e) => errors.push(e.message));
  page.on('worker', (worker) => workers.push(worker.url()));
});
const page = await context.newPage();
const openWorkspace = async () => {
  await page.getByRole('button', { name: '学工部工作台' }).click();
  await page.getByRole('tab', { name: '截图离线 OCR' }).click();
  await page.locator('#notice-image').waitFor({ state: 'attached' });
};
const area = page.getByTestId('notice-import');
const local = area.getByRole('button', { name: '本地开源 OCR 识别（免 Key · 零上传）' });
const input = page.locator('#affairs-notice');
const reminders = (name) => page.locator(`[aria-label="通知要点确认"] section[aria-label="${name}"] textarea`).evaluateAll((nodes) => nodes.map((node) => node.value));
const modelRequests = () => requests.filter((path) => path.includes('/ocr-models/'));
const upload = async () => {
  await page.locator('#notice-image').setInputFiles(fixture);
  await area.getByAltText('通知截图预览').waitFor();
  await local.waitFor();
  assert(await page.locator('#notice-vision-send').isHidden());
};
async function recognize(label) {
  await local.click();
  await area.getByRole('progressbar').waitFor();
  assert(await local.isDisabled());
  const status = area.getByText(/本地 OCR 完成/).or(area.getByRole('alert'));
  await status.waitFor({ timeout: 120000 });
  const message = await status.innerText();
  console.log(label, message);
  assert.match(message, /识别 \d+ 行 · 耗时 [\d.]+s · 零数据上传/);
  const text = await input.inputValue();
  if (process.env.OCR_VERBOSE) console.log(text);
  assert.match(text, /助学金/);
  assert.match(text, /民主评议/);
  assert.match(text, /公示/);
  assert.match(text, /10月19日[\s\S]*公示日期[\s\S]*10月20日/);
  const dates = await reminders('关键时间节点');
  const eligibility = await reminders('申报资格红线');
  console.log('编译回显', dates, eligibility.length, '条资格提醒');
  assert(dates.some((d) => d.includes('10月19日')) && dates.some((d) => d.includes('10月20日')));
  assert(eligibility.length > 0);
  return { text, message };
}

try {
  await page.goto(base, { waitUntil: 'networkidle' });
  await openWorkspace();
  await upload();
  for (const [width, height] of [[390, 844], [1280, 800], [1440, 900]]) {
    await page.setViewportSize({ width, height });
    assert(await page.evaluate(() => document.documentElement.scrollWidth === innerWidth));
    await area.screenshot({ path: `/tmp/uniform-ocr-${width}.png` });
  }
  assert.deepEqual(requests.filter((path) => /ocr|onnx/i.test(path)), []);
  assert.equal(workers.length, 0);
  const first = await recognize('真实截图 · 首次');
  assert.equal(modelRequests().length, 3);
  assert.equal(workers.length, 1);
  assert.match(workers[0], /ocr\.worker/);
  const assets = await page.evaluate(async () => {
    const urls = [];
    for (const name of await caches.keys()) {
      const cache = await caches.open(name);
      for (const req of await cache.keys()) urls.push(new URL(req.url).pathname);
    }
    return urls;
  });
  assert.equal(assets.filter((path) => path.includes('/ocr-models/')).length, 3);
  assert.equal(assets.filter((path) => path.includes('/ocr-wasm/')).length, 2);
  assert(assets.every((path) => !path.endsWith('.png') && !path.endsWith('.jpg')));
  await input.fill(first.text.replace('10月19日', '10月18日'));
  assert((await reminders('关键时间节点')).some((line) => line.includes('10月18日')));

  await context.setOffline(true);
  await context.grantPermissions(['clipboard-read', 'clipboard-write'], { origin });
  await input.focus();
  await page.evaluate(async (base64) => {
    const blob = await (await fetch(`data:image/png;base64,${base64}`)).blob();
    await navigator.clipboard.write([new ClipboardItem({ 'image/png': blob })]);
  }, readFileSync(fixture, 'base64'));
  await page.keyboard.press('Control+v');
  const warm = await recognize('断网 · Ctrl+V 复用');
  assert.equal(warm.text, first.text);
  assert.equal(workers.length, 1);
  await page.reload({ waitUntil: 'domcontentloaded' });
  await openWorkspace();
  await upload();
  // 反色拼接真实截图，跨切片保留不同位置内容相同的两段，消除重叠带重复行。
  const dark = await area.getByAltText('通知截图预览').evaluate(async (image) => {
    await image.decode();
    const canvas = document.createElement('canvas');
    canvas.width = image.naturalWidth;
    canvas.height = image.naturalHeight * 2 + 100;
    const ctx = canvas.getContext('2d');
    ctx.fillRect(0, 0, canvas.width, canvas.height);
    ctx.filter = 'invert(100%)';
    ctx.drawImage(image, 0, 0);
    ctx.drawImage(image, 0, image.naturalHeight + 100);
    return canvas.toDataURL().split(',')[1];
  });
  await page.locator('#notice-image').setInputFiles({ name: '暗色长截图.png', mimeType: 'image/png', buffer: Buffer.from(dark, 'base64') });
  const long = await recognize('断网刷新 · 暗色长截图');
  assert.match(long.message, /已反色 · 2 片已合并/);
  for (const key of ['民主评议', '公示日期', '10月19日', '10月20日']) {
    const count = (text) => text.split(key).length - 1;
    assert.equal(count(long.text), 2 * count(first.text), key);
  }
  assert.equal(modelRequests().length, 3);
  assert.equal(workers.length, 2);

  await area.getByRole('button', { name: '用内置脱敏截图试用离线 OCR' }).click();
  await area.getByRole('progressbar').waitFor();
  await area.getByText(/本地 OCR 完成/).waitFor({ timeout: 120000 });
  const demo = await input.inputValue();
  assert.match(demo, /国家奖学金/);
  assert.match(demo, /10月19日/);
  assert.match(demo, /成绩单/);
  assert((await reminders('关键时间节点')).some(line => line.includes('10月19日')));
  assert.equal(modelRequests().length, 3);
  assert.equal(workers.length, 2);
  console.log('PASS 断网试用 Canvas 通知截图，复用原 Worker 识别并编译时间节点');

  // 仅破坏此临时浏览器上下文中的缓存。服务端也返回损坏的模型时，必须保留原文且允许恢复。
  await context.setOffline(false);
  await page.reload();
  await openWorkspace();
  const original = '保留老师已校对的内容，会议日期：10月18日。';
  const files = page.getByRole('tab', { name: '粘贴 / 上传通知' });
  const screenshots = page.getByRole('tab', { name: '截图离线 OCR' });
  await files.click();
  await input.fill(original);
  await screenshots.click();
  assert.equal(await input.inputValue(), original);
  await upload();
  const damagedUrl = await page.evaluate(async () => {
    const cache = await caches.open('uniform-ocr-models-v1');
    const model = (await cache.keys()).find((req) => req.url.endsWith('_det_infer.onnx'));
    await cache.put(model, new Response('<html>模型不存在</html>', { headers: { 'content-type': 'text/html' } }));
    return model.url;
  });
  await context.route(damagedUrl, (route) => route.fulfill({
    status: 200, contentType: 'application/octet-stream', body: Buffer.alloc(2048),
  }), { times: 1 });
  await local.click();
  const alert = area.getByRole('alert');
  await alert.waitFor();
  assert.match(await alert.innerText(), /模型或运行时加载失败[\s\S]*微信、系统提取文字/);
  assert.equal(await input.inputValue(), original);
  assert(await local.isEnabled() && await page.locator('#notice-vision-send').isHidden());
  assert.equal(modelRequests().length, 4);
  const [chooser] = await Promise.all([
    page.waitForEvent('filechooser'), alert.getByRole('button', { name: '改用原件导入' }).click(),
  ]);
  await chooser.setFiles('tests/fixtures/机电评选通知.docx');
  await area.getByText(/已在本地导入/).waitFor();
  assert.match(await input.inputValue(), /班级评审情况表/);
  assert.equal(await files.getAttribute('aria-selected'), 'true');
  await screenshots.click();
  await upload();
  const recovered = await recognize('模型损坏后重新下载单个资源');
  assert.equal(recovered.text, first.text);
  assert.equal(modelRequests().length, 5);
  assert.equal(workers.length, 4);
  assert.deepEqual(errors, []);
  console.log('PASS · 首屏及预览未加载 OCR，缓存命中，无外部请求、上传、控制台错误');
} catch (error) {
  console.log('OCR 请求', requests.filter((path) => /ocr|onnx/i.test(path)), '错误', errors);
  throw error;
} finally {
  await browser.close();
}
