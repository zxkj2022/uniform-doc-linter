import { chromium } from 'playwright';
import fs from 'node:fs/promises';
import JSZip from 'jszip';

const BASE = process.argv[2] || 'http://127.0.0.1:5173/';
const OUT = '/tmp/campus-workspace-regression';
await fs.mkdir(OUT, { recursive: true });
const checks = [];
function check(name, ok, evidence = null) {
  checks.push({ name, ok: !!ok, evidence });
  console.log(`${ok ? 'PASS' : 'FAIL'} ${name}${!ok && evidence ? ` ${JSON.stringify(evidence)}` : ''}`);
}
const browser = await chromium.launch({ headless: true, args: ['--no-sandbox'] });
try {
  for (const [width, height] of [[1280, 800], [1440, 900], [390, 844]]) {
    const context = await browser.newContext({ viewport: { width, height }, acceptDownloads: true });
    const page = await context.newPage();
    try {
      await page.goto(BASE, { waitUntil: 'networkidle' });
      await page.getByRole('button', { name: /先用翻车样表试一把/ }).click();
      await page.getByRole('button', { name: '下载规范 .docx', exact: true }).waitFor({ state: 'visible' });
      const fixture = await page.evaluate(async () => {
        const { generateDemoSample } = await import('/src/core/demoGenerator.ts');
        const { parseDocx, extractFields, applyCellEditsLosslessDetailed, rebuildDocx } = await import('/src/core/docxEngine.ts');
        const { scholarshipRulePack } = await import('/src/rules/scholarshipRulePack.ts');
        const generated = await generateDemoSample(0);
        const original = await parseDocx(generated.bytes, generated.fileName);
        const fields = extractFields(original, scholarshipRulePack.fields);
        const edited = await applyCellEditsLosslessDetailed(generated.bytes.buffer.slice(generated.bytes.byteOffset, generated.bytes.byteOffset + generated.bytes.byteLength), ['name', 'reason'].map((key) => ({
          tableIndex: fields[key].tableIndex,
          row: fields[key].row,
          col: fields[key].col,
          newValue: key === 'name' ? '朱平' : `朱平认真负责，学号2024010101，手机13812345678，身份证110101200607150019。推荐理由：朱  平表现优秀。${fields.reason.value}`,
          label: fields[key].label,
          source: '手动补填',
        })));
        const parsed = await parseDocx(edited.buffer, generated.fileName);
        const ns = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
        const body = parsed.document.getElementsByTagNameNS(ns, 'body')[0];
        const section = Array.from(body.childNodes).find((node) => node.localName === 'sectPr') ?? null;
        for (const text of ['院系意见：朱　平符合推荐条件。', '学校意见：同意推荐朱平。', '申请人承诺：朱  平确认以上内容属实。']) {
          const p = parsed.document.createElementNS(ns, 'w:p');
          const r = parsed.document.createElementNS(ns, 'w:r');
          const t = parsed.document.createElementNS(ns, 'w:t');
          t.appendChild(parsed.document.createTextNode(text));
          r.appendChild(t);
          p.appendChild(r);
          body.insertBefore(p, section);
        }
        const bytes = await rebuildDocx(parsed);
        const roundtrip = await parseDocx(bytes, generated.fileName);
        return {
          bytes: Array.from(bytes),
          fileName: `${fields.studentId.value}-朱平-国家奖学金申请表.docx`,
          emptyCells: roundtrip.tables.flatMap((table) => table.rows.flatMap((row) => row
            .filter((cell) => cell.text === '' && !cell.continuation)
            .map((cell) => `${table.index}:${cell.row}:${cell.col}`))),
          reason: `${fields.reason.tableIndex}:${fields.reason.row}:${fields.reason.col}`,
        };
      });
      await page.getByRole('button', { name: '更换文件', exact: true }).click();
      await page.locator('input[type="file"]').first().setInputFiles({
        name: fixture.fileName,
        mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
        buffer: Buffer.from(fixture.bytes),
      });
      await page.getByRole('button', { name: '下载规范 .docx', exact: true }).waitFor({ state: 'visible' });
      await page.waitForFunction(() => !document.body.innerText.includes('正在本地解析文档'));
      const geometry = async () => page.evaluate(() => {
        const root = document.documentElement;
        const header = document.querySelector('header > div');
        const toolbar = document.querySelector('[data-testid="file-toolbar"]');
        const boxes = [...toolbar.querySelectorAll('button'), toolbar.querySelector('p'), document.querySelector('[data-testid="preview-metadata"]')]
          .filter(Boolean).map((element) => {
            const box = element.getBoundingClientRect();
            return { text: element.textContent?.trim(), left: box.left, right: box.right, width: box.width };
          });
        const toolBox = toolbar.getBoundingClientRect();
        const navBox = header.getBoundingClientRect();
        const style = getComputedStyle(header);
        return {
          overflow: root.scrollWidth > root.clientWidth,
          clientWidth: root.clientWidth,
          boxes,
          leftAligned: Math.abs(toolBox.left - navBox.left - parseFloat(style.paddingLeft)) < 2,
          rightAligned: Math.abs(toolBox.right - navBox.right + parseFloat(style.paddingRight)) < 2,
        };
      });
      const before = await geometry();
      check(`${width} 顶部首尾完整且无横向溢出`, !before.overflow && before.boxes.every((box) => box.left >= 0 && box.right <= before.clientWidth && box.width > 0), before);
      check(`${width} 操作栏与导航左右内边距对齐`, before.leftAligned && before.rightAligned, before);
      check(`${width} 手签空白格保持真实留白`, fixture.emptyCells.length > 0 && (await Promise.all(fixture.emptyCells.map(async (key) => {
        const cell = page.locator(`[data-cell="${key}"]`);
        return await cell.count() === 1 && (await cell.innerText()).trim() === '' && (await cell.boundingBox()).height >= 30;
      }))).every(Boolean));
      check(`${width} 表尾独立中文标尺`, (await page.getByTestId('table-ruler').allTextContents()).every((value) => /^\s*表 \d+ · \d+×\d+\s*$/.test(value)));
      const metadata = await page.getByTestId('preview-metadata').innerText();
      check(`${width} 图例统一必须改与建议改`, metadata.includes('必须改') && metadata.includes('建议改'));
      await page.screenshot({ path: `${OUT}/workspace-${width}-toolbar.png` });

      await page.getByRole('button', { name: '隐私打码', exact: true }).click();
      const maskedText = await page.getByTestId('single-workspace').innerText();
      check(`${width} 正文全视图姓名与内嵌号码展示脱敏`, !/朱\s*平/.test(maskedText) && maskedText.includes('朱*') && !['2024010101', '13812345678', '110101200607150019'].some((value) => maskedText.includes(value)));
      await page.locator(`[data-cell="${fixture.reason}"]`).dblclick();
      check(`${width} 打码态不能将星号串带入原地编辑`, await page.getByRole('textbox', { name: /原地编辑/ }).count() === 0);
      const downloadEvent = page.waitForEvent('download');
      await page.getByRole('button', { name: '下载规范 .docx', exact: true }).click();
      const download = await downloadEvent;
      const archive = await JSZip.loadAsync(await fs.readFile(await download.path()));
      const xml = await archive.file('word/document.xml').async('string');
      check(`${width} 打码下载保留原始姓名与号码`, /朱\s*平/.test(xml) && xml.includes('朱平') && !xml.includes('朱*') && xml.includes('13812345678') && xml.includes('110101200607150019'), { name: /朱\s*平/.test(xml), originalPhone: xml.includes('13812345678'), originalId: xml.includes('110101200607150019'), stars: xml.includes('朱*') });
      await page.getByRole('button', { name: '打码中', exact: true }).click();
      if (await page.getByRole('button', { name: /一键无损修复/ }).count() && await page.getByRole('button', { name: /一键无损修复/ }).isEnabled()) {
        await page.getByRole('button', { name: /一键无损修复/ }).click();
        await page.waitForFunction(() => document.body.innerText.includes('已全部修复'));
      }
      const after = await geometry();
      check(`${width} 合规条与文件名提示无溢出`, !after.overflow && after.boxes.every((box) => box.left >= 0 && box.right <= after.clientWidth), after);
      const cta = await page.getByRole('button', { name: '下载规范 .docx', exact: true }).evaluate((button) => ({ bg: getComputedStyle(button).backgroundColor, color: getComputedStyle(button).color }));
      check(`${width} 合规下载为蓝色主按钮`, cta.bg === 'rgb(37, 99, 235)' && cta.color === 'rgb(255, 255, 255)', { ...cta, diagnostics: (await page.getByTestId('diagnostics-sidebar').innerText()).slice(0, 1600) });
      if (width >= 1024) {
        await page.getByTestId('table-ruler').last().evaluate((ruler) => ruler.scrollIntoView({ block: 'start', behavior: 'instant' }));
        await page.waitForFunction(() => {
          const panel = document.querySelector('[data-testid="diagnostics-sidebar"]');
          return Math.abs(panel.getBoundingClientRect().top - parseFloat(getComputedStyle(panel).top)) < 2;
        });
        const sticky = await page.getByTestId('diagnostics-sidebar').evaluate((panel) => {
          const box = panel.getBoundingClientRect();
          const headerBottom = document.querySelector('header').getBoundingClientRect().bottom;
          const style = getComputedStyle(panel);
          return { top: box.top, bottom: box.bottom, height: box.height, maxHeight: style.maxHeight, cssTop: style.top, scrollY: window.scrollY, parentBottom: panel.parentElement.getBoundingClientRect().bottom, headerBottom, position: style.position, overflowY: style.overflowY };
        });
        check(`${width} 表尾诊断面板吸顶可见并独立滚动`, sticky.position === 'sticky' && sticky.top >= sticky.headerBottom && sticky.top <= sticky.headerBottom + 18 && sticky.bottom <= height && sticky.overflowY === 'auto', sticky);
        check(`${width} 满分默认展开已通过核验`, await page.getByRole('button', { name: /已通过.*项规范核验/ }).getAttribute('aria-expanded') === 'true');
      } else {
        await page.getByRole('tab', { name: /^问题清单/ }).click();
        check('390 单栏诊断不吸顶且满分默认展开', await page.getByTestId('diagnostics-sidebar').evaluate((panel) => getComputedStyle(panel).position) !== 'sticky' && await page.getByRole('button', { name: /已通过.*项规范核验/ }).getAttribute('aria-expanded') === 'true');
      }
      await page.screenshot({ path: `${OUT}/workspace-${width}-complete.png`, fullPage: true });
    } finally {
      await context.close();
    }
  }
} finally {
  await browser.close();
  await fs.writeFile(`${OUT}/results.json`, JSON.stringify(checks, null, 2));
}
const failed = checks.filter((item) => !item.ok);
console.log(`Workspace regression: ${checks.length - failed.length}/${checks.length} passed`);
if (failed.length) process.exitCode = 1;
