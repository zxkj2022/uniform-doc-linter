/**
 * 端到端实测验收脚本（含 1440×900、1280×800 和 390×844 首页验收）。
 *
 * 用法：`node scripts/v152-acceptance.mjs http://127.0.0.1:4173/`
 */
import { chromium } from 'playwright';
import { mkdirSync, writeFileSync } from 'node:fs';
import JSZip from 'jszip';

const BASE = process.argv[2] ?? 'http://127.0.0.1:4173/';
const OUT = '/tmp/v152-shots';
mkdirSync(OUT, { recursive: true });

const results = [];
const consoleIssues = [];

function check(name, ok, detail = '') {
  results.push({ name, ok: Boolean(ok), detail });
  console.log(`${ok ? 'PASS' : 'FAIL'}  ${name}${detail ? ` — ${detail}` : ''}`);
}

const browser = await chromium.launch({ executablePath: process.env.CHROME });

/** 构造一张冷门 / 非标高校表格（复学申请表）用于验证流 2 回退。 */
async function buildColdDocx() {
  const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
  const cell = (text) =>
    `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`;
  const rows = [
    ['姓名', '陆知行'],
    ['身份证号', ''],
    ['复学原因', '因病休学期满，经校医院复查已康复。'],
    ['家长意见', '同意复学。'],
  ];
  const table = `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr>${rows
    .map((row) => `<w:tr>${row.map(cell).join('')}</w:tr>`)
    .join('')}</w:tbl>`;
  const zip = new JSZip();
  zip.file(
    '[Content_Types].xml',
    '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>',
  );
  zip.file(
    'word/document.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${W}><w:body><w:p><w:r><w:t>复学申请表</w:t></w:r></w:p>${table}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:body></w:document>`,
  );
  return zip.generateAsync({ type: 'nodebuffer' });
}

const COLD_PATH = '/tmp/复学申请表.docx';
writeFileSync(COLD_PATH, await buildColdDocx());

/** 标题 + 5 个毕业场景强表头，避免把「切换场景」当成上传异类材料。 */
async function buildGraduateDocx() {
  const rows = [
    ['姓名', '陆知行'],
    ['生源地', '浙江省杭州市'],
    ['学制', '四年'],
    ['就业意向', '软件研发'],
    ['培养方式', '普通全日制'],
    ['个人鉴定', '在校期间认真完成学业，积极参与实践。'],
  ];
  const escape = (text) => text.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
  const cell = (text) =>
    `<w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>${escape(text)}</w:t></w:r></w:p></w:tc>`;
  const zip = new JSZip();
  zip.file(
    '[Content_Types].xml',
    '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>',
  );
  zip.file(
    '_rels/.rels',
    '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>',
  );
  zip.file(
    'word/document.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>毕业生登记表</w:t></w:r></w:p><w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="4500"/><w:gridCol w:w="4500"/></w:tblGrid>${rows.map((row) => `<w:tr>${row.map(cell).join('')}</w:tr>`).join('')}</w:tbl><w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:body></w:document>`,
  );
  return zip.generateAsync({ type: 'nodebuffer' });
}

const GRADUATE_PATH = '/tmp/毕业生登记表.docx';
writeFileSync(GRADUATE_PATH, await buildGraduateDocx());

async function openPage(width, height) {
  const context = await browser.newContext({ viewport: { width, height } });
  const page = await context.newPage();
  page.on('console', (msg) => {
    if (msg.type() === 'error' || msg.type() === 'warning') {
      consoleIssues.push(`[${width}] ${msg.type()}: ${msg.text()}`);
    }
  });
  page.on('pageerror', (error) => consoleIssues.push(`[${width}] pageerror: ${error.message}`));
  await page.goto(BASE, { waitUntil: 'networkidle' });
  return { context, page };
}

/** 元素是否被任何祖先容器裁剪（getBoundingClientRect 校验）。 */
const CLIPPED = `(() => {
  const bad = [];
  document.querySelectorAll('[data-verify]').forEach((el) => {
    const rect = el.getBoundingClientRect();
    let node = el.parentElement;
    while (node && node !== document.body) {
      const style = getComputedStyle(node);
      if (style.overflowY === 'hidden' || style.overflowX === 'hidden') {
        const box = node.getBoundingClientRect();
        if (rect.bottom > box.bottom + 1 || rect.top < box.top - 1) {
          bad.push(el.getAttribute('data-verify'));
          break;
        }
      }
      node = node.parentElement;
    }
  });
  return bad;
})()`;

/* ------------------------------------------------------------------ */
/* 1440px                                                              */
/* ------------------------------------------------------------------ */

{
  const { context, page } = await openPage(1440, 900);

  // ---------- 首页 ----------
  check('首页无横向溢出（1440）', await page.evaluate(
    'document.documentElement.scrollWidth === document.documentElement.clientWidth',
  ));

  // Hero 标题：不允许再压在标题上的荧光底块
  const lemon = await page.evaluate(
    `document.querySelectorAll('.lemon-mark, mark.lemon-mark').length`,
  );
  check('Hero 标题无荧光底纹贴行', lemon === 0, `lemon-mark 数量 ${lemon}`);

  // 顶栏仅 3 个核心 Tab + 品牌 + 单入口
  const navTabs = await page.evaluate(
    `Array.from(document.querySelectorAll('header nav[aria-label="主导航"] button')).map((b) => b.textContent.trim())`,
  );
  check('顶栏仅 3 个核心工作台 Tab', navTabs.length === 3, navTabs.join(' | '));

  const sceneLabel = await page.evaluate(
    `document.querySelector('header button[title*="切换表格场景"]')?.textContent.trim() ?? ''`,
  );
  check('顶栏默认显示「自动识别（推荐）」', sceneLabel.includes('自动识别'), sceneLabel);

  const headerButtons = await page.evaluate(
    `Array.from(document.querySelectorAll('header button')).length`,
  );
  check('顶栏按钮总数收敛（品牌 + 3 Tab + 1 场景入口 = 5）', headerButtons === 5, `实际 ${headerButtons}`);

  // ---------- Hero Split Slider ----------
  const slider = page.locator('[role="slider"][aria-label="修复前后对比滑块"]');
  check('Hero 存在可拖拽对比滑块', (await slider.count()) === 1);
  const before = await slider.getAttribute('aria-valuenow');
  await slider.focus();
  for (let i = 0; i < 5; i += 1) await page.keyboard.press('ArrowRight');
  const afterKeyboard = await slider.getAttribute('aria-valuenow');
  check('键盘方向键可调节分割比例', Number(afterKeyboard) > Number(before), `${before} → ${afterKeyboard}`);

  const box = await slider.boundingBox();
  await page.mouse.move(box.x + box.width * 0.5, box.y + box.height / 2);
  await page.mouse.down();
  await page.mouse.move(box.x + box.width * 0.85, box.y + box.height / 2, { steps: 6 });
  await page.mouse.up();
  const afterDrag = Number(await slider.getAttribute('aria-valuenow'));
  check('鼠标拖拽可改变分割比例', afterDrag > 70, `aria-valuenow=${afterDrag}`);

  // 两层图层必须逐行像素级对齐（否则裁切边界会与中线错位）
  const layerRows = await page.evaluate(`(() => {
    const root = document.querySelector('[role="slider"][aria-label="修复前后对比滑块"] > div');
    const [afterLayer, beforeLayer, divider] = Array.from(root.children);
    const rect = (node) => {
      const r = node.getBoundingClientRect();
      return { x: r.left, y: r.top, w: r.width, h: r.height };
    };
    const afterRows = Array.from(afterLayer.querySelectorAll('li')).map(rect);
    const beforeRows = Array.from(beforeLayer.querySelectorAll('li')).map(rect);
    const rootRect = rect(root);
    const dividerRect = rect(divider);
    return {
      afterRows,
      beforeRows,
      rootRect,
      dividerCenterX: dividerRect.x + dividerRect.w / 2,
      position: Number(root.parentElement.getAttribute('aria-valuenow')),
    };
  })()`);
  const rowMisaligned = layerRows.afterRows.some((row, index) => {
    const other = layerRows.beforeRows[index];
    return (
      !other ||
      Math.abs(row.x - other.x) > 0.5 ||
      Math.abs(row.y - other.y) > 0.5 ||
      Math.abs(row.w - other.w) > 0.5 ||
      Math.abs(row.h - other.h) > 0.5
    );
  });
  check('修复前 / 修复后两层图层逐行像素级对齐', !rowMisaligned, `rows=${layerRows.afterRows.length}`);

  const expectedCenterX =
    layerRows.rootRect.x + (layerRows.rootRect.w * layerRows.position) / 100;
  check(
    '分割中线与 clip-path 裁切边界重合',
    Math.abs(layerRows.dividerCenterX - expectedCenterX) <= 1,
    `中线 ${layerRows.dividerCenterX.toFixed(1)}px / 期望 ${expectedCenterX.toFixed(1)}px`,
  );

  // 指针坐标换算必须以「无内边距的图层坐标系」为基准
  const innerBox = await page.evaluate(`(() => {
    const root = document.querySelector('[role="slider"][aria-label="修复前后对比滑块"] > div');
    const r = root.getBoundingClientRect();
    return { x: r.left, y: r.top, w: r.width, h: r.height };
  })()`);
  await page.mouse.move(innerBox.x + innerBox.w * 0.5, innerBox.y + innerBox.h / 2);
  await page.mouse.down();
  await page.mouse.move(innerBox.x + innerBox.w * 0.8, innerBox.y + innerBox.h / 2, { steps: 6 });
  await page.mouse.up();
  const mapped = Number(await slider.getAttribute('aria-valuenow'));
  check(
    '指针坐标换算与图层坐标系一致（拖到 80% 处）',
    Math.abs(mapped - 80) <= 2,
    `aria-valuenow=${mapped}`,
  );

  await page.screenshot({ path: `${OUT}/1440-home.png`, fullPage: false });

  // ---------- 学生自查：载入演示样表 ----------
  await page.getByRole('button', { name: '先用翻车样表试一把' }).click();
  await page.waitForSelector('[aria-label="文档表格预览"]', { timeout: 20000 });
  await page.waitForTimeout(1200);

  const autoBar = await page.evaluate(
    `document.body.innerText.includes('已自动识别为') || document.body.innerText.includes('通用公文基础校验')`,
  );
  check('学生自查自动识别状态条出现', autoBar);

  // CircularProgress 细圆环渲染（学生总分）
  const ringCount = await page.evaluate(
    `document.querySelectorAll('[aria-label*="合规总分"] svg circle').length`,
  );
  check('学生自查合规总分细圆环渲染', ringCount >= 2, `circle 数 ${ringCount}`);

  // 已通过项默认折叠为单行
  const passSummary = await page.evaluate(
    `document.body.innerText.includes('已通过') && !!document.querySelector('button[aria-controls="passed-summary-body"]')`,
  );
  check('已通过项默认折叠为单行汇总条', passSummary);
  const passBodyHidden = await page.evaluate(
    `!document.getElementById('passed-summary-body')`,
  );
  check('已通过项默认未展开', passBodyHidden);

  await page.getByRole('button', { name: /已通过 \d+ 项规范核验/ }).click();
  await page.waitForTimeout(250);
  const passRows = await page.evaluate(
    `Array.from(document.querySelectorAll('#passed-summary-body li')).map((li) => li.innerText.trim()).slice(0, 6)`,
  );
  check(
    '展开后显示具体规则名（不再重复「这一项没问题」）',
    passRows.length > 0 && passRows.every((row) => !row.includes('这一项没问题')),
    passRows.slice(0, 3).join(' / '),
  );

  // 悬停「一键无损修复」触发左侧预览更新
  const fixButton = page.getByRole('button', { name: /一键无损修复/ }).first();
  const previewBefore = await page.evaluate(
    `document.querySelectorAll('.cell-preview').length`,
  );
  await fixButton.hover();
  await page.waitForTimeout(200);
  const previewDuring = await page.evaluate(
    `document.querySelectorAll('.cell-preview').length`,
  );
  await page.mouse.move(5, 5);
  await page.waitForTimeout(200);
  const previewAfter = await page.evaluate(
    `document.querySelectorAll('.cell-preview').length`,
  );
  check(
    '悬停修复按钮触发左侧单元格预览态，移开恢复',
    previewDuring > previewBefore && previewAfter === previewBefore,
    `${previewBefore} → ${previewDuring} → ${previewAfter}`,
  );

  // 行内 Diff
  const diffCount = await page.evaluate(() =>
    [...document.querySelectorAll('[aria-label="问题清单"] li')].filter((item) => {
      const before = item.querySelector('.line-through');
      const after = before?.parentElement?.querySelector('.font-mono');
      return before?.textContent?.trim() && after?.textContent?.trim();
    }).length,
  );
  check('报错卡呈现修改前后文本', diffCount > 0, `命中 ${diffCount} 条`);

  await page.screenshot({ path: `${OUT}/1440-student.png`, fullPage: false });

  // ---------- 班委批审：一键载入全班演示样表 ----------
  await page.getByRole('button', { name: '班委批审' }).click();
  await page.waitForTimeout(400);
  const loadBtn = page.getByRole('button', { name: /一键载入全班 \d+ 份演示样表/ });
  const loadLabel = (await loadBtn.textContent()) ?? '';
  await loadBtn.click();
  await page.waitForSelector('[aria-label="全班质检大盘"]', { timeout: 60000 });
  await page.waitForTimeout(2500);

  const total = await page.evaluate(
    `(() => {
      const section = document.querySelector('[aria-label="全班质检大盘"]');
      const label = Array.from(section.querySelectorAll('span')).find((s) => s.textContent.trim() === '总份数');
      return label ? Number(label.nextElementSibling.textContent.trim()) : -1;
    })()`,
  );
  const labelNumber = Number((loadLabel.match(/(\d+)/) ?? [])[1]);
  check(
    '按钮文案份数与大盘「总份数」严格一致',
    total === labelNumber && total > 0,
    `按钮 ${labelNumber} / 大盘 ${total}`,
  );

  // 合规通过率细圆环
  const passRing = await page.evaluate(
    `document.querySelectorAll('[aria-label*="合规通过率"] svg circle').length`,
  );
  check('批审「合规通过率」细圆环渲染', passRing >= 2, `circle 数 ${passRing}`);

  // 高频错误 TOP 3：零裁切（保留在汇总看板内）
  await page.evaluate(
    `(() => {
      const section = document.querySelector('[aria-label="全班质检大盘"]');
      const ol = section.querySelector('ol');
      Array.from(ol.children).forEach((li, i) => li.setAttribute('data-verify', 'top3-' + (i + 1)));
    })()`,
  );
  const clipped = await page.evaluate(CLIPPED);
  check('高频错误 TOP 3 零裁切', clipped.length === 0, clipped.join(',') || '无裁切');

  // 花名册对账 Tab：切换后再校验微圆环与裁切
  await page.getByRole('tab', { name: /花名册对账/ }).click();
  await page.waitForTimeout(250);
  await page.evaluate(
    `(() => {
      const section = document.querySelector('[aria-label="批审工具箱"]');
      if (section) section.setAttribute('data-verify', 'roster');
    })()`,
  );
  const rosterClipped = await page.evaluate(CLIPPED);
  check('花名册对账栏零裁切', rosterClipped.length === 0, rosterClipped.join(',') || '无裁切');

  // 花名册 32px 微圆环
  const rosterRing = await page.evaluate(
    `document.querySelectorAll('[aria-label*="花名册已提交率"] svg circle').length`,
  );
  check('花名册对账「已提交率」微圆环渲染', rosterRing >= 2);

  // 横向 BarList 水平条
  const barList = await page.evaluate(
    `document.querySelectorAll('[aria-label="全班质检大盘"] ol li div.h-1\\\\.5').length`,
  );
  check('高频错误 TOP 3 保留水平对比条', barList >= 2, `条数 ${barList}`);

  await page.screenshot({ path: `${OUT}/1440-batch.png`, fullPage: true });

  // ---------- 学工部工作台：原文 ↔ 规则双向高亮 ----------
  await page.getByRole('button', { name: '学工部工作台' }).click();
  await page.waitForTimeout(600);
  await page.getByRole('button', { name: /填入：/ }).first().click();
  await page.waitForTimeout(500);
  const marks = await page.evaluate(`document.querySelectorAll('mark').length`);
  check('通知原文渲染可交互溯源高亮片段', marks > 0, `mark 数 ${marks}`);
  await page.locator('mark').first().hover();
  await page.waitForTimeout(200);
  const activeCards = await page.evaluate(
    `document.querySelectorAll('li.border-accent').length`,
  );
  check('悬停原文片段时右侧规则卡同步高亮', activeCards > 0, `高亮卡 ${activeCards}`);
  await page.screenshot({ path: `${OUT}/1440-affairs.png`, fullPage: false });

  // ---------- 流 2：冷门表自动回退「通用公文基础校验」 ----------
  // （放在最后：需要一份全新的、未被手动锁定的学生自查会话）

  // ---------- 流 3：手动锁定后保持锁定 + 非打断切换建议 ----------
  await page.getByRole('button', { name: '学生自查' }).click();
  await page.waitForTimeout(600);
  await page.locator('header button[title*="切换表格场景"]').click();
  await page.waitForTimeout(500);
  const radios = page.locator('button[role="menuitemradio"]');
  check('规则抽屉呈现「自动识别（推荐）」+ 9 套预设', (await radios.count()) === 10, `实际 ${await radios.count()}`);
  await page.getByRole('menuitemradio', { name: /评优评先/ }).click();
  await page.waitForTimeout(700);
  await page.keyboard.press('Escape');
  await page.waitForTimeout(300);

  const lockedLabel = await page.evaluate(
    `document.querySelector('header button[title*="切换表格场景"]')?.textContent.trim() ?? ''`,
  );
  check('手动锁定后顶栏不再显示「自动识别」', lockedLabel.includes('评优评先') && !lockedLabel.includes('自动识别'), lockedLabel);
  await page.getByRole('button', { name: '更换文件', exact: true }).click();
  await page.locator('input[type="file"]').first().setInputFiles(GRADUATE_PATH);
  await page.waitForSelector('[aria-label="文档表格预览"] table', { timeout: 20000 });
  const suggestionReady = await page.waitForFunction(() =>
    Array.from(document.querySelectorAll('[role="status"]')).some((node) =>
      node.textContent.includes('看起来更像') && node.textContent.includes('毕业生'),
    ),
  null, { timeout: 20000 }).then(() => true, () => false);
  const suggestion = await page.evaluate(() => {
    const label = document.querySelector('header button[title*="切换表格场景"]')?.textContent.trim() ?? '';
    const status = Array.from(document.querySelectorAll('[role="status"]')).find((node) =>
      node.textContent.includes('看起来更像') && node.textContent.includes('毕业生'),
    );
    return {
      label,
      text: status?.textContent.trim() ?? '',
      canKeep: Array.from(status?.querySelectorAll('button') ?? []).some((button) => button.textContent.trim() === '保持当前'),
      dialogOpen: Boolean(document.querySelector('[role="dialog"]')),
    };
  });
  check(
    '手动锁定时给出不打断的切换建议（流 3）',
    suggestionReady && suggestion.label === lockedLabel && suggestion.canKeep && !suggestion.dialogOpen,
    `上传毕业生登记表后仍为 ${suggestion.label}；${suggestion.text}`,
  );
  await page.screenshot({ path: `${OUT}/1440-locked.png`, fullPage: false });

  // ---------- #rule= 专属链接覆盖自动模式 ----------
  await page.getByRole('button', { name: '学工部工作台' }).click();
  await page.waitForTimeout(500);
  await page.getByRole('button', { name: /填入：/ }).first().click();
  await page.waitForTimeout(400);
  await page.getByRole('button', { name: /写入本院标准/ }).click();
  await page.waitForTimeout(500);
  await page.getByRole('button', { name: '生成本院专属自查链接' }).click();
  await page.waitForTimeout(800);
  const ruleUrl = await page.evaluate(
    `(() => {
      const input = Array.from(document.querySelectorAll('input, textarea')).find((el) => (el.value ?? '').includes('#rule='));
      return input ? input.value : null;
    })()`,
  );
  check('学工部生成 #rule= 专属链接', Boolean(ruleUrl), ruleUrl ? ruleUrl.slice(0, 60) + '…' : '未找到');
  if (ruleUrl) {
    await page.goto(ruleUrl, { waitUntil: 'networkidle' });
    await page.waitForTimeout(800);
    const afterRuleLabel = await page.evaluate(
      `document.querySelector('header button[title*="切换表格场景"]')?.textContent.trim() ?? ''`,
    );
    check('#rule= 链接覆盖自动模式并锁定本院标准', !afterRuleLabel.includes('自动识别'), afterRuleLabel);
    const autoBadge = await page.evaluate(
      `document.body.innerText.includes('本批已自动锁定规范')`,
    );
    check('#rule= 下不再出现自动锁定提示', !autoBadge);
  }

  check('1440px 全站无横向溢出', await page.evaluate(
    'document.documentElement.scrollWidth === document.documentElement.clientWidth',
  ));

  // ---------- 流 2：冷门表自动回退「通用公文基础校验」 ----------
  await page.goto(BASE, { waitUntil: 'networkidle' });
  await page.waitForTimeout(600);
  await page.getByRole('button', { name: '学生自查', exact: true }).click();
  await page.waitForTimeout(400);
  await page.locator('input[type="file"]').first().setInputFiles(COLD_PATH);
  await page.waitForSelector('[aria-label="文档表格预览"]', { timeout: 20000 });
  await page.waitForTimeout(1500);
  const fallbackBar = await page.evaluate(
    `document.body.innerText.includes('未归入常见 9 类表') && document.body.innerText.includes('通用公文基础校验')`,
  );
  check('流 2：冷门表自动回退「通用公文基础校验」', fallbackBar);
  const coldErrors = await page.evaluate(
    `document.body.innerText.includes('还有') && document.body.innerText.includes('处必须改')`,
  );
  check('冷门表零误报（无「必须改」报错）', !coldErrors);
  await page.screenshot({ path: `${OUT}/1440-fallback.png`, fullPage: false });

  await context.close();
}

/* ------------------------------------------------------------------ */
/* 390px                                                               */
/* ------------------------------------------------------------------ */

{
  const { context, page } = await openPage(390, 844);
  await page.waitForTimeout(600);

  check('首页无横向溢出（390）', await page.evaluate(
    'document.documentElement.scrollWidth === document.documentElement.clientWidth',
  ));

  const navTabs = await page.evaluate(
    `Array.from(document.querySelectorAll('header nav[aria-label="主导航"] button')).map((b) => b.textContent.trim())`,
  );
  check('390px 顶栏仍为 3 个核心 Tab', navTabs.length === 3, navTabs.join(' | '));

  // 390px 下两层图层仍须逐行对齐，且中线与 clip-path 裁切边界重合
  const mobileLayers = await page.evaluate(`(() => {
    const root = document.querySelector('[role="slider"][aria-label="修复前后对比滑块"] > div');
    const [afterLayer, beforeLayer, divider] = Array.from(root.children);
    const rect = (node) => {
      const r = node.getBoundingClientRect();
      return { x: r.left, y: r.top, w: r.width, h: r.height };
    };
    return {
      afterRows: Array.from(afterLayer.querySelectorAll('li')).map(rect),
      beforeRows: Array.from(beforeLayer.querySelectorAll('li')).map(rect),
      rootRect: rect(root),
      dividerCenterX: rect(divider).x + rect(divider).w / 2,
      position: Number(root.parentElement.getAttribute('aria-valuenow')),
    };
  })()`);
  const mobileMisaligned = mobileLayers.afterRows.some((row, index) => {
    const other = mobileLayers.beforeRows[index];
    return (
      !other ||
      Math.abs(row.x - other.x) > 0.5 ||
      Math.abs(row.y - other.y) > 0.5 ||
      Math.abs(row.w - other.w) > 0.5 ||
      Math.abs(row.h - other.h) > 0.5
    );
  });
  check('390px 两层图层逐行像素级对齐', !mobileMisaligned, `rows=${mobileLayers.afterRows.length}`);

  const mobileExpectedX =
    mobileLayers.rootRect.x + (mobileLayers.rootRect.w * mobileLayers.position) / 100;
  check(
    '390px 分割中线与裁切边界重合',
    Math.abs(mobileLayers.dividerCenterX - mobileExpectedX) <= 1,
    `中线 ${mobileLayers.dividerCenterX.toFixed(1)}px / 期望 ${mobileExpectedX.toFixed(1)}px`,
  );

  // 触控滑动：指针坐标换算与图层坐标系一致
  await page.mouse.move(
    mobileLayers.rootRect.x + mobileLayers.rootRect.w * 0.3,
    mobileLayers.rootRect.y + mobileLayers.rootRect.h / 2,
  );
  await page.mouse.down();
  await page.mouse.move(
    mobileLayers.rootRect.x + mobileLayers.rootRect.w * 0.7,
    mobileLayers.rootRect.y + mobileLayers.rootRect.h / 2,
    { steps: 6 },
  );
  await page.mouse.up();
  const mobileMapped = Number(
    await page.locator('[role="slider"][aria-label="修复前后对比滑块"]').getAttribute('aria-valuenow'),
  );
  check(
    '390px 拖到 70% 处换算准确',
    Math.abs(mobileMapped - 70) <= 2,
    `aria-valuenow=${mobileMapped}`,
  );

  await page.screenshot({ path: `${OUT}/390-home.png`, fullPage: false });

  await page.getByRole('button', { name: '先用翻车样表试一把' }).click();
  await page.waitForSelector('[aria-label="文档表格预览"]', { timeout: 20000 });
  await page.waitForTimeout(1200);
  check('390px 学生自查无横向溢出', await page.evaluate(
    'document.documentElement.scrollWidth === document.documentElement.clientWidth',
  ));
  await page.screenshot({ path: `${OUT}/390-student.png`, fullPage: false });

  await page.getByRole('button', { name: '班委' }).click();
  await page.waitForTimeout(400);
  await page.getByRole('button', { name: /一键载入全班 \d+ 份演示样表/ }).click();
  await page.waitForSelector('[aria-label="全班质检大盘"]', { timeout: 60000 });
  await page.waitForTimeout(2500);
  check('390px 班委批审无横向溢出', await page.evaluate(
    'document.documentElement.scrollWidth === document.documentElement.clientWidth',
  ));
  await page.screenshot({ path: `${OUT}/390-batch.png`, fullPage: true });

  await context.close();
}

/* ------------------------------------------------------------------ */
/* 第二阶段：冷白画布、暗色技术区、真实交互与减少动态                     */
/* ------------------------------------------------------------------ */

const stage2FontRequests = [];

async function openStage2Page(width, height, reducedMotion = 'no-preference') {
  const context = await browser.newContext({ viewport: { width, height }, reducedMotion });
  context.on('request', (request) => {
    const url = new URL(request.url());
    if (url.protocol !== 'http:' && url.protocol !== 'https:') return;
    const external = url.origin !== new URL(BASE).origin;
    if (external && (request.resourceType() === 'font' || /\.(?:woff2?|ttf|otf)(?:$|\?)/i.test(url.href) || /(^|\.)fonts\.(?:googleapis|gstatic)\.com$/.test(url.hostname))) {
      stage2FontRequests.push(request.url());
    }
  });
  const page = await context.newPage();
  page.on('console', (msg) => {
    if (msg.type() === 'error' || msg.type() === 'warning') {
      consoleIssues.push(`[stage2 ${width} ${reducedMotion}] ${msg.type()}: ${msg.text()}`);
    }
  });
  page.on('pageerror', (error) => consoleIssues.push(`[stage2 ${width} ${reducedMotion}] pageerror: ${error.message}`));
  await page.addInitScript(() => {
    window.__stage2Animations = [];
    document.addEventListener('animationstart', (event) => {
      const element = event.target;
      if (!(element instanceof Element)) return;
      const style = getComputedStyle(element, event.pseudoElement || null);
      const properties = new Set();
      const visit = (rules) => {
        for (const rule of rules) {
          if (rule.type === CSSRule.KEYFRAMES_RULE && rule.name === event.animationName) {
            for (const frame of rule.cssRules) {
              for (const property of frame.style) properties.add(property);
            }
          } else if (rule.cssRules) visit(rule.cssRules);
        }
      };
      for (const sheet of document.styleSheets) {
        try { visit(sheet.cssRules); } catch { /* 跨域样式不影响本地动画取证。 */ }
      }
      let visible = style.display !== 'none' && style.visibility !== 'hidden' && Number(style.opacity) > 0;
      const rect = element.getBoundingClientRect();
      let left = Math.max(rect.left, 0);
      let top = Math.max(rect.top, 0);
      let right = Math.min(rect.right, innerWidth);
      let bottom = Math.min(rect.bottom, innerHeight);
      for (let parent = element.parentElement; parent; parent = parent.parentElement) {
        const parentStyle = getComputedStyle(parent);
        visible &&= parentStyle.display !== 'none' && parentStyle.visibility !== 'hidden' && Number(parentStyle.opacity) > 0;
        const bounds = parent.getBoundingClientRect();
        if (/(auto|scroll|hidden|clip)/.test(parentStyle.overflowX)) {
          left = Math.max(left, bounds.left);
          right = Math.min(right, bounds.right);
        }
        if (/(auto|scroll|hidden|clip)/.test(parentStyle.overflowY)) {
          top = Math.max(top, bounds.top);
          bottom = Math.min(bottom, bounds.bottom);
        }
      }
      window.__stage2Animations.push({
        name: event.animationName,
        pseudo: event.pseudoElement,
        classes: Array.from(element.classList),
        duration: style.animationDuration.split(',').map((value) => parseFloat(value) * (value.trim().endsWith('ms') ? 1 : 1000)),
        properties: Array.from(properties),
        visible: visible && right > left && bottom > top,
      });
    }, true);
  });
  return { context, page };
}

// 对比度使用每个文本节点实际继承的前景色和逐层合成的 computed background。
async function inspectStage2Surface(locator) {
  return locator.evaluate((root) => {
    const rgba = (value) => {
      const parts = value.match(/[\d.]+/g)?.map(Number) ?? [];
      return [parts[0] ?? 0, parts[1] ?? 0, parts[2] ?? 0, parts[3] ?? 1];
    };
    const over = (front, back) => [
      ...front.slice(0, 3).map((channel, index) => channel * front[3] + back[index] * (1 - front[3])),
      1,
    ];
    const background = (element) => {
      const layers = [];
      for (let node = element; node; node = node.parentElement) layers.push(rgba(getComputedStyle(node).backgroundColor));
      return layers.reverse().reduce((back, front) => over(front, back), [255, 255, 255, 1]);
    };
    const luminance = (color) => color.slice(0, 3).map((channel) => {
      const value = channel / 255;
      return value <= 0.04045 ? value / 12.92 : ((value + 0.055) / 1.055) ** 2.4;
    }).reduce((sum, value, index) => sum + value * [0.2126, 0.7152, 0.0722][index], 0);
    const ratio = (front, back) => {
      const values = [luminance(front), luminance(back)].sort((a, b) => b - a);
      return (values[0] + 0.05) / (values[1] + 0.05);
    };
    const darkText = [];
    const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT);
    while (walker.nextNode()) {
      const node = walker.currentNode;
      const element = node.parentElement;
      if (!node.textContent.trim() || element.closest('svg, style, script, .sr-only')) continue;
      const style = getComputedStyle(element);
      if (style.display === 'none' || style.visibility === 'hidden') continue;
      const range = document.createRange();
      range.selectNodeContents(node);
      const bounds = range.getBoundingClientRect();
      if (bounds.width <= 1 || bounds.height <= 1) continue;
      const bg = background(element);
      if (luminance(bg) >= 0.15) continue;
      const fg = rgba(style.color);
      for (let parent = element; parent; parent = parent.parentElement) fg[3] *= Number(getComputedStyle(parent).opacity);
      darkText.push({ text: node.textContent.trim().slice(0, 60), ratio: ratio(over(fg, bg), bg), bg: bg.slice(0, 3) });
    }
    const style = getComputedStyle(root);
    const outline = rgba(style.outlineColor);
    return {
      technical: root.classList.contains('technical-card'),
      background: style.backgroundColor,
      paintedBackground: background(root).slice(0, 3),
      darkTextCount: darkText.length,
      minimum: darkText.length ? Math.min(...darkText.map((item) => item.ratio)) : 0,
      failures: darkText.filter((item) => item.ratio < 4.5),
      focusVisible: root === document.activeElement && root.matches(':focus-visible'),
      outlineColor: style.outlineColor,
      outlineWidth: parseFloat(style.outlineWidth),
      outlineStyle: style.outlineStyle,
      outlineContrast: outline[3] ? ratio(over(outline, background(root)), background(root)) : 0,
    };
  });
}

async function checkStage2Dark(locator, name) {
  const surface = await inspectStage2Surface(locator);
  check(`${name}：实际背景为 rgb(11,18,32)`, surface.technical && surface.background === 'rgb(11, 18, 32)' && surface.paintedBackground.join(',') === '11,18,32', surface.background);
  check(`${name}：暗底可见文本对比度 ≥ 4.5`, surface.darkTextCount > 0 && surface.failures.length === 0, `文本 ${surface.darkTextCount}，最低 ${surface.minimum.toFixed(2)}；${JSON.stringify(surface.failures)}`);
}

async function checkStage2Focus(page, locator, name) {
  await page.keyboard.press('Tab');
  await locator.focus();
  const surface = await inspectStage2Surface(locator);
  check(name, surface.focusVisible && surface.outlineWidth >= 2 && surface.outlineStyle !== 'none' && surface.outlineContrast >= 3, `${surface.outlineColor} / ${surface.outlineWidth}px / 对比度 ${surface.outlineContrast.toFixed(2)}`);
}

async function startStage2ScoreObservation(page, sampleFrames) {
  await page.evaluate((frames) => {
    const read = () => {
      const score = document.querySelector('[role="img"][aria-label^="合规总分"]');
      const label = score?.getAttribute('aria-label') ?? '';
      const value = score?.querySelector('span.font-mono')?.textContent.trim() ?? '';
      return { label, target: Number(label.match(/合规总分\s+([\d.]+)/)?.[1] ?? NaN), value: value === '' ? null : Number(value) };
    };
    const baseline = read();
    const data = { baseline, changedAt: null, samples: [], frame: 0 };
    window.__stage2Score = data;
    const sample = () => {
      const state = read();
      const now = performance.now();
      if (Number.isFinite(state.target) && state.target !== baseline.target && data.changedAt === null) data.changedAt = now;
      data.samples.push({ ...state, time: now, elapsed: data.changedAt === null ? null : now - data.changedAt });
    };
    const observer = new MutationObserver(sample);
    observer.observe(document.body, { subtree: true, childList: true, characterData: true, attributes: true, attributeFilter: ['aria-label', 'disabled'] });
    if (frames) {
      const tick = () => { sample(); data.frame = requestAnimationFrame(tick); };
      data.frame = requestAnimationFrame(tick);
    }
    sample();
    window.__stage2StopScore = () => {
      cancelAnimationFrame(data.frame);
      observer.disconnect();
      sample();
      return { baseline: data.baseline, samples: data.samples };
    };
  }, sampleFrames);
}

async function waitStage2Diagnosis(page) {
  await page.waitForFunction(() => {
    const score = document.querySelector('[role="img"][aria-label^="合规总分"]');
    const target = Number(score?.getAttribute('aria-label')?.match(/合规总分\s+([\d.]+)/)?.[1]);
    const value = Number(score?.querySelector('span.font-mono')?.textContent.trim());
    const download = Array.from(document.querySelectorAll('button')).find((button) => button.textContent.includes('下载规范 .docx'));
    return document.querySelector('[aria-label="文档表格预览"] table') && score && Number.isFinite(target) && value === target && download && !download.disabled;
  }, null, { timeout: 20000 });
}

async function checkLandingLayout(page, width) {
  const layout = await page.evaluate(() => {
    const hero = document.querySelector('[aria-label="首屏"]');
    const rect = (el) => el.getBoundingClientRect();
    const fits = (el) => el.scrollWidth <= el.clientWidth && rect(el).left >= 0 && rect(el).right <= innerWidth;
    const lines = Array.from(hero.querySelectorAll('h1 > span'));
    const gradient = getComputedStyle(lines[1].querySelector('span'));
    const eyebrow = hero.querySelector('p');
    const [upload, demo] = hero.querySelectorAll('button');
    const slider = hero.querySelector('[role="slider"]');
    const [after, before, divider] = slider.firstElementChild.children;
    const center = (rect(slider).left + rect(slider).right) / 2;
    const scores = Array.from(hero.querySelectorAll('figure p'));
    const cards = Array.from(document.querySelectorAll('[aria-label="三端协同"] button'));
    const aligned = (a, b) => ['x', 'y', 'width', 'height'].every((key) => Math.abs(rect(a)[key] - rect(b)[key]) < 0.5);
    const textFits = (el, left, right) => {
      const range = document.createRange();
      range.selectNodeContents(el);
      const bounds = range.getBoundingClientRect();
      return bounds.left >= left && bounds.right <= right && bounds.width > 0;
    };
    const rows = Array.from(before.querySelectorAll('li'));
    const otherRows = after.querySelectorAll('li');
    return {
      title: lines.map((el) => el.textContent.trim()).join('|'),
      twoLines: lines.length === 2 && lines.every((line) => fits(line) &&
        Math.abs(rect(line).height - parseFloat(getComputedStyle(line).lineHeight)) < 1),
      gradient: gradient.backgroundClip === 'text' && gradient.backgroundImage.includes('linear-gradient') &&
        gradient.backgroundColor === 'rgba(0, 0, 0, 0)' && gradient.textDecorationLine === 'none',
      pill: parseFloat(getComputedStyle(eyebrow).borderRadius) >= rect(eyebrow).height / 2,
      buttons: rect(upload).height === rect(demo).height && getComputedStyle(demo).borderWidth === '1px' &&
        getComputedStyle(demo).backgroundColor === 'rgb(255, 255, 255)',
      scores: slider.getAttribute('aria-valuenow') === '50' && Math.abs(rect(divider).left + rect(divider).width / 2 - center) < 0.5 &&
        scores.length === 2 && scores[0].textContent.trim() === '60 分 · 3 处必须改 + 1 处建议改' &&
        scores[1].textContent.trim() === '100 分 · 0 错误，可直接交' &&
        textFits(scores[0], rect(slider).left, center - 1) && textFits(scores[1], center + 1, rect(slider).right),
      birth: rows.some((row, i) => row.textContent.includes('出生年月') &&
        row.firstElementChild.lastElementChild.textContent === '2005/9/15' &&
        otherRows[i].lastElementChild.firstElementChild.textContent === '2005年09月'),
      table: rows.length === 4 && otherRows.length === 4 && rows.every((row, i) => {
        const other = otherRows[i];
        const oldValue = row.firstElementChild.lastElementChild;
        const newValue = other.lastElementChild.firstElementChild;
        return aligned(row, other) && aligned(row.firstElementChild, other.firstElementChild) &&
          aligned(row.lastElementChild, other.lastElementChild) && getComputedStyle(oldValue).fontSize === getComputedStyle(newValue).fontSize &&
          textFits(oldValue, rect(row).left, center - 1) && textFits(newValue, center + 1, rect(other).right) &&
          rect(oldValue).height <= rect(row).height && rect(newValue).height <= rect(other).height;
      }),
      cards: cards.length === 3 && cards.every((card, i) => fits(card) &&
        Math.abs(rect(card).width - rect(cards[0]).width) < 0.5 && rect(card).height === rect(cards[0]).height &&
        (innerWidth < 768 ? rect(card).left === rect(cards[0]).left && (!i || rect(card).top > rect(cards[i - 1]).bottom)
          : rect(card).top === rect(cards[0]).top && rect(card).bottom <= innerHeight)),
    };
  });
  check(`${width} Hero 标题恰好两行且文字渐变无底块`, layout.title === '大学四年的 Word 表格|一次填对，零返工' && layout.twoLines && layout.gradient, layout.title);
  check(`${width} Hero 微胶囊与等高主次按钮`, layout.pill && layout.buttons);
  check(`${width} 默认 50% 中线左右分数与说明完整`, layout.scores);
  check(`${width} 出生年月演示 2005/9/15 → 2005年09月`, layout.birth);
  check(`${width} 四行表格等宽等高、字号一致且值避开中线`, layout.table);
  check(`${width} 三端入口等宽对齐，移动端单列堆叠`, layout.cards);
}

async function checkSegmentedNav(page, width) {
  const nav = page.getByRole('navigation', { name: '主导航' });
  const student = nav.getByRole('button', { name: /^(学生自查|自查)$/ });
  const brand = page.getByRole('button', { name: '格度 UniForm，返回首页' });
  const keyboardRing = (node) => node.matches(':focus-visible') &&
    getComputedStyle(node).boxShadow.includes('rgba(37, 99, 235, 0.4) 0px 0px 0px 2px');
  await student.click();
  const active = await student.evaluate((node) => {
    const style = getComputedStyle(node);
    const group = getComputedStyle(node.parentElement);
    for (let parent = node; parent && parent !== document.body; parent = parent.parentElement) {
      if (getComputedStyle(parent).overflow !== 'visible') return false;
    }
    return node.getAttribute('aria-current') === 'page' && style.backgroundColor === 'rgb(255, 255, 255)' &&
      style.borderWidth === '0px' && style.borderRadius === '7px' && style.boxShadow !== 'none' &&
      !node.matches(':focus-visible') && group.borderRadius === '10px' && group.padding === '4px';
  });
  check(`${width} 自查激活态无底边、祖先无裁切`, active);
  await page.keyboard.press('Shift+Tab');
  const brandRing = await brand.evaluate(keyboardRing);
  await page.keyboard.press('Tab');
  check(`${width} 品牌和激活 Tab 键盘聚焦显示柔和蓝环`, brandRing && await student.evaluate(keyboardRing));
  await page.locator('header').screenshot({ path: `${OUT}/stage2-${width}-nav.png` });
  await brand.click();
  check(`${width} 鼠标点击品牌无边框或焦点环`, await brand.evaluate((node) => {
    const style = getComputedStyle(node);
    return !node.matches(':focus-visible') && style.borderWidth === '0px' &&
      (style.outlineStyle === 'none' || style.outlineColor === 'rgba(0, 0, 0, 0)') && !style.boxShadow.includes('37, 99, 235');
  }));
  await page.getByRole('slider', { name: '修复前后对比滑块' }).waitFor();
}

async function checkScenarioGrid(page, width) {
  const section = page.locator('[aria-label="大一到大四表格索引"]');
  const grid = await section.evaluate((root) => {
    const cards = [...root.querySelectorAll('button[data-preset-id]')];
    const roles = [...document.querySelectorAll('[aria-label="三端协同"] button')];
    const columns = innerWidth >= 1024 ? 3 : innerWidth >= 768 ? 2 : 1;
    const boxes = cards.map((card) => card.getBoundingClientRect());
    const title = getComputedStyle(root.querySelector('h2'));
    const filters = root.querySelector('[aria-label="按场景筛选"]');
    const badges = [...document.querySelectorAll('footer ul li')];
    return {
      heading: title.fontFamily === getComputedStyle(document.querySelector('[aria-label="三端协同"] h2')).fontFamily && title.fontWeight === '700',
      filters: getComputedStyle(filters).borderRadius === '10px' && getComputedStyle(filters).padding === '4px',
      aligned: boxes.length === 9 && boxes.every((box, i) => {
        const column = i % columns;
        const reference = roles[column].getBoundingClientRect();
        return (columns === 2 || (Math.abs(box.left - reference.left) < 0.5 && Math.abs(box.right - reference.right) < 0.5)) &&
          box.top === boxes[i - column].top && (!column || box.left > boxes[i - 1].right) &&
          (i < columns || box.top > boxes[i - columns].bottom) && Math.abs(box.height - boxes[0].height) < 0.5;
      }),
      warnings: cards.every((card) => card.innerText.includes('最易踩坑') && card.scrollWidth <= card.clientWidth &&
        card.lastElementChild.firstElementChild.getBoundingClientRect().width === 6),
      footer: badges.map((li) => li.innerText).join('|'),
    };
  });
  check(`${width} 场景网格等高、与三端卡片边缘重合且含提示条`, grid.aligned && grid.warnings);
  check(`${width} 下半屏标题、分段条和三枚工程徽章`, grid.heading && grid.filters && grid.footer === '文档外发 0 B|端侧离线引擎就绪|90 份真表 + 26 份通知验证');
  const capabilities = page.getByRole('region', { name: '6 项高校专属硬核细节' });
  const matrix = await capabilities.evaluate(root => {
    const boxes = [...root.querySelectorAll('li')].map(li => li.getBoundingClientRect());
    const cols = innerWidth >= 1024 ? 3 : innerWidth >= 640 ? 2 : 1;
    return {
      titles: [...root.querySelectorAll('h3')].map(h => h.lastChild.textContent),
      fits: boxes.length === 6 && boxes.every((box, i) => box.right <= innerWidth && box.left >= 0 &&
        box.top === boxes[i - i % cols].top && Math.abs(box.width - boxes[0].width) < 0.5 &&
        (i < cols || box.top > boxes[i - cols].bottom)) &&
        root.previousElementSibling.getAttribute('aria-label') === '三端协同' &&
        root.nextElementSibling.getAttribute('aria-label') === '大一到大四表格索引',
    };
  });
  check(`${width} 六项能力矩阵顺序、布局和文案`, matrix.fits && matrix.titles.join('|') ===
    'OOXML 原地无损写回|端侧离线 ONNX OCR|本地档案卡一键预填|原版空表基准校准|批量代修 + 防乱码汇总|隐形暗雷与方框打勾');
  await section.screenshot({ path: `${OUT}/stage2-${width}-grid.png` });
  const filters = section.getByRole('group', { name: '按场景筛选' });
  for (const [label, digits] of [['评优资助', '1234'], ['毕业实践', '567'], ['学业深造', '89'], ['全部 9 类', '123456789']]) {
    const filter = filters.getByRole('button', { name: label });
    await filter.click();
    const numbers = await section.locator('[data-preset-id] .tabular-nums').allTextContents();
    const active = await filter.evaluate((node) => node.getAttribute('aria-pressed') === 'true' &&
      getComputedStyle(node).borderRadius === '7px' && getComputedStyle(node).backgroundColor === 'rgb(255, 255, 255)' &&
      document.documentElement.scrollWidth <= innerWidth);
    check(`${width} 筛选 ${label} 保留原编号、无横向溢出`, active && numbers.join('') === [...digits].map((n) => '0' + n).join(''));
  }
}

async function checkStage2Home(page, width, label) {
  await page.waitForFunction(() => document.querySelector('[aria-label="首屏"] [role="slider"]'));
  await checkLandingLayout(page, width);
  await page.screenshot({ path: `${OUT}/stage2-${label}-home.png` });
  if (width === 390) await page.locator('[aria-label="三端协同"]').screenshot({ path: `${OUT}/stage2-390-roles.png` });
  await checkScenarioGrid(page, width);
  await checkSegmentedNav(page, width);
  const layout = await page.evaluate(() => {
    const brand = document.querySelector('header button[title="回到首页概览"]');
    const spans = Array.from(brand?.querySelectorAll('span') ?? []);
    return {
      overflow: Math.max(document.documentElement.scrollWidth, document.body.scrollWidth) - document.documentElement.clientWidth,
      brand: spans.map((span) => {
        const range = document.createRange();
        range.selectNodeContents(span);
        return { text: span.textContent.trim(), nowrap: getComputedStyle(span).whiteSpace === 'nowrap', lines: range.getClientRects().length };
      }),
    };
  });
  check(`stage2 ${label} 首页横向 overflow = 0`, layout.overflow === 0, `${layout.overflow}px`);
  check(`stage2 ${label} 品牌保持单行 nowrap`, layout.brand.length === 2 && layout.brand.every((item) => item.nowrap && item.lines === 1), JSON.stringify(layout.brand));

  const logos = await page.evaluate(() => {
    const header = document.querySelector('header button[title="回到首页概览"] > svg');
    const hero = document.querySelector('[aria-label="首屏"] figure svg');
    const allIds = Array.from(document.querySelectorAll('svg[id], svg [id]')).map((node) => node.id);
    const inspect = (svg) => {
      if (!svg) return null;
      const gradients = Array.from(svg.querySelectorAll('linearGradient'));
      const references = Array.from(svg.querySelectorAll('[stroke], [fill]')).flatMap((node) =>
        ['stroke', 'fill'].map((attribute) => node.getAttribute(attribute)?.match(/^url\(#(.+)\)$/)?.[1]).filter(Boolean),
      );
      const box = svg.viewBox.baseVal;
      const backgrounds = Array.from(svg.querySelectorAll('rect')).filter((rect) =>
        rect.x.baseVal.value <= box.x && rect.y.baseVal.value <= box.y &&
        rect.x.baseVal.value + rect.width.baseVal.value >= box.x + box.width &&
        rect.y.baseVal.value + rect.height.baseVal.value >= box.y + box.height,
      );
      return {
        ids: gradients.map((node) => node.id),
        localReferences: references.length > 0 && references.every((id) => gradients.some((node) => node.id === id)),
        backgrounds: backgrounds.length,
      };
    };
    return { header: inspect(header), hero: inspect(hero), allIds, unique: new Set(allIds).size === allIds.length };
  });
  check(`stage2 ${label} 顶栏 / Hero Logo 渐变 ID 唯一且本地引用有效`, logos.header?.ids.length > 0 && logos.hero?.ids.length > 0 && logos.header.localReferences && logos.hero.localReferences && logos.unique && new Set([...logos.header.ids, ...logos.hero.ids]).size === logos.header.ids.length + logos.hero.ids.length, JSON.stringify(logos));
  check(`stage2 ${label} 两个 Logo 均无铺满画布的背景 rect`, Boolean(logos.header && logos.hero) && logos.header.backgrounds === 0 && logos.hero.backgrounds === 0);

  const grid = await page.evaluate(() => {
    const hero = document.querySelector('[aria-label="首屏"]');
    const dots = getComputedStyle(hero, '::before');
    return {
      heroOnly: dots.backgroundImage.includes('radial-gradient') && dots.backgroundImage.includes('rgba(15, 23, 42, 0.07)') &&
        dots.backgroundSize === '20px 20px' && dots.maskImage.includes('radial-gradient'),
      elsewhere: Array.from(document.querySelectorAll('body *')).filter((node) => node !== hero &&
        [null, '::before'].some((pseudo) => getComputedStyle(node, pseudo).backgroundImage.includes('radial-gradient'))).length,
      body: getComputedStyle(document.body).backgroundImage,
    };
  });
  check(`stage2 ${label} 工程点阵只在 Hero`, grid.heroOnly && grid.elsewhere === 0 && grid.body === 'none', JSON.stringify(grid));
  const slider = page.getByRole('slider', { name: '修复前后对比滑块' });
  await checkStage2Focus(page, slider, `stage2 ${label} Slider 键盘焦点轮廓清晰`);
  await page.keyboard.press('Home');
  const home = Number(await slider.getAttribute('aria-valuenow'));
  await page.keyboard.press('ArrowRight');
  const right = Number(await slider.getAttribute('aria-valuenow'));
  await page.keyboard.press('End');
  const end = Number(await slider.getAttribute('aria-valuenow'));
  await page.keyboard.press('ArrowLeft');
  const left = Number(await slider.getAttribute('aria-valuenow'));
  check(`stage2 ${label} Slider 支持 Home / End / 双向键`, home === 0 && right > home && end === 100 && left < end, `${home} → ${right} → ${end} → ${left}`);
}

// 每档首页使用独立 context，桌面完整流程不会继承旧验收的规则或草稿。
for (const [width, height] of [[1440, 900], [1280, 800], [390, 844], [1024, 900], [1920, 1080]]) {
  const { context, page } = await openStage2Page(width, height);
  await page.goto(BASE, { waitUntil: 'networkidle' });
  await checkStage2Home(page, width, String(width));
  if (width !== 1440) {
    await context.close();
    continue;
  }

  const tokens = await page.evaluate(() => {
    const style = getComputedStyle(document.documentElement);
    return Object.fromEntries(['--bg', '--ink', '--accent', '--signal'].map((name) => [name, style.getPropertyValue(name).trim().toUpperCase()]));
  });
  check('stage2 root 冷白 / 墨色 / 蓝 / 青色 tokens', tokens['--bg'] === '#F4F7FB' && tokens['--ink'] === '#0F172A' && tokens['--accent'] === '#2563EB' && tokens['--signal'] === '#06B6D4', JSON.stringify(tokens));
  const faviconHref = await page.locator('link[rel~="icon"]').first().getAttribute('href');
  const favicon = faviconHref ? await context.request.get(new URL(faviconHref, BASE).href) : null;
  check('stage2 favicon 为可访问的 /favicon.svg', Boolean(favicon && favicon.ok()) && new URL(faviconHref, BASE).pathname === '/favicon.svg' && /<svg\b/.test(await favicon.text()), faviconHref ?? '缺少 favicon');
  const figure = page.locator('[aria-label="首屏"] figure');
  const panel = await inspectStage2Surface(figure);
  const titleBar = await inspectStage2Surface(figure.locator(':scope > div').first());
  check('Hero 对比卡白色外壳与石墨色标题栏', panel.background === 'rgb(255, 255, 255)' && titleBar.background === 'rgb(15, 23, 42)');
  check('Hero 标题栏文字对比度 ≥ 4.5', titleBar.darkTextCount > 0 && titleBar.failures.length === 0, `最低 ${titleBar.minimum.toFixed(2)}`);
  await page.getByRole('button', { name: /先用翻车样表试一把/ }).click();
  await waitStage2Diagnosis(page);

  const scan = await page.evaluate(() => {
    const element = document.querySelector('.inspection-scan');
    const style = element && getComputedStyle(element, '::after');
    return {
      exists: Boolean(element),
      duration: style?.animationDuration ?? '',
      events: window.__stage2Animations.filter((event) => event.classes.includes('inspection-scan')),
    };
  });
  check('stage2 样表触发真实 300ms 扫描，::after 仅动画 transform / opacity', scan.exists && scan.duration === '0.3s' && scan.events.some((event) => event.pseudo === '::after' && event.duration.includes(300) && event.properties.includes('transform') && event.properties.includes('opacity') && event.properties.every((name) => ['transform', 'opacity'].includes(name))), JSON.stringify(scan));
  const score = await page.locator('[aria-label="问题清单"] [role="img"][aria-label^="合规总分"]').evaluate((node) => {
    const numeric = Array.from(node.querySelectorAll('span')).filter((span) => span.childElementCount === 0 && /^\d+(?:\.\d+)?$/.test(span.textContent.trim()));
    return { label: node.getAttribute('aria-label'), count: numeric.length, mono: numeric.every((span) => span.classList.contains('font-mono') && /mono/i.test(getComputedStyle(span).fontFamily)) };
  });
  check('stage2 合规总分有 role img / aria-label 且数字使用 font-mono', /^合规总分\s+\d+/.test(score.label) && score.count > 0 && score.mono, JSON.stringify(score));

  const counts = await page.locator('[aria-label="问题清单"]').textContent();
  const tableText = page.locator('[aria-label="文档表格预览"] table').first();
  check('实测样表原值及 60 分、3 处必须改、1 处建议改与 Hero 一致',
    score.label === '合规总分 60 / 100' && /必须改\s*3/.test(counts) && /建议改\s*1/.test(counts) && (await tableText.innerText()).includes('2005/9/15'));
  const detailsButton = page.locator('[aria-label="问题清单"]').getByRole('button', { name: '技术详情', exact: true }).first();
  await detailsButton.click();
  const details = detailsButton.locator('xpath=../following-sibling::dl[1]');
  await page.waitForFunction(() => Array.from(document.querySelectorAll('[aria-label="问题清单"] button')).some((button) => button.textContent.trim() === '技术详情' && button.parentElement?.nextElementSibling?.matches('dl.technical-card')));
  check('stage2 技术详情按钮展开相邻 dl.technical-card', (await details.evaluate((node) => node.matches('dl.technical-card'))) && await details.isVisible() && await detailsButton.getAttribute('aria-expanded') === 'true');
  await checkStage2Dark(details, 'stage2 技术详情');
  await checkStage2Focus(page, detailsButton, 'stage2 技术详情按钮键盘焦点清晰');

  const preview = page.locator('[aria-label="文档表格预览"]');
  await preview.locator('table').first().scrollIntoViewIfNeeded();
  const paper = await preview.evaluate((root) => {
    const sheet = root.querySelector('.card-surface');
    let tableBackground = '';
    for (let node = root.querySelector('table'); node; node = node.parentElement) {
      const background = getComputedStyle(node).backgroundColor;
      if (background === 'transparent' || /rgba\([^)]*,\s*0\)$/.test(background)) continue;
      tableBackground = background;
      break;
    }
    return { paper: sheet && getComputedStyle(sheet).backgroundColor, table: tableBackground };
  });
  check('stage2 实际 Word 纸张及表格继承背景为白色', paper.paper === 'rgb(255, 255, 255)' && paper.table === 'rgb(255, 255, 255)', JSON.stringify(paper));
  await page.screenshot({ path: `${OUT}/stage2-1440-diagnostics.png`, fullPage: false });

  await startStage2ScoreObservation(page, true);
  await page.getByRole('button', { name: /^一键无损修复/ }).click();
  await page.waitForFunction(() => {
    const data = window.__stage2Score;
    const latest = data.samples.at(-1);
    const complete = Array.from(document.querySelectorAll('button')).some((button) => Array.from(button.querySelectorAll('span')).some((span) => span.textContent.trim() === '已全部修复' && getComputedStyle(span).display !== 'none'));
    const rolled = data.changedAt === null || performance.now() - data.changedAt >= 240;
    return complete && rolled && latest && latest.value === latest.target && document.querySelector('#edit-diff-body, button[aria-controls="edit-diff-body"]');
  }, null, { timeout: 20000 });
  const roll = await page.evaluate(() => window.__stage2StopScore());
  const finalScore = roll.samples.at(-1);
  const repairedText = await tableText.innerText();
  check('修复后预览为 2005年09月 且得分 100', finalScore.target === 100 && repairedText.includes('2005年09月') && !repairedText.includes('2005/9/15'));
  const changedScore = roll.baseline.target !== finalScore.target;
  const during = roll.samples.filter((sample) => sample.elapsed !== null && sample.elapsed >= 0 && sample.elapsed <= 240 && sample.target === finalScore.target);
  const lower = Math.min(roll.baseline.value, finalScore.target);
  const upper = Math.max(roll.baseline.value, finalScore.target);
  check('stage2 修复得分在 240ms 内有真实数字滚动（同分不误报）', !changedScore || during.some((sample) => sample.value > lower && sample.value < upper), `修复前 ${roll.baseline.value}，目标 ${finalScore.target}；240ms 采样 ${[...new Set(during.map((sample) => sample.value))].join(', ')}`);
  const direction = Math.sign(finalScore.target - roll.baseline.value);
  check('stage2 分数滚动保持在起止值之间并单向逼近目标', during.every((sample, index) =>
    sample.value >= lower && sample.value <= upper &&
    (index === 0 || direction * (sample.value - during[index - 1].value) >= 0),
  ), `${roll.baseline.value} → ${finalScore.target}`);
  check('stage2 修复末值与 aria-label 目标一致', Number.isFinite(finalScore.target) && finalScore.value === finalScore.target, `${finalScore.value} / ${finalScore.label}`);
  const confirms = await page.evaluate(() => window.__stage2Animations.filter((event) => event.classes.includes('cell-confirm')));
  check('stage2 修复时可见 cell-confirm 播放 180ms 动画', confirms.some((event) => event.visible && event.name === 'cell-confirm' && event.duration.includes(180)), JSON.stringify(confirms));
  check('stage2 修复结束显示「已全部修复」且可下载规范文档', await page.getByRole('button', { name: /^已全部修复/ }).isVisible() && await page.getByRole('button', { name: '下载规范 .docx', exact: true }).isEnabled());

  const diffButton = page.locator('button[aria-controls="edit-diff-body"]');
  await diffButton.click();
  await page.waitForFunction(() => document.querySelector('#edit-diff-body.technical-card li'));
  await checkStage2Dark(page.locator('#edit-diff-body'), 'stage2 写回 XML diff');
  const changes = await page.locator('#edit-diff-body li').allTextContents();
  check('一键修复展开本次 4 处明细，含原值、写回值和文件名',
    (await diffButton.textContent()).trim() === '查看本次逐格改动明细（4 处）' &&
    changes.length === 4 && changes.every(text => text.includes('自动修复')) &&
    changes.some(text => /民族.*原文：汉→写回：汉族/.test(text)) &&
    changes.some(text => /政治面貌.*原文：团员→写回：共青团员/.test(text)) &&
    changes.some(text => /出生年月.*原文：2005\/9\/15→写回：2005年09月/.test(text)) &&
    changes.some(text => /原文：新建 Word 文档\.docx→写回：2024010102-陆知行-国家奖学金申请表\.docx/.test(text)));
  await page.screenshot({ path: `${OUT}/stage2-1440-fixed-diff.png`, fullPage: false });
  const editableCell = preview.locator('td[title="双击或按 Enter 可原地改字"]').first();
  await editableCell.focus();
  await editableCell.press('Enter');
  const cellInput = preview.locator('textarea');
  await cellInput.waitFor({ state: 'visible' });
  const cellLabel = await cellInput.getAttribute('aria-label');
  check('stage2 键盘编辑单元格后 textarea 有坐标 aria-label 且获得焦点', /^编辑 Table \d+ · R\d+C\d+$/.test(cellLabel ?? '') && await cellInput.evaluate((node) => node === document.activeElement), cellLabel ?? '缺少 aria-label');
  await page.screenshot({ path: `${OUT}/stage2-1440-cell-input.png`, fullPage: false });
  await cellInput.press('Escape');
  await page.waitForFunction(() => document.activeElement?.matches('td[tabindex="0"]'));
  check('stage2 Escape 退出编辑并将焦点还给单元格', await editableCell.evaluate((node) => node === document.activeElement));

  await page.getByRole('button', { name: '更换文件', exact: true }).click();
  await page.waitForFunction(() => document.querySelector('input[type="file"]') && !document.querySelector('[aria-label="文档表格预览"]'));
  const uploadGrid = await page.evaluate(() => {
    const grids = Array.from(document.querySelectorAll('.engineering-grid'));
    return {
      count: grids.length,
      uploadOnly: grids.length === 1 && Boolean(grids[0].querySelector('input[type="file"]')) && getComputedStyle(grids[0]).backgroundImage.includes('radial-gradient'),
      elsewhere: Array.from(document.querySelectorAll('body *')).filter((node) => getComputedStyle(node).backgroundImage.includes('radial-gradient') && !node.closest('.engineering-grid')).length,
    };
  });
  check('stage2 上传页工程点阵限定在上传区域', uploadGrid.uploadOnly && uploadGrid.elsewhere === 0, JSON.stringify(uploadGrid));
  await page.screenshot({ path: `${OUT}/stage2-1440-upload.png`, fullPage: false });
  await context.close();
}

{
  const { context, page } = await openStage2Page(1440, 900, 'reduce');
  await page.goto(BASE, { waitUntil: 'networkidle' });
  await page.waitForFunction(() => document.querySelector('[aria-label="首屏"] [role="slider"]'));
  const reducedHome = await page.evaluate(() => ({
    reduce: matchMedia('(prefers-reduced-motion: reduce)').matches,
    running: document.getAnimations().filter((animation) => animation.pending || animation.playState === 'running').length,
    starts: window.__stage2Animations.length,
  }));
  check('stage2 reduce 首页无自动动画', reducedHome.reduce && reducedHome.running === 0 && reducedHome.starts === 0, JSON.stringify(reducedHome));
  await checkStage2Focus(page, page.getByRole('slider', { name: '修复前后对比滑块' }), 'stage2 reduce Slider 焦点保持可见');
  await page.screenshot({ path: `${OUT}/stage2-reduce-home.png`, fullPage: false });
  await page.getByRole('button', { name: /先用翻车样表试一把/ }).click();
  await waitStage2Diagnosis(page);
  const reducedScan = await page.evaluate(() => {
    const scan = document.querySelector('.inspection-scan');
    return {
      display: scan && getComputedStyle(scan).display,
      afterAnimation: scan && getComputedStyle(scan, '::after').animationName,
      starts: window.__stage2Animations.filter((event) => event.classes.includes('inspection-scan')).length,
    };
  });
  check('stage2 reduce 样表扫描 display:none 且 ::after 无动画', reducedScan.display === 'none' && reducedScan.afterAnimation === 'none' && reducedScan.starts === 0, JSON.stringify(reducedScan));
  await startStage2ScoreObservation(page, false);
  await page.getByRole('button', { name: /^一键无损修复/ }).click();
  await page.waitForFunction(() => {
    const complete = Array.from(document.querySelectorAll('button')).some((button) => Array.from(button.querySelectorAll('span')).some((span) => span.textContent.trim() === '已全部修复' && getComputedStyle(span).display !== 'none'));
    const score = document.querySelector('[role="img"][aria-label^="合规总分"]');
    const target = Number(score?.getAttribute('aria-label')?.match(/合规总分\s+([\d.]+)/)?.[1]);
    return complete && Number.isFinite(target) && Number(score?.querySelector('span.font-mono')?.textContent.trim()) === target;
  }, null, { timeout: 20000 });
  const immediate = await page.evaluate(() => window.__stage2StopScore());
  const final = immediate.samples.at(-1);
  const newTargets = immediate.samples.filter((sample) => sample.target !== immediate.baseline.target && Number.isFinite(sample.target));
  check('stage2 reduce 修复得分立即匹配目标，不经过滚动中间值', Number.isFinite(final.target) && final.value === final.target && newTargets.every((sample) => sample.value === sample.target), `修复前 ${immediate.baseline.value}；目标 / 显示 ${newTargets.map((sample) => `${sample.target}/${sample.value}`).join(', ') || `${final.target}/${final.value}（同分）`}`);
  const reduceEffects = await page.evaluate(() => ({
    starts: window.__stage2Animations.filter((event) => event.classes.some((name) => ['cell-confirm', 'score-pop', 'inspection-scan'].includes(name))),
    scanDisplay: getComputedStyle(document.querySelector('.inspection-scan')).display,
    running: document.getAnimations().filter((animation) => animation.pending || animation.playState === 'running').length,
  }));
  check('stage2 reduce 修复后扫描隐藏、确认 / 得分动画均停用', reduceEffects.scanDisplay === 'none' && reduceEffects.starts.length === 0 && reduceEffects.running === 0, JSON.stringify(reduceEffects));
  await page.locator('button[aria-controls="edit-diff-body"]').click();
  await page.waitForFunction(() => document.querySelector('#edit-diff-body.technical-card li'));
  await checkStage2Dark(page.locator('#edit-diff-body'), 'stage2 reduce 写回 XML diff');
  await page.screenshot({ path: `${OUT}/stage2-reduce-fixed-diff.png`, fullPage: false });
  await context.close();
}
check('stage2 所有独立 context 外部字体请求为 0', stage2FontRequests.length === 0, `${stage2FontRequests.length} 次；${[...new Set(stage2FontRequests)].join(', ')}`);

await browser.close();

/* ------------------------------------------------------------------ */
/* 汇总                                                                */
/* ------------------------------------------------------------------ */

console.log('\n=== 控制台 error / warning ===');
if (consoleIssues.length === 0) console.log('（无）');
else consoleIssues.forEach((line) => console.log(line));

const failed = results.filter((item) => !item.ok);
console.log(`\n=== 汇总：${results.length - failed.length}/${results.length} 通过 ===`);
if (failed.length > 0) {
  failed.forEach((item) => console.log(`FAIL ${item.name} ${item.detail}`));
  process.exitCode = 1;
}
