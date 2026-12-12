/**
 * v1.5.2 端到端实测验收脚本（1440px + 390px）.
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

const browser = await chromium.launch();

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
  const diffCount = await page.evaluate(
    `Array.from(document.querySelectorAll('li')).filter((li) => li.querySelector('.line-through') && li.querySelector('.text-accent')).length`,
  );
  check('报错卡内渲染行内 Diff（删除线 → 藏青）', diffCount > 0, `命中 ${diffCount} 条`);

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
  await radios.nth(2).click();
  await page.waitForTimeout(700);
  await page.keyboard.press('Escape');
  await page.waitForTimeout(300);

  const lockedLabel = await page.evaluate(
    `document.querySelector('header button[title*="切换表格场景"]')?.textContent.trim() ?? ''`,
  );
  check('手动锁定后顶栏不再显示「自动识别」', !lockedLabel.includes('自动识别'), lockedLabel);
  const suggestion = await page.evaluate(
    `document.body.innerText.includes('这看起来更像') || document.body.innerText.includes('看起来更像')`,
  );
  check('手动锁定时给出不打断的切换建议（流 3）', suggestion);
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
