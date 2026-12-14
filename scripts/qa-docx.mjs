import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import JSZip from 'jszip';
import { chromium } from 'playwright';

const base = process.env.BASE_URL ?? 'http://127.0.0.1:4173/';
const w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const r = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const opc = 'http://schemas.openxmlformats.org/package/2006';
const mime = 'application/vnd.openxmlformats-officedocument.wordprocessingml';
const ole = Buffer.from([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]);
const encrypted = Buffer.concat([ole, Buffer.alloc(4096), Buffer.from('EncryptedPackage', 'utf16le')]);
const run = (value) => `<w:r><w:t>${value}</w:t></w:r>`;
const row = (label, value) => `<w:tr><w:tc><w:p>${run(label)}</w:p></w:tc><w:tc><w:p>${run(value)}</w:p></w:tc></w:tr>`;
const table = (rows) => `<w:tbl><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="5000"/></w:tblGrid>${rows}</w:tbl>`;
const form = (header, value = '') => table(`<w:tr><w:trPr><w:trHeight w:val="100" w:hRule="exact"/></w:trPr>
  <w:tc><w:p><w:r><w:rPr><w:rFonts w:eastAsia="本校专用字体"/></w:rPr><w:t>${header}</w:t></w:r></w:p></w:tc>
  <w:tc><w:p>${run(value)}</w:p></w:tc></w:tr>`);

async function docx(body, { hidden = false, photo = false, page = false } = {}) {
  const zip = new JSZip();
  let types = `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
    <Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="${mime}.document.main+xml"/>`;
  let root = `<Relationship Id="rId1" Type="${r}/officeDocument" Target="word/document.xml"/>`;
  let rels = '';
  if (hidden) {
    types += `<Override PartName="/word/comments.xml" ContentType="${mime}.comments+xml"/>
      <Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>`;
    root += `<Relationship Id="rId2" Type="${opc}/relationships/metadata/core-properties" Target="docProps/core.xml"/>`;
    rels += `<Relationship Id="rId3" Type="${r}/comments" Target="comments.xml"/>`;
    zip.file('word/comments.xml', `<w:comments xmlns:w="${w}"><w:comment w:id="3" w:author="甲"><w:p>${run('批注内容')}</w:p></w:comment></w:comments>`);
    zip.file('docProps/core.xml', `<cp:coreProperties xmlns:cp="${opc}/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:title>保留标题</dc:title><dc:creator>原作者</dc:creator><cp:lastModifiedBy>修改者</cp:lastModifiedBy></cp:coreProperties>`);
    body += `<w:p><w:commentRangeStart w:id="3"/><w:ins w:id="1" w:author="甲"><w:r><w:rPr><w:b/></w:rPr><w:t>保留插入</w:t></w:r></w:ins>
      <w:del w:id="2" w:author="乙"><w:r><w:delText>删去旧文</w:delText></w:r></w:del><w:commentRangeEnd w:id="3"/><w:r><w:commentReference w:id="3"/></w:r></w:p>`;
  }
  if (photo) {
    types += '<Default Extension="png" ContentType="image/png"/>';
    rels += `<Relationship Id="rId4" Type="${r}/image" Target="media/photo.png"/>`;
    zip.file('word/media/photo.png', Buffer.alloc(1024 * 1024 + 1));
    body += `<w:p><w:r><w:drawing><wp:inline><wp:extent cx="3600000" cy="720000"/><a:blip r:embed="rId4"/></wp:inline></w:drawing></w:r></w:p>`;
  }
  if (page) body += '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:left="1440" w:right="1440" w:top="1440" w:bottom="1440"/></w:sectPr>';
  zip.file('[Content_Types].xml', `<Types xmlns="${opc}/content-types">${types}</Types>`);
  zip.file('_rels/.rels', `<Relationships xmlns="${opc}/relationships">${root}</Relationships>`);
  if (rels) zip.file('word/_rels/document.xml.rels', `<Relationships xmlns="${opc}/relationships">${rels}</Relationships>`);
  zip.file('word/document.xml', `<w:document xmlns:w="${w}" xmlns:r="${r}" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><w:body>${body}</w:body></w:document>`);
  return zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
}

const browser = await chromium.launch({ executablePath: process.env.CHROME ?? process.env.CHROME_PATH });
const page = await browser.newPage({ viewport: { width: 1440, height: 900 } });
page.setDefaultTimeout(8000);
const errors = [];
page.on('pageerror', (error) => errors.push(error.message));
page.on('console', (message) => { if (message.type() === 'error') errors.push(message.text()); });
const button = (name) => page.getByRole('button', { name, exact: typeof name === 'string' });
const issues = page.locator('[aria-label="问题清单"]');
const issue = (text) => issues.getByText(text, { exact: true });
const score = (value) => page.getByRole('img', { name: `合规总分 ${value} / 100` }).waitFor();
const file = (name, buffer) => ({ name, buffer, mimeType: 'application/octet-stream' });
async function open(role = '学生自查') {
  await page.goto(base);
  await button(role).click();
}
async function upload(buffer) {
  await open();
  await page.locator('input[accept=".docx,.doc,.pdf"]').setInputFiles(file('复学登记表.docx', buffer));
  await issues.waitFor();
}
async function drop(name, buffer) {
  const dataTransfer = await page.evaluateHandle(({ name, bytes }) => {
    const dt = new DataTransfer();
    dt.items.add(new File([Uint8Array.from(bytes)], name));
    return dt;
  }, { name, bytes: [...buffer] });
  const target = page.getByRole('group', { name: /^(单表|批量)上传区$/ });
  await target.dispatchEvent('dragover', { dataTransfer });
  await target.dispatchEvent('drop', { dataTransfer });
  await dataTransfer.dispose();
}
async function download() {
  const [item] = await Promise.all([page.waitForEvent('download'), button('导出 .docx').click()]);
  return JSZip.loadAsync(await readFile(await item.path()), { checkCRC32: true });
}

try {
  await open();
  for (const [name, bytes, code, hint] of [
    ['旧表.doc', ole, 'LEGACY_DOC_FORMAT', '请勿直接修改后缀名'],
    ['加密.docx', encrypted, 'ENCRYPTED_DOCX', '取消密码保护'],
    ['改名.docx', ole, 'FAKE_DOCX_FORMAT', '旧版 .doc 直接改了后缀'],
    ['损坏.docx', Buffer.from([80, 75, 3, 4]), 'INVALID_OOXML_ARCHIVE', '假 .docx / 格式损坏'],
  ]) {
    await drop(name, bytes);
    const guide = page.locator('[aria-label="文件格式引导"]');
    await guide.getByText(code).waitFor();
    assert((await guide.innerText()).includes(hint));
    await button('重新选择文件').click();
  }
  await button('学工部工作台').click();
  await page.locator('#notice-file').setInputFiles(file('加密通知.docx', encrypted));
  await page.getByText(/取消密码保护/).waitFor();
  console.log('PASS 学生拖入 OLE2、加密、伪装与截断文件，学工部加密通知提示');

  await open();
  await button(/裴知微-评优评先申请表/).click();
  await button(/改选场景 · 已自动识别为《优秀团员 \/ 三好学生评优表》/).waitFor();
  await button('一键更正合计（3300）').click();
  const totalChange = page.locator('#edit-diff-body li').filter({ hasText: '合计更正' });
  assert.match(await totalChange.textContent(), /3000.*3300/);
  await button('更换文件').click();
  await button(/毕业论文盲审表-送审版/).click();
  await button(/改选场景 · 已自动识别为《盲审表强制脱敏专检》/).waitFor();
  assert.equal(await button(/改选场景 · 已自动识别为《优秀团员/).count(), 0);
  await button('更换文件').click();
  await button(/苏念安-家庭经济困难认定表/).click();
  await issues.getByText(/请在\s*特别困难 \/ 一般困难 \/ 不困难\s*中勾选一项/).waitFor();
  assert.doesNotMatch(await issues.innerText(), /这一格有\s*在|中勾选一项\s*几个选项/);
  console.log('PASS 经费合计修复与历史来源、切换盲审场景横幅、困难认定选项文案');

  const identity = (id) => table(row('身份证号', id) + row('性别', '男') + row('出生年月', '1950.03'));
  await upload(await docx(identity('11010519491231002x'), { photo: true }));
  for (const label of ['性别和身份证号对不上', '出生年月和身份证号对不上', '嵌入图片体积过大', '证件照显示尺寸异常']) await issue(label).waitFor();
  await upload(await docx(identity('110105194912310021')));
  await issue('身份证号校验不通过').waitFor();
  assert(!/证件照显示尺寸异常|嵌入图片体积过大/.test(await issues.innerText()));
  console.log('PASS 身份证校验码、年月与性别冲突，嵌入照片大小和尺寸');

  const raw = await docx(table(row('项目', '说明')), { hidden: true });
  await upload(raw);
  for (const label of ['文档里还留着修订痕迹', '文档里还留着批注', '文档属性里还留着作者信息']) await issue(label).waitFor();
  await score(77);
  await button(/^一键无损修复/).click();
  await score(100);
  const cleaned = await download();
  const body = await cleaned.file('word/document.xml').async('string');
  assert.match(body, /<w:b\s*\/>.*保留插入/);
  assert.doesNotMatch(body, /删去旧文|<w:(?:ins|del|comment\w+)\b/);
  assert(!cleaned.file('word/comments.xml'));
  for (const path of ['word/_rels/document.xml.rels', '[Content_Types].xml']) assert.doesNotMatch(await cleaned.file(path).async('string'), /comments/);
  const props = await cleaned.file('docProps/core.xml').async('string');
  assert.match(props, /保留标题/);
  assert.doesNotMatch(props, /原作者|修改者/);
  await upload(await cleaned.generateAsync({ type: 'nodebuffer' }));
  await score(100);
  console.log('PASS 修订、批注、作者一键清理，检查下载包并回传复检');

  await upload(await docx(table(row('类别', '□甲 ☐乙')) + `<w:p>${run('□住宿 □走读')}</w:p>`));
  await score(94);
  const box = (scope, index, checked) => page.locator(`[data-checkbox-scope="${scope}"][data-checkbox-index="${index}"][aria-checked="${checked}"]`);
  assert.equal(await issue('方框一个都没勾').count(), 2);
  await box('cell', 1, false).click();
  await score(97);
  await box('cell', 1, true).waitFor();
  await button(/撤销上一步/).click();
  await score(94);
  await box('cell', 1, false).waitFor();
  await button(/重做上一步/).click();
  await score(97);
  await box('paragraph', 0, false).click();
  await score(100);
  const edited = await (await download()).file('word/document.xml').async('string');
  assert.match(edited, /□甲 ☑乙/);
  assert.match(edited, /☑住宿 □走读/);
  console.log('PASS 表格与段落点选、重评分、撤销重做、导出字形');

  const pasted = '<w:tr><w:tc><w:p>' + run('申请理由') + '</w:p></w:tc><w:tc><w:p><w:r><w:rPr><w:b/><w:shd w:fill="EAEAEA"/></w:rPr><w:t>社区\u200b服务</w:t></w:r></w:p></w:tc></w:tr>';
  const layered = await docx(`<w:p>${run('国家奖学金申请表')}</w:p>` + table(row('姓名', '陈文') + row('成绩排名', '5/49') + pasted) +
    `<w:p>${run('个人简历')}</w:p>` + table(row('起止时间', '学校') + row('2020.09-2022.06', '中学') + row('2023.09-2025.06', '大学')), { hidden: true, page: true });
  await upload(layered);
  const filters = issues.getByRole('group', { name: '按问题分类筛选' });
  const category = (name) => filters.getByRole('button', { name, exact: true });
  const strip = page.getByRole('group', { name: '文档透视' });
  const core = strip.getByRole('button', { name: /core.xml/ });
  const preview = page.getByLabel('文档表格预览');
  await preview.getByText('A4 · 版心正常', { exact: true }).first().waitFor();
  const shade = preview.getByTitle('含网页/AI 复制底纹，打印发灰');
  await shade.hover();
  assert.match(await shade.evaluate(el => getComputedStyle(el).backgroundImage), /repeating-linear-gradient/);
  assert.equal(await shade.evaluate(el => getComputedStyle(el, '::before').width), '5px');
  await category('逻辑算术').click();
  await issue('5 ÷ 49 = 10.20% > 10.00%').waitFor();
  await issue('2022.06 ── 断档 15 个月 ── 2023.09').waitFor();
  assert.equal(await issues.locator('[data-evidence="layer"]').count(), 0);
  await core.click();
  await issues.locator('li[aria-current="true"] [data-evidence="layer"]').filter({ hasText: 'core.xml' }).waitFor();
  assert.equal(await category('全部').getAttribute('aria-pressed'), 'true');
  await category('隐形暗雷').click();
  assert.equal(await issues.locator('[data-evidence="formula"]').count(), 0);
  await button('一键清洗此格').click();
  await shade.waitFor({ state: 'detached' });
  const cleanCell = preview.getByRole('cell', { name: /R3C2，社区服务，/ });
  await cleanCell.waitFor();
  assert.equal(await cleanCell.evaluate(el => getComputedStyle(el).backgroundImage), 'none');
  const diff = page.getByLabel('XML 原地写回差异');
  if (!await diff.isVisible()) await button(/查看本次逐格改动明细/).click();
  assert.match(await diff.textContent(), /原文：社区\u200b服务（底纹 #EAEAEA、零宽字符）→写回：社区服务/);
  await core.waitFor();
  await page.setViewportSize({ width: 390, height: 844 });
  await page.getByRole('tab', { name: '表格预览' }).click();
  await core.click();
  await issues.locator('li[aria-current="true"] [data-evidence="layer"]').waitFor();
  assert(await page.evaluate(() => document.documentElement.scrollWidth <= innerWidth));
  await button('一键清空作者信息').click();
  await page.setViewportSize({ width: 1440, height: 900 });
  await strip.waitFor({ state: 'detached' });
  const cleanBody = await (await download()).file('word/document.xml').async('string');
  assert.match(cleanBody, /<w:b\s*\/>.*社区服务/);
  assert.doesNotMatch(cleanBody, /<w:shd|\u200b/);
  console.log('PASS 分类、精确算式和时间轴、桌面与手机透视联动、版心、底纹清洗及下载');

  const baseline = file('本校空表.docx', await docx(form('所在院系')));
  await upload(await docx(form('所在院系', '中文系')));
  await issue('用了学院没允许的字体').waitFor();
  await issue('这格行高被锁死了').waitFor();
  await button('基准校准').click();
  await page.getByLabel('选择校准空表').setInputFiles(baseline);
  await score(100);
  await button('清除校准').click();
  await issue('这格行高被锁死了').waitFor();
  await button('从模板库选择').click();
  await page.getByRole('searchbox').fill('中国美术学院');
  await button('设为校准空表').click();
  await button('基准校准').click();
  await page.getByText(/已校准 · .*中国美术学院/).waitFor();
  await button('清除校准').click();
  console.log('PASS 空表豁免原字体与固定行高、解除后复检、从模板库绑定');

  await open('班委批审');
  await drop('截断.zip', Buffer.from([80, 75, 3, 4]));
  await page.getByText(/请重新打包为 ZIP/).waitFor();
  await button('原版空表校准').click();
  await page.getByLabel('选择校准空表').setInputFiles(baseline);
  await button('清除校准').waitFor();
  const batch = new JSZip();
  batch.file('甲.docx', ole).file('乙.docx', encrypted).file('丙.docx', 'bad').file('丁.docx', await docx(form('专业名称', '中文系')));
  await drop('材料.zip', await batch.generateAsync({ type: 'nodebuffer' }));
  await page.locator('[aria-label="全班成员核验明细"]').getByText('这是加密文档').waitFor();
  await page.getByText('群催改清单', { exact: true }).click();
  const list = await page.locator('[aria-label="批审工具箱"] pre').innerText();
  assert.equal(list.match(/假 \.docx \/ 格式损坏/g)?.length, 2);
  assert.match(list, /取消密码保护/);
  assert.match(list, /表头/);
  console.log('PASS 班委校准、压缩包批审与群催改清单');
  assert.deepEqual(errors, []);
} catch (error) {
  console.error((await page.locator('body').innerText()).slice(-1200), errors);
  throw error;
} finally {
  await browser.close();
}
