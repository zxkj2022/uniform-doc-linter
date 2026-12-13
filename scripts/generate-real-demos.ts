import assert from 'node:assert/strict';
import { mkdir, readFile, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { createW, descendantElements, firstElement, parseXml, serializeXml } from '../src/core/dom';
import { findCellByCoordinate, parseDocx, rebuildDocx, setCellText, verifyPackage } from '../src/core/docxEngine';
import { realDemos, blindDemoTerms } from '../src/core/realDemos';

const dir = fileURLToPath(new URL('../public/', import.meta.url));
const originals = {
  award: '02_奖助学金/山东大学_本专科生国家奖学金申请审批表_2024_2025.docx',
  merit: '03_评优评先/北京_北京市三好学生申请表.docx',
  employment: '05_毕业登记与就业推荐/湖北_湖北省定向选调生报名推荐表_2026.docx',
  blind: '08_盲审脱敏与送审/苏州大学_五类学位论文盲审送审封面模板.docx',
};

await mkdir(join(dir, 'real-demos'), { recursive: true });
for (const demo of realDemos) {
  const original = await readFile(join(dir, 'template-library', originals[demo.id]));
  const doc = await parseDocx(original, demo.fileName);
  const put = (row: number, col: number, value: string, table = 1) => {
    const cell = findCellByCoordinate(doc, table, row, col);
    assert(cell && cell.row === row && cell.col === col, `原表坐标变更 T${table} R${row}C${col}`);
    setCellText(cell.tc, value);
  };

  // Redact the template editor and workstation identifiers only in the practice copies.
  for (const part of ['docProps/core.xml', 'docProps/app.xml', 'docProps/custom.xml']) {
    const file = doc.zip.file(part);
    if (!file) continue;
    const xml = parseXml(await file.async('string'));
    let changed = false;
    for (const key of ['creator', 'lastModifiedBy', 'Company', 'Manager', 'property']) {
      for (const node of descendantElements(xml.documentElement, key)) {
        if (key === 'property') {
          if (node.getAttribute('name') === 'KSOProductBuildVer') continue;
          node.parentNode!.removeChild(node);
        } else node.textContent = '';
        changed = true;
      }
    }
    if (changed) doc.zip.file(part, '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + serializeXml(xml));
  }

  switch (demo.id) {
    case 'award': {
      const number = descendantElements(doc.document.documentElement, 't').find((t) => t.textContent === '学号：');
      assert(number);
      number.textContent += '2023000099';
      put(1, 3, '陆知行'); put(1, 10, '男'); put(1, 19, '2005年7月');
      put(2, 3, '共青团员'); put(2, 10, '汉'); put(2, 19, '2023年09月');
      put(3, 3, '信息学院'); put(3, 10, '软件工程'); put(3, 19, '四年');
      put(4, 3, '2023级'); put(4, 10, '软件一班');
      put(9, 2, '2024年12月'); put(9, 3, '校园科创展示一等奖'); put(9, 15, '示例科创中心');
      break;
    }
    case 'merit':
      put(1, 3, '林清扬'); put(1, 5, '女'); put(1, 8, '21岁'); put(1, 12, '汉族');
      put(2, 3, '党员'); put(3, 4, '2/50（4%）'); put(3, 11, '1/50（2%）');
      put(4, 3, '示例大学 信息学院 计算机科学与技术 2023级'); put(5, 3, '2023000088');
      put(7, 3, '校级优秀学生干部、校级三好学生');
      put(8, 2, '林清扬，女，2005年03月生，汉族，2023.09入学，现任班级学习委员。她组织同学为新生开设程序设计答疑课，每周整理大家在实验课上遇到的问题，并将解题步骤编写成易懂的练习手册。她与同伴走访社区，协助居民使用数字化公共服务，还为视力不便的居民制作了大字版指南。');
      break;
    case 'employment': {
      put(1, 2, '沈星禾'); put(1, 6, '女'); put(1, 10, '汉族');
      put(2, 2, '2004/08'); put(2, 6, '中共党员'); put(2, 10, '湖北');
      put(3, 2, '示例大学'); put(3, 7, '行政管理 120402'); put(4, 2, '本科'); put(4, 7, '管理学学士');
      put(5, 2, '2026年06月'); put(5, 12, '否'); put(6, 2, '个人：虚构样例'); put(6, 8, '院系：虚构样例');
      put(8, 2, '2019年09月至2022年06月，示例中学高中部学习。2022年09月至今，示例大学行政管理专业学习。');
      put(9, 2, '2024年09月起任班级学习委员。');
      const body = firstElement(doc.document.documentElement, 'body')!;
      const section = firstElement(body, 'sectPr');
      for (let i = 0; i < 3; i++) body.insertBefore(createW(doc.document, 'p'), section);
      break;
    }
    case 'blind': {
      const [name, id, tutor] = blindDemoTerms;
      put(1, 1, '城市公共空间的可达性研究'); put(2, 1, `作者：${name}　导师：${tutor}`);
      put(3, 1, 'Accessibility of Urban Public Spaces');
      put(1, 2, id, 2); put(2, 2, '城乡规划学', 2); put(3, 2, '城市交通', 2); put(4, 2, '公共空间、可达性', 2);
      break;
    }
  }
  const bytes = await rebuildDocx(doc);
  assert.deepEqual(await verifyPackage(bytes), []);
  await writeFile(join(dir, 'real-demos', demo.fileName), bytes);
  console.log(demo.source, bytes.length, 'bytes');
}
