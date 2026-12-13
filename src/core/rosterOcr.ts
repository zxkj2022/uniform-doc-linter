import { parseRosterText } from './rosterDiff';

const noise = /序号|学号|姓名|性别|学院|院系|专业|班级|年级|名单|花名册|备注|手机号|电话|教务|统计|合计|总计|人数|学生信息|已交|未交|已提交|未提交|群成员|管理员|辅导员|班主任|^(?:男|女|团员|群众|中共党员|共青团员)$|[班系级族]$/;

/** 先按 OCR 复原的行提取候选，再交给花名册解析器统一去重。 */
export function parseRosterFromOcrText(text: string): string {
  const lines: string[] = [];
  let header: string[] = [];
  for (const raw of text.normalize('NFKC').split(/\r?\n/)) {
    const line = raw.trim().replace(/(?:^|\s)(?:[\p{Script=Han}]\s+){1,3}[\p{Script=Han}](?=\s|$)/gu, part => ' ' + part.replace(/\s/g, ''));
    const columns = line.split(/[\s|,;、:]+/).filter(Boolean);
    if (columns.includes('姓名')) {
      header = columns;
      continue;
    }
    const ids = [...line.matchAll(/(?<!\d)\d{6,14}(?!\d)/g)];
    const names = [...line.matchAll(/[\p{Script=Han}·•]{2,}/gu)]
      .filter(match => match[0].length <= 8 && !noise.test(match[0]));
    if (!names.length) continue;
    // 表头齐全时优先按列配对，避免将同一行的手机号当成学号。
    if (header.length === columns.length) {
      const nameCells = columns.filter((_, i) => header[i] === '姓名');
      const idCells = columns.filter((_, i) => header[i] === '学号');
      if (nameCells.every(value => names.some(name => name[0] === value)) &&
          idCells.every(value => ids.some(id => id[0] === value))) {
        nameCells.forEach((name, index) => lines.push([idCells[index], name].filter(Boolean).join(' ')));
        continue;
      }
    }
    if (!ids.length) {
      lines.push(...names.map(name => name[0]));
    } else if (ids.length === names.length) {
      names.forEach((name, index) => lines.push(`${ids[index][0]} ${name[0]}`));
    } else {
      const id = ids.find(match => match[0] === columns[header.indexOf('学号')]) ?? ids[0];
      const distance = (name: RegExpMatchArray) => Math.min(Math.abs(name.index! - id.index! - id[0].length), Math.abs(name.index! + name[0].length - id.index!));
      names.sort((a, b) => distance(a) - distance(b));
      const name = names.find(match => match[0] === columns[header.indexOf('姓名')]) ?? names[0];
      lines.push(`${id[0]} ${name[0]}`);
    }
  }
  return parseRosterText(lines.join('\n')).map(entry => entry.raw).join('\n');
}
