const HEADER_WORDS = /(?:序号|序|学号|姓名|班级|专业|学院|性别|联系方式|联系电话|电话|民族|政治面貌|学生名单)/;

export interface ParsedRosterOcrRow {
  studentId: string;
  name: string;
}

export function parseRosterFromOcrText(text: string): ParsedRosterOcrRow[] {
  const rows = new Map<string, ParsedRosterOcrRow>();
  for (const rawLine of text.split(/[\r\n]+/)) {
    const line = rawLine.trim();
    if (!line || /学生名单|班级名单/.test(line)) continue;
    const id = line.match(/(?:^|\D)(\d{6,14})(?:\D|$)/)?.[1] ?? '';
    const clean = (part: string): string => part.replace(/^[序号.、:：]+|[，,。;；]+$/g, '').trim();
    const tokens = line.split(/[\s,，;；|\t]+/).map(clean).filter(Boolean);
    const candidates = tokens.filter((part) => /^[\u3400-\u9fff·]{2,8}$/.test(part) && !HEADER_WORDS.test(part));
    const compact = line.replace(/\d{6,14}/g, ' ').replace(/[\s,，;；|\t序号.、:：]/g, '');
    const compactName = /^[\u3400-\u9fff·]{2,8}$/.test(compact) && !HEADER_WORDS.test(compact) ? compact : '';
    const name = id ? candidates[0] ?? compactName : candidates.length === 1 ? candidates[0] : compactName;
    if (HEADER_WORDS.test(name) || (!name && !id)) continue;
    if (id && !name) continue;
    const key = id || name;
    const existing = rows.get(key);
    rows.set(key, { studentId: id || existing?.studentId || '', name: name || existing?.name || '' });
  }
  return [...rows.values()];
}
