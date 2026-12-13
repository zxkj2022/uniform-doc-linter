import type { OcrTile } from './ocrPreprocess';

type Points = readonly (readonly [number, number])[];
type Frame = { left: number; top: number; height: number; width: number };
export interface OcrItem {
  text: string;
  score?: number;
  confidence?: number;
  frame?: Frame | Points;
  box?: { x: number; y: number; width: number; height: number } | Points;
  points?: Points;
  tile?: OcrTile;
}

function bounds(item: OcrItem): Frame | undefined {
  const rect = item.box ?? item.frame ?? item.points;
  if (!rect) return;
  if ('left' in rect) return rect;
  if ('x' in rect) return { left: rect.x, top: rect.y, height: rect.height, width: rect.width };
  if (rect.length !== 4) return;
  const xs = rect.map(([x]) => x);
  const ys = rect.map(([, y]) => y);
  const left = Math.min(...xs);
  const top = Math.min(...ys);
  return { left, top, height: Math.max(...ys) - top, width: Math.max(...xs) - left };
}

function fragments(items: readonly OcrItem[]) {
  return items.flatMap((item) => {
    const rect = bounds(item);
    const text = item.text.trim();
    const score = item.confidence ?? item.score ?? 1;
    if (!rect || !text || (score < 0.35 && [...text].length === 1)) return [];
    const { top, left, height, width } = rect;
    const tileY = item.tile?.y ?? 0;
    const center = top + height / 2;
    const margin = item.tile ? Math.min(center, item.tile.height - center) : Infinity;
    return [{ text, left, width, height, y: center + tileY, tileY, margin, score }];
  }).sort((a, b) => a.y - b.y);
}

type Row = ReturnType<typeof fragments>;

function readRow(row: Row, layout: 'notice' | 'roster') {
  // 接缝处同一行可能一边是整框、另一边是多个残框。优先保留离切边远的版本。
  const kept: Row = [];
  for (const part of row.sort((a, b) => b.margin - a.margin || b.score - a.score)) {
    const duplicate = kept.some((p) => p.tileY !== part.tileY &&
      Math.min(p.left + p.width, part.left + part.width) - Math.max(p.left, part.left) > 0.5 * Math.min(p.width, part.width));
    if (!duplicate) kept.push(part);
  }
  const parts = kept.sort((a, b) => a.left - b.left).map(({ text }) => text);
  if (layout === 'roster') return parts.join('\t');
  return parts.join('')
    .replace(/([\d年月])\s+(?=[\d年月日])/g, '$1')
    .replace(/(\p{Script=Han})\s+(?=\p{Script=Han})/gu, '$1');
}

export function reconstructLinesFromOcr(items: readonly OcrItem[], layout: 'notice' | 'roster' = 'notice'): string {
  const rows: Row[] = [];
  for (const part of fragments(items)) {
    const row = rows.at(-1);
    const first = row?.[0];
    if (row && first && part.y - first.y <= (part.height + first.height) * 0.25) row.push(part);
    else rows.push([part]);
  }
  // 正文排满一行时，中文词语可能被硬换行截断。保留标题、短行和编号段落。
  const lines = rows.map(row => readRow(row, layout));
  if (layout === 'roster') return lines.join('\n');
  return lines.map((line, index) => {
    const previous = lines[index - 1];
    if (!previous) return line;
    const inDate = /\d$/.test(previous) && /^[年月日]/.test(line) || /[年月]$/.test(previous) && /^\d{1,2}[月日]/.test(line);
    const wrap = previous.length >= 18 && /\p{Script=Han}$/u.test(previous) && /^\p{Script=Han}/u.test(line)
      && !/^(?:[一二三四五六七八九十]+[、.]|电子版|纸质|公示日期|会议日期)/.test(line);
    return (inDate || wrap ? '' : '\n') + line;
  }).join('');
}
