/**
 * crossFileAudit.ts — 跨文件「撞号查重 + 理由雷同预警」风控.
 *
 * 纯前端：只在浏览器本地比对已经提取出的字段，绝不上传任何学生信息。
 *  - `CROSS_FILE_ID_COLLISION`：不同姓名同学出现完全相同的身份证号 / 手机号 / 学号；
 *  - `TEXT_PLAGIARISM_RISK`：申请理由 / 自我鉴定先做公共套话降噪，再比对
 *    3-gram Jaccard（≥ 72%）。单独的连续片段预警不计入班级高雷同对。
 */

export interface CrossFileMember {
  id: string;
  fileName: string;
  /** 文档里提取到的姓名。 */
  name: string;
  idCard: string;
  phone: string;
  studentId: string;
  /** 申请理由 / 自我鉴定 / 个人总结等长文本。 */
  reasonText: string;
  longTexts?: { label: string; text: string }[];
}

export type SensitiveIdKind = 'idCard' | 'phone' | 'studentId';

export const SENSITIVE_ID_LABEL: Record<SensitiveIdKind, string> = {
  idCard: '身份证号',
  phone: '手机号',
  studentId: '学号',
};

export interface IdCollision {
  kind: SensitiveIdKind;
  value: string;
  members: { id: string; fileName: string; name: string }[];
}

export interface ComparedText {
  id: string;
  fileName: string;
  name: string;
  label: string;
  text: string;
}

export interface PlagiarismPair {
  a: ComparedText;
  b: ComparedText;
  similarity: number;
  /** 最长连续重合片段，方便班委点开核对。 */
  matchedSnippet: string;
}

export interface CrossFileAuditResult {
  collisions: IdCollision[];
  plagiarism: PlagiarismPair[];
}

export const PLAGIARISM_THRESHOLD = 0.72;
/** 去噪后的有效文本低于这个长度不参与雷同比对，避免短句误报。 */
export const PLAGIARISM_MIN_LENGTH = 60;
/** 单独的连续片段预警长度。 */
export const PLAGIARISM_MIN_SUBSTRING = 35;

/**
 * 高校申请表高频公共套话停用短语表。
 *
 * 这些句子几乎每份申请表都有，出现在两份文档里完全不构成抄袭证据；
 * 切分 3-gram 之前先把它们连同标点一起剔除，避免「9 份样表误报 17 对雷同」。
 */
const RAW_BOILERPLATE_PHRASES = [
  '尊敬的各位领导老师',
  '尊敬的学院领导',
  '尊敬的校领导',
  '尊敬的老师',
  '请结合自身实际情况填写',
  '本人自入校以来',
  '本人自入学以来',
  '思想积极要求进步',
  '严格遵守学校各项规章制度',
  '遵守学校各项规章制度',
  '尊敬师长',
  '团结同学',
  '学习刻苦认真',
  '积极参加社会实践',
  '在今后的学习生活中',
  '在今后的学习和生活中',
  '特此申请',
  '恳请领导批准',
  '请领导批准',
  '望批准',
  '请予以批准',
  '本人申请',
  '在校期间',
  '表现良好',
  '成绩优异',
  '思想端正',
  '热爱祖国',
  '拥护党的领导',
  '遵守校纪校规',
  '积极向上',
  '努力提高自身素质',
  '不断加强自身修养',
  '虚心接受批评',
  '如有不足之处',
  '此致敬礼',
  '自入校以来',
  '入学以来',
];

/** 规范化后的停用短语（长句优先，避免短句先被吃掉导致长句匹配不到）。 */
export const COMMON_BOILERPLATE_PHRASES: readonly string[] = [...RAW_BOILERPLATE_PHRASES]
  .map((phrase) => phrase.replace(/[^0-9a-z\u4e00-\u9fff]/g, '').toLowerCase())
  .filter((phrase) => phrase.length > 0)
  .sort((a, b) => b.length - a.length);

function normalizeId(value: string): string {
  return value.replace(/\s/g, '').toUpperCase();
}

function normalizeName(value: string): string {
  return value.replace(/\s/g, '');
}

/** 去标点、空白，只留中日韩字符与字母数字。 */
export function normalizeForSimilarity(text: string): string {
  return text
    .toLowerCase()
    .replace(/[^0-9a-z\u4e00-\u9fff]/g, '');
}

/** 中文 3-gram 集合。 */
export function trigramSet(text: string): Set<string> {
  const normalized = normalizeForSimilarity(text);
  const out = new Set<string>();
  for (let i = 0; i + 3 <= normalized.length; i += 1) out.add(normalized.slice(i, i + 3));
  return out;
}

/**
 * 套话降噪：去标点后剔除高校申请表高频公共套话。
 *
 * 只在渲染 / 比对层做字符串处理，不触碰任何文档数据。
 */
const boilerplate = new RegExp(COMMON_BOILERPLATE_PHRASES.join('|'), 'g');

export function denoiseForSimilarity(text: string): string {
  return normalizeForSimilarity(text).replace(boilerplate, '');
}

/** 只在查看原文时还原坐标。标点保留，删除的套话会切断标记区间。 */
export function sharedTextRanges(text: string, other: string): { start: number; end: number }[] {
  const positions: number[] = [];
  const normalized = normalizeForSimilarity(text);
  for (const hit of text.matchAll(/[0-9a-z\u4e00-\u9fff]/gi)) positions.push(hit.index);
  const target = denoiseForSimilarity(other);
  const ranges: { start: number; end: number }[] = [];
  let start = 0;
  for (const match of normalized.matchAll(boilerplate)) {
    mark(start, match.index);
    start = match.index + match[0].length;
  }
  mark(start, normalized.length);
  return ranges;

  function mark(from: number, limit: number) {
    for (let i = from; i + 3 <= limit;) {
      const length = commonPrefixLength(normalized, i, limit, target, 3);
      if (!length) { i++; continue; }
      ranges.push({ start: positions[i], end: positions[i + length - 1] + 1 });
      i += length;
    }
  }
}

function commonPrefixLength(text: string, start: number, limit: number, other: string, min: number) {
  if (!other.includes(text.slice(start, start + min))) return 0;
  let hi = Math.min(limit - start, other.length);
  while (min < hi) {
    const mid = Math.ceil((min + hi) / 2);
    if (other.includes(text.slice(start, start + mid))) min = mid;
    else hi = mid - 1;
  }
  return min;
}

/** Jaccard 相似度（0 ~ 1）。 */
export function jaccardSimilarity(a: string, b: string): number {
  const setA = trigramSet(a);
  const setB = trigramSet(b);
  if (setA.size === 0 || setB.size === 0) return 0;
  let intersection = 0;
  for (const gram of setA) if (setB.has(gram)) intersection += 1;
  const union = setA.size + setB.size - intersection;
  return union === 0 ? 0 : intersection / union;
}

/** 去噪后的 Jaccard 相似度（雷同判定的正式口径）。 */
export function denoisedJaccardSimilarity(a: string, b: string): number {
  return jaccardSimilarity(denoiseForSimilarity(a), denoiseForSimilarity(b));
}

/** 只查找比当前最佳匹配更长的连续子串。 */
export function longestCommonSubstring(a: string, b: string): { length: number; snippet: string } {
  const left = normalizeForSimilarity(a);
  const right = normalizeForSimilarity(b);
  let snippet = '';
  for (let i = 0; i + snippet.length < left.length && snippet.length < right.length; i++) {
    const length = commonPrefixLength(left, i, left.length, right, snippet.length + 1);
    if (length) snippet = left.slice(i, i + length);
  }
  return { length: snippet.length, snippet };
}

function detectCollisions(members: CrossFileMember[], kind: SensitiveIdKind): IdCollision[] {
  const groups = new Map<string, CrossFileMember[]>();
  for (const member of members) {
    const value = normalizeId(member[kind]);
    if (value.length < 6) continue;
    const bucket = groups.get(value);
    if (bucket) bucket.push(member);
    else groups.set(value, [member]);
  }

  const out: IdCollision[] = [];
  for (const [value, bucket] of groups) {
    if (bucket.length < 2) continue;
    // 同一个人重复提交不算撞号：只有姓名不同才预警。
    const names = new Set(bucket.map((member) => normalizeName(member.name)));
    if (names.size < 2) continue;
    out.push({
      kind,
      value,
      members: bucket.map((member) => ({
        id: member.id,
        fileName: member.fileName,
        name: member.name,
      })),
    });
  }
  return out;
}

function detectPlagiarism(members: CrossFileMember[], includePartial: boolean): PlagiarismPair[] {
  const candidates = members.flatMap(({ id, name, fileName, reasonText, longTexts }, index) =>
    (longTexts ?? [{ label: '申请理由', text: reasonText }]).map(({ label, text }) => ({
      index, author: normalizeName(name), source: { id, name, fileName, label, text },
      effective: denoiseForSimilarity(text), size: 0,
    })),
  ).filter(c => c.effective.length >= PLAGIARISM_MIN_LENGTH);

  // 倒排每个 3-gram，只为真正共有的词组累加交集。每对文件只报相似度最高的栏位。
  const postings = new Map<string, number[]>();
  const best = new Map<number, PlagiarismPair>();
  const intersection = new Uint32Array(candidates.length);
  candidates.forEach((b, j) => {
    const grams = trigramSet(b.effective);
    b.size = grams.size;
    intersection.fill(0, 0, j);
    for (const gram of grams) {
      const seen = postings.get(gram);
      if (!seen) postings.set(gram, [j]);
      else {
        for (const i of seen) intersection[i]++;
        seen.push(j);
      }
    }
    for (let i = 0; i < j; i++) {
      const a = candidates[i];
      if (!intersection[i] || a.index === b.index || (a.author && a.author === b.author)) continue;
      const similarity = intersection[i] / (a.size + b.size - intersection[i]);
      const key = a.index * members.length + b.index;
      if (similarity <= (best.get(key)?.similarity ?? 0)) continue;
      if (similarity < PLAGIARISM_THRESHOLD && !includePartial) continue;
      const { snippet } = longestCommonSubstring(a.effective, b.effective);
      if (similarity < PLAGIARISM_THRESHOLD && snippet.length < PLAGIARISM_MIN_SUBSTRING) continue;
      best.set(key, { a: a.source, b: b.source, similarity, matchedSnippet: snippet });
    }
  });
  return [...best.values()].sort((x, y) => y.similarity - x.similarity);
}

/** 批量审阅 ≥ 2 份文档时调用。 */
export function auditCrossFiles(members: CrossFileMember[], { includePartial = true } = {}): CrossFileAuditResult {
  if (members.length < 2) return { collisions: [], plagiarism: [] };
  return {
    collisions: [
      ...detectCollisions(members, 'idCard'),
      ...detectCollisions(members, 'phone'),
      ...detectCollisions(members, 'studentId'),
    ],
    plagiarism: detectPlagiarism(members, includePartial),
  };
}

/** 命中撞号的成员 id 集合（批审大盘标红用）。 */
export function collisionMemberIds(result: CrossFileAuditResult): Set<string> {
  const ids = new Set<string>();
  for (const collision of result.collisions) {
    for (const member of collision.members) ids.add(member.id);
  }
  return ids;
}

/** 命中雷同的成员 id 集合。 */
export function plagiarismMemberIds(result: CrossFileAuditResult): Set<string> {
  const ids = new Set<string>();
  for (const pair of result.plagiarism) {
    ids.add(pair.a.id);
    ids.add(pair.b.id);
  }
  return ids;
}
