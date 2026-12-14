/**
 * crossFileAudit.ts — 跨文件「撞号查重 + 理由雷同预警」风控.
 *
 * 纯前端：只在浏览器本地比对已经提取出的字段，绝不上传任何学生信息。
 *  - `CROSS_FILE_ID_COLLISION`：不同姓名同学出现完全相同的身份证号 / 手机号 / 学号；
 *  - `TEXT_PLAGIARISM_RISK`：申请理由 / 自我鉴定先做公共套话降噪，再比对
 *    3-gram Jaccard（≥ 72%），另保留连续重合 ≥ 35 字的片段复核。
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
  texts?: LongText[];
  caliber?: Partial<Record<CaliberField, string>>;
}

export type MemberRef = Pick<CrossFileMember, 'id' | 'fileName' | 'name'>;
export interface LongText { label: string; text: string }
export interface TextRange { start: number; end: number }

const CALIBER_LABELS = {
  college: '学院全称', major: '专业名称', className: '班级名称',
  majorTotal: '专业总人数', classTotal: '班级总人数', rankTotal: '专业/班级总人数',
  courseTotal: '必修课总门数',
};
type CaliberField = keyof typeof CALIBER_LABELS;

export interface CaliberOutlierGroup {
  field: CaliberField;
  label: string;
  mainstream: string;
  mainstreamCount: number;
  sampleCount: number;
  outliers: { value: string; students: MemberRef[] }[];
}

/** 每栏单独计算分母，缺填和模板占位不投票，也不加入离群名单。 */
export function detectCaliberOutliers(members: CrossFileMember[]): CaliberOutlierGroup[] {
  const groups: CaliberOutlierGroup[] = [];
  for (const field of Object.keys(CALIBER_LABELS) as CaliberField[]) {
    const buckets = new Map<string, MemberRef[]>();
    let sampleCount = 0;
    for (const { id, name, fileName, caliber } of members) {
      let value = caliber?.[field]?.normalize('NFKC').replace(/[\s\u200b]/g, '');
      if (!value || /^(?:[-_—…×Xx.]+|无|待填|未填|请填.*|示例.*|.*[某×]{2}.*)$/.test(value)) continue;
      if (field.endsWith('Total')) {
        const number = /^(?:共)?0*([1-9]\d{0,5})[人门]?$/.exec(value);
        if (!number) continue;
        value = number[1];
      }
      const students = buckets.get(value) ?? [];
      students.push({ id, name, fileName });
      buckets.set(value, students);
      sampleCount++;
    }
    if (sampleCount < 3 || buckets.size < 2) continue;
    const mode = [...buckets].find(([, students]) => students.length / sampleCount >= 0.6);
    if (!mode) continue;
    const [mainstream, students] = mode;
    buckets.delete(mainstream);
    groups.push({
      field, label: CALIBER_LABELS[field], mainstream, mainstreamCount: students.length, sampleCount,
      outliers: [...buckets].map(([value, students]) => ({ value, students })),
    });
  }
  return groups;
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

export interface PlagiarismPair {
  a: MemberRef & LongText & { ranges: TextRange[] };
  b: MemberRef & LongText & { ranges: TextRange[] };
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
/** 仅供原风控页核对连续片段，不等同于高雷同。 */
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

const boilerplate = new RegExp(COMMON_BOILERPLATE_PHRASES.join('|'), 'g');

export function denoiseForSimilarity(text: string): string {
  return normalizeForSimilarity(text).replace(boilerplate, '');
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

/**
 * 最长连续重合子串（动态规划，滚动两行）。
 *
 * 返回 `{ length, snippet }`，`snippet` 直接作为 `matchedSnippet` 展示给班委核对。
 */
export function longestCommonSubstring(
  a: string,
  b: string,
): { length: number; snippet: string } {
  const left = normalizeForSimilarity(a);
  const right = normalizeForSimilarity(b);
  if (left.length === 0 || right.length === 0) return { length: 0, snippet: '' };

  let previous = new Uint16Array(right.length + 1);
  let current = new Uint16Array(right.length + 1);
  let best = 0;
  let bestEnd = 0;

  for (let i = 1; i <= left.length; i += 1) {
    for (let j = 1; j <= right.length; j += 1) {
      if (left[i - 1] === right[j - 1]) {
        current[j] = previous[j - 1] + 1;
        if (current[j] > best) {
          best = current[j];
          bestEnd = i;
        }
      } else {
        current[j] = 0;
      }
    }
    const swap = previous;
    previous = current;
    current = swap;
    current.fill(0);
  }

  return { length: best, snippet: best > 0 ? left.slice(bestEnd - best, bestEnd) : '' };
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

// 仅命中后建立净文到原文的坐标映射。标点留在句内，被剔除的套话不着色。
function originalOffsets(text: string): number[] {
  const offsets: number[] = [];
  const chars = normalizeForSimilarity(text);
  for (const match of text.matchAll(/[0-9a-z\u4e00-\u9fff]/gi)) offsets.push(match.index);
  const kept: number[] = [];
  let start = 0;
  for (const match of chars.matchAll(boilerplate)) {
    for (; start < match.index; start++) kept.push(offsets[start]);
    start += match[0].length;
  }
  for (; start < offsets.length; start++) kept.push(offsets[start]);
  return kept;
}

function commonRanges(original: string, source: string, other: string, offsets: number[], min: number) {
  const ranges: TextRange[] = [];
  let longest = '';
  for (let i = 0; i <= source.length - min;) {
    const seed = source.slice(i, i + min);
    let length = 0;
    for (let pos = other.indexOf(seed); pos >= 0; pos = other.indexOf(seed, pos + 1)) {
      let n = min;
      while (i + n < source.length && source[i + n] === other[pos + n]) n++;
      length = Math.max(length, n);
      if (i + length === source.length) break;
    }
    if (!length) { i++; continue; }
    if (length > longest.length) longest = source.slice(i, i + length);
    let start = offsets[i];
    for (let k = i + 1; k < i + length; k++) {
      const end = offsets[k - 1] + 1;
      if (offsets[k] > end && normalizeForSimilarity(original.slice(end, offsets[k]))) {
        ranges.push({ start, end });
        start = offsets[k];
      }
    }
    ranges.push({ start, end: offsets[i + length - 1] + 1 });
    i += length;
  }
  return { ranges, longest };
}

/** 连续 35 字必含一个对齐的 18 字窗口，避免对每一对做二次方动态规划。 */
function sharesPassage(a: string, b: string): boolean {
  const step = Math.ceil(PLAGIARISM_MIN_SUBSTRING / 2);
  for (let i = 0; i + step <= a.length; i += step) {
    if (b.includes(a.slice(i, i + step))) return true;
  }
  return false;
}

function detectPlagiarism(members: CrossFileMember[]): PlagiarismPair[] {
  const candidates = members.flatMap((member, doc) =>
    (member.texts ?? [{ label: '申请理由', text: member.reasonText }]).map(({ label, text }) => ({
      doc, member, label, text, effective: denoiseForSimilarity(text), size: 0,
      offsets: undefined as number[] | undefined,
    })),
  ).filter(c => c.effective.length >= PLAGIARISM_MIN_LENGTH);

  // 三个 BMP 字符可无碰撞地放入 48 位整数。倒排表每栏只记一次，计数即集合交集。
  if (candidates.length < 2) return [];
  const capacity = candidates.reduce((n, c) => n + c.effective.length, 1);
  const postings = new Map<number, number>();
  // 倒排链用连续数组存放，索引 0 是链尾，避免每个词都分配一个数组。
  const docs = new Uint32Array(capacity);
  const next = new Uint32Array(capacity);
  let cursor = 0;
  const counts = new Uint32Array(candidates.length);
  const pairs = new Map<number, PlagiarismPair>();
  for (let j = 0; j < candidates.length; j++) {
    const b = candidates[j];
    const s = b.effective;
    counts.fill(0, 0, j);
    for (let k = 2; k < s.length; k++) {
      const gram = s.charCodeAt(k - 2) * 4294967296 + s.charCodeAt(k - 1) * 65536 + s.charCodeAt(k);
      const prev = postings.get(gram) ?? 0;
      if (prev && docs[prev] === j) continue;
      for (let p = prev; p; p = next[p]) counts[docs[p]]++;
      docs[++cursor] = j;
      next[cursor] = prev;
      postings.set(gram, cursor);
      b.size++;
    }
    for (let i = 0; i < j; i++) {
      const a = candidates[i];
      if (!counts[i] || a.doc === b.doc) continue;
      if (a.member.name && normalizeName(a.member.name) === normalizeName(b.member.name)) continue;
      if (a.member.studentId && normalizeId(a.member.studentId) === normalizeId(b.member.studentId)) continue;
      const similarity = counts[i] / (a.size + b.size - counts[i]);
      const key = a.doc * members.length + b.doc;
      if ((pairs.get(key)?.similarity ?? 0) >= similarity) continue;
      const high = similarity >= PLAGIARISM_THRESHOLD;
      if (!high && !sharesPassage(a.effective, b.effective)) continue;
      const left = commonRanges(a.text, a.effective, b.effective, a.offsets ??= originalOffsets(a.text), high ? 3 : PLAGIARISM_MIN_SUBSTRING);
      if (!high && !left.longest) continue;
      const right = commonRanges(b.text, b.effective, a.effective, b.offsets ??= originalOffsets(b.text), 3);
      const side = ({ member: { id, name, fileName }, text, label }: typeof a, ranges: TextRange[]) =>
        ({ id, name, fileName, text, label, ranges });
      pairs.set(key, {
        a: side(a, left.ranges), b: side(b, right.ranges), similarity,
        matchedSnippet: left.longest || right.longest,
      });
    }
  }
  return [...pairs.values()].sort((x, y) => y.similarity - x.similarity);
}

/** 批量审阅 ≥ 2 份文档时调用。 */
export function auditCrossFiles(members: CrossFileMember[]): CrossFileAuditResult {
  if (members.length < 2) return { collisions: [], plagiarism: [] };
  return {
    collisions: [
      ...detectCollisions(members, 'idCard'),
      ...detectCollisions(members, 'phone'),
      ...detectCollisions(members, 'studentId'),
    ],
    plagiarism: detectPlagiarism(members),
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
    if (pair.similarity < PLAGIARISM_THRESHOLD) continue;
    ids.add(pair.a.id);
    ids.add(pair.b.id);
  }
  return ids;
}
