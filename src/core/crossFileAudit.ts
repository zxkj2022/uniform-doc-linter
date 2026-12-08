/**
 * crossFileAudit.ts — 跨文件「撞号查重 + 理由雷同预警」风控.
 *
 * 纯前端：只在浏览器本地比对已经提取出的字段，绝不上传任何学生信息。
 *  - `CROSS_FILE_ID_COLLISION`：不同姓名同学出现完全相同的身份证号 / 手机号 / 学号；
 *  - `TEXT_PLAGIARISM_RISK`：申请理由 / 自我鉴定先做公共套话降噪，再比对
 *    3-gram Jaccard（≥ 70%）或最长连续重合子串（≥ 35 字）。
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
  a: { id: string; fileName: string; name: string };
  b: { id: string; fileName: string; name: string };
  similarity: number;
  /** 最长连续重合片段，方便班委点开核对。 */
  matchedSnippet: string;
}

export interface CrossFileAuditResult {
  collisions: IdCollision[];
  plagiarism: PlagiarismPair[];
}

/** 雷同预警阈值：去噪后 Jaccard 相似度 ≥ 70%。 */
export const PLAGIARISM_THRESHOLD = 0.7;
/** 去噪后的有效文本低于这个长度不参与雷同比对，避免短句误报。 */
export const PLAGIARISM_MIN_LENGTH = 60;
/** 最长连续重合子串达到这个长度即视为抄袭（即使 Jaccard 未达标）。 */
export const PLAGIARISM_MIN_SUBSTRING = 35;

/**
 * 高校申请表高频公共套话停用短语表。
 *
 * 这些句子几乎每份申请表都有，出现在两份文档里完全不构成抄袭证据；
 * 切分 3-gram 之前先把它们连同标点一起剔除，避免「9 份样表误报 17 对雷同」。
 */
const RAW_BOILERPLATE_PHRASES = [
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
export function denoiseForSimilarity(text: string): string {
  let out = normalizeForSimilarity(text);
  for (const phrase of COMMON_BOILERPLATE_PHRASES) {
    if (!out.includes(phrase)) continue;
    out = out.split(phrase).join('');
  }
  return out;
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

function detectPlagiarism(members: CrossFileMember[]): PlagiarismPair[] {
  // 只保留「去噪后有效文本仍 ≥ 60 字」的文档：纯套话堆砌的短文不参与比对。
  const candidates = members
    .map((member) => ({ member, effective: denoiseForSimilarity(member.reasonText) }))
    .filter((entry) => entry.effective.length >= PLAGIARISM_MIN_LENGTH);

  const out: PlagiarismPair[] = [];
  for (let i = 0; i < candidates.length; i += 1) {
    for (let j = i + 1; j < candidates.length; j += 1) {
      const a = candidates[i];
      const b = candidates[j];
      if (normalizeName(a.member.name) === normalizeName(b.member.name)) continue;

      const similarity = jaccardSimilarity(a.effective, b.effective);
      const longest = longestCommonSubstring(a.effective, b.effective);
      const hit =
        similarity >= PLAGIARISM_THRESHOLD || longest.length >= PLAGIARISM_MIN_SUBSTRING;
      if (!hit) continue;

      out.push({
        a: { id: a.member.id, fileName: a.member.fileName, name: a.member.name },
        b: { id: b.member.id, fileName: b.member.fileName, name: b.member.name },
        similarity,
        matchedSnippet: longest.snippet,
      });
    }
  }
  return out.sort((x, y) => y.similarity - x.similarity);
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
    ids.add(pair.a.id);
    ids.add(pair.b.id);
  }
  return ids;
}
