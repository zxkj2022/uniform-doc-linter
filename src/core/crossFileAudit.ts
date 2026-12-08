/**
 * crossFileAudit.ts — 跨文件「撞号查重 + 理由雷同预警」风控.
 *
 * 纯前端：只在浏览器本地比对已经提取出的字段，绝不上传任何学生信息。
 *  - `CROSS_FILE_ID_COLLISION`：不同姓名同学出现完全相同的身份证号 / 手机号 / 学号；
 *  - `TEXT_PLAGIARISM_RISK`：申请理由 / 自我鉴定去标点后 3-gram Jaccard ≥ 65%。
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
}

export interface CrossFileAuditResult {
  collisions: IdCollision[];
  plagiarism: PlagiarismPair[];
}

/** 雷同预警阈值：Jaccard 相似度 ≥ 65%。 */
export const PLAGIARISM_THRESHOLD = 0.65;
/** 低于这个长度的文本不参与雷同比对，避免短句误报。 */
export const PLAGIARISM_MIN_LENGTH = 30;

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
  const candidates = members.filter(
    (member) => normalizeForSimilarity(member.reasonText).length >= PLAGIARISM_MIN_LENGTH,
  );
  const out: PlagiarismPair[] = [];
  for (let i = 0; i < candidates.length; i += 1) {
    for (let j = i + 1; j < candidates.length; j += 1) {
      const a = candidates[i];
      const b = candidates[j];
      if (normalizeName(a.name) === normalizeName(b.name)) continue;
      const similarity = jaccardSimilarity(a.reasonText, b.reasonText);
      if (similarity < PLAGIARISM_THRESHOLD) continue;
      out.push({
        a: { id: a.id, fileName: a.fileName, name: a.name },
        b: { id: b.id, fileName: b.fileName, name: b.name },
        similarity,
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
