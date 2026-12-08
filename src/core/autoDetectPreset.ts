/**
 * autoDetectPreset.ts — 确定性文档指纹分类器.
 *
 * 只依赖标题段落与前 20 个表头特征对全部 9 套预设打分，不引入任何随机或
 * 模型推断，因此同一份文档永远得到同一个判定结果。
 *
 *  - `detectRecommendedPreset(doc)` → `{ presetId, confidence, matchedSignals }`
 *  - `detectBatchMajorityPreset(docs)` → 按众数命中场景统一锁定本批尺子
 */
import type { ParsedDocx } from '../types';
import { GENERAL_FALLBACK_RULE_PACK } from '../rules/generalFallbackRulePack';

export type DetectConfidence = 'high' | 'low';

export interface DetectResult {
  /** 命中的预设 ID；低置信度时为 `null`（应回退通用兜底规则包）。 */
  presetId: string | null;
  confidence: DetectConfidence;
  /** 命中的具体特征词，便于在 UI 上解释「凭什么这么判」。 */
  matchedSignals: string[];
  /** 得分明细（调试 / 测试用）。 */
  scores: Record<string, number>;
}

/** 判定为「高置信度」所需的最低得分。 */
const HIGH_CONFIDENCE_SCORE = 3;

/** 采集表头特征时最多读取的单元格数量。 */
const HEADER_SCAN_LIMIT = 20;

interface PresetFingerprint {
  presetId: string;
  /** 标题 / 正文段落里的强特征词（命中一词 +2）。 */
  titleSignals: string[];
  /** 表头里的强特征词（命中一词 +2）。 */
  headerSignals: string[];
  /** 表头里的弱特征词（命中一词 +1）。 */
  weakSignals: string[];
}

/**
 * 9 套预设的确定性指纹表。
 *
 * 特征词全部取自各场景真实模板的表名与表头用词，避免同义词漂移。
 * 刻意**不放宽**到「复学 / 志愿者 / 学术交流」这类冷门表：它们应当落进
 * 低置信度并回退通用兜底，而不是被硬塞进某一类具体场景。
 */
export const PRESET_FINGERPRINTS: PresetFingerprint[] = [
  {
    presetId: 'cn-uni-scholarship-v1',
    titleSignals: ['奖学金', '国家奖学金', '励志奖学金', '助学金'],
    headerSignals: ['申请理由', '家庭经济情况', '获奖情况', '申请等级'],
    weakSignals: ['学年', '学期', '指导教师'],
  },
  {
    presetId: 'cn-uni-merit-v1',
    titleSignals: ['三好学生', '优秀学生', '评优评先', '优秀团员', '优秀团干'],
    headerSignals: ['主要事迹', '获奖情况', '班级评议', '评优'],
    weakSignals: ['班级', '学年'],
  },
  {
    presetId: 'cn-uni-party-v1',
    titleSignals: ['入党积极分子', '推优考察', '入党推优', '发展对象'],
    headerSignals: ['入团时间', '个人自传', '党支部意见', '培养联系人'],
    weakSignals: ['籍贯', '本人简历'],
  },
  {
    presetId: 'cn-uni-aid-v1',
    titleSignals: ['家庭经济困难', '困难认定', '贫困生认定', '经济困难认定'],
    headerSignals: ['家庭人口', '人均年收入', '认定类型', '资助申请理由'],
    weakSignals: ['家庭住址', '经济情况'],
  },
  {
    presetId: 'cn-uni-graduate-v1',
    titleSignals: ['毕业生登记', '就业推荐', '毕业生就业', '毕业登记'],
    headerSignals: ['生源地', '就业意向', '学制', '培养方式', '个人鉴定'],
    weakSignals: ['专业', '毕业时间', '学历'],
  },
  {
    presetId: 'cn-uni-internship-v1',
    titleSignals: ['毕业实习', '实习鉴定', '实习报告', '大创申报', '大学生创新创业'],
    headerSignals: ['实习单位', '实习开始时间', '实习起止日期', '实习总结'],
    weakSignals: ['实习岗位', '指导教师'],
  },
  {
    presetId: 'cn-uni-thesis-v1',
    titleSignals: ['毕业论文', '毕业设计', '学位论文', '开题报告'],
    headerSignals: ['论文题目', '开题日期', '中期日期', '答辩日期', '研究内容'],
    weakSignals: ['指导教师', '学院', '专业'],
  },
  {
    presetId: 'cn-uni-blind-review-v1',
    titleSignals: ['盲审', '匿名评审', '盲审表'],
    headerSignals: ['学科专业', '研究方向', '内容摘要', '匿名'],
    weakSignals: ['论文题目', '指导教师'],
  },
  {
    presetId: 'cn-uni-academic-v1',
    titleSignals: ['学籍异动', '教务异动', '转专业申请', '休学申请', '退学申请'],
    headerSignals: ['申请类型', '异动类型', '办理事项', '课程代码', '学分'],
    weakSignals: ['申请理由', '教务处意见', '家长意见'],
  },
];

function normalize(value: string): string {
  return value.replace(/[\s　()（）《》【】\[\]:：,，。.、/\\-]/g, '').toLowerCase();
}

/** 标题段落 + 前 20 个表头特征的拼接文本。 */
function fingerprintText(doc: ParsedDocx): { titles: string; headers: string } {
  const titles = normalize(doc.paragraphs.slice(0, 12).join(' '));

  const headerParts: string[] = [];
  for (const table of doc.tables) {
    for (const row of table.rows) {
      for (const cell of row) {
        if (cell.continuation) continue;
        if (headerParts.length >= HEADER_SCAN_LIMIT) break;
        headerParts.push(cell.text);
      }
      if (headerParts.length >= HEADER_SCAN_LIMIT) break;
    }
    if (headerParts.length >= HEADER_SCAN_LIMIT) break;
  }
  return { titles, headers: normalize(headerParts.join(' ')) };
}

function scoreFingerprint(
  fingerprint: PresetFingerprint,
  text: { titles: string; headers: string },
): { score: number; signals: string[] } {
  let score = 0;
  const signals: string[] = [];

  for (const signal of fingerprint.titleSignals) {
    if (text.titles.includes(normalize(signal))) {
      score += 2;
      signals.push(`标题：${signal}`);
    }
  }
  for (const signal of fingerprint.headerSignals) {
    if (text.headers.includes(normalize(signal))) {
      score += 2;
      signals.push(`表头：${signal}`);
    }
  }
  for (const signal of fingerprint.weakSignals) {
    if (text.headers.includes(normalize(signal))) {
      score += 1;
      signals.push(`表头（弱）：${signal}`);
    }
  }
  return { score, signals };
}

/**
 * 对单份文档做确定性场景识别。
 *
 * 最高分 ≥ 3 视为高置信度（命中具体 9 类之一）；否则返回 `presetId: null`，
 * 调用方应回退 `GENERAL_FALLBACK_RULE_PACK`。
 */
export function detectRecommendedPreset(doc: ParsedDocx): DetectResult {
  const text = fingerprintText(doc);
  const scores: Record<string, number> = {};
  let best: { presetId: string; score: number; signals: string[] } | null = null;

  for (const fingerprint of PRESET_FINGERPRINTS) {
    const { score, signals } = scoreFingerprint(fingerprint, text);
    scores[fingerprint.presetId] = score;
    if (score > 0 && (!best || score > best.score)) {
      best = { presetId: fingerprint.presetId, score, signals };
    }
  }

  if (!best || best.score < HIGH_CONFIDENCE_SCORE) {
    return {
      presetId: null,
      confidence: 'low',
      matchedSignals: best?.signals ?? [],
      scores,
    };
  }

  // 分数打平时视为低置信度：宁可回退通用兜底，也不猜错场景。
  const tied = PRESET_FINGERPRINTS.filter(
    (fingerprint) => scores[fingerprint.presetId] === best.score,
  );
  if (tied.length > 1) {
    return { presetId: null, confidence: 'low', matchedSignals: best.signals, scores };
  }

  return {
    presetId: best.presetId,
    confidence: 'high',
    matchedSignals: best.signals,
    scores,
  };
}

export interface BatchMajorityResult {
  /** 本批统一锁定的预设 ID；无众数共识时为 `null`（统一用通用兜底规则包）。 */
  presetId: string | null;
  /** 众数命中的份数。 */
  majorityCount: number;
  /** 本批参与判定的总份数。 */
  total: number;
  /** 命中的具体特征词。 */
  matchedSignals: string[];
}

/**
 * 批量众数决策：按拖入全班文件的**众数命中场景**统一锁定本批尺子，
 * 保证全班评分口径一致；若无众数共识（无高置信度命中或出现并列），
 * 统一采用 `GENERAL_FALLBACK_RULE_PACK`。
 */
export function detectBatchMajorityPreset(docs: ParsedDocx[]): BatchMajorityResult {
  const counts = new Map<string, { count: number; signals: string[] }>();
  let highConfidence = 0;

  for (const doc of docs) {
    const result = detectRecommendedPreset(doc);
    if (result.confidence !== 'high' || !result.presetId) continue;
    highConfidence += 1;
    const entry = counts.get(result.presetId);
    if (entry) {
      entry.count += 1;
      for (const signal of result.matchedSignals) {
        if (!entry.signals.includes(signal)) entry.signals.push(signal);
      }
    } else {
      counts.set(result.presetId, { count: 1, signals: [...result.matchedSignals] });
    }
  }

  let bestId: string | null = null;
  let bestCount = 0;
  let tie = false;
  for (const [presetId, entry] of counts) {
    if (entry.count > bestCount) {
      bestId = presetId;
      bestCount = entry.count;
      tie = false;
    } else if (entry.count === bestCount) {
      tie = true;
    }
  }

  if (!bestId || tie || bestCount === 0) {
    return { presetId: null, majorityCount: 0, total: docs.length, matchedSignals: [] };
  }

  return {
    presetId: bestId,
    majorityCount: bestCount,
    total: docs.length,
    matchedSignals: counts.get(bestId)?.signals ?? [],
  };
}

/** 兜底规则包 ID（供 UI 标注本批/本表实际启用的规范名）。 */
export const GENERAL_FALLBACK_PACK_ID = GENERAL_FALLBACK_RULE_PACK.id;
