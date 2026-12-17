/**
 * batch.ts — class-monitor review mode: multi-file ingestion, statistics,
 * the paste-ready reject list, and batch fix + ZIP export.
 */
import JSZip from 'jszip';
import {
  classFields,
  compactSchemaLabel,
  detectCaliberOutliers,
  detectStudentIdOutliers,
  detectTableStructureOutliers,
} from './classPerspective';
import { BinaryFormatError, inspectBinaryFormat } from './docxEngine';
import { fixDocument, inspectBytesDeep } from './pipeline';
import { inspectPdf, isPdfDocument } from './pdfInspector';
import type { PdfInspection } from './pdfInspector';
import {
  SENSITIVE_ID_LABEL,
  auditCrossFiles,
  collisionMemberIds,
  plagiarismMemberIds,
  type CrossFileAuditResult,
} from './crossFileAudit';
import type {
  AppliedFix,
  BinaryFormatInspection,
  Diagnostic,
  ParsedDocx,
  RulePack,
  TemplateBaseline,
  ValidationResult,
} from '../types';

export interface BatchItem {
  id: string;
  fileName: string;
  bytes: Uint8Array;
  parsed: ParsedDocx | null;
  result: ValidationResult | null;
  /** Present when the file could not be parsed at all. */
  error: string | null;
  /** Set when the magic-byte guard rejected the file before unzipping. */
  formatIssue: BinaryFormatInspection | null;
  fixed: { bytes: Uint8Array; fileName: string; applied: AppliedFix[] } | null;
  /** PDF 终稿：只读复核，不参与无损写回与 ZIP 导出。 */
  readOnly?: boolean;
  /** PDF 复核结果（含真实页数与每页文本）。 */
  pdf?: PdfInspection | null;
}

export interface BatchStats {
  total: number;
  passed: number;
  rejected: number;
  complianceRate: number;
  topErrors: { code: string; title: string; count: number }[];
}

export interface RawFile {
  name: string;
  bytes: Uint8Array;
}

function createId(name: string, index: number): string {
  return `${index}-${name}`;
}

/** Minimum batch size before a "class-wide mainstream length" is meaningful. */
const OUTLIER_MIN_FILES = 3;
/** Share the mainstream length must reach to be treated as the class norm. */
const OUTLIER_MODE_SHARE = 0.6;

export const STUDENT_ID_OUTLIER_CODE = 'STUDENT_ID_LENGTH_OUTLIER';

function rescore(
  result: ValidationResult,
  diagnostics: Diagnostic[],
  pack: RulePack,
): ValidationResult {
  const errorCount = diagnostics.filter((d) => d.severity === 'error').length;
  const warningCount = diagnostics.filter((d) => d.severity === 'warning').length;
  const raw =
    pack.scoring.base -
    errorCount * pack.scoring.errorPenalty -
    warningCount * pack.scoring.warningPenalty;
  return {
    ...result,
    diagnostics,
    errorCount,
    warningCount,
    passCount: diagnostics.filter((d) => d.severity === 'pass').length,
    autoFixableCount: diagnostics.filter((d) => d.autoFixable && d.fix).length,
    score: Math.max(0, Math.min(pack.scoring.base, raw)),
    passed: errorCount === 0,
  };
}

function participatesInStudentIdVote(item: BatchItem): boolean {
  return Boolean(item.parsed && item.result && !item.error && !item.formatIssue && !item.readOnly && !isBatchJunk(item.fileName));
}

function withOutlierWarning(item: BatchItem, modeLength: number, pack: RulePack): BatchItem {
  const result = item.result!;
  const field = result.fields.studentId;
  const value = field?.value.trim() ?? '';
  const diagnostic: Diagnostic = {
    id: `${STUDENT_ID_OUTLIER_CODE}#${result.diagnostics.length}`,
    code: STUDENT_ID_OUTLIER_CODE,
    layer: 'field',
    severity: 'warning',
    title: '学号位数异常',
    fieldKey: 'studentId',
    coordinate: field?.coordinate ?? '',
    location: field
      ? { tableIndex: field.tableIndex, row: field.row, col: field.col }
      : undefined,
    originalValue: '',
    expected: `${modeLength} 位（全班主流）`,
    message: `学号为 ${value.length} 位，与全班主流 ${modeLength} 位不一致，请核对是否误输`,
    autoFixable: false,
  };
  return {
    ...item,
    result: rescore(result, [...result.diagnostics, diagnostic], pack),
  };
}

/**
 * Flag files whose 学号 length deviates from a clear class-wide mainstream
 * length — the classic "one student typed an extra digit" case.
 */
export function applyStudentIdOutliers(items: BatchItem[], pack: RulePack): BatchItem[] {
  const lengths = new Map<number, number>();
  for (const item of items) {
    if (!participatesInStudentIdVote(item)) continue;
    const value = item.result!.fields.studentId?.value.trim();
    if (!value) continue;
    if (!/^\d+$/.test(value)) continue;
    const length = value.length;
    lengths.set(length, (lengths.get(length) ?? 0) + 1);
  }

  const total = [...lengths.values()].reduce((sum, count) => sum + count, 0);
  if (total < OUTLIER_MIN_FILES || total === 0) return items;

  let modeLength = 0;
  let modeCount = 0;
  for (const [length, count] of lengths) {
    if (count > modeCount) {
      modeLength = length;
      modeCount = count;
    }
  }
  if (modeCount / total < OUTLIER_MODE_SHARE) return items;

  return items.map((item) => {
    if (!participatesInStudentIdVote(item)) return item;
    const value = item.result!.fields.studentId?.value.trim();
    if (!value || !/^\d+$/.test(value) || value.length === modeLength || item.result!.diagnostics.some(d => d.code === STUDENT_ID_OUTLIER_CODE)) return item;
    return withOutlierWarning(item, modeLength, pack);
  });
}

export async function inspectBatch(files: RawFile[], pack: RulePack, baseline?: TemplateBaseline): Promise<BatchItem[]> {
  const items: BatchItem[] = [];
  for (let i = 0; i < files.length; i += 1) {
    const file = files[i];
    if (isBatchJunk(file.name)) continue;
    const base: BatchItem = {
      id: createId(file.name, i),
      fileName: file.name,
      bytes: file.bytes,
      parsed: null,
      result: null,
      error: null,
      formatIssue: null,
      fixed: null,
      readOnly: false,
      pdf: null,
    };

    // PDF 终稿走只读复核：真实页数 + 文本层核心规则，照常打分进大盘。
    if (isPdfDocument(file.bytes, file.name)) {
      try {
        const pdf = await inspectPdf(file.bytes, file.name, pack);
        items.push({ ...base, readOnly: true, pdf, result: pdf.result });
      } catch (error) {
        items.push({
          ...base,
          readOnly: true,
          error: error instanceof Error ? error.message : 'PDF 解析失败',
        });
      }
      continue;
    }

    try {
      const { parsed, result } = await inspectBytesDeep(file.bytes, file.name, pack, { baseline });
      items.push({ ...base, parsed, result });
    } catch (error) {
      if (error instanceof BinaryFormatError) {
        const formatIssue = error.inspection.code === 'FAKE_DOCX_FORMAT'
          ? { ...error.inspection, title: '假 .docx / 格式损坏' }
          : error.inspection;
        items.push({ ...base, formatIssue, result: formatFailureResult(file.name, formatIssue, pack) });
        continue;
      }
      items.push({ ...base, error: (error as Error).message });
    }
  }
  return applyStudentIdOutliers(items, pack);
}

/**
 * A `.doc` / 伪 `.docx` / 损坏文件 becomes a normal 0-score rejection with its
 * own error code, so stats, filters and the reject list all treat it uniformly.
 */
function formatFailureResult(
  fileName: string,
  inspection: BinaryFormatInspection,
  pack: RulePack,
): ValidationResult {
  const diagnostic: Diagnostic = {
    id: `${inspection.code}#0`,
    code: inspection.code,
    layer: 'file',
    severity: 'error',
    title: inspection.title,
    coordinate: '',
    originalValue: fileName,
    expected: 'Word 文档 (*.docx)',
    message: inspection.message,
    autoFixable: false,
  };
  return {
    fileName,
    rulePackId: pack.id,
    diagnostics: [diagnostic],
    fields: {},
    score: 0,
    errorCount: 1,
    warningCount: 0,
    passCount: 0,
    autoFixableCount: 0,
    passed: false,
    suggestedFileName: fileName,
    durationMs: 1,
  };
}

export function isBatchJunk(path: string): boolean {
  return path.split(/[\\/]/).some(part => /^(?:~\$|\._|(?:__MACOSX|\.DS_Store|Thumbs\.db)$)/i.test(part));
}

/** 拖入、文件选择与内置样表共用入口。先看路径，锁文件不读内容。 */
export async function collectBatchFiles(input: (File | RawFile)[]) {
  const files: RawFile[] = [];
  const skipped: string[] = [];
  for (const file of input) {
    const path = 'webkitRelativePath' in file && file.webkitRelativePath || file.name;
    if (isBatchJunk(path)) {
      skipped.push(path);
      continue;
    }
    if (!/\.(?:docx?|pdf|zip)$/i.test(file.name)) continue;
    const bytes = 'arrayBuffer' in file ? new Uint8Array(await file.arrayBuffer()) : file.bytes;
    if (/\.zip$/i.test(file.name)) files.push(...await expandZip(bytes, skipped));
    else files.push({ name: file.name, bytes });
  }
  return { files, skipped };
}

/** Extract every `.docx` / `.doc` / `.pdf` entry from an uploaded archive. */
export async function expandZip(bytes: Uint8Array, skipped: string[] = []): Promise<RawFile[]> {
  const message = '压缩包格式损坏，请重新打包为 ZIP 后上传。';
  if (!inspectBinaryFormat(bytes, 'batch.zip').ok) throw new Error(message);
  try {
    const zip = await JSZip.loadAsync(bytes);
    const out: RawFile[] = [];
    const names = Object.keys(zip.files).sort((a, b) => a.localeCompare(b, 'zh-Hans-CN'));
    for (const name of names) {
      const entry = zip.files[name];
      if (entry.dir) continue;
      if (isBatchJunk(name)) {
        skipped.push(name);
        continue;
      }
      if (!/\.(docx?|pdf)$/i.test(name)) continue;
      const fileName = name.split(/[\\/]/).pop() ?? name;
      out.push({ name: fileName, bytes: await entry.async('uint8array') });
    }
    return out;
  } catch {
    throw new Error(message);
  }
}

/** Words that appear in file names but are never a student's name. */
const FILE_NAME_STOP_WORDS = new Set([
  '新建', '文档', '材料', '表格', '提交', '副本', '最终', '班级', '学院', '院系',
  '专业班级', '学号', '姓名', '表名', '文件名', '申请表', '登记表', '评审表',
  '推荐表', '考察表', '评审', '汇总', '名单',
]);

/** Segment tails that mark a form name rather than a person. */
const FORM_WORD_TAIL = /(?:[表书料件册录]|证明|说明|大学|学院|学校|模板|填写参考|填写规范)$/;

/**
 * Best-effort student name from a file name — the only evidence available when
 * the file itself cannot be opened. Prefers the segment right after a 学号.
 */
export function extractNameFromFileName(fileName: string): string {
  const base = fileName.replace(/\.[^.]+$/, '');
  const segments = base
    .split(/[-_\s·]+/)
    .map((segment) => segment.trim())
    .filter((segment) => segment.length > 0);

  const idIndex = segments.findIndex((segment) => /^\d{6,}$/.test(segment));
  const ordered =
    idIndex >= 0
      ? [...segments.slice(idIndex + 1), ...segments.slice(0, idIndex)]
      : segments;

  for (const segment of ordered) {
    if (FILE_NAME_STOP_WORDS.has(segment)) continue;
    if (!/^[\u4e00-\u9fa5]{2,4}$/.test(segment)) continue;
    if (FORM_WORD_TAIL.test(segment)) continue;
    // 「省市简称_省市全称…」是材料来源，不是提交人。
    if (segments.some(part => part.startsWith(`${segment}省`) || part.startsWith(`${segment}市`))) continue;
    return segment;
  }
  return '';
}

/** Findings that must reach the class chat even though they are not errors. */
const REJECT_EXTRA_CODES = new Set([STUDENT_ID_OUTLIER_CODE]);

function rejectIssues(result: ValidationResult): Diagnostic[] {
  return result.diagnostics.filter(
    (d) => d.severity === 'error' || REJECT_EXTRA_CODES.has(d.code),
  );
}

/**
 * 需要退回修改的问题清单（Error + 学号位数异常），供退回清单与审核台账共用。
 */
export function collectRejectIssues(result: ValidationResult): Diagnostic[] {
  return rejectIssues(result);
}

export function computeStats(items: BatchItem[]): BatchStats {
  const inspected = items.filter((item) => item.result);
  const passed = inspected.filter((item) => rejectIssues(item.result!).length === 0).length;
  const total = inspected.length;
  const counts = new Map<string, { code: string; title: string; count: number }>();

  for (const item of inspected) {
    for (const diagnostic of item.result?.diagnostics ?? []) {
      if (diagnostic.severity !== 'error') continue;
      const key = diagnostic.code;
      const existing = counts.get(key);
      if (existing) existing.count += 1;
      else counts.set(key, { code: key, title: diagnostic.title, count: 1 });
    }
  }

  return {
    total,
    passed,
    rejected: total - passed,
    complianceRate: total === 0 ? 0 : Math.round((passed / total) * 100),
    topErrors: [...counts.values()].sort((a, b) => b.count - a.count).slice(0, 3),
  };
}

/** One line of the reject list, phrased for a class chat. */
export function describeIssue(diagnostic: Diagnostic): string {
  const where = diagnostic.coordinate ? `${diagnostic.coordinate}，` : '';
  switch (diagnostic.code) {
    case 'LEGACY_DOC_FORMAT':
      return '文件为旧版 .doc 格式，请用 Word/WPS「另存为 .docx」后重新提交';
    case 'ENCRYPTED_DOCX':
      return diagnostic.message;
    case 'FAKE_DOCX_FORMAT':
      return '假 .docx / 格式损坏：文件为仅修改了后缀的伪 .docx，请用 Word/WPS「另存为 .docx」后重新提交';
    case 'INVALID_OOXML_ARCHIVE':
      return '假 .docx / 格式损坏：文件不是合法的 .docx，请重新导出为 .docx 后提交';
    case 'PDF_FORMAT':
      return '文件是 PDF 终稿，本工具只能只读复核；如需无损修复请提交源 .docx';
    case 'PDF_PAGE_OVERFLOW':
      return `PDF 终稿真实页数超限（${diagnostic.originalValue}，应${diagnostic.expected}），打印会串页`;
    case 'PDF_TEXT_TOO_SHORT':
      return `PDF 正文约 ${diagnostic.originalValue}，${diagnostic.expected}`;
    case 'FILE_NAME_INVALID':
      return diagnostic.autoFixable && diagnostic.fix?.type === 'rename'
        ? `文件命名不符合「${diagnostic.expected}」规范（当前为“${diagnostic.originalValue}”，应改为“${diagnostic.fix.newFileName}”）`
        : `文件命名不符合「${diagnostic.expected}」规范`;
    case 'ETHNIC_MISSING_SUFFIX':
      return `民族缺少“族”字（${where}当前为“${diagnostic.originalValue}”，应为“${diagnostic.expected}”）`;
    case 'DATE_IRREGULAR':
      return `「${diagnostic.title}」书写不规范（${where}当前为“${diagnostic.originalValue}”，应为“${diagnostic.expected}”）`;
    case 'DATE_STYLE_MISMATCH':
      return `「${diagnostic.title}」与规则包格式不一致（${where}当前为“${diagnostic.originalValue}”，建议统一为“${diagnostic.expected}”）`;
    case 'POLITICAL_ALIAS':
      return `政治面貌应使用标准全称（${where}当前为“${diagnostic.originalValue}”，应为“${diagnostic.expected}”）`;
    case 'CROSS_GENDER_MISMATCH':
      return `性别与身份证号矛盾（${where}当前为“${diagnostic.originalValue}”，身份证推算为“${diagnostic.expected}”）`;
    case 'CROSS_BIRTH_MISMATCH':
      return `出生年月与身份证号矛盾（${where}当前为“${diagnostic.originalValue}”，身份证推算为“${diagnostic.expected}”）`;
    case 'PHONE_INVALID':
      return `联系电话格式不正确（${where}当前为“${diagnostic.originalValue}”，应为${diagnostic.expected}）`;
    case 'STUDENT_ID_INVALID':
      return `学号格式不正确（${where}当前为“${diagnostic.originalValue}”，应为 ${diagnostic.expected}）`;
    case STUDENT_ID_OUTLIER_CODE:
      return diagnostic.message;
    case 'FIELD_REQUIRED':
      return `「${diagnostic.title}」未填写（${diagnostic.coordinate}）`;
    case 'PAGE_BREAK_IN_TABLE':
      return `表格疑似跨页串页（${diagnostic.coordinate}）`;
    case 'MANUAL_BREAK_IN_TABLE':
      return `表格内存在手动分页符（${diagnostic.coordinate}）`;
    case 'ROW_HEIGHT_CLIP_RISK':
      return `表格固定行高过小，文字可能被裁切（${diagnostic.coordinate}）`;
    case 'FONT_NOT_ALLOWED':
      return `使用了白名单以外的字体“${diagnostic.originalValue}”`;
    default:
      return `${diagnostic.title}：${diagnostic.message}`;
  }
}

/** 只有成功读取的材料参与横向统计，保留每个栏位的原文与文件标识。 */
export function crossFileMembersOf(items: BatchItem[]) {
  return items
    .filter(item => item.result && !item.error && !item.formatIssue && !isBatchJunk(item.fileName))
    .map((item) => {
      const fields = item.result!.fields;
      return {
        id: item.id,
        fileName: item.fileName,
        name: fields.name?.value.trim() || extractNameFromFileName(item.fileName),
        studentId: fields.studentId?.value.trim() ?? '',
        idCard: fields.idCard?.value.trim() ?? '',
        phone: fields.phone?.value.trim() ?? '',
        reasonText: fields.reason?.value ?? '',
        ...classFields(item),
      };
    });
}

/** 批量审阅 ≥ 2 份文档时的跨文件撞号 + 雷同风控。 */
export function auditBatchCrossFiles(items: BatchItem[]): CrossFileAuditResult {
  return auditCrossFiles(crossFileMembersOf(items), { includePartial: false });
}

export function classPerspective(items: BatchItem[]) {
  const members = crossFileMembersOf(items);
  const votingMembers = crossFileMembersOf(items.filter(item => item.parsed && !item.readOnly));
  const tableMembers = items
    .filter(item => item.result && item.parsed && !item.readOnly && !item.error && !item.formatIssue && !isBatchJunk(item.fileName))
    .map(item => {
      const titleText = item.parsed!.paragraphs.slice(0, 4).join(' ');
      const titleMatch = titleText.match(/((?:国家助学金|国家励志奖学金|国家奖学金)(?:申请表)?)/);
      const titleSignature = titleMatch ? compactSchemaLabel(titleMatch[1]) : '';
      const mainColumns = item.parsed!.tables.map(table => {
        const labels = table.rows.flat().map(cell => compactSchemaLabel(cell.text));
        const hasIdentity = labels.some(label => /^(?:姓名|学号|身份证号|性别)$/.test(label));
        const hasApplication = labels.some(label => /^(?:申请理由|申请事由|个人总结)$/.test(label));
        const schema = titleSignature && hasIdentity && hasApplication ? `aid-form:${titleSignature}` : '';
        return { table, schema };
      });
      const studentId = item.result!.fields.studentId?.value.trim() ?? '';
      return {
        id: item.id,
        fileName: item.fileName,
        name: item.result!.fields.name?.value.trim() || extractNameFromFileName(item.fileName),
        studentId,
        tableStructures: mainColumns.map(({ table, schema }) => ({
          schema: schema || `unclassified:${table.columnCount}c:${table.rows.length}r`,
          rowCount: table.rows.length,
          columnCount: table.columnCount,
        })),
      };
    });
  const calibers = detectCaliberOutliers(votingMembers);
  return {
    ...auditCrossFiles(members, { includePartial: false }),
    calibers: [...calibers, ...detectStudentIdOutliers(votingMembers)],
    tableStructures: detectTableStructureOutliers(tableMembers),
  };
}

/** 命中撞号 / 雷同的成员 id 集合，供大盘标红。 */
export function crossRiskMemberIds(result: CrossFileAuditResult): {
  collisions: Set<string>;
  plagiarism: Set<string>;
} {
  return {
    collisions: collisionMemberIds(result),
    plagiarism: plagiarismMemberIds(result),
  };
}

interface MemberIdentity {
  name: string;
  studentId: string;
}

export function batchMember(item: BatchItem): MemberIdentity {
  const fields = item.result?.fields;
  const name = fields?.name?.value.trim() || extractNameFromFileName(item.fileName);
  let studentId = fields?.studentId?.value.trim() || '';
  if (!studentId && !item.parsed && !item.readOnly) {
    // 仅作班委核对用，不把文件名猜测值写进学生原表。排除手机号和身份证号。
    studentId = item.fileName.match(/(?<!\d)(?!1[3-9]\d{9}(?!\d))\d{8,16}(?!\d)/)?.[0] ?? '';
  }
  return { name, studentId };
}

export function reminderMentioner(members: MemberIdentity[]) {
  const idsByName = new Map<string, Set<string>>();
  for (const { name, studentId } of members) {
    const ids = idsByName.get(name) ?? new Set<string>();
    ids.add(studentId);
    idsByName.set(name, ids);
  }
  return ({ name, studentId }: MemberIdentity) => {
    const duplicate = (idsByName.get(name)?.size ?? 0) > 1;
    const suffix = name && duplicate && studentId ? `（学号尾号 ${studentId.slice(-4)}）` : '';
    return `@${name || studentId || '未识别姓名'}${suffix}`;
  };
}

export function buildRejectMessage(
  items: BatchItem[],
  crossAudit?: CrossFileAuditResult,
  missing: MemberIdentity[] = [],
): string {
  const failed = items.filter((item) => item.result && rejectIssues(item.result).length > 0);
  if (failed.length === 0 && (!crossAudit || (crossAudit.collisions.length === 0 && crossAudit.plagiarism.length === 0))) {
    return '本次提交的材料全部通过格式质检，无需退回修改。';
  }

  const lines: string[] = [
    `【UniForm · 格度】退回修改清单（共 ${failed.length} 人）`,
    '请按下列问题修改后重新提交：',
    '',
  ];

  const mention = reminderMentioner([...items.map(batchMember), ...missing]);
  for (const item of failed) {
    const issues = rejectIssues(item.result!).map((d, index) => `${index + 1}. ${describeIssue(d)}`);
    lines.push(`${mention(batchMember(item))}：${issues.join('；')}`);
  }

  if (crossAudit && (crossAudit.collisions.length > 0 || crossAudit.plagiarism.length > 0)) {
    lines.push('', '【跨文件风控】');
    for (const collision of crossAudit.collisions) {
      const who = collision.members.map((member) => member.name || member.fileName).join(' / ');
      lines.push(
        `撞号预警：${who} 的${SENSITIVE_ID_LABEL[collision.kind]}完全相同（${collision.value}），疑似拿旧表改漏了`,
      );
    }
    for (const pair of crossAudit.plagiarism) {
      lines.push(
        `雷同预警：${pair.a.name || pair.a.fileName} 与 ${pair.b.name || pair.b.fileName} 的申请理由相似度 ${Math.round(
          pair.similarity * 100,
        )}%`,
      );
    }
  }

  lines.push('', '—— 由 UniForm · 格度 本地离线引擎生成，文件未上传任何服务器');
  return lines.join('\n');
}

export interface BatchFixOutcome {
  zipBytes: Uint8Array;
  fixedItems: BatchItem[];
  /** Files that cannot be written back and were deliberately left out. */
  skipped: { fileName: string; reason: string }[];
  /** 其中属于只读 PDF 终稿的份数。 */
  skippedPdfCount: number;
}

/** Fix every file that has auto-fixable findings and pack the results. */
export async function batchFixToZip(items: BatchItem[]): Promise<BatchFixOutcome> {
  const zip = new JSZip();
  const used = new Map<string, number>();
  const fixedItems: BatchItem[] = [];
  const skipped: { fileName: string; reason: string }[] = [];

  for (const item of items) {
    if (item.readOnly) {
      skipped.push({ fileName: item.fileName, reason: '只读 PDF 终稿' });
      continue;
    }
    if (item.formatIssue) {
      skipped.push({ fileName: item.fileName, reason: item.formatIssue.title });
      continue;
    }
    if (!item.parsed || !item.result) {
      skipped.push({ fileName: item.fileName, reason: item.error ?? '无法解析' });
      continue;
    }
    if (item.result.autoFixableCount === 0) continue;

    const outcome = await fixDocument(item.parsed, item.result);
    let name = outcome.fileName;
    const seen = used.get(name);
    if (seen) {
      used.set(name, seen + 1);
      name = name.replace(/\.docx$/i, `(${seen + 1}).docx`);
    } else {
      used.set(name, 1);
    }

    zip.file(name, outcome.bytes);
    fixedItems.push({
      ...item,
      fixed: { bytes: outcome.bytes, fileName: name, applied: outcome.applied },
    });
  }

  const zipBytes = await zip.generateAsync({
    type: 'uint8array',
    compression: 'DEFLATE',
    compressionOptions: { level: 6 },
  });
  return {
    zipBytes,
    fixedItems,
    skipped,
    skippedPdfCount: skipped.filter((entry) => entry.reason === '只读 PDF 终稿').length,
  };
}

export function downloadBlob(blob: Blob, fileName: string): void {
  const url = URL.createObjectURL(blob);
  const anchor = document.createElement('a');
  anchor.href = url;
  anchor.download = fileName;
  anchor.rel = 'noopener';
  document.body.appendChild(anchor);
  anchor.click();
  anchor.remove();
  window.setTimeout(() => URL.revokeObjectURL(url), 2000);
}
