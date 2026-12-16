import { useEffect, useMemo, useRef, useState, type ReactNode } from 'react';
import {
  ArrowRight,
  Check,
  ChevronDown,
  Code2,
  Download,
  Eraser,
  IdCard,
  ImagePlus,
  Loader2,
  MapPin,
  PenLine,
  ShieldCheck,
  SquareCheckBig,
  Wrench,
} from 'lucide-react';
import { categories, categoryOf, sortDiagnostics, type IssueCategory } from '../core/diagnostics';
import { inlineDiffOf } from '../core/fixPreview';
import { formatPassSummary, humanizeDiagnostic } from '../core/humanize';
import { CircularProgress } from './CircularProgress';
import {
  applyCheckboxChoice,
  checkIdCard,
  countMeaningfulChars,
  parseCheckboxOptions,
} from '../core/ruleEngine';
import type {
  CellEditPatch,
  Diagnostic,
  DocxOperation,
  EditSource,
  RulePack,
  Severity,
  ValidationResult,
} from '../types';
import { Button, Segmented, SeverityChip } from './ui';

type Filter = 'all' | Severity;

interface DiagnosticsPanelProps {
  result: ValidationResult;
  pack: RulePack;
  numbers: Map<string, number>;
  activeId: string | null;
  selectionNonce?: number;
  onSelect: (diagnostic: Diagnostic) => void;
  onFix: (id: string) => void;
  onDownload: () => void;
  changeDetails: ReactNode;
  /** 原地无损写回；缺省时卡片只展示说明，不提供补填控件。 */
  onApplyEdits?: (edits: CellEditPatch[]) => Promise<void>;
  /** 包级无损操作（净表 / 脱敏 / 抬头补填）。 */
  onApplyOperations?: (ops: DocxOperation[]) => Promise<void>;
  /** 选择照片后在本地按 5:7 裁剪并无损贴入照片格。 */
  onEmbedPhoto?: (location: NonNullable<Diagnostic['location']>, file: File) => Promise<void>;
  /** 盲审敏感词（本人姓名 / 学号 / 导师 / 学院简称）。 */
  blindTerms?: string[];
  onBlindTermsChange?: (terms: string[]) => void;
  /** 写回进行中。 */
  editing?: boolean;
  /**
   * 悬停预演：鼠标移入某条可自动修复的报错卡（或其中的「修复」按钮）时，
   * 左侧对应单元格以淡色预览态显示修复后的文本；移开恢复原文。
   */
  onPreviewChange?: (diagnostics: Diagnostic[] | null) => void;
  /** 一键修复完成信号：已修好的报错卡片平滑淡出收起。 */
  fadeNonce?: number;
  displayText: (value: string) => string;
}

/** 可以直接在卡片里原地补填的错误码。 */
const INLINE_FILL_CODES = new Set([
  'FIELD_REQUIRED',
  'LONG_TEXT_TOO_SHORT',
  'PHONE_INVALID',
  'STUDENT_ID_INVALID',
  'GENDER_INVALID',
  'ETHNIC_UNKNOWN',
  'POLITICAL_INVALID',
  'DATE_UNPARSEABLE',
  'DATE_OUT_OF_RANGE',
  'ID_LENGTH',
  'ID_FORMAT',
  'ID_REGION',
  'ID_DATE',
  'ID_CHECKSUM',
  'ID_INVALID',
  'OUTER_HEADER_UNFILLED',
]);

/** 净表 / 脱敏类一键按钮的文案。 */
const OPERATION_LABEL: Record<string, string> = {
  compressTrailingEmptyParagraphs: '一键压扁文末空行',
  acceptRevisions: '一键接受全部修订',
  stripComments: '一键剥离全部批注',
  clearAuthorMetadata: '一键清空作者信息',
  clearWpsSaveRecord: '仅清除 WPS 保存记录',
  cleanPaste: '一键清洗此格',
  cleanBlindLayer: '仅清理这一层',
  clearRedTemplateHints: '一键清理红字说明',
  blindDesensitize: '一键无损全文档盲审脱敏',
};

const ID_CARD_CODES = new Set(['ID_LENGTH', 'ID_FORMAT', 'ID_REGION', 'ID_DATE', 'ID_CHECKSUM', 'ID_INVALID']);

function fieldLabelOf(diagnostic: Diagnostic): string {
  const head = diagnostic.title.split('·')[0]?.trim() ?? '';
  return head === '' ? diagnostic.title : head;
}

function patchOf(
  location: NonNullable<Diagnostic['location']>,
  newValue: string,
  label: string,
  source: EditSource,
): CellEditPatch {
  return {
    tableIndex: location.tableIndex,
    row: location.row,
    col: location.col,
    newValue,
    label,
    source,
  };
}

interface DiagnosticActionsProps {
  diagnostic: Diagnostic;
  pack: RulePack;
  result: ValidationResult;
  onApplyEdits: (edits: CellEditPatch[]) => Promise<void>;
  onApplyOperations?: (ops: DocxOperation[]) => Promise<void>;
  onEmbedPhoto?: (location: NonNullable<Diagnostic['location']>, file: File) => Promise<void>;
  blindTerms?: string[];
  onBlindTermsChange?: (terms: string[]) => void;
  editing: boolean;
}

function DiagnosticActions({
  diagnostic,
  pack,
  result,
  onApplyEdits,
  onApplyOperations,
  onEmbedPhoto,
  blindTerms,
  editing,
}: DiagnosticActionsProps) {
  const [fillOpen, setFillOpen] = useState(false);
  const [draft, setDraft] = useState(diagnostic.originalValue);
  const [idOpen, setIdOpen] = useState(false);
  const [idDraft, setIdDraft] = useState(result.fields.idCard?.value ?? '');
  const [pending, setPending] = useState(false);
  const photoInput = useRef<HTMLInputElement>(null);

  const busy = pending || editing;
  const location = diagnostic.location;
  const label = fieldLabelOf(diagnostic);

  const run = async (edits: CellEditPatch[]): Promise<void> => {
    setPending(true);
    try {
      await onApplyEdits(edits);
      setFillOpen(false);
      setIdOpen(false);
    } finally {
      setPending(false);
    }
  };

  const runOperation = async (ops: DocxOperation[]): Promise<void> => {
    if (!onApplyOperations) return;
    setPending(true);
    try {
      await onApplyOperations(ops);
      setFillOpen(false);
    } finally {
      setPending(false);
    }
  };

  const runPhoto = async (file: File): Promise<void> => {
    if (!onEmbedPhoto || !location) return;
    setPending(true);
    try {
      await onEmbedPhoto(location, file);
    } finally {
      setPending(false);
    }
  };

  /* ---------------- 身份证交叉矛盾一键裁决 ---------------- */
  if (diagnostic.code === 'CROSS_GENDER_MISMATCH' || diagnostic.code === 'CROSS_BIRTH_MISMATCH') {
    if (!location) return null;
    const idLocation = result.fields.idCard
      ? {
          tableIndex: result.fields.idCard.tableIndex,
          row: result.fields.idCard.row,
          col: result.fields.idCard.col,
        }
      : null;
    const idCheck = checkIdCard(idDraft, pack);
    const idLengthOk = idDraft.replace(/\s/g, '').length === 18;

    return (
      <div className="mt-2 space-y-2">
        <div className="flex flex-wrap items-center gap-2">
          <Button
            size="sm"
            variant="primary"
            disabled={busy}
            onClick={() =>
              void run([patchOf(location, diagnostic.expected, label, '冲突裁决')])
            }
            icon={
              busy ? (
                <Loader2 className="h-3.5 w-3.5 animate-spin" strokeWidth={1.75} aria-hidden />
              ) : (
                <Wrench className="h-3.5 w-3.5" strokeWidth={1.75} aria-hidden />
              )
            }
          >
            以身份证为准，改为“{diagnostic.expected}”
          </Button>
          {idLocation && (
            <Button
              size="sm"
              onClick={() => setIdOpen((open) => !open)}
              aria-expanded={idOpen}
              icon={<IdCard className="h-3.5 w-3.5" strokeWidth={1.75} aria-hidden />}
            >
              修改身份证号
            </Button>
          )}
        </div>

        {idOpen && idLocation && (
          <div className="rounded-md border border-line bg-canvas p-2.5">
            <label htmlFor={`id-${diagnostic.id}`} className="block text-2xs text-muted">
              身份证号（18 位，改完立即重新校验）
            </label>
            <input
              id={`id-${diagnostic.id}`}
              type="text"
              inputMode="text"
              maxLength={18}
              value={idDraft}
              onChange={(event) => setIdDraft(event.target.value)}
              className="mt-1 w-full rounded-lg border border-line bg-surface px-2 py-1.5 font-mono text-xs text-ink focus:border-accent"
            />
            <p
              className={`mt-1 text-2xs ${
                idCheck.valid ? 'text-pass' : idLengthOk ? 'text-warning' : 'text-muted'
              }`}
            >
              {idDraft.trim() === ''
                ? '请输入 18 位身份证号'
                : idCheck.valid
                  ? `校验通过 · 推算性别「${idCheck.gender}」· 出生年月「${idCheck.birth}」`
                  : `当前 ${idDraft.replace(/\s/g, '').length} 位 · ${idCheck.message ?? '身份证号不合法'}`}
            </p>
            <Button
              size="sm"
              variant="primary"
              className="mt-2"
              disabled={busy || !idCheck.valid}
              onClick={() =>
                void run([patchOf(idLocation, idDraft.trim(), '身份证号', '冲突裁决')])
              }
            >
              写入表格并复检
            </Button>
          </div>
        )}
      </div>
    );
  }

  /* ---------------- 勾选框一键点选（三轨无损改写） ---------------- */
  if (diagnostic.code === 'CHECKBOX_UNSELECTED') {
    if (!location) return null;
    const options = parseCheckboxOptions(diagnostic.originalValue);
    if (options.length < 2) return null;

    return (
      <div className="mt-2">
        <p className="text-2xs text-muted">点一下要选的选项，系统直接帮你勾上：</p>
        <div className="mt-1.5 flex flex-wrap gap-1.5">
          {options.map((option, index) => (
            <button
              key={`${option}-${index}`}
              type="button"
              disabled={busy}
              onClick={() =>
                void run([
                  {
                    ...patchOf(
                      location,
                      applyCheckboxChoice(diagnostic.originalValue, index),
                      label,
                      '勾选点选',
                    ),
                    checkbox: { index, checked: true },
                  },
                ])
              }
              className="inline-flex items-center gap-1.5 rounded-full border border-line bg-surface px-2.5 py-1 text-xs font-medium text-ink transition-colors duration-150 hover:border-accent/40 hover:bg-accent/[0.04] disabled:cursor-not-allowed disabled:text-muted"
            >
              <SquareCheckBig className="h-3.5 w-3.5 text-accent" strokeWidth={1.75} aria-hidden />
              {option || `选项 ${index + 1}`}
            </button>
          ))}
        </div>
      </div>
    );
  }

  /* ---------------- 证件照：本地 5:7 裁剪 + 无损嵌表 ---------------- */
  if (diagnostic.code === 'PHOTO_MISSING' || diagnostic.code === 'PHOTO_ASPECT_DISTORTED') {
    if (!location || !onEmbedPhoto) return null;
    return (
      <div className="mt-2">
        <input
          ref={photoInput}
          type="file"
          accept="image/*"
          className="hidden"
          onChange={(event) => {
            const file = event.target.files?.[0];
            event.target.value = '';
            if (file) void runPhoto(file);
          }}
        />
        <Button
          size="sm"
          variant="primary"
          disabled={busy}
          onClick={() => photoInput.current?.click()}
          icon={
            busy ? (
              <Loader2 className="h-3.5 w-3.5 animate-spin" strokeWidth={1.75} aria-hidden />
            ) : (
              <ImagePlus className="h-3.5 w-3.5" strokeWidth={1.75} aria-hidden />
            )
          }
        >
          选择照片自动裁剪贴入
        </Button>
        <p className="mt-1 text-2xs text-muted">
          照片只在浏览器本地按 5:7 裁剪成 295 × 413 后贴入表格，绝不上传。
        </p>
      </div>
    );
  }

  /* ---------------- 盲审泄露：敏感词输入 + 一键脱敏 ---------------- */
  if (diagnostic.code === 'BLIND_REVIEW_LEAK') {
    const terms = blindTerms ?? [];
    return (
      <div className="mt-2 space-y-2">
        {onApplyOperations && terms.length > 0 && (
          <Button
            size="sm"
            variant="primary"
            disabled={busy}
            onClick={() => void runOperation([{ kind: 'blindDesensitize', terms }])}
            icon={
              busy ? (
                <Loader2 className="h-3.5 w-3.5 animate-spin" strokeWidth={1.75} aria-hidden />
              ) : (
                <ShieldCheck className="h-3.5 w-3.5" strokeWidth={1.75} aria-hidden />
              )
            }
          >
            一键无损全文档盲审脱敏
          </Button>
        )}
      </div>
    );
  }

  /* ---------------- 表外抬头段落：原地补填 ---------------- */
  if (diagnostic.fix?.type === 'docxOp' && diagnostic.fix.op.kind === 'setParagraphText') {
    const paragraphIndex = diagnostic.fix.op.paragraphIndex;
    if (!onApplyOperations) return null;
    return (
      <div className="mt-2 rounded-md border border-line bg-canvas p-2.5">
        <label htmlFor={`outer-${diagnostic.id}`} className="block text-2xs text-muted">
          表外抬头整段内容（补全后直接写回该段落）
        </label>
        <textarea
          id={`outer-${diagnostic.id}`}
          value={draft}
          rows={2}
          onChange={(event) => setDraft(event.target.value)}
          className="thin-scroll mt-1 w-full resize-y rounded-lg border border-line bg-surface p-2 text-xs leading-relaxed text-ink focus:border-accent"
        />
        <Button
          size="sm"
          variant="primary"
          className="mt-2"
          disabled={busy || draft.trim() === ''}
          onClick={() =>
            void runOperation([
              { kind: 'setParagraphText', paragraphIndex, newText: draft.trim() },
            ])
          }
        >
          写入抬头并复检
        </Button>
      </div>
    );
  }

  /* ---------------- 净表黑科技：一键包级无损操作 ---------------- */
  if (diagnostic.fix?.type === 'docxOp' && diagnostic.fix.op.kind !== 'setParagraphText') {
    const op = diagnostic.fix.op;
    if (!onApplyOperations) return null;
    return (
      <div className="mt-2">
        <Button
          size="sm"
          variant="primary"
          disabled={busy}
          onClick={() => void runOperation([op])}
          icon={
            busy ? (
              <Loader2 className="h-3.5 w-3.5 animate-spin" strokeWidth={1.75} aria-hidden />
            ) : (
              <Wrench className="h-3.5 w-3.5" strokeWidth={1.75} aria-hidden />
            )
          }
        >
          {op.kind === 'protectRow' ? (op.flag === 'tblHeader' ? '启用跨页重复表头' : '保持此行不跨页')
            : OPERATION_LABEL[op.kind] ?? '一键无损修复'}
        </Button>
      </div>
    );
  }

  if (diagnostic.fix?.type === 'cellTextAt') {
    const fix = diagnostic.fix;
    const actions: Record<string, [EditSource, string]> = {
      PLACEHOLDER_RESIDUAL: ['占位清理', '一键清理占位废话'],
      STALE_APPLICATION_DATE: ['日期更新', `更新为当前年月（${fix.newValue}）`],
      BUDGET_SUM_MISMATCH: ['合计更正', `一键更正合计（${fix.newValue}）`],
    };
    const [source, action] = actions[diagnostic.code] ?? ['自动修复', `一键修复（${fix.newValue}）`];
    return (
      <div className="mt-2">
        <Button
          size="sm"
          variant="primary"
          disabled={busy}
          onClick={() =>
            void run([
              patchOf(
                { tableIndex: fix.tableIndex, row: fix.row, col: fix.col },
                fix.newValue,
                label,
                source,
              ),
            ])
          }
          icon={
            busy ? (
              <Loader2 className="h-3.5 w-3.5 animate-spin" strokeWidth={1.75} aria-hidden />
            ) : source === '占位清理' ? (
              <Eraser className="h-3.5 w-3.5" strokeWidth={1.75} aria-hidden />
            ) : (
              <Wrench className="h-3.5 w-3.5" strokeWidth={1.75} aria-hidden />
            )
          }
        >
          {action}
        </Button>
      </div>
    );
  }

  /* ---------------- 缺项 / 字数不足原地补填 ---------------- */
  if (!location || !INLINE_FILL_CODES.has(diagnostic.code)) return null;

  const field = pack.fields.find((item) => item.key === diagnostic.fieldKey);
  const isLongText = diagnostic.code === 'LONG_TEXT_TOO_SHORT';
  const minLength = field?.minLength ?? 0;
  const length = countMeaningfulChars(draft);
  const isIdCard = ID_CARD_CODES.has(diagnostic.code);
  const idCheck = isIdCard ? checkIdCard(draft, pack) : null;
  const canWrite = draft.trim() !== '' && (!isIdCard || idCheck?.valid === true);

  if (!fillOpen) {
    return (
      <div className="mt-2">
        <Button
          size="sm"
          onClick={() => setFillOpen(true)}
          icon={<PenLine className="h-3.5 w-3.5" strokeWidth={1.75} aria-hidden />}
        >
          {isLongText ? '原地补写' : '原地补填'}
        </Button>
      </div>
    );
  }

  return (
    <div className="mt-2 rounded-md border border-line bg-canvas p-2.5">
      <label htmlFor={`fill-${diagnostic.id}`} className="block text-2xs text-muted">
        {label}（直接写回表格，无需下载再改）
      </label>
      {isLongText ? (
        <textarea
          id={`fill-${diagnostic.id}`}
          value={draft}
          rows={5}
          onChange={(event) => setDraft(event.target.value)}
          className="thin-scroll mt-1 w-full resize-y rounded-lg border border-line bg-surface p-2 text-xs leading-relaxed text-ink focus:border-accent"
        />
      ) : (
        <input
          id={`fill-${diagnostic.id}`}
          type="text"
          maxLength={isIdCard ? 18 : 60}
          value={draft}
          onChange={(event) => setDraft(event.target.value)}
          className="mt-1 w-full rounded-lg border border-line bg-surface px-2 py-1.5 text-xs text-ink focus:border-accent"
        />
      )}

      {minLength > 0 && (
        <div className="mt-2">
          <div className="h-1.5 w-full overflow-hidden rounded-full bg-line">
            <div
              className={`h-full origin-left rounded-full transition-transform duration-200 ${
                length >= minLength ? 'bg-pass' : 'bg-warning'
              }`}
              style={{ transform: `scaleX(${Math.min(1, length / minLength)})` }}
            />
          </div>
          <p className="tabular mt-1 font-mono text-2xs text-muted">
            当前 {length} / 目标 {minLength} 字
            {length < minLength ? `，还差 ${minLength - length} 字` : '，已达标'}
          </p>
        </div>
      )}

      {isIdCard && idCheck && (
        <p className={`mt-1 text-2xs ${idCheck.valid ? 'text-pass' : 'text-warning'}`}>
          {idCheck.valid
            ? `校验通过 · 推算性别「${idCheck.gender}」· 出生年月「${idCheck.birth}」`
            : `当前 ${draft.replace(/\s/g, '').length} 位 · ${idCheck.message ?? '身份证号不合法'}`}
        </p>
      )}

      <div className="mt-2 flex flex-wrap items-center gap-2">
        <Button
          size="sm"
          variant="primary"
          disabled={busy || !canWrite}
          onClick={() => void run([patchOf(location, draft.trim(), label, '手动补填')])}
          icon={
            busy ? (
              <Loader2 className="h-3.5 w-3.5 animate-spin" strokeWidth={1.75} aria-hidden />
            ) : undefined
          }
        >
          写入表格并复检
        </Button>
        <Button size="sm" variant="ghost" onClick={() => setFillOpen(false)} disabled={busy}>
          收起
        </Button>
      </div>
    </div>
  );
}

export function DiagnosticsPanel({
  result,
  pack,
  numbers,
  activeId,
  selectionNonce,
  onSelect,
  onFix,
  onDownload,
  changeDetails,
  onApplyEdits,
  onApplyOperations,
  onEmbedPhoto,
  blindTerms,
  onBlindTermsChange,
  editing = false,
  onPreviewChange,
  fadeNonce = 0,
  displayText,
}: DiagnosticsPanelProps) {
  const [filter, setFilter] = useState<Filter>('all');
  const [openTech, setOpenTech] = useState<string[]>([]);
  /** 「已通过 N 项」默认折叠成单行，避免已通过项刷屏。 */
  const [passOpen, setPassOpen] = useState(false);
  /** 一键修复后正在淡出的「已修好」卡片。 */
  const [ghosts, setGhosts] = useState<Diagnostic[]>([]);
  const cardRefs = useRef(new Map<string, HTMLLIElement>());
  const prevIssuesRef = useRef<Diagnostic[]>([]);
  const fadeNonceRef = useRef(fadeNonce);

  const sorted = useMemo(() => sortDiagnostics(result.diagnostics), [result.diagnostics]);
  /** 问题项（必须改 / 建议改）——已通过项单独折叠，不再混排。 */
  const issues = useMemo(
    () => sorted.filter((item) => item.severity !== 'pass'),
    [sorted],
  );
  const passed = useMemo(() => sorted.filter((item) => item.severity === 'pass'), [sorted]);
  const [category, setCategory] = useState<IssueCategory | '全部'>('全部');
  const matches = filter === 'all' ? issues : issues.filter(item => item.severity === filter);
  const groups = categories.filter(group => matches.some(item => categoryOf(item) === group));
  const selected = category !== '全部' && groups.length > 1 && groups.includes(category) ? category : '全部';
  const visible = selected === '全部' ? matches : matches.filter(item => categoryOf(item) === selected);
  /** 切到「已通过」筛选时直接展开，切回其他筛选时保持用户的手动选择。 */
  const passExpanded = filter === 'pass' || passOpen;
  const complete = filter === 'all' && issues.length === 0 && result.score === pack.scoring.base;
  const percent = (result.score * 100) / pack.scoring.base;

  // 一键修复完成后：把「刚消失的报错卡」以淡出动画收场，随后汇入底部已通过折叠条。
  useEffect(() => {
    const previous = prevIssuesRef.current;
    const currentIds = new Set(issues.map((item) => item.id));
    const disappeared = previous.filter(
      (item) => item.severity !== 'pass' && !currentIds.has(item.id),
    );
    prevIssuesRef.current = issues;
    if (fadeNonce === fadeNonceRef.current || disappeared.length === 0) return;
    fadeNonceRef.current = fadeNonce;
    setGhosts(disappeared);
    const timer = window.setTimeout(() => setGhosts([]), 220);
    return () => window.clearTimeout(timer);
  }, [issues, fadeNonce]);

  // 反向联动：点击左侧标红 / 标黄单元格后，右侧对应诊断卡片平滑滚动入视口。
  useEffect(() => {
    if (!activeId) return;
    if (!cardRefs.current.has(activeId)) {
      setFilter('all');
      setCategory('全部');
    }
    const frame = requestAnimationFrame(() => cardRefs.current.get(activeId)?.scrollIntoView({
      behavior: window.matchMedia('(prefers-reduced-motion: reduce)').matches ? 'instant' : 'smooth',
      block: 'nearest',
    }));
    return () => cancelAnimationFrame(frame);
  }, [activeId, selectionNonce]);

  const previewDiagnostics = (diagnostic: Diagnostic): void => {
    if (!onPreviewChange || !diagnostic.autoFixable) return;
    onPreviewChange([diagnostic]);
  };

  const toggleTech = (id: string): void => {
    setOpenTech((prev) => (prev.includes(id) ? prev.filter((item) => item !== id) : [...prev, id]));
  };

  return (
    <div className="flex h-full flex-col">
      <div className="border-b border-line px-4 py-3">
        <div className="flex flex-wrap items-center justify-between gap-x-4 gap-y-2">
          <div className="flex items-center gap-3">
            <CircularProgress
              value={result.score}
              max={pack.scoring.base}
              size={56}
              strokeWidth={3}
              tone={percent < 70 ? 'error' : percent < 95 ? 'warning' : 'pass'}
              label={result.score}
              caption={`/ ${pack.scoring.base}`}
              ariaLabel={`合规总分 ${Math.round(result.score)} / ${pack.scoring.base}`}
            />
            <div>
              <span className="text-2xs uppercase tracking-wide text-subtle">合规评分</span>
              <p className="mt-1 text-2xs text-muted">
                {result.errorCount > 0 ? `还有 ${result.errorCount} 处必须改。`
                  : result.warningCount > 0 ? `有 ${result.warningCount} 处建议核对。` : '当前标准下未发现问题。'}
              </p>
            </div>
          </div>
          <div className="flex flex-wrap items-center gap-2">
            <SeverityChip severity="error" count={result.errorCount} />
            <SeverityChip severity="warning" count={result.warningCount} />
            <SeverityChip severity="pass" count={result.passCount} />
          </div>
        </div>
      </div>

      {/* 盲审专检：敏感词输入框常驻，泄露点出现在下方卡片里 */}
      {pack.features?.blindReview && onBlindTermsChange && (
        <section
          aria-label="盲审敏感词"
          className="border-b border-line bg-accent/[0.04] px-4 py-3"
        >
          <div className="flex items-center gap-2">
            <ShieldCheck className="h-4 w-4 text-accent" strokeWidth={1.75} aria-hidden />
            <h3 className="text-xs font-semibold text-ink">盲审脱敏专检</h3>
          </div>
          <label htmlFor="blind-terms" className="mt-2 block text-2xs text-muted">
            敏感关键词（逗号分隔：本人姓名 / 学号 / 导师姓名 / 学院或实验室简称）
          </label>
          <input
            id="blind-terms"
            type="text"
            value={(blindTerms ?? []).join('，')}
            onChange={(event) =>
              onBlindTermsChange(
                event.target.value
                  .split(/[，,、;\s]+/)
                  .map((item) => item.trim())
                  .filter((item) => item.length >= 2),
              )
            }
            placeholder="例如：林清扬，2024010101，王思远"
            className="mt-1 w-full rounded-lg border border-line bg-surface px-2 py-1.5 text-xs text-ink focus:border-accent"
          />
          <p className="mt-1 text-2xs text-muted">
            扫描范围：正文、表格、页眉页脚、批注与文档作者元数据；仅在本机比对，不上传。
          </p>
          {onApplyOperations && (blindTerms ?? []).length > 0 && (
            <Button
              size="sm"
              variant="primary"
              className="mt-2"
              disabled={editing}
              onClick={() =>
                void onApplyOperations([{ kind: 'blindDesensitize', terms: blindTerms ?? [] }])
              }
              icon={<ShieldCheck className="h-3.5 w-3.5" strokeWidth={1.75} aria-hidden />}
            >
              一键无损全文档盲审脱敏
            </Button>
          )}
        </section>
      )}

      <div className="border-b border-line px-4 py-2">
        <Segmented<Filter>
          size="sm"
          ariaLabel="按严重级别筛选"
          value={filter}
          onChange={value => { setFilter(value); setCategory('全部'); }}
          options={[
            { value: 'all', label: '全部', count: result.diagnostics.length },
            { value: 'error', label: '必须改', count: result.errorCount },
            { value: 'warning', label: '建议改', count: result.warningCount },
            { value: 'pass', label: '已通过', count: result.passCount },
          ]}
        />
        {groups.length > 1 && (
          <div role="group" aria-label="按问题分类筛选" className="mt-2 flex flex-wrap gap-1">
            {(['全部', ...groups] as const).map(group => (
              <button key={group} type="button" aria-pressed={selected === group}
                onClick={() => setCategory(group)}
                className="rounded-full border border-transparent px-2 py-1 text-2xs font-medium text-muted transition-colors hover:bg-canvas aria-pressed:border-accent/20 aria-pressed:bg-accent/[0.07] aria-pressed:text-accent">
                {group}
              </button>
            ))}
          </div>
        )}
      </div>

      <ul className="thin-scroll flex-1 divide-y divide-line overflow-y-auto">
        {complete && (
          <li className="p-4">
            <section aria-label="满分完成" className="rounded-xl border border-pass/25 bg-pass/5 p-4">
              <h3 className="flex items-center gap-2 text-base font-semibold text-pass">
                <ShieldCheck className="h-5 w-5" aria-hidden />全部检查通过
              </h3>
              <p className="mb-3 mt-1 text-xs leading-5 text-muted">
                已按当前标准核验 {result.passCount} 项，保留原表排版，可直接提交。
              </p>
              <Button variant="primary" onClick={onDownload} disabled={editing}
                icon={<Download className="h-4 w-4" aria-hidden />}>
                导出规范 .docx
              </Button>
            </section>
          </li>
        )}
        {changeDetails && <li>{changeDetails}</li>}
        {!complete && visible.length === 0 && filter !== 'pass' && ghosts.length === 0 && (
          <li className="px-4 py-8 text-center text-sm text-muted">这一类下面没有问题</li>
        )}

        {/* 一键修复后：已修好的报错卡平滑淡出收起（约 200ms） */}
        {!complete && ghosts.map((ghost) => (
          <li key={`ghost-${ghost.id}`} className="fade-out">
            <div className="flex items-start gap-2 border-l-2 border-pass px-4 py-3">
              <Check className="mt-0.5 h-4 w-4 shrink-0 text-pass" strokeWidth={2} aria-hidden />
              <span className="min-w-0">
                <span className="block text-sm font-semibold text-ink">
                  {humanizeDiagnostic(ghost, pack).headline}
                </span>
                <span className="mt-0.5 block text-2xs text-pass">已修复</span>
              </span>
            </div>
          </li>
        ))}
        {visible.map((diagnostic) => {
          const active = diagnostic.id === activeId;
          const number = numbers.get(diagnostic.id);
          const human = humanizeDiagnostic(diagnostic, pack);

          if (diagnostic.severity === 'pass') {
            return (
              <li key={diagnostic.id}>
                <button
                  type="button"
                  onClick={() => onSelect(diagnostic)}
                  className={`flex w-full items-center gap-2 px-4 py-2 text-left transition-colors duration-150 hover:bg-canvas ${
                    active ? 'bg-canvas' : ''
                  }`}
                >
                  <Check className="h-3.5 w-3.5 shrink-0 text-pass" strokeWidth={2} aria-hidden />
                  <span className="truncate text-xs font-medium text-ink">
                    {formatPassSummary(diagnostic, pack)}
                  </span>
                  <span className="ml-auto shrink-0 text-2xs text-muted">{human.location}</span>
                </button>
              </li>
            );
          }

          const isError = diagnostic.severity === 'error';
          const expanded = openTech.includes(diagnostic.id);
          const diff = inlineDiffOf(diagnostic);
          const explanation = diagnostic.autoFixable
            ? human.explanation.replace(/，点一键修复即可统一$/, '')
            : human.explanation;

          return (
            <li
              key={`${diagnostic.id}-${diagnostic.originalValue}`}
              aria-current={active ? 'true' : undefined}
              ref={(node) => {
                if (node) cardRefs.current.set(diagnostic.id, node);
                else cardRefs.current.delete(diagnostic.id);
              }}
              onMouseEnter={() => previewDiagnostics(diagnostic)}
              onMouseLeave={() => onPreviewChange?.(null)}
            >
              <div
                className={`w-full border-l-2 px-4 py-2.5 transition-colors duration-150 ${
                  active
                    ? 'border-accent bg-accent/[0.04]'
                    : isError
                      ? 'border-error/60'
                      : 'border-warning/60'
                }`}
              >
                <button
                  type="button"
                  onClick={() => onSelect(diagnostic)}
                  aria-current={active}
                  className="block w-full text-left"
                >
                  <div className="flex items-start gap-2">
                    <span
                      className={`tabular mt-0.5 inline-flex h-5 min-w-[20px] shrink-0 items-center justify-center rounded-full px-1 font-mono text-2xs font-medium ${
                        isError ? 'bg-error text-white' : 'bg-warning text-ink dark:text-surface'
                      }`}
                    >
                      {number}
                    </span>
                    <span className="min-w-0">
                      <span className="block text-sm font-semibold text-ink">{human.headline}</span>
                      <span className="mt-0.5 flex items-center gap-1 text-2xs text-muted">
                        <MapPin className="h-3 w-3 text-muted" strokeWidth={1.75} aria-hidden />
                        {human.location}
                      </span>
                    </span>
                  </div>

                  <p className="mt-1.5 text-xs leading-relaxed text-muted">{displayText(explanation)}</p>

                  {diagnostic.evidence && (
                    <span data-evidence={diagnostic.evidence.type}
                      className="mt-1.5 block break-words rounded border-l-2 border-accent/30 bg-accent/[0.045] px-2 py-1.5 font-mono text-2xs leading-relaxed tabular-nums text-ink [overflow-wrap:anywhere]">
                      {displayText(diagnostic.evidence.text)}
                    </span>
                  )}

                  {/* 行内 Diff：改前删除线与改后值。 */}
                  {diff && (
                    <p className="mt-2 flex flex-wrap items-center gap-x-2 gap-y-1 whitespace-pre-wrap rounded border border-line bg-canvas px-2.5 py-1.5 font-mono text-xs">
                      {diff.before && (
                        <span className="break-all text-muted line-through decoration-error/70">
                          {displayText(diff.before)}
                        </span>
                      )}
                      <ArrowRight className="h-3 w-3 shrink-0 text-subtle" strokeWidth={1.75} aria-hidden />
                      <span className="break-all font-medium text-pass">{displayText(diff.after)}</span>
                    </p>
                  )}

                  {!diagnostic.autoFixable && (
                    <p className="mt-2 flex items-start gap-1.5 text-xs leading-relaxed text-ink">
                      <Wrench className="mt-0.5 h-3.5 w-3.5 shrink-0 text-muted" strokeWidth={1.75} aria-hidden />
                      <span>{displayText(human.howToFix)}</span>
                    </p>
                  )}
                </button>

                {(onApplyEdits || onApplyOperations || onEmbedPhoto) && (
                  <DiagnosticActions
                    diagnostic={diagnostic}
                    pack={pack}
                    result={result}
                    onApplyEdits={onApplyEdits ?? (async () => undefined)}
                    onApplyOperations={onApplyOperations}
                    onEmbedPhoto={onEmbedPhoto}
                    blindTerms={blindTerms}
                    onBlindTermsChange={onBlindTermsChange}
                    editing={editing}
                  />
                )}

                <div className="mt-2 flex flex-wrap items-center gap-2">
                  {(diagnostic.fix?.type === 'textRanges' || (diagnostic.autoFixable && (diagnostic.fix?.type === 'cellText' || diagnostic.fix?.type === 'rename'))) && (
                    <button type="button" disabled={editing} onClick={() => onFix(diagnostic.id)}
                      className="inline-flex min-h-8 items-center gap-1.5 rounded-lg bg-accent/5 px-3 text-xs font-medium text-accent hover:bg-accent/10 disabled:opacity-60">
                      <Wrench className="h-3.5 w-3.5" strokeWidth={1.75} aria-hidden />
                      {diagnostic.fix.type === 'rename' ? '规范文件名' : diagnostic.code === 'SIGNATURE_DATE_TABS' ? '改为固定空格' : '修复此项'}
                    </button>
                  )}
                  <button
                    type="button"
                    onClick={() => toggleTech(diagnostic.id)}
                    aria-expanded={expanded}
                    className="ml-auto inline-flex items-center gap-1 rounded-full px-2 py-0.5 text-2xs text-muted transition-colors duration-150 hover:bg-canvas hover:text-ink"
                  >
                    <Code2 className="h-3 w-3" strokeWidth={1.75} aria-hidden />
                    技术详情
                    <ChevronDown
                      className={`h-3 w-3 transition-transform duration-150 ${
                        expanded ? 'rotate-180' : ''
                      }`}
                      strokeWidth={1.75}
                      aria-hidden
                    />
                  </button>
                </div>

                {expanded && (
                  <dl className="technical-card mt-2 grid grid-cols-[64px_minmax(0,1fr)] gap-x-2 gap-y-2 px-3 py-3 text-2xs">
                    <dt className="text-muted">错误码</dt>
                    <dd className="break-all font-mono text-technical-signal">{diagnostic.code}</dd>
                    <dt className="text-muted">原始坐标</dt>
                    <dd className="break-all font-mono text-technical-ink">
                      {diagnostic.coordinate || '（文件级）'}
                    </dd>
                    <dt className="text-muted">原文值</dt>
                    <dd className="break-all font-mono text-technical-ink">
                      {diagnostic.originalValue ? `“${displayText(diagnostic.originalValue)}”` : '（空）'}
                    </dd>
                    <dt className="text-muted">规范要求</dt>
                    <dd className="break-words text-technical-ink">{displayText(diagnostic.expected)}</dd>
                    <dt className="text-muted">引擎原文</dt>
                    <dd className="break-words text-muted">{displayText(diagnostic.message)}</dd>
                  </dl>
                )}
              </div>
            </li>
          );
        })}

        {/* ---------------- 已通过项：默认折叠成单行汇总条 ---------------- */}
        {passed.length > 0 && selected === '全部' && filter !== 'error' && filter !== 'warning' && (
          <li className="border-t border-line">
            <button
              type="button"
              onClick={() => setPassOpen((open) => !open)}
              aria-expanded={passExpanded}
              aria-controls="passed-summary-body"
              className="flex w-full items-center gap-2 px-4 py-3 text-left transition-colors duration-150 hover:bg-canvas"
            >
              <span className="h-1.5 w-1.5 shrink-0 rounded-full bg-pass" aria-hidden />
              <span className="text-xs font-medium text-ink">
                已通过 <span className="tabular-nums">{passed.length}</span> 项规范核验
              </span>
              <ChevronDown
                className={`ml-auto h-3.5 w-3.5 shrink-0 text-muted transition-transform duration-150 ${
                  passExpanded ? '' : '-rotate-90'
                }`}
                strokeWidth={1.75}
                aria-hidden
              />
            </button>

            {passExpanded && (
              <ul id="passed-summary-body" className="divide-y divide-line border-t border-line">
                {passed.map((diagnostic) => (
                  <li key={diagnostic.id}>
                    <button
                      type="button"
                      onClick={() => onSelect(diagnostic)}
                      className={`flex w-full items-center gap-2 px-4 py-2 text-left transition-colors duration-150 hover:bg-canvas ${
                        diagnostic.id === activeId ? 'bg-canvas' : ''
                      }`}
                    >
                      <Check
                        className="h-3.5 w-3.5 shrink-0 text-pass"
                        strokeWidth={2}
                        aria-hidden
                      />
                      <span className="truncate text-xs text-ink">
                        {formatPassSummary(diagnostic, pack)}
                      </span>
                      <span className="ml-auto shrink-0 text-2xs text-muted">
                        {humanizeDiagnostic(diagnostic, pack).location}
                      </span>
                    </button>
                  </li>
                ))}
              </ul>
            )}
          </li>
        )}
      </ul>
    </div>
  );
}
