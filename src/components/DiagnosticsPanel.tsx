import { useMemo, useRef, useState } from 'react';
import {
  ChevronDown,
  Code2,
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
import { sortDiagnostics } from '../core/diagnostics';
import { humanizeDiagnostic } from '../core/humanize';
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
  onSelect: (diagnostic: Diagnostic) => void;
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
          <div className="rounded-xl border border-line bg-canvas p-2.5">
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
      <div className="mt-2 rounded-xl border border-line bg-canvas p-2.5">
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
          {OPERATION_LABEL[op.kind] ?? '一键无损修复'}
        </Button>
      </div>
    );
  }

  /* ---------------- 占位废话 / 跨年旧表：一键写回 ---------------- */
  if (diagnostic.fix?.type === 'cellTextAt') {
    const fix = diagnostic.fix;
    const isPlaceholder = diagnostic.code === 'PLACEHOLDER_RESIDUAL';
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
                isPlaceholder ? '占位清理' : '日期更新',
              ),
            ])
          }
          icon={
            busy ? (
              <Loader2 className="h-3.5 w-3.5 animate-spin" strokeWidth={1.75} aria-hidden />
            ) : isPlaceholder ? (
              <Eraser className="h-3.5 w-3.5" strokeWidth={1.75} aria-hidden />
            ) : (
              <Wrench className="h-3.5 w-3.5" strokeWidth={1.75} aria-hidden />
            )
          }
        >
          {isPlaceholder ? '一键清理占位废话' : `更新为当前年月（${fix.newValue}）`}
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
    <div className="mt-2 rounded-xl border border-line bg-canvas p-2.5">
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
              className={`h-full rounded-full transition-all duration-150 ${
                length >= minLength ? 'bg-pass' : 'bg-warning'
              }`}
              style={{ width: `${Math.min(100, Math.round((length / minLength) * 100))}%` }}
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
  onSelect,
  onApplyEdits,
  onApplyOperations,
  onEmbedPhoto,
  blindTerms,
  onBlindTermsChange,
  editing = false,
}: DiagnosticsPanelProps) {
  const [filter, setFilter] = useState<Filter>('all');
  const [openTech, setOpenTech] = useState<string[]>([]);

  const sorted = useMemo(() => sortDiagnostics(result.diagnostics), [result.diagnostics]);
  const visible = useMemo(
    () => (filter === 'all' ? sorted : sorted.filter((item) => item.severity === filter)),
    [sorted, filter],
  );

  const toggleTech = (id: string): void => {
    setOpenTech((prev) => (prev.includes(id) ? prev.filter((item) => item !== id) : [...prev, id]));
  };

  return (
    <div className="flex h-full flex-col">
      <div className="border-b border-line px-4 py-3">
        <div className="flex flex-wrap items-end justify-between gap-x-4 gap-y-2">
          <div>
            <span className="text-2xs uppercase tracking-wide text-muted">合规评分</span>
            <div className="flex items-baseline gap-1.5">
              <span
                className={`tabular text-3xl font-semibold leading-none ${
                  result.passed ? 'text-pass' : 'text-ink'
                }`}
              >
                {result.score}
              </span>
              <span className="font-mono text-2xs text-muted">/ {pack.scoring.base}</span>
            </div>
          </div>
          <div className="flex flex-wrap items-center gap-2">
            <SeverityChip severity="error" count={result.errorCount} />
            <SeverityChip severity="warning" count={result.warningCount} />
            <SeverityChip severity="pass" count={result.passCount} />
          </div>
        </div>
        <p className="mt-2 text-2xs text-muted">
          {result.passed
            ? '没有必须改的问题，可以直接交。'
            : `还有 ${result.errorCount} 处必须改，改完就能交。`}
        </p>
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
          onChange={setFilter}
          options={[
            { value: 'all', label: '全部', count: result.diagnostics.length },
            { value: 'error', label: '必须改', count: result.errorCount },
            { value: 'warning', label: '建议改', count: result.warningCount },
            { value: 'pass', label: '已通过', count: result.passCount },
          ]}
        />
      </div>

      <ul className="thin-scroll flex-1 divide-y divide-line overflow-y-auto">
        {visible.length === 0 && (
          <li className="px-4 py-8 text-center text-sm text-muted">这一类下面没有问题</li>
        )}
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
                  className={`flex w-full items-center gap-2 px-4 py-2.5 text-left transition-colors duration-150 hover:bg-canvas ${
                    active ? 'bg-canvas' : ''
                  }`}
                >
                  <SeverityChip severity="pass" />
                  <span className="truncate text-xs font-medium text-ink">{human.headline}</span>
                  <span className="ml-auto shrink-0 text-2xs text-muted">{human.location}</span>
                </button>
              </li>
            );
          }

          const isError = diagnostic.severity === 'error';
          const expanded = openTech.includes(diagnostic.id);

          return (
            <li key={`${diagnostic.id}-${diagnostic.originalValue}`}>
              <div
                className={`w-full border-l-2 px-4 py-3 transition-colors duration-150 ${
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
                  className="w-full text-left"
                >
                  <div className="flex items-start gap-2">
                    <span
                      className={`tabular mt-0.5 inline-flex h-5 min-w-[20px] shrink-0 items-center justify-center rounded-full px-1 font-mono text-2xs font-medium text-white ${
                        isError ? 'bg-error' : 'bg-warning'
                      }`}
                    >
                      {number}
                    </span>
                    <span className="min-w-0">
                      <span className="block text-sm font-semibold text-ink">{human.headline}</span>
                      <span className="mt-1 inline-flex items-center gap-1 rounded-full bg-canvas px-2 py-0.5 text-2xs font-medium text-ink">
                        <MapPin className="h-3 w-3 text-accent" strokeWidth={1.75} aria-hidden />
                        {human.location}
                      </span>
                    </span>
                  </div>

                  <p className="mt-2 text-xs leading-relaxed text-muted">{human.explanation}</p>

                  <p className="mt-2 flex items-start gap-1.5 rounded-xl bg-canvas px-2.5 py-2 text-xs leading-relaxed text-ink">
                    <Wrench
                      className="mt-0.5 h-3.5 w-3.5 shrink-0 text-accent"
                      strokeWidth={1.75}
                      aria-hidden
                    />
                    <span>{human.howToFix}</span>
                  </p>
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
                  {diagnostic.autoFixable &&
                    diagnostic.fix?.type !== 'cellTextAt' &&
                    diagnostic.fix?.type !== 'docxOp' && (
                      <span className="inline-flex items-center gap-1 rounded-full border border-accent/30 bg-accent/[0.06] px-2 py-0.5 text-2xs font-medium text-accent">
                        <Wrench className="h-3 w-3" strokeWidth={1.75} aria-hidden />
                        点「一键修复」可自动改好
                      </span>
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
                  <dl className="mt-2 grid grid-cols-[64px_1fr] gap-x-2 gap-y-1 rounded-xl border border-line bg-canvas px-2.5 py-2 text-2xs">
                    <dt className="text-muted">错误码</dt>
                    <dd className="break-all font-mono text-ink">{diagnostic.code}</dd>
                    <dt className="text-muted">原始坐标</dt>
                    <dd className="break-all font-mono text-ink">
                      {diagnostic.coordinate || '（文件级）'}
                    </dd>
                    <dt className="text-muted">原文值</dt>
                    <dd className="break-all font-mono text-ink">
                      {diagnostic.originalValue ? `“${diagnostic.originalValue}”` : '（空）'}
                    </dd>
                    <dt className="text-muted">规范要求</dt>
                    <dd className="break-words text-ink">{diagnostic.expected}</dd>
                    <dt className="text-muted">引擎原文</dt>
                    <dd className="break-words text-muted">{diagnostic.message}</dd>
                  </dl>
                )}
              </div>
            </li>
          );
        })}
      </ul>
    </div>
  );
}
