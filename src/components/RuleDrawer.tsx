import { useEffect, useMemo, useRef, useState } from 'react';
import { applyRuleChanges, compileNoticeLocally } from '../core/noticeCompiler';
import { CHECKLIST_GROUPS, type NoticeChecklist } from '../core/noticeChecklist';
import { NoticeImport } from './NoticeImport';
import {
  ArrowDown,
  ArrowUp,
  Download,
  FileCode2,
  Plus,
  RotateCcw,
  Upload,
  X,
} from 'lucide-react';
import { downloadBlob } from '../core/batch';
import {
  buildFileNameExample,
  FILE_NAME_SEPARATORS,
  FILE_NAME_TOKENS,
  resolveNaming,
  TOKEN_FIELD_KEY,
  TOKEN_LABEL,
  withNamingTemplate,
} from '../core/fileNaming';
import {
  DATE_TARGET_FORMATS,
  parseRulePack,
  validateRulePack,
  yearMonthExample,
} from '../core/ruleEngine';
import type {
  DateTargetFormat,
  FileNameSeparator,
  FileNameToken,
  RulePack,
} from '../types';
import { SCENARIO_PRESETS } from '../rules/presets';
import { SCENE_MODE_AUTO } from './TopBar';
import { Button, Segmented } from './ui';

interface RuleDrawerProps {
  open: boolean;
  onClose: () => void;
  pack: RulePack;
  onPackChange: (pack: RulePack) => void;
  onReset: () => void;
  onOpenCompiler: () => void;
  onApplyNotice?: (pack: RulePack, label: string, checklist?: NoticeChecklist) => void;
  /** 当前场景模式：'auto'（自动识别）或某个具体预设 ID。 */
  sceneMode: string;
  /** 自动识别命中的预设（低置信度时为 null）。 */
  detectedPresetId: string | null;
  onSceneModeChange: (mode: string) => void;
}

type View = 'simple' | 'json';

/** 换算成「手机设置页」式的小白开关：默认值 + 一句人话说明。 */
function Switch({
  checked,
  onChange,
  label,
  hint,
}: {
  checked: boolean;
  onChange: (next: boolean) => void;
  label: string;
  hint: string;
}) {
  return (
    <div className="flex items-start gap-3 rounded-lg border border-line bg-canvas px-3.5 py-3">
      <div className="min-w-0 flex-1">
        <p className="text-sm font-medium text-ink">{label}</p>
        <p className="mt-0.5 text-2xs leading-relaxed text-muted">{hint}</p>
      </div>
      <button
        type="button"
        role="switch"
        aria-checked={checked}
        aria-label={label}
        onClick={() => onChange(!checked)}
        className={`mt-0.5 inline-flex h-6 w-11 shrink-0 items-center rounded-full p-0.5 transition-colors duration-150 ${
          checked ? 'bg-accent' : 'bg-line'
        }`}
      >
        <span
          className={`h-5 w-5 rounded-full bg-surface shadow-panel transition-transform duration-150 ${
            checked ? 'translate-x-5' : 'translate-x-0'
          }`}
        />
      </button>
    </div>
  );
}

export function RuleDrawer({
  open,
  onClose,
  pack,
  onPackChange,
  onReset,
  onOpenCompiler,
  onApplyNotice,
  sceneMode,
  detectedPresetId,
  onSceneModeChange,
}: RuleDrawerProps) {
  const [view, setView] = useState<View>('simple');
  const [noticeOpen, setNoticeOpen] = useState(false);
  const [noticeText, setNoticeText] = useState('');
  const notice = useMemo(() => noticeText.trim() ? compileNoticeLocally(noticeText, pack) : null, [noticeText, pack]);
  const groups = CHECKLIST_GROUPS.filter(({ key }) => notice?.checklist[key].length);
  const [importError, setImportError] = useState<string | null>(null);
  const [editError, setEditError] = useState<string | null>(null);
  const fileRef = useRef<HTMLInputElement>(null);
  const closeRef = useRef<HTMLButtonElement>(null);

  useEffect(() => {
    if (!open) return;
    closeRef.current?.focus();
    const onKey = (event: KeyboardEvent): void => {
      if (event.key === 'Escape') onClose();
    };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, [open, onClose]);

  if (!open) return null;

  const json = JSON.stringify(pack, null, 2);
  const naming = resolveNaming(pack);
  const longTextFields = pack.fields.filter((field) => field.kind === 'longText');
  const remainingTokens = FILE_NAME_TOKENS.filter((token) => !naming.tokens.includes(token));

  /** 任何改动都先过一遍引擎的合法性校验，绝不把坏规则包放进工作台。 */
  const commit = (next: RulePack): void => {
    try {
      const safe = validateRulePack(JSON.parse(JSON.stringify(next)) as unknown);
      onPackChange(safe);
      setEditError(null);
    } catch (error) {
      setEditError(error instanceof Error ? error.message : '这组设置不合法，已保留原设置');
    }
  };

  const setTokens = (tokens: FileNameToken[], separator: FileNameSeparator): void => {
    commit(withNamingTemplate(pack, tokens, separator));
  };

  const handleExport = (): void => {
    downloadBlob(new Blob([json], { type: 'application/json' }), `${pack.id}.rulepack.json`);
  };

  const handleImport = async (file: File): Promise<void> => {
    try {
      const next = parseRulePack(await file.text());
      onPackChange(next);
      setImportError(null);
    } catch (error) {
      setImportError(error instanceof Error ? error.message : '规则包导入失败');
    }
  };

  return (
    <div className="fixed inset-0 z-50 flex justify-end">
      {/* 极轻遮罩渐隐过渡（200ms，只动 opacity） */}
      <div className="fixed inset-0 bg-ink/25 fade-in" onClick={onClose} aria-hidden />
      <div
        role="dialog"
        aria-modal="true"
        aria-label="本表检查标准"
        className="drawer-enter relative z-10 flex h-dvh w-full max-w-[560px] flex-col border-l border-line bg-surface shadow-drawer"
      >
        <header className="flex items-start gap-3 border-b border-line px-4 py-3 sm:px-6">
          <div className="min-w-0">
            <h2 className="text-sm font-semibold text-ink">本表检查标准</h2>
            <p className="mt-0.5 truncate text-xs text-muted">{pack.name}</p>
          </div>
          <button
            ref={closeRef}
            type="button"
            onClick={onClose}
            aria-label="关闭检查标准抽屉"
            className="ml-auto rounded-full border border-transparent p-1 text-muted transition-colors duration-150 hover:border-line hover:text-ink"
          >
            <X className="h-4 w-4" strokeWidth={1.75} aria-hidden />
          </button>
        </header>

        {/* 顶部 Tab：小白视图 / 高级 JSON 模式 */}
        <div className="flex flex-wrap items-center gap-2 border-b border-line px-4 py-2 sm:px-6">
          <div className="inline-flex rounded-full border border-line bg-canvas p-0.5">
            {(['simple', 'json'] as View[]).map((item) => (
              <button
                key={item}
                type="button"
                onClick={() => setView(item)}
                className={`rounded-full px-3 py-1 text-xs font-medium transition-colors duration-150 ${
                  view === item ? 'bg-surface text-ink shadow-panel ring-1 ring-line' : 'text-muted'
                }`}
              >
                {item === 'simple' ? '本表检查项' : '高级 JSON 模式'}
              </button>
            ))}
          </div>
          <Button
            size="sm"
            variant="primary"
            className="sm:ml-auto"
            onClick={onOpenCompiler}
            icon={<FileCode2 className="h-3.5 w-3.5" strokeWidth={1.75} aria-hidden />}
          >
            从群通知生成
          </Button>
        </div>

        {editError && (
          <p role="alert" className="border-b border-line bg-error/5 px-4 py-2 text-xs text-error sm:px-6">
            {editError}
          </p>
        )}

        <div className="thin-scroll min-h-0 flex-1 overflow-y-auto px-4 py-4 sm:px-6">
          {onApplyNotice && <details className="mb-6 rounded-lg border border-line bg-canvas px-3.5 py-3" onToggle={event => setNoticeOpen(event.currentTarget.open)}>
            <summary className="cursor-pointer text-sm font-medium text-ink">从学院通知文件或截图导入本院标准</summary>
            {noticeOpen && <div className="mt-3 space-y-3 text-xs text-muted">
              <NoticeImport noticeText={noticeText} onText={setNoticeText} />
              <label className="block">通知原文（可粘贴或校对）
                <textarea value={noticeText} rows={4} onChange={event => setNoticeText(event.target.value)}
                  className="mt-1 w-full rounded-md border border-line bg-surface p-2 leading-5 text-ink" />
              </label>
              {notice && <>
                <ul className="space-y-1 break-words leading-5 text-ink">
                  {notice.changes.map(change => <li key={change.id}>{change.label} · {change.afterValue}</li>)}
                  {groups.map(({ key, label }) => <li key={key}>{label} · {notice.checklist[key].length} 项</li>)}
                </ul>
                {!notice.changes.length && !groups.length ? <p role="status">未识别到明确要求，请核对通知原文。</p> :
                  <Button size="sm" variant="primary" onClick={() => {
                    try {
                      onApplyNotice(applyRuleChanges(pack, notice.changes), notice.publisher || '本院', groups.length ? notice.checklist : undefined);
                    } catch (error) {
                      setEditError(error instanceof Error ? error.message : '请核对通知中的格式要求');
                    }
                  }}>应用本院标准与清单</Button>}
              </>}
            </div>}
          </details>}
          {/* ---------------- 场景选择：自动识别（推荐）+ 手动锁定 ---------------- */}
          <section className="mb-6">
            <h3 className="text-sm font-semibold text-ink">场景</h3>
            <p className="mt-1 text-2xs leading-relaxed text-muted">
              默认自动识别表格类型并套用对应规范；冷门 / 非标表会回退到「通用公文基础校验」防误报。
            </p>
            <ul className="mt-2 divide-y divide-line rounded border border-line">
              <li>
                <button
                  type="button"
                  role="menuitemradio"
                  aria-checked={sceneMode === SCENE_MODE_AUTO}
                  onClick={() => onSceneModeChange(SCENE_MODE_AUTO)}
                  className={`flex w-full items-start gap-2 px-3 py-2.5 text-left transition-colors duration-150 ${
                    sceneMode === SCENE_MODE_AUTO ? 'bg-accent/[0.06]' : 'hover:bg-canvas'
                  }`}
                >
                  <span
                    className={`mt-1 h-1.5 w-1.5 shrink-0 rounded-full ${
                      sceneMode === SCENE_MODE_AUTO ? 'bg-accent' : 'bg-line'
                    }`}
                    aria-hidden
                  />
                  <span className="min-w-0">
                    <span className="block text-xs font-medium text-ink">自动识别（推荐）</span>
                    <span className="mt-0.5 block text-2xs leading-relaxed text-muted">
                      {sceneMode === SCENE_MODE_AUTO && detectedPresetId
                        ? `当前已识别为「${
                            SCENARIO_PRESETS.find((preset) => preset.id === detectedPresetId)
                              ?.scenario ?? detectedPresetId
                          }」`
                        : '拖入表格后按标题与表头特征自动判定'}
                    </span>
                  </span>
                </button>
              </li>
              {SCENARIO_PRESETS.map((preset) => {
                const active = sceneMode === preset.id;
                return (
                  <li key={preset.id}>
                    <button
                      type="button"
                      role="menuitemradio"
                      aria-checked={active}
                      onClick={() => onSceneModeChange(preset.id)}
                      className={`flex w-full items-start gap-2 px-3 py-2.5 text-left transition-colors duration-150 ${
                        active ? 'bg-accent/[0.06]' : 'hover:bg-canvas'
                      }`}
                    >
                      <span
                        className={`mt-1 h-1.5 w-1.5 shrink-0 rounded-full ${
                          active ? 'bg-accent' : 'bg-line'
                        }`}
                        aria-hidden
                      />
                      <span className="min-w-0">
                        <span className="block text-xs font-medium text-ink">
                          {preset.shortLabel}
                        </span>
                        <span className="mt-0.5 block truncate text-2xs text-muted">
                          {preset.scenario}
                        </span>
                      </span>
                    </button>
                  </li>
                );
              })}
            </ul>
          </section>

          {view === 'json' ? (
            <div className="space-y-3">
              <p className="text-2xs leading-relaxed text-muted">
                原始 RulePack JSON：技术评委可在此验货，也支持导出成文件交给其他系统。
              </p>
              <div className="flex flex-wrap items-center gap-2">
                <Button
                  size="sm"
                  onClick={handleExport}
                  icon={<Download className="h-3.5 w-3.5" strokeWidth={1.75} aria-hidden />}
                >
                  导出 .json
                </Button>
                <Button
                  size="sm"
                  onClick={() => fileRef.current?.click()}
                  icon={<Upload className="h-3.5 w-3.5" strokeWidth={1.75} aria-hidden />}
                >
                  导入 .json
                </Button>
                <Button
                  size="sm"
                  variant="ghost"
                  onClick={() => {
                    onReset();
                    setImportError(null);
                  }}
                  icon={<RotateCcw className="h-3.5 w-3.5" strokeWidth={1.75} aria-hidden />}
                >
                  恢复默认
                </Button>
              </div>
              <input
                ref={fileRef}
                type="file"
                accept=".json,application/json"
                className="hidden"
                onChange={(event) => {
                  const file = event.target.files?.[0];
                  if (file) void handleImport(file);
                  event.target.value = '';
                }}
              />
              {importError && (
                <p role="alert" className="rounded-lg border border-error/30 bg-error/5 px-3 py-2 text-xs text-error">
                  {importError}
                </p>
              )}
              <pre className="overflow-x-auto rounded-lg border border-line bg-canvas p-3 font-mono text-2xs leading-relaxed text-ink">
                {json}
              </pre>
            </div>
          ) : (
            <div className="space-y-6">
              {/* 日期写法 */}
              <section>
                <h3 className="text-sm font-semibold text-ink">日期写法</h3>
                <p className="mt-1 text-2xs leading-relaxed text-muted">
                  表里所有「年月」都按这个写法统一；切换后立刻对已载入的文档重新检查。
                </p>
                <div className="mt-2 [&>div]:max-w-full [&>div]:flex-wrap max-sm:[&>div]:flex-col max-sm:[&_button]:min-h-[42px]">
                  <Segmented<DateTargetFormat>
                    size="sm"
                    ariaLabel="日期写法"
                    value={pack.dates.targetFormat}
                    onChange={(targetFormat) =>
                      commit({ ...pack, dates: { targetFormat, ...(targetFormat === 'YYYY.MM' && { locked: true }) } })
                    }
                    options={DATE_TARGET_FORMATS.map((format) => ({
                      value: format,
                      label: `${format}（${yearMonthExample(format)}）`,
                    }))}
                  />
                </div>
              </section>

              {/* 命名顺序 */}
              <section>
                <h3 className="text-sm font-semibold text-ink">文件命名顺序</h3>
                <p className="mt-1 text-2xs leading-relaxed text-muted">
                  决定文件名由哪几段、按什么顺序拼起来。
                </p>
                <ul className="mt-2 space-y-1.5">
                  {naming.tokens.map((token, index) => (
                    <li
                      key={token}
                      className="flex items-center gap-2 rounded-lg border border-line bg-canvas px-3 py-2"
                    >
                      <span className="tabular inline-flex h-5 w-5 items-center justify-center rounded-full bg-accent/10 font-mono text-2xs font-semibold text-accent">
                        {index + 1}
                      </span>
                      <span className="text-sm text-ink">{TOKEN_LABEL[token]}</span>
                      <span className="ml-auto flex items-center gap-1">
                        <button
                          type="button"
                          aria-label={`把「${TOKEN_LABEL[token]}」往前移`}
                          disabled={index === 0}
                          onClick={() => {
                            const tokens = [...naming.tokens];
                            [tokens[index - 1], tokens[index]] = [tokens[index], tokens[index - 1]];
                            setTokens(tokens, naming.separator);
                          }}
                          className="rounded-full p-1 text-muted transition-colors duration-150 hover:bg-surface hover:text-ink disabled:opacity-40"
                        >
                          <ArrowUp className="h-3.5 w-3.5" strokeWidth={1.75} aria-hidden />
                        </button>
                        <button
                          type="button"
                          aria-label={`把「${TOKEN_LABEL[token]}」往后移`}
                          disabled={index === naming.tokens.length - 1}
                          onClick={() => {
                            const tokens = [...naming.tokens];
                            [tokens[index + 1], tokens[index]] = [tokens[index], tokens[index + 1]];
                            setTokens(tokens, naming.separator);
                          }}
                          className="rounded-full p-1 text-muted transition-colors duration-150 hover:bg-surface hover:text-ink disabled:opacity-40"
                        >
                          <ArrowDown className="h-3.5 w-3.5" strokeWidth={1.75} aria-hidden />
                        </button>
                        <button
                          type="button"
                          aria-label={`从文件名里去掉「${TOKEN_LABEL[token]}」`}
                          disabled={naming.tokens.length <= 1}
                          onClick={() =>
                            setTokens(
                              naming.tokens.filter((item) => item !== token),
                              naming.separator,
                            )
                          }
                          className="rounded-full p-1 text-muted transition-colors duration-150 hover:bg-surface hover:text-ink disabled:opacity-40"
                        >
                          <X className="h-3.5 w-3.5" strokeWidth={1.75} aria-hidden />
                        </button>
                      </span>
                    </li>
                  ))}
                </ul>

                {remainingTokens.length > 0 && (
                  <div className="mt-2 flex flex-wrap items-center gap-1.5">
                    {remainingTokens.map((token) => (
                      <button
                        key={token}
                        type="button"
                        onClick={() => setTokens([...naming.tokens, token], naming.separator)}
                        className="inline-flex items-center gap-1 rounded-full border border-dashed border-line px-2.5 py-1 text-2xs text-muted transition-colors duration-150 hover:border-accent/50 hover:text-ink"
                      >
                        <Plus className="h-3 w-3" strokeWidth={1.75} aria-hidden />
                        加「{TOKEN_LABEL[token]}」
                      </button>
                    ))}
                  </div>
                )}

                <div className="mt-3 flex flex-wrap items-center gap-2">
                  <span className="text-2xs text-muted">连接符</span>
                  <Segmented<FileNameSeparator>
                    size="sm"
                    ariaLabel="命名连接符"
                    value={naming.separator}
                    onChange={(separator) => setTokens(naming.tokens, separator)}
                    options={FILE_NAME_SEPARATORS.map((separator) => ({
                      value: separator,
                      label: separator === '-' ? '短横线 -' : '下划线 _',
                    }))}
                  />
                </div>

                <p className="mt-2 rounded-lg border border-line bg-canvas px-3 py-2 font-mono text-2xs break-all text-ink">
                  示例：{buildFileNameExample(naming.tokens, naming.separator, pack.fileName.defaultFormName)}
                </p>
              </section>

              {/* 字数要求 */}
              <section>
                <h3 className="text-sm font-semibold text-ink">字数要求</h3>
                <p className="mt-1 text-2xs leading-relaxed text-muted">
                  大段文字（申请理由、个人自传、实习总结等）写不够字数会提醒。
                </p>
                {longTextFields.length === 0 ? (
                  <p className="mt-2 text-2xs text-muted">本表没有设字数要求的栏位。</p>
                ) : (
                  <ul className="mt-2 space-y-1.5">
                    {longTextFields.map((field) => (
                      <li
                        key={field.key}
                        className="flex flex-wrap items-center gap-2 rounded-lg border border-line bg-canvas px-3 py-2"
                      >
                        <label htmlFor={`min-${field.key}`} className="text-sm text-ink">
                          {field.label}
                        </label>
                        <span className="text-2xs text-muted">不少于</span>
                        <input
                          id={`min-${field.key}`}
                          type="number"
                          min={0}
                          max={5000}
                          step={10}
                          value={field.minLength ?? 0}
                          onChange={(event) => {
                            const raw = Number.parseInt(event.target.value, 10);
                            const minLength = Number.isFinite(raw) ? Math.max(0, Math.min(5000, raw)) : 0;
                            commit({
                              ...pack,
                              fields: pack.fields.map((item) =>
                                item.key === field.key ? { ...item, minLength } : item,
                              ),
                            });
                          }}
                          className="tabular w-24 rounded-full border border-line bg-surface px-2.5 py-1 text-sm text-ink"
                        />
                        <span className="text-2xs text-muted">字</span>
                      </li>
                    ))}
                  </ul>
                )}
              </section>

              {/* 跨页拦截 */}
              <section>
                <h3 className="text-sm font-semibold text-ink">跨页拦截</h3>
                <div className="mt-2">
                  <Switch
                    checked={pack.layout.pageBreakSeverity === 'error'}
                    onChange={(checked) =>
                      commit({
                        ...pack,
                        layout: { ...pack.layout, pageBreakSeverity: checked ? 'error' : 'warning' },
                      })
                    }
                    label="表格一旦被拆到两页就判为不合规"
                    hint="档案装订、党团材料建议打开；普通申请表只提醒即可。"
                  />
                </div>
              </section>

              {/* 学号位数 */}
              <section>
                <h3 className="text-sm font-semibold text-ink">学号位数</h3>
                <p className="mt-1 text-2xs leading-relaxed text-muted">
                  当前要求：{pack.studentId.patternDescription}
                </p>
                <div className="mt-2 flex flex-wrap items-center gap-2">
                  <label htmlFor="sid-min" className="text-2xs text-muted">
                    最少
                  </label>
                  <input
                    id="sid-min"
                    type="number"
                    min={4}
                    max={20}
                    value={pack.studentId.minDigits}
                    onChange={(event) => {
                      const min = Number.parseInt(event.target.value, 10);
                      if (!Number.isFinite(min)) return;
                      commit({
                        ...pack,
                        studentId: {
                          minDigits: min,
                          maxDigits: Math.max(min, pack.studentId.maxDigits),
                          patternDescription:
                            min === Math.max(min, pack.studentId.maxDigits)
                              ? `${min} 位纯数字`
                              : `${min}–${Math.max(min, pack.studentId.maxDigits)} 位纯数字`,
                        },
                      });
                    }}
                    className="tabular w-20 rounded-full border border-line bg-surface px-2.5 py-1 text-sm text-ink"
                  />
                  <label htmlFor="sid-max" className="text-2xs text-muted">
                    最多
                  </label>
                  <input
                    id="sid-max"
                    type="number"
                    min={4}
                    max={20}
                    value={pack.studentId.maxDigits}
                    onChange={(event) => {
                      const max = Number.parseInt(event.target.value, 10);
                      if (!Number.isFinite(max)) return;
                      const min = Math.min(pack.studentId.minDigits, max);
                      commit({
                        ...pack,
                        studentId: {
                          minDigits: min,
                          maxDigits: max,
                          patternDescription:
                            min === max ? `${min} 位纯数字` : `${min}–${max} 位纯数字`,
                        },
                      });
                    }}
                    className="tabular w-20 rounded-full border border-line bg-surface px-2.5 py-1 text-sm text-ink"
                  />
                  <span className="text-2xs text-muted">位数字</span>
                </div>
              </section>

              {/* 字体 */}
              <section>
                <h3 className="text-sm font-semibold text-ink">允许的字体</h3>
                <p className="mt-1 text-2xs leading-relaxed text-muted">
                  用了清单以外的字体，换电脑或打印时可能被悄悄替换。
                </p>
                <div className="mt-2 flex flex-wrap gap-1">
                  {pack.fonts.whitelist.map((font) => (
                    <span
                      key={font}
                      className="rounded-full border border-line bg-canvas px-2 py-0.5 text-2xs text-ink"
                    >
                      {font}
                    </span>
                  ))}
                </div>
              </section>

              {/* 检查项一览 */}
              <section>
                <h3 className="text-sm font-semibold text-ink">
                  本表会检查的栏位 · {pack.fields.length} 项
                </h3>
                <ul className="mt-2 divide-y divide-line rounded-lg border border-line">
                  {pack.fields.map((field) => (
                    <li key={field.key} className="flex items-center gap-2 px-3 py-2">
                      <span className="text-sm text-ink">{field.label}</span>
                      {field.required && (
                        <span className="rounded-full border border-line bg-canvas px-2 py-0.5 text-2xs text-muted">
                          必填
                        </span>
                      )}
                      <span className="ml-auto truncate text-2xs text-muted">
                        {naming.tokens.some((token) => TOKEN_FIELD_KEY[token] === field.key)
                          ? '参与文件命名'
                          : field.kind === 'longText'
                            ? `不少于 ${field.minLength ?? 0} 字`
                            : '格式校验'}
                      </span>
                    </li>
                  ))}
                </ul>
              </section>
            </div>
          )}
        </div>

        <footer className="flex flex-wrap items-center gap-2 border-t border-line px-4 py-3 sm:px-6">
          <Button
            size="sm"
            onClick={() => {
              onReset();
              setEditError(null);
              setImportError(null);
            }}
            icon={<RotateCcw className="h-3.5 w-3.5" strokeWidth={1.75} aria-hidden />}
          >
            恢复默认
          </Button>
          <span className="text-2xs text-muted">
            改完立刻对已载入的文档生效，不用重新上传。
          </span>
        </footer>
      </div>
    </div>
  );
}
