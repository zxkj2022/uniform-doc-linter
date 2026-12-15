import { useEffect, useMemo, useRef, useState } from 'react';
import {
  CheckCircle2,
  ChevronDown,
  FileCode2,
  Loader2,
  RotateCcw,
  ShieldCheck,
  SlidersHorizontal,
  X,
} from 'lucide-react';
import {
  applyRuleChanges,
  compileNoticeLocally,
  type NoticeCompileResult,
} from '../core/noticeCompiler';
import {
  compileNoticeWithLlm,
  DEFAULT_LLM_BASE_URL,
  DEFAULT_LLM_MODEL,
  type LlmConfig,
} from '../core/llmNoticeCompiler';
import { DEMO_NOTICES } from '../rules/demoNotices';
import { getPresetById } from '../rules/presets';
import type { RuleChangeItem, RulePack } from '../types';
import { Button } from './ui';
import { CHECKLIST_GROUPS, type NoticeChecklist } from '../core/noticeChecklist';
import { NoticeImport } from './NoticeImport';

interface NoticeCompilerModalProps {
  open: boolean;
  onClose: () => void;
  /** The pack the compiled rules will be layered on top of. */
  basePack: RulePack;
  /** Id of the preset currently in effect, used by the scenario hint. */
  activePresetId: string | null;
  onApply: (pack: RulePack, label: string, checklist?: NoticeChecklist) => void;
  includeChecklist: boolean;
  onResetToPreset: () => void;
  onSwitchPreset: (presetId: string) => void;
}

type View = 'diff' | 'json';

export function NoticeCompilerModal({
  open,
  onClose,
  basePack,
  activePresetId,
  onApply,
  includeChecklist,
  onResetToPreset,
  onSwitchPreset,
}: NoticeCompilerModalProps) {
  const [noticeText, setNoticeText] = useState('');
  const [changes, setChanges] = useState<RuleChangeItem[]>([]);
  const [source, setSource] = useState<'local' | 'llm'>('local');
  const [view, setView] = useState<View>('diff');
  const [advancedOpen, setAdvancedOpen] = useState(false);
  const [llmBusy, setLlmBusy] = useState(false);
  const [llmMessage, setLlmMessage] = useState<string | null>(null);
  // Privacy red line: the key lives in React memory only, never persisted.
  const [llmConfig, setLlmConfig] = useState<LlmConfig>({
    baseUrl: DEFAULT_LLM_BASE_URL,
    apiKey: '',
    model: DEFAULT_LLM_MODEL,
  });

  const dialogRef = useRef<HTMLDialogElement>(null);

  const localResult: NoticeCompileResult = useMemo(
    () => compileNoticeLocally(noticeText, basePack),
    [noticeText, basePack],
  );

  useEffect(() => {
    if (source === 'local') setChanges(localResult.changes);
  }, [localResult, source]);

  useEffect(() => {
    if (!open) return;
    const dialog = dialogRef.current!;
    dialog.showModal();
    return () => dialog.close();
  }, [open]);

  if (!open) return null;

  const enabledCount = changes.filter((change) => change.enabled).length;
  const groups = includeChecklist ? CHECKLIST_GROUPS.filter(({ key }) => localResult.checklist[key].length) : [];

  const compiledPack = ((): { pack: RulePack | null; error: string | null } => {
    if (changes.length === 0) return { pack: basePack, error: null };
    try {
      return { pack: applyRuleChanges(basePack, changes), error: null };
    } catch (error) {
      return {
        pack: null,
        error: error instanceof Error ? error.message : '编译结果不是合法规则包',
      };
    }
  })();

  const suggestedPreset =
    localResult.suggestedPresetId && localResult.suggestedPresetId !== activePresetId
      ? getPresetById(localResult.suggestedPresetId)
      : undefined;

  const handleText = (value: string): void => {
    setNoticeText(value);
    setSource('local');
    setLlmMessage(null);
  };

  const handleToggle = (id: string): void => {
    setChanges((prev) =>
      prev.map((change) => (change.id === id ? { ...change, enabled: !change.enabled } : change)),
    );
  };

  const handleRunLlm = async (): Promise<void> => {
    setLlmBusy(true);
    setLlmMessage(null);
    const outcome = await compileNoticeWithLlm(noticeText, basePack, llmConfig);
    setLlmBusy(false);
    if (outcome.fallback) {
      setSource('local');
      setLlmMessage(outcome.error);
      return;
    }
    setSource('llm');
    setChanges(outcome.changes);
    setLlmMessage(
      outcome.rejected > 0
        ? `接口解析完成，已丢弃 ${outcome.rejected} 条未通过严格校验的规则`
        : '接口解析完成，请逐条审核后应用',
    );
  };

  const handleApply = (): void => {
    if (!compiledPack.pack || (!enabledCount && !groups.length)) return;
    onApply(compiledPack.pack, localResult.publisher || '本院', groups.length ? localResult.checklist : undefined);
    onClose();
  };

  return (
    <dialog ref={dialogRef} aria-label="导入通知生成标准" onCancel={onClose}
      onClick={event => { if (event.target === event.currentTarget) onClose(); }}
      className="m-auto max-h-none w-full max-w-[1120px] bg-transparent p-0 shadow-drawer backdrop:bg-scrim/25">
      <div className="flex h-dvh flex-col bg-canvas sm:h-[min(90dvh,840px)] sm:rounded-xl sm:border sm:border-line">
        <header className="flex items-start gap-3 border-b border-line px-4 py-3 sm:px-6">
          <FileCode2 className="mt-0.5 h-5 w-5 shrink-0 text-ink" strokeWidth={1.5} aria-hidden />
          <div className="min-w-0">
            <h2 className="text-sm font-semibold text-ink">导入通知生成标准</h2>
            <p className="mt-0.5 text-2xs leading-relaxed text-muted">
              粘贴群通知、上传文件或导入截图。在本地解析后，逐条确认检查要求。
            </p>
          </div>
          <button
            type="button"
            onClick={onClose}
            aria-label="关闭群通知规则编译器"
            className="ml-auto rounded border border-transparent p-1 text-muted transition-colors duration-150 hover:border-line hover:text-ink"
          >
            <X className="h-4 w-4" strokeWidth={1.5} aria-hidden />
          </button>
        </header>

        <div className="thin-scroll min-h-0 flex-1 overflow-y-auto lg:overflow-hidden">
          <div className="grid h-full lg:grid-cols-[minmax(0,1fr)_minmax(0,1.15fr)]">
            {/* 左侧：通知输入 */}
            <section
              aria-label="群通知原文"
              className="thin-scroll flex min-w-0 flex-col border-b border-line lg:min-h-0 lg:overflow-y-auto lg:border-b-0 lg:border-r"
            >
              <div className="flex flex-wrap items-center gap-2 border-b border-line px-4 py-2 sm:px-6">
                <span className="text-xs font-semibold uppercase tracking-wide text-muted">
                  群通知原文
                </span>
                <div className="flex flex-wrap gap-1.5 sm:ml-auto">
                  {DEMO_NOTICES.map((notice) => (
                    <Button
                      key={notice.id}
                      size="sm"
                      onClick={() => handleText(notice.text)}
                      title={notice.title}
                    >
                      {notice.buttonLabel}
                    </Button>
                  ))}
                </div>
              </div>

              <div className="px-4 pt-3 sm:px-6"><NoticeImport noticeText={noticeText} onText={handleText} /></div>
              <div className="flex min-h-[216px] flex-1 flex-col px-4 py-3 sm:px-6">
                <label htmlFor="notice-textarea" className="text-2xs text-muted">
                  支持「命名为 班级-学号-姓名」「出生年月统一用 2005年04月」「申请理由不少于 200 字」「严禁跨页」「12 位学号」「正文用仿宋_GB2312」等口语表述
                </label>
                <textarea
                  id="notice-textarea"
                  value={noticeText}
                  onChange={(event) => handleText(event.target.value)}
                  placeholder="在此粘贴群通知全文，或点击上方按钮填入演示通知…"
                  spellCheck={false}
                  className="thin-scroll mt-2 min-h-[200px] w-full flex-1 resize-y rounded border border-line bg-surface p-3 font-sans text-xs leading-relaxed text-ink placeholder:text-muted focus:border-accent focus:bg-canvas lg:min-h-0"
                />
              </div>

              {/* 高级：可选的 API 深度解析 */}
              <div className="border-t border-line">
                <button
                  type="button"
                  onClick={() => setAdvancedOpen((value) => !value)}
                  aria-expanded={advancedOpen}
                  aria-controls="notice-advanced-panel"
                  className="flex w-full items-center gap-2 px-4 py-2.5 text-left transition-colors duration-150 hover:bg-surface sm:px-6"
                >
                  <SlidersHorizontal className="h-4 w-4 shrink-0 text-muted" strokeWidth={1.5} aria-hidden />
                  <span className="text-xs font-medium text-ink">
                    高级：自定义 OpenAI 兼容 API 深度解析（可选）
                  </span>
                  <ChevronDown
                    className={`ml-auto h-4 w-4 shrink-0 text-muted transition-transform duration-150 ${
                      advancedOpen ? '' : '-rotate-90'
                    }`}
                    strokeWidth={1.5}
                    aria-hidden
                  />
                </button>

                {advancedOpen && (
                  <div id="notice-advanced-panel" className="border-t border-line bg-surface/60 px-4 py-3 sm:px-6">
                    <p className="flex items-start gap-1.5 text-2xs leading-relaxed text-muted">
                      <ShieldCheck className="mt-0.5 h-3.5 w-3.5 shrink-0 text-pass" strokeWidth={1.5} aria-hidden />
                      <span>
                        隐私边界：仅发送群通知文本与规则 Schema，绝不发送任何学生文档内容。API Key 仅保存在当前页面内存中，关闭页面即销毁，不写入 localStorage 或任何持久化存储。
                      </span>
                    </p>

                    <div className="mt-3 grid gap-2 sm:grid-cols-3">
                      <label className="block min-w-0">
                        <span className="block text-2xs text-muted">Base URL</span>
                        <input
                          type="url"
                          value={llmConfig.baseUrl}
                          onChange={(event) =>
                            setLlmConfig((prev) => ({ ...prev, baseUrl: event.target.value }))
                          }
                          className="mt-1 w-full rounded border border-line bg-canvas px-2 py-1 font-mono text-2xs text-ink"
                        />
                      </label>
                      <label className="block min-w-0">
                        <span className="block text-2xs text-muted">API Key</span>
                        <input
                          type="password"
                          autoComplete="off"
                          value={llmConfig.apiKey}
                          onChange={(event) =>
                            setLlmConfig((prev) => ({ ...prev, apiKey: event.target.value }))
                          }
                          placeholder="仅内存保存"
                          className="mt-1 w-full rounded border border-line bg-canvas px-2 py-1 font-mono text-2xs text-ink"
                        />
                      </label>
                      <label className="block min-w-0">
                        <span className="block text-2xs text-muted">Model</span>
                        <input
                          type="text"
                          value={llmConfig.model}
                          onChange={(event) =>
                            setLlmConfig((prev) => ({ ...prev, model: event.target.value }))
                          }
                          className="mt-1 w-full rounded border border-line bg-canvas px-2 py-1 font-mono text-2xs text-ink"
                        />
                      </label>
                    </div>

                    <div className="mt-3 flex flex-wrap items-center gap-2">
                      <Button
                        size="sm"
                        onClick={() => void handleRunLlm()}
                        disabled={llmBusy || noticeText.trim() === ''}
                        icon={
                          llmBusy ? (
                            <Loader2 className="h-3.5 w-3.5 animate-spin" strokeWidth={1.5} aria-hidden />
                          ) : undefined
                        }
                      >
                        调用接口深度解析
                      </Button>
                      <span className="text-2xs text-muted">
                        失败时自动回退本地解析结果
                      </span>
                    </div>

                    {llmMessage && (
                      <p className="mt-2 text-2xs leading-relaxed text-ink">{llmMessage}</p>
                    )}
                  </div>
                )}
              </div>
            </section>

            {/* 右侧：编译结果 */}
            <section aria-label="编译结果" className="flex min-w-0 flex-col lg:min-h-0">
              <div className="flex flex-wrap items-center gap-2 border-b border-line px-4 py-2 sm:px-6">
                <span className="text-xs font-semibold uppercase tracking-wide text-muted">
                  编译结果
                </span>
                <span className="tabular font-mono text-2xs text-muted">
                  {changes.length} 项 · 已勾选 {enabledCount} 项
                </span>
                <div className="ml-auto inline-flex rounded border border-line bg-surface p-0.5">
                  {(['diff', 'json'] as View[]).map((item) => (
                    <button
                      key={item}
                      type="button"
                      onClick={() => setView(item)}
                      className={`rounded-sm px-2 py-1 text-xs transition-colors duration-150 ${
                        view === item ? 'bg-canvas text-ink ring-1 ring-line' : 'text-muted'
                      }`}
                    >
                      {item === 'diff' ? '变更清单' : '编译后 RulePack JSON'}
                    </button>
                  ))}
                </div>
              </div>

              {suggestedPreset && (
                <div className="flex flex-wrap items-center gap-2 border-b border-line bg-surface/60 px-4 py-2 sm:px-6">
                  <span className="text-2xs leading-relaxed text-muted">
                    通知内容偏向「{suggestedPreset.scenario}」，可切换到该预设后再叠加编译。
                  </span>
                  <Button size="sm" onClick={() => onSwitchPreset(suggestedPreset.id)}>
                    切换到{suggestedPreset.shortLabel}预设
                  </Button>
                </div>
              )}

              <div className="thin-scroll min-h-0 flex-1 overflow-y-auto px-4 py-3 sm:px-6">
                {groups.length > 0 && <ul className="mb-3 flex flex-wrap gap-x-4 gap-y-1 text-xs text-muted">
                  {groups.map(({ key, label }) => <li key={key}>{label} · {localResult.checklist[key].length} 项</li>)}
                </ul>}
                {view === 'json' ? (
                  <pre className="overflow-x-auto rounded border border-line bg-surface p-3 font-mono text-2xs leading-relaxed text-ink">
                    {compiledPack.pack
                      ? JSON.stringify(compiledPack.pack, null, 2)
                      : compiledPack.error}
                  </pre>
                ) : changes.length === 0 ? (
                  <div className="flex h-full min-h-[160px] flex-col items-start justify-center gap-1">
                    <p className="text-sm text-ink">
                      {noticeText.trim() === ''
                        ? '粘贴群通知或点击上方演示按钮，编译结果将实时出现在这里'
                        : '未识别到可确定性映射的规则'}
                    </p>
                    <p className="text-2xs leading-relaxed text-muted">
                      支持命名模板、日期格式、字数下限、跨页严格度、学号位数与字体要求六类规则
                    </p>
                  </div>
                ) : (
                  <ul className="space-y-2">
                    {changes.map((change) => (
                      <li key={change.id} className="border border-line bg-canvas">
                        <label className="flex cursor-pointer items-start gap-2.5 px-3 py-2.5">
                          <input
                            type="checkbox"
                            checked={change.enabled}
                            onChange={() => handleToggle(change.id)}
                            className="mt-0.5 h-4 w-4 shrink-0 accent-accent"
                          />
                          <span className="min-w-0 flex-1">
                            <span className="flex flex-wrap items-center gap-2">
                              <span className="text-sm font-medium text-ink">{change.label}</span>
                              <span className="rounded-sm border border-line bg-surface px-1 py-0.5 font-mono text-2xs text-muted">
                                {change.dimension}
                              </span>
                            </span>

                            <span className="mt-1.5 flex flex-wrap items-center gap-1.5 font-mono text-2xs">
                              <span className="break-all text-muted">{change.beforeValue}</span>
                              <span className="text-muted" aria-hidden>
                                →
                              </span>
                              <span className="break-all font-medium text-pass">
                                {change.afterValue}
                              </span>
                            </span>

                            <span className="mt-1.5 block border-l-2 border-line pl-2 text-2xs leading-relaxed text-muted">
                              <span className="text-muted">命中原文：</span>
                              <span className="break-words">{change.matchedSnippet}</span>
                            </span>
                          </span>
                        </label>
                      </li>
                    ))}
                  </ul>
                )}

                {view === 'diff' && localResult.notes.length > 0 && (
                  <div className="mt-3 border-t border-line pt-2">
                    <p className="text-2xs font-semibold uppercase tracking-wide text-muted">
                      未映射的片段
                    </p>
                    <ul className="mt-1 space-y-1">
                      {localResult.notes.map((note) => (
                        <li key={note} className="break-words text-2xs leading-relaxed text-muted">
                          {note}
                        </li>
                      ))}
                    </ul>
                  </div>
                )}
              </div>
            </section>
          </div>
        </div>

        <footer className="flex flex-wrap items-center gap-2 border-t border-line px-4 py-3 sm:px-6">
          <Button
            variant="primary"
            onClick={handleApply}
            disabled={(!enabledCount && !groups.length) || !compiledPack.pack}
            icon={<CheckCircle2 className="h-4 w-4" strokeWidth={1.5} aria-hidden />}
          >
            {includeChecklist ? '应用本院标准与清单' : `应用已勾选规则（${enabledCount} 项）并立即重检`}
          </Button>
          <Button
            onClick={() => {
              onResetToPreset();
              setSource('local');
              setLlmMessage(null);
            }}
            icon={<RotateCcw className="h-4 w-4" strokeWidth={1.5} aria-hidden />}
          >
            重置为当前预设
          </Button>
          {compiledPack.error && (
            <span role="alert" className="text-2xs text-error">
              {compiledPack.error}
            </span>
          )}
          <span className="ml-auto hidden text-2xs text-muted sm:inline">
            应用后立即刷新当前工作区的校验结果与一键修复目标
          </span>
        </footer>
      </div>
    </dialog>
  );
}
