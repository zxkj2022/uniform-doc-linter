import { useEffect, useMemo, useRef, useState } from 'react';
import { TemplateLibrary } from './TemplateLibrary';
import type { TemplateBaseline } from '../types';
import {
  AlertTriangle,
  Check,
  Copy,
  Download,
  FileText,
  ListChecks,
  Loader2,
  PenLine,
  X,
} from 'lucide-react';
import { downloadBlob } from '../core/batch';
import {
  BLANK_TEMPLATES,
  SCENARIO_GROUPS,
  generateBlankTemplate,
  scenarioGroupOf,
  type ScenarioGroupId,
  type TemplateScenarioId,
} from '../core/templateGenerator';
import { getScenarioGuide, skeletonToText, type WritingSkeleton } from '../data/scenarioGuides';
import { toDocxBlob } from '../core/docxEngine';
import { Button } from './ui';

interface TemplateHubModalProps {
  open: boolean;
  initialLibrary: boolean;
  onCalibrate: (baseline: TemplateBaseline) => void;
  onLoad?: (fileName: string, bytes: Uint8Array) => void;
  onClose: () => void;
  /** 打开时默认选中的场景。 */
  initialScenario?: TemplateScenarioId;
  /** 切换到该场景的规则预设并直达学生自查。 */
  onStartWithScenario: (presetId: string) => void;
}

async function copyText(text: string): Promise<boolean> {
  try {
    await navigator.clipboard.writeText(text);
    return true;
  } catch {
    const area = document.createElement('textarea');
    area.value = text;
    area.setAttribute('readonly', 'true');
    area.style.position = 'fixed';
    area.style.opacity = '0';
    document.body.appendChild(area);
    area.select();
    const ok = document.execCommand('copy');
    area.remove();
    return ok;
  }
}

export function TemplateHubModal({
  open,
  onClose: finishClose,
  initialScenario,
  initialLibrary,
  onCalibrate,
  onLoad,
  onStartWithScenario,
}: TemplateHubModalProps) {
  const [scenarioId, setScenarioId] = useState<TemplateScenarioId>(
    initialScenario ?? BLANK_TEMPLATES[0].id,
  );
  const [group, setGroup] = useState<ScenarioGroupId | 'all'>('all');
  const [expanded, setExpanded] = useState(false);
  const picker = useRef<HTMLButtonElement>(null);
  const [library, setLibrary] = useState(initialLibrary);
  const dialog = useRef<HTMLDialogElement>(null);
  const onClose = () => {
    const node = dialog.current!;
    if (node.dataset.closing) return;
    node.dataset.closing = 'true';
    const exit = node.getAnimations().find(animation => animation instanceof CSSAnimation && animation.animationName === 'fade-out');
    if (exit) void exit.finished.then(finishClose, finishClose);
    else finishClose();
  };
  useEffect(() => {
    if (!open) return;
    const node = dialog.current!;
    const previous = document.body.style.overflow;
    document.body.style.overflow = 'hidden';
    delete node.dataset.closing;
    node.showModal();
    return () => {
      node.close();
      document.body.style.overflow = previous;
    };
  }, [open]);
  const [downloading, setDownloading] = useState(false);
  const [status, setStatus] = useState<string | null>(null);
  const [copiedId, setCopiedId] = useState<string | null>(null);

  const meta = useMemo(
    () => BLANK_TEMPLATES.find((item) => item.id === scenarioId) ?? BLANK_TEMPLATES[0],
    [scenarioId],
  );
  const guide = useMemo(() => getScenarioGuide(meta.id), [meta.id]);
  const visibleTemplates = useMemo(
    () =>
      group === 'all'
        ? BLANK_TEMPLATES
        : BLANK_TEMPLATES.filter((item) => scenarioGroupOf(item.id) === group),
    [group],
  );

  if (!open) return null;

  const handleDownload = async (): Promise<void> => {
    setDownloading(true);
    setStatus(null);
    try {
      const template = await generateBlankTemplate(meta.id);
      downloadBlob(toDocxBlob(template.bytes), template.fileName);
      setStatus(`已下载 ${template.fileName}，填完拖回本工具即可自动识别`);
    } catch (error) {
      setStatus(error instanceof Error ? error.message : '空表生成失败');
    } finally {
      setDownloading(false);
    }
  };

  const handleCopySkeleton = async (skeleton: WritingSkeleton): Promise<void> => {
    const ok = await copyText(skeletonToText(guide, skeleton));
    setCopiedId(ok ? skeleton.id : null);
    setStatus(ok ? `已复制「${skeleton.name}」写作骨架` : '复制失败，请手动选中复制');
  };

  return (
    <dialog
      ref={dialog}
      onCancel={event => { event.preventDefault(); onClose(); }}
      aria-modal="true"
      aria-label="标准空表与避坑指南"
      className="fixed inset-0 m-0 flex h-dvh max-h-none w-full max-w-none items-end justify-center bg-scrim/40 p-0 backdrop:bg-transparent sm:items-center sm:p-4"
    >
      <div className="dialog-panel card-surface flex max-h-[92dvh] w-full max-w-[1040px] flex-col overflow-hidden">
        <header className="flex items-center gap-2 border-b border-line px-4 py-3">
          <FileText className="h-4 w-4 shrink-0 text-accent" strokeWidth={1.75} aria-hidden />
          <h2 className="min-w-0 truncate text-sm font-semibold text-ink">
            标准空表与避坑指南
          </h2>
          <button
            type="button"
            onClick={onClose}
            aria-label="关闭标准空表与避坑指南"
            className="ml-auto rounded-full p-1 text-muted transition-colors duration-150 hover:text-ink"
          >
            <X className="h-4 w-4" strokeWidth={1.75} aria-hidden />
          </button>
        </header>

        <nav aria-label="空表类型" className="flex shrink-0 items-center gap-4 border-b border-line px-4">
          {['通用快捷空表', '高校 / 省级标准空表'].map((label, index) => (
            <button
              key={label}
              type="button"
              aria-pressed={library === (index === 1)}
              onClick={() => setLibrary(index === 1)}
              className="border-b-2 border-transparent py-2.5 text-xs font-medium text-muted hover:text-ink aria-pressed:border-accent aria-pressed:text-accent"
            >
              {label}
            </button>
          ))}
        </nav>

        {library ? <TemplateLibrary onLoad={onLoad} onCalibrate={(baseline) => { onCalibrate(baseline); onClose(); }} /> : <div className="flex min-h-0 flex-1 flex-col lg:flex-row">
        <button ref={picker} type="button" aria-expanded={expanded} aria-controls="template-scenes"
          onClick={() => setExpanded(!expanded)}
          className="flex shrink-0 items-center justify-between gap-2 border-b border-line px-4 py-3 text-xs text-ink lg:hidden">
          {meta.scenario}<span className="shrink-0 text-accent">{expanded ? '收起场景' : '切换场景'}</span>
        </button>
        <nav id="template-scenes" aria-label="9 大场景" className={`${expanded ? 'block' : 'hidden'} thin-scroll max-h-[34dvh] shrink-0 overflow-y-auto border-b border-line px-3 py-3 lg:block lg:max-h-none lg:w-[284px] lg:border-b-0 lg:border-r`}>
          <div className="flex flex-wrap items-center gap-1.5 lg:grid lg:grid-cols-2">
            <button
              type="button"
              aria-pressed={group === 'all'}
              onClick={() => setGroup('all')}
              className={`rounded-full border px-2.5 py-1 text-2xs font-medium transition-colors duration-150 ${
                group === 'all'
                  ? 'border-accent/50 bg-accent/[0.08] text-accent'
                  : 'border-line bg-surface text-muted hover:text-ink'
              }`}
            >
              全部 9 类
            </button>
            {SCENARIO_GROUPS.map((item) => (
              <button
                key={item.id}
                type="button"
                aria-pressed={group === item.id}
                onClick={() => setGroup(item.id)}
                className={`rounded-full border px-2.5 py-1 text-2xs font-medium transition-colors duration-150 ${
                  group === item.id
                    ? 'border-accent/50 bg-accent/[0.08] text-accent'
                    : 'border-line bg-surface text-muted hover:text-ink'
                }`}
              >
                {item.label}
              </button>
            ))}
          </div>

          <div className="mt-3 flex flex-wrap gap-1.5 lg:flex-col">
            {visibleTemplates.map((item) => {
              const active = item.id === meta.id;
              return (
                <button
                  key={item.id}
                  type="button"
                  aria-pressed={active}
                  onClick={() => {
                    setScenarioId(item.id);
                    setExpanded(false);
                    picker.current?.focus();
                    setStatus(null);
                    setCopiedId(null);
                  }}
                  className={`rounded-lg border px-3 py-2 text-left text-xs font-medium transition-colors duration-150 lg:text-sm ${
                    active
                      ? 'border-accent/40 bg-accent/10 text-accent'
                      : 'border-line text-muted hover:border-accent/40 hover:text-ink lg:border-transparent'
                  }`}
                >
                  {item.scenario}
                </button>
              );
            })}
          </div>
        </nav>

        <div key={meta.id} className="thin-scroll min-h-0 min-w-0 flex-1 overflow-y-auto p-4 lg:border-l-0 lg:p-5">
          {/* 场景头 + 下载 */}
          <section aria-label="标准空表" className="rounded-lg border border-line bg-canvas p-4">
            <p className="text-2xs uppercase tracking-wide text-muted">标准干净空表</p>
            <h3 className="mt-1 text-base font-semibold text-ink">{meta.scenario}</h3>
            <p className="mt-1.5 text-xs leading-relaxed text-muted">{guide.headline}</p>
            <ul className="mt-3 flex flex-wrap gap-1.5 text-2xs text-muted">
              <li className="rounded-full border border-line bg-surface px-2 py-0.5">
                公文字体：宋体 / 仿宋
              </li>
              <li className="rounded-full border border-line bg-surface px-2 py-0.5">
                自动行高，不裁切
              </li>
              <li className="rounded-full border border-line bg-surface px-2 py-0.5">
                填完拖回可 100% 识别
              </li>
            </ul>
            <div className="mt-3 flex flex-wrap items-center gap-2">
              <Button
                variant="primary"
                size="sm"
                onClick={() => void handleDownload()}
                disabled={downloading}
                icon={
                  downloading ? (
                    <Loader2 className="h-3.5 w-3.5 animate-spin" strokeWidth={1.75} aria-hidden />
                  ) : (
                    <Download className="h-3.5 w-3.5" strokeWidth={1.75} aria-hidden />
                  )
                }
              >
                一键下载标准 .docx 空表
              </Button>
              <Button
                size="sm"
                onClick={() => {
                  onStartWithScenario(meta.presetId);
                  onClose();
                }}
              >
                用此场景开始质检
              </Button>
            </div>
            {status && <p className="mt-2 font-mono text-2xs text-muted">{status}</p>}
          </section>

          {/* 最易被退回的 5 个坑 */}
          <section aria-label="最易被退回的 5 个坑" className="mt-4">
            <h3 className="flex items-center gap-1.5 text-xs font-semibold uppercase tracking-wide text-muted">
              <AlertTriangle className="h-3.5 w-3.5 text-warning" strokeWidth={1.75} aria-hidden />
              最易被退回的 5 个坑
            </h3>
            <ol className="mt-2 space-y-2">
              {guide.pitfalls.map((pitfall, index) => (
                <li
                  key={pitfall.title}
                  className="rounded-lg border border-line bg-surface px-3.5 py-3"
                >
                  <div className="flex items-start gap-2">
                    <span className="tabular mt-0.5 inline-flex h-5 min-w-[20px] shrink-0 items-center justify-center rounded-full bg-warning px-1 font-mono text-2xs font-medium text-ink dark:text-surface">
                      {index + 1}
                    </span>
                    <div className="min-w-0">
                      <p className="text-sm font-medium leading-snug text-ink">{pitfall.title}</p>
                      <p className="mt-1 text-xs leading-relaxed text-muted">{pitfall.detail}</p>
                      <p className="mt-1.5 text-2xs leading-relaxed text-warning">
                        常见退回意见：{pitfall.consequence}
                      </p>
                    </div>
                  </div>
                </li>
              ))}
            </ol>
          </section>

          {/* 非套话写作骨架 */}
          <section aria-label="非套话写作骨架" className="mt-5">
            <h3 className="flex items-center gap-1.5 text-xs font-semibold uppercase tracking-wide text-muted">
              <PenLine className="h-3.5 w-3.5 text-accent" strokeWidth={1.75} aria-hidden />
              非套话写作骨架（只给结构，不编经历）
            </h3>
            <div className="mt-2 grid gap-3 lg:grid-cols-2">
              {guide.skeletons.map((skeleton) => (
                <article
                  key={skeleton.id}
                  className="flex flex-col rounded-lg border border-line bg-surface p-3.5"
                >
                  <div className="flex flex-wrap items-center gap-2">
                    <h4 className="text-sm font-semibold text-ink">{skeleton.name}</h4>
                    <span className="tabular rounded-full border border-line bg-canvas px-2 py-0.5 font-mono text-2xs text-muted">
                      约 {skeleton.totalWords} 字
                    </span>
                  </div>
                  <p className="mt-1 text-2xs leading-relaxed text-muted">
                    适用：{skeleton.fitFor}
                  </p>

                  <ol className="mt-2.5 space-y-2">
                    {skeleton.paragraphs.map((paragraph, index) => (
                      <li
                        key={paragraph.heading}
                        className="rounded-md border border-line bg-canvas px-2.5 py-2"
                      >
                        <p className="flex flex-wrap items-center gap-1.5 text-xs font-medium text-ink">
                          <ListChecks
                            className="h-3.5 w-3.5 shrink-0 text-accent"
                            strokeWidth={1.75}
                            aria-hidden
                          />
                          第 {index + 1} 段 · {paragraph.heading}
                          <span className="tabular ml-auto font-mono text-2xs text-muted">
                            约 {paragraph.words} 字
                          </span>
                        </p>
                        <ul className="mt-1 space-y-0.5">
                          {paragraph.points.map((point) => (
                            <li key={point} className="text-2xs leading-relaxed text-muted">
                              · {point}
                            </li>
                          ))}
                        </ul>
                      </li>
                    ))}
                  </ol>

                  <Button
                    size="sm"
                    className="mt-3 self-start"
                    onClick={() => void handleCopySkeleton(skeleton)}
                    icon={
                      copiedId === skeleton.id ? (
                        <Check className="h-3.5 w-3.5 text-pass" strokeWidth={1.75} aria-hidden />
                      ) : (
                        <Copy className="h-3.5 w-3.5" strokeWidth={1.75} aria-hidden />
                      )
                    }
                  >
                    {copiedId === skeleton.id ? '已复制骨架' : '一键复制骨架'}
                  </Button>
                </article>
              ))}
            </div>
          </section>
        </div>

        </div>}
        <footer className="flex shrink-0 items-center gap-2 border-t border-line px-4 py-3">
          <span className="min-w-0 flex-1 text-2xs text-muted">
            {library
              ? '按需加载原表，结构预览仅供参考。提交前请核对学校最新通知。'
              : '空表由浏览器本地生成，不上传任何服务器；骨架只提供结构，请填入自己的真实经历。'}
          </span>
          <Button variant="ghost" size="sm" className="ml-auto" onClick={onClose}>
            关闭
          </Button>
        </footer>
      </div>
    </dialog>
  );
}
