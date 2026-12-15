import { useCallback, useEffect, useRef, useState } from 'react';
import { ChevronDown, FileUp, ImagePlus, ScanText, ShieldCheck, X } from 'lucide-react';
import {
  extractNoticeText,
  NO_VISION_KEY,
  recognizeNoticeScreenshot,
  type NoticeVisionConfig,
} from '../core/noticeImport';

const STORAGE_KEY = 'uniform.notice.vision';
const DEFAULT_CONFIG: NoticeVisionConfig = {
  baseUrl: 'https://api.openai.com/v1',
  model: 'gpt-4o-mini',
  apiKey: '',
};

function readConfig(): NoticeVisionConfig {
  try {
    const saved = JSON.parse(sessionStorage.getItem(STORAGE_KEY) ?? 'null');
    if (typeof saved?.baseUrl === 'string' && typeof saved.model === 'string' && typeof saved.apiKey === 'string') {
      return saved;
    }
  } catch { /* 会话存储不可用时仅保留在内存中。 */ }
  return DEFAULT_CONFIG;
}

function isScreenshot(file: File): boolean {
  return /^image\/(png|jpeg)$/i.test(file.type) || /\.(png|jpe?g)$/i.test(file.name);
}

function readScreenshot(file: File): Promise<string> {
  const type = file.type === 'image/png' || /\.png$/i.test(file.name) ? 'image/png' : 'image/jpeg';
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve(String(reader.result));
    reader.onerror = () => reject(new Error('截图读取失败，请重新选择 PNG 或 JPG 文件。'));
    reader.readAsDataURL(file.slice(0, file.size, type));
  });
}

type Feedback = { kind: 'local' | 'ocr' | 'sending' | 'success' | 'error'; text: string; progress?: number; total?: number };

export function NoticeImport({ onText, noticeText, mode, onModeChange }: {
  onText: (text: string) => void;
  noticeText: string;
  mode?: 'file' | 'ocr' | 'samples';
  onModeChange?: (mode: 'file' | 'ocr') => void;
}) {
  const fileInput = useRef<HTMLInputElement>(null);
  const imageInput = useRef<HTMLInputElement>(null);
  const active = useRef<AbortController | null>(null);
  const [dragging, setDragging] = useState(false);
  const [preview, setPreview] = useState<{ file: File; url: string } | null>(null);
  const [feedback, setFeedback] = useState<Feedback | null>(null);
  const [expanded, setExpanded] = useState(false);
  const [config, setConfig] = useState(readConfig);
  const [memoryOnly, setMemoryOnly] = useState(false);
  const recognizing = feedback?.kind === 'ocr';
  const sending = feedback?.kind === 'sending' || recognizing;
  const noKey = !config.apiKey.trim();

  function updateConfig(next: NoticeVisionConfig) {
    setConfig(next);
    if (preview) setFeedback(null);
    try {
      sessionStorage.setItem(STORAGE_KEY, JSON.stringify(next));
    } catch {
      setMemoryOnly(true);
    }
  }

  const clearPreview = useCallback(() => {
    active.current?.abort();
    active.current = null;
    setPreview(null);
    setExpanded(false);
    setFeedback(null);
  }, []);

  useEffect(() => () => {
    if (preview) URL.revokeObjectURL(preview.url);
  }, [preview]);

  // 输入框已被编辑或载入了另一份通知时，不能用迟到的识别结果覆盖原文。
  useEffect(() => {
    if (active.current) clearPreview();
  }, [noticeText, clearPreview]);

  const selectFile = useCallback(async (file?: File) => {
    if (!file) return;
    clearPreview();
    onModeChange?.(isScreenshot(file) ? 'ocr' : 'file');
    if (isScreenshot(file)) {
      setPreview({ file, url: URL.createObjectURL(file) });
      return;
    }
    const task = new AbortController();
    active.current = task;
    setFeedback({ kind: 'local', text: '正在本地读取…' });
    try {
      const result = await extractNoticeText(file);
      if (task.signal.aborted) return;
      onText(result);
      setFeedback({ kind: 'success', text: `已在本地导入 ${file.name}` });
    } catch (error) {
      if (!task.signal.aborted) setFeedback({ kind: 'error', text: (error as Error).message });
    } finally {
      if (active.current === task) active.current = null;
    }
  }, [clearPreview, onText, onModeChange]);

  useEffect(() => {
    function paste(event: ClipboardEvent) {
      const data = event.clipboardData;
      if (event.defaultPrevented || !data || data.types.includes('text/plain')) return;
      const image = Array.from(data.files).find(isScreenshot)
        ?? Array.from(data.items).find((item) => item.kind === 'file' && /^image\/(png|jpeg)$/.test(item.type))?.getAsFile();
      if (!image) return;
      event.preventDefault();
      void selectFile(image);
    }
    window.addEventListener('paste', paste);
    return () => window.removeEventListener('paste', paste);
  }, [selectFile]);

  useEffect(() => () => {
    active.current?.abort();
    active.current = null;
  }, []);

  async function recognizeLocally(source: File | 'demo') {
    if (active.current) return;
    if (source === 'demo') clearPreview();
    const task = new AbortController();
    active.current = task;
    setExpanded(false);
    const start = performance.now();
    setFeedback({ kind: 'ocr', text: '加载本地引擎…' });
    try {
      const { drawDemoScreenshot, recognizeLocalScreenshot } = await import('../lib/localOcr');
      const file = source === 'demo' ? await drawDemoScreenshot() : source;
      if (task.signal.aborted) return;
      if (source === 'demo') setPreview({ file, url: URL.createObjectURL(file) });
      const result = await recognizeLocalScreenshot(file, (stage, text, progress, total) => {
        if (stage !== 'done' && !task.signal.aborted) setFeedback({ kind: 'ocr', text, progress, total });
      }, task.signal);
      if (task.signal.aborted) return;
      const seconds = ((performance.now() - start) / 1000).toFixed(1);
      const lines = result.text.split('\n').length;
      onText(result.text);
      clearPreview();
      const extra = [result.dark && '已反色', result.tiles > 1 && `${result.tiles} 片已合并`, !result.persisted && '离线缓存未就绪'].filter(Boolean);
      setFeedback({ kind: 'success', text: [`本地 OCR 完成 · 识别 ${lines} 行 · 耗时 ${seconds}s · 零数据上传`, ...extra].join(' · ') });
    } catch (error) {
      if (task.signal.aborted) return;
      const text = error instanceof Error && /^(本地|无法处理|未识别)/.test(error.message)
        ? error.message : '本地 OCR 加载失败，请检查离线资源或联网重试。';
      setFeedback({ kind: 'error', text });
    } finally {
      if (active.current === task) active.current = null;
    }
  }

  async function recognizeWithVision() {
    if (!preview || active.current) return;
    if (noKey) {
      document.getElementById('notice-vision-apiKey')?.focus();
      return;
    }
    const task = new AbortController();
    active.current = task;
    const timeout = window.setTimeout(() => task.abort(), 45_000);
    setFeedback({ kind: 'sending', text: '正在识别公开截图…' });
    try {
      const image = await readScreenshot(preview.file);
      if (active.current !== task) return;
      const text = await recognizeNoticeScreenshot(image, config, task.signal);
      if (active.current !== task) return;
      onText(text);
      clearPreview();
      setFeedback({ kind: 'success', text: '截图文字已导入，请对照原文核对。' });
    } catch (error) {
      if (active.current === task) setFeedback({ kind: 'error', text: (error as Error).message });
    } finally {
      window.clearTimeout(timeout);
      if (active.current === task) active.current = null;
    }
  }

  return (
    <div
      data-testid="notice-import" hidden={mode === 'samples'}
      className="min-w-0 space-y-1.5 text-xs leading-relaxed text-muted"
      onDragOver={(event) => {
        if (!event.dataTransfer.types.includes('Files')) return;
        event.preventDefault();
        event.stopPropagation();
        setDragging(true);
      }}
      onDragLeave={(event) => {
        if (!event.currentTarget.contains(event.relatedTarget as Node | null)) setDragging(false);
      }}
      onDrop={(event) => {
        setDragging(false);
        if (!event.dataTransfer.files.length) return;
        event.preventDefault();
        event.stopPropagation();
        void selectFile(event.dataTransfer.files[0]);
      }}
    >
      <input
        ref={fileInput} id="notice-file" type="file" accept=".docx,.doc,.pdf,.txt" hidden aria-label="通知原件"
        onChange={(event) => { void selectFile(event.target.files?.[0]); event.target.value = ''; }}
      />
      <input
        ref={imageInput} id="notice-image" type="file" accept=".png,.jpg,.jpeg" hidden aria-label="通知截图"
        onChange={(event) => { void selectFile(event.target.files?.[0]); event.target.value = ''; }}
      />
      {mode !== 'ocr' && <button
        type="button" data-testid="notice-dropzone" onClick={() => fileInput.current?.click()}
        className={`flex w-full items-center gap-2.5 rounded-md border border-dashed px-3 py-2.5 text-left hover:border-accent ${
          dragging ? 'border-accent bg-accent/10' : 'border-muted/30 bg-canvas'
        }`}
      >
        <FileUp className="h-5 w-5 shrink-0 text-accent" strokeWidth={1.75} aria-hidden />
        <span className="min-w-0 flex-1">
          <span className="block font-semibold text-ink">{dragging ? '松开以导入' : '拖入通知原件'}</span>
          <span className="text-2xs">DOCX / PDF / TXT · 本地提取</span>
        </span>
        <span className="shrink-0 font-medium text-accent">选择文件</span>
      </button>}
      {mode !== 'file' && <div className="flex flex-wrap items-center gap-x-2 gap-y-2">
        <button type="button" onClick={() => imageInput.current?.click()} className="inline-flex items-center gap-1 py-1 font-medium text-accent hover:underline">
          <ImagePlus className="h-4 w-4" aria-hidden />选择截图
        </button>
        <span className="text-2xs">PNG / JPG · Ctrl+V 粘贴 · 支持长截图</span>
        <button type="button" disabled={sending || feedback?.kind === 'local'} onClick={() => void recognizeLocally('demo')}
          className="rounded-md border border-line px-2 py-1 font-medium text-accent hover:bg-canvas disabled:opacity-60">用内置脱敏截图试用离线 OCR</button>
      </div>}
      {mode !== 'file' && preview && (
        <div className="space-y-2 rounded-lg border border-line p-2.5" aria-busy={sending}>
          <div className="flex items-center gap-2">
            <img
              src={preview.url} alt="通知截图预览" className="h-12 w-12 shrink-0 rounded-sm bg-canvas object-contain"
              onError={() => {
                clearPreview();
                setFeedback({ kind: 'error', text: '无法预览截图，请重新选择 PNG 或 JPG 文件。' });
              }}
            />
            <div className="min-w-0 flex-1">
              <p className="truncate font-medium text-ink">{preview.file.name}</p>
              <p className="text-2xs">中文模型约 15 MB，缓存后可离线使用</p>
            </div>
            <button type="button" aria-label={sending ? '取消识别并移除截图' : '移除截图'} onClick={clearPreview} className="shrink-0 rounded-md p-2 hover:bg-canvas hover:text-ink">
              <X className="h-4 w-4" aria-hidden />
            </button>
          </div>
          <button type="button" id="notice-local-ocr" disabled={sending} onClick={() => void recognizeLocally(preview.file)}
            className="inline-flex w-full items-center justify-center gap-1 rounded-md bg-accent px-2 py-2.5 font-medium text-white hover:bg-accent-hover disabled:opacity-60">
            <ScanText className="h-4 w-4 shrink-0" aria-hidden />本地开源 OCR 识别（免 Key · 零上传）
          </button>
        </div>
      )}
      {feedback && !(mode === 'file' && preview) && (
        <div role={feedback.kind === 'error' ? 'alert' : 'status'} className={`tabular-nums break-words ${feedback.kind === 'error' ? 'text-error' : 'text-ink'}`}>
          {recognizing && <div className="task-progress mb-2 mt-4">
            <progress aria-label="本地 OCR 进度" value={feedback.progress} max={feedback.total} className="block h-full w-full accent-accent" />
          </div>}
          <span className={recognizing ? 'font-mono' : ''}>{feedback.text}</span>
          {feedback.kind === 'error' && preview && !expanded && (
            <p className="text-muted">
              <button type="button" className="font-medium text-accent hover:underline" onClick={() => fileInput.current?.click()}>改用原件导入</button>
              ，或用微信、系统提取文字后粘贴。
            </p>
          )}
        </div>
      )}
      {mode !== 'file' && <>
      <button
        type="button" aria-expanded={expanded} aria-controls="notice-vision-config" disabled={sending}
        className="inline-flex items-center gap-1 py-1 hover:text-accent"
        onClick={() => setExpanded(!expanded)}
      >
        拍照歪斜/手写体？切换自有视觉模型<ChevronDown className={`h-3.5 w-3.5 ${expanded ? 'rotate-180' : ''}`} aria-hidden />
      </button>
      <div id="notice-vision-config" hidden={!expanded} className="space-y-2 rounded-md border border-line bg-canvas p-2.5">
        {([['baseUrl', 'BaseURL'], ['model', 'Model'], ['apiKey', 'API Key']] as const).map(([field, label]) => (
          <label key={field} className="grid grid-cols-[54px_minmax(0,1fr)] items-center gap-2">
            {label}
            <input
              id={`notice-vision-${field}`} type={field === 'apiKey' ? 'password' : field === 'baseUrl' ? 'url' : 'text'}
              autoComplete="off" spellCheck={false} value={config[field]} disabled={sending}
              onChange={(event) => updateConfig({ ...config, [field]: event.target.value })}
              className="min-w-0 rounded-sm border border-muted/25 bg-surface px-2 py-1 text-ink focus:border-accent"
            />
          </label>
        ))}
        <p className="text-2xs">兼容 OpenAI Vision · {memoryOnly ? '会话存储不可用，仅在当前页面有效' : '配置仅保留在当前标签页会话中'}</p>
        {preview && (
          <>
            <p role="status" className="break-all text-warning">{noKey ? NO_VISION_KEY : `仅限公开通知。点击发送将把此图上传至 ${config.baseUrl}`}</p>
            <button type="button" id="notice-vision-send" disabled={sending} onClick={() => void recognizeWithVision()}
              className="rounded-md border border-line bg-surface px-2.5 py-1.5 font-medium text-ink hover:border-accent disabled:opacity-60">
              {noKey ? '填写 API Key' : '发送并识别截图'}
            </button>
          </>
        )}
      </div>
      <p className="flex items-start gap-1.5 text-2xs leading-relaxed">
        <ShieldCheck className="mt-0.5 h-3.5 w-3.5 shrink-0 text-signal-ink" aria-hidden />
        原件和本地 OCR 均在浏览器处理。只有手动发送到自有模型才会上传截图。
      </p>
      </>}
    </div>
  );
}
