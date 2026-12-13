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

type Feedback = { kind: 'local' | 'sending' | 'success' | 'error'; text: string };

export function NoticeImport({ onText }: { onText: (text: string) => void }) {
  const fileInput = useRef<HTMLInputElement>(null);
  const imageInput = useRef<HTMLInputElement>(null);
  const active = useRef<AbortController | null>(null);
  const [dragging, setDragging] = useState(false);
  const [preview, setPreview] = useState('');
  const [feedback, setFeedback] = useState<Feedback | null>(null);
  const [expanded, setExpanded] = useState(false);
  const [config, setConfig] = useState(readConfig);
  const [memoryOnly, setMemoryOnly] = useState(false);
  const sending = feedback?.kind === 'sending';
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
    setPreview('');
    setFeedback(null);
  }, []);

  const selectFile = useCallback(async (file?: File) => {
    if (!file) return;
    clearPreview();
    const task = new AbortController();
    active.current = task;
    setFeedback({ kind: 'local', text: '正在本地读取…' });
    try {
      const image = isScreenshot(file);
      const result = image ? await readScreenshot(file) : await extractNoticeText(file);
      if (task.signal.aborted) return;
      if (image) {
        setPreview(result);
        setFeedback(null);
      } else {
        onText(result);
        setFeedback({ kind: 'success', text: `已在本地导入 ${file.name}` });
      }
    } catch (error) {
      if (!task.signal.aborted) setFeedback({ kind: 'error', text: (error as Error).message });
    }
  }, [clearPreview, onText]);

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

  async function recognize() {
    if (!preview || sending) return;
    if (noKey) {
      setExpanded(true);
      return;
    }
    const task = new AbortController();
    active.current = task;
    const timeout = window.setTimeout(() => task.abort(), 45_000);
    setFeedback({ kind: 'sending', text: '正在识别公开截图…' });
    try {
      const text = await recognizeNoticeScreenshot(preview, config, task.signal);
      if (active.current !== task) return;
      onText(text);
      clearPreview();
      setFeedback({ kind: 'success', text: '截图文字已导入，请对照原文核对。' });
    } catch (error) {
      if (active.current === task) setFeedback({ kind: 'error', text: (error as Error).message });
    } finally {
      window.clearTimeout(timeout);
    }
  }

  return (
    <div
      data-testid="notice-import"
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
        ref={fileInput} id="notice-file" type="file" accept=".docx,.pdf,.txt" hidden aria-label="通知原件"
        onChange={(event) => { void selectFile(event.target.files?.[0]); event.target.value = ''; }}
      />
      <input
        ref={imageInput} id="notice-image" type="file" accept=".png,.jpg,.jpeg" hidden aria-label="通知截图"
        onChange={(event) => { void selectFile(event.target.files?.[0]); event.target.value = ''; }}
      />
      <button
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
      </button>
      <div className="flex flex-wrap items-center gap-x-2 gap-y-1">
        <button type="button" onClick={() => imageInput.current?.click()} className="inline-flex items-center gap-1 py-1 font-medium text-accent hover:underline">
          <ImagePlus className="h-4 w-4" aria-hidden />选择截图
        </button>
        <span className="text-2xs">PNG / JPG · Ctrl+V 粘贴</span>
        <button
          type="button" aria-expanded={expanded} aria-controls="notice-vision-config"
          className="ml-auto inline-flex items-center gap-1 py-1 hover:text-accent"
          onClick={() => setExpanded(!expanded)}
        >
          配置识图接口<ChevronDown className={`h-3.5 w-3.5 ${expanded ? 'rotate-180' : ''}`} aria-hidden />
        </button>
      </div>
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
      </div>
      {preview && (
        <div className="flex items-start gap-2 rounded-md border border-line p-2">
          <img
            src={preview} alt="通知截图预览" className="h-16 w-16 shrink-0 rounded-sm bg-canvas object-contain"
            onError={() => {
              clearPreview();
              setFeedback({ kind: 'error', text: '无法预览截图，请重新选择 PNG 或 JPG 文件。' });
            }}
          />
          <div className="min-w-0 flex-1 space-y-1.5">
            <p className="break-all text-2xs">{noKey ? '仅本地预览' : `仅发送此图至 ${config.baseUrl}`}</p>
            <button
              type="button" id="notice-vision-send" disabled={sending} onClick={() => void recognize()}
              className="inline-flex items-center gap-1 rounded-sm bg-accent px-2.5 py-1.5 font-medium text-white hover:bg-accent-hover disabled:opacity-60"
            >
              <ScanText className="h-4 w-4 shrink-0" aria-hidden />{noKey ? '配置后识别截图' : '发送并识别截图'}
            </button>
          </div>
          <button type="button" aria-label="移除截图" onClick={clearPreview} className="shrink-0 p-1 hover:bg-canvas hover:text-ink">
            <X className="h-4 w-4" aria-hidden />
          </button>
        </div>
      )}
      {preview && noKey && <p role="status" className="text-warning">{NO_VISION_KEY}</p>}
      {feedback && (
        <p role={feedback.kind === 'error' ? 'alert' : 'status'} className={`break-all ${feedback.kind === 'error' ? 'text-error' : 'text-muted'}`}>
          {feedback.text}
        </p>
      )}
      <p className="flex items-start gap-1.5 text-2xs leading-relaxed">
        <ShieldCheck className="mt-0.5 h-3.5 w-3.5 shrink-0 text-signal-ink" aria-hidden />
        仅公开通知截图可选调用识图；学生个人表格全程 100% 本地零上传
      </p>
    </div>
  );
}
