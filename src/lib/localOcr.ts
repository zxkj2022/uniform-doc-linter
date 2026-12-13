export { reconstructLinesFromOcr } from './ocrLayout';

export type OcrStage = 'loading-engine' | 'loading-models' | 'recognizing' | 'done';
type Result = { text: string; persisted: boolean; tiles: number; dark: boolean };
export type OcrMessage =
  | { stage: 'loading-models' | 'error'; detail: string }
  | { stage: 'recognizing'; detail: string; current: number; total: number }
  | ({ stage: 'done' } & Result);

type Progress = (stage: OcrStage, detail: string, current?: number, total?: number) => void;
let worker: Worker | undefined;
let running = false;

// 只在主动识图时注册。浏览器禁用站点存储或安装缓慢时，不阻止本次识别。
async function enableOffline() {
  if (!import.meta.env.PROD || !('serviceWorker' in navigator)) return false;
  const url = new URL(`${import.meta.env.BASE_URL}ocr-offline.js`, location.href).href;
  const active = () => navigator.serviceWorker.controller?.scriptURL === url;
  if (active()) return true;
  const register = async () => {
    await navigator.serviceWorker.register(url);
    await navigator.serviceWorker.ready;
    if (!active()) {
      await new Promise<void>((resolve) => navigator.serviceWorker.addEventListener('controllerchange', () => resolve(), { once: true }));
    }
    return active();
  };
  return Promise.race([register().catch(() => false), new Promise<false>((resolve) => setTimeout(() => resolve(false), 6000))]);
}

export async function recognizeLocalScreenshot(image: Blob, onProgress: Progress, signal: AbortSignal, layout: 'notice' | 'roster' = 'notice'): Promise<Result> {
  if (running) throw new Error('请等待当前截图识别完成。');
  running = true;
  try {
    onProgress('loading-engine', '加载本地引擎');
    const offline = await enableOffline();
    signal.throwIfAborted();
    worker ??= new Worker(new URL('../workers/ocr.worker.ts', import.meta.url), { type: 'module', name: 'uniform-ocr' });
    const instance = worker;
    return await new Promise<Result>((resolve, reject) => {
      const abort = () => fail('识别已取消。');
      const timeout = () => fail('本地识别超时，请缩短截图后重试。');
      let timer = setTimeout(timeout, 90000);
      function cleanup() {
        clearTimeout(timer);
        signal.removeEventListener('abort', abort);
        instance.onmessage = instance.onerror = instance.onmessageerror = null;
      }
      function fail(message: string) {
        cleanup();
        instance.terminate();
        worker = undefined;
        reject(new Error(message));
      }
      signal.addEventListener('abort', abort, { once: true });
      instance.onerror = instance.onmessageerror = () => fail('本地 OCR 引擎不可用，请检查站点资源或更新浏览器后重试。');
      instance.onmessage = ({ data }: MessageEvent<OcrMessage>) => {
        clearTimeout(timer);
        if (data.stage === 'error') return fail(data.detail);
        if (data.stage === 'done') {
          cleanup();
          onProgress('done', '本地 OCR 完成');
          resolve({ ...data, persisted: offline && data.persisted });
          return;
        }
        timer = setTimeout(timeout, 90000);
        if (data.stage === 'recognizing') onProgress(data.stage, data.detail, data.current, data.total);
        else onProgress(data.stage, data.detail);
      };
      instance.postMessage({ image, layout });
    });
  } finally {
    running = false;
  }
}
