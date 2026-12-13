import * as ort from 'onnxruntime-web';
import { PaddleOcrService } from 'ppu-paddle-ocr/web';
import type { OcrMessage } from '../lib/localOcr';
import { reconstructLinesFromOcr, type OcrItem } from '../lib/ocrLayout';
import models from '../lib/ocrModels.json';
import { preprocessScreenshot } from '../lib/ocrPreprocess';

const root = new URL(import.meta.env.BASE_URL, self.location.href);
ort.env.wasm.wasmPaths = new URL('ocr-wasm/', root).href;
ort.env.wasm.numThreads = 1;
ort.env.wasm.proxy = false;
ort.env.logLevel = 'error';

function send(message: OcrMessage) {
  self.postMessage(message);
}

async function loadModel(cache: Cache | undefined, model: typeof models.detection) {
  const url = new URL(`ocr-models/${model.name}`, root).href;
  async function verified(response: Response) {
    if (!response.ok || /html/i.test(response.headers.get('content-type') ?? '')) return;
    const bytes = await response.arrayBuffer();
    if (bytes.byteLength < 1024 || bytes.byteLength >= 25 * 1024 * 1024) return;
    if (crypto.subtle) {
      const digest = new Uint8Array(await crypto.subtle.digest('SHA-256', bytes));
      if (Array.from(digest, (n) => n.toString(16).padStart(2, '0')).join('') !== model.sha256) return;
    }
    return bytes;
  }
  const hit = await cache?.match(url).catch(() => undefined);
  const cached = hit && await verified(hit).catch(() => undefined);
  if (cached) return { bytes: cached, persisted: true };
  if (hit) await cache?.delete(url).catch(() => false);
  const response = await fetch(url, {
    mode: 'same-origin', redirect: 'error', signal: AbortSignal.timeout(60000),
  });
  const bytes = await verified(response);
  if (!bytes) throw new Error(model.name);
  const persisted = await cache?.put(url, new Response(bytes)).then(() => true, () => false);
  return { bytes, persisted: !!persisted };
}

async function initialize() {
  let cache: Cache | undefined;
  try {
    cache = await caches.open('uniform-ocr-models-v1');
  } catch { /* 无痕模式或存储受限时仍可在内存中识别。 */ }
  const [det, rec, keys] = await Promise.all([
    loadModel(cache, models.detection), loadModel(cache, models.recognition), loadModel(cache, models.charactersDictionary),
  ]);
  const service = new PaddleOcrService({
    model: { detection: det.bytes, recognition: rec.bytes, charactersDictionary: keys.bytes },
    session: { executionProviders: ['wasm'], executionMode: 'sequential', graphOptimizationLevel: 'all' },
    processing: { engine: 'canvas-native' },
    detection: { maxSideLength: 1400 },
  });
  await service.initialize();
  return { service, persisted: det.persisted && rec.persisted && keys.persisted };
}

let engine: ReturnType<typeof initialize> | undefined;
self.onmessage = async ({ data }: MessageEvent<{ image: Blob; layout: 'notice' | 'roster' }>) => {
  let bitmap: ImageBitmap | undefined;
  let error = '本地 OCR 模型或运行时加载失败，请联网重试或检查站点资源。';
  try {
    if (!engine) {
      send({ stage: 'loading-models', detail: '加载中文模型 · 首次约 15 MB，自动缓存' });
      engine = initialize();
    }
    const { service, persisted } = await engine;
    error = '无法处理截图，请使用支持画布的新版浏览器，或换一张清晰的 PNG / JPG。';
    bitmap = await createImageBitmap(data.image);
    const { tiles, dark, slices } = preprocessScreenshot(bitmap);
    const items: OcrItem[] = [];
    let current = 0;
    for (const { tile, canvas } of slices) {
      current++;
      send({ stage: 'recognizing', detail: `${dark ? '已反色 · ' : ''}本地识别文字 · ${current}/${tiles.length} 片`, current, total: tiles.length });
      const { results } = await service.recognize(canvas, { flatten: true, noCache: true });
      for (const item of results) items.push({ ...item, tile });
    }
    const text = reconstructLinesFromOcr(items, data.layout);
    if (!text) {
      send({ stage: 'error', detail: '未识别出文字，请换一张清晰的截图。' });
      return;
    }
    send({ stage: 'done', text, persisted, dark, tiles: tiles.length });
  } catch {
    engine = undefined;
    send({ stage: 'error', detail: error });
  } finally {
    bitmap?.close();
  }
};
