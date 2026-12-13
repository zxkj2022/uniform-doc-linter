import { afterEach, describe, expect, it, vi } from 'vitest';
import { invertDarkPixels, isDarkScreenshot, planOcrTiles } from '../src/lib/ocrPreprocess';
import { reconstructLinesFromOcr, type OcrMessage } from '../src/lib/localOcr';

const frame = (left: number, top: number, width = 90) => ({ left, top, width, height: 20 });

describe('高校通知截图预处理', () => {
  it('采样平均亮度，透明背景按白色处理', () => {
    expect(isDarkScreenshot(Uint8ClampedArray.from([10, 20, 30, 255, 130, 130, 130, 255]))).toBe(true);
    expect(isDarkScreenshot(Uint8ClampedArray.from([100, 100, 100, 255]))).toBe(false);
    expect(isDarkScreenshot(Uint8ClampedArray.from([0, 0, 0, 0]))).toBe(false);
  });
  it('反色并拉开黑白对比，保留透明度', () => {
    const pixels = Uint8ClampedArray.from([20, 20, 20, 255, 240, 240, 240, 180]);
    invertDarkPixels(pixels);
    expect([...pixels]).toEqual([255, 255, 255, 255, 0, 0, 0, 180]);
  });
  it('小图平滑放大，普通截图保持原始尺寸，超宽照片等比限制到 2200', () => {
    expect(planOcrTiles(480, 720)).toMatchObject({ width: 960, height: 1440 });
    expect(planOcrTiles(880, 960).width).toBe(1320);
    expect(planOcrTiles(1086, 1177)).toMatchObject({ width: 1086, height: 1177, tiles: [{ y: 0, height: 1177 }] });
    expect(planOcrTiles(4400, 3200)).toMatchObject({ width: 2200, height: 1600 });
  });
  it.each([[1080, 5400], [550, 1300], [3600, 12000], [1080, 2620]])('长图 %i × %i 覆盖到底，每片重叠 180px，坐标可回推', (width, height) => {
    const plan = planOcrTiles(width, height);
    expect(plan.tiles.length).toBeGreaterThan(1);
    for (const [index, tile] of plan.tiles.entries()) {
      expect(tile.height).toBeLessThanOrEqual(1400);
      expect(tile.height).toBeGreaterThan(180);
      expect(tile.sourceY).toBeCloseTo(tile.y * height / plan.height);
      if (index === 0) expect(tile.y).toBe(0);
      else {
        const previous = plan.tiles[index - 1];
        expect(previous.y + previous.height - tile.y).toBe(180);
      }
    }
    const end = plan.tiles.at(-1)!;
    expect(end.sourceY + end.sourceHeight).toBeCloseTo(height);
  });
});

describe('截图排版还原', () => {
  it('支持实际 box、矩形和四点框，左右拼接后还原断行日期', () => {
    const items = [
      { text: '10月20日', box: { x: 235, y: 67, width: 80, height: 18 } },
      { text: '公示日期：', frame: frame(115, 62) },
      { text: '会议日期：', frame: frame(5, 31) },
      { text: '10', points: [[99, 28], [119, 29], [119, 48], [99, 48]] as const },
      { text: '月 19 日，', frame: frame(0, 64) },
      { text: '国家助学金', frame: frame(0, 0) },
    ];
    expect(reconstructLinesFromOcr(items)).toBe('国家助学金\n会议日期：10月19日，公示日期：10月20日');
  });
  it('过滤低置信单字噪点，保留高置信标点和低置信多字内容供校对', () => {
    expect(reconstructLinesFromOcr([
      { text: '民主 评议', confidence: 0.29, frame: frame(10, 10) },
      { text: 'x', confidence: 0.12, frame: frame(12, 45) },
      { text: '.', score: 0.1, frame: frame(104, 10) },
      { text: '。', score: 0.95, frame: frame(120, 10) },
    ])).toBe('民主评议。');
    expect(reconstructLinesFromOcr([])).toBe('');
  });
  it('合并跨行词，不把新编号误并入上一段', () => {
    expect(reconstructLinesFromOcr([
      { text: '请申请国家助学金的同学先在班级进行民主评', frame: frame(10, 10) },
      { text: '议，公示名单。', frame: frame(10, 40) },
      { text: '二、上交材料', frame: frame(10, 70) },
    ])).toBe('请申请国家助学金的同学先在班级进行民主评议，公示名单。\n二、上交材料');
  });
  it('重叠区只保留完整行和互补片段，不删其他位置的同文行', () => {
    const [a, b] = planOcrTiles(1080, 3800).tiles;
    expect(reconstructLinesFromOcr([
      { text: '班级公示', frame: frame(10, 100), tile: a },
      { text: '班级公示', frame: frame(10, 135), tile: b },
      { text: '班级', frame: frame(10, 1357, 40), tile: a },
      { text: '公示', frame: frame(55, 1357, 45), tile: a },
      { text: '10月20日', frame: frame(108, 1356), tile: a },
    ])).toBe('班级公示\n班级公示10月20日');
  });
});

describe('本地 OCR Worker 生命周期', () => {
  afterEach(() => {
    vi.unstubAllGlobals();
    vi.resetModules();
  });

  async function setup() {
    const terminate = vi.fn();
    const messages: OcrMessage[] = [];
    const created = vi.fn();
    class TestWorker {
      onmessage?: (event: { data: OcrMessage }) => void;
      terminate = terminate;
      constructor() { created(); }
      postMessage() {
        for (const data of messages.splice(0)) this.onmessage?.({ data });
      }
    }
    vi.stubGlobal('Worker', TestWorker);
    const { recognizeLocalScreenshot } = await import('../src/lib/localOcr');
    const progress = vi.fn();
    const controller = new AbortController();
    const recognize = () => recognizeLocalScreenshot(new Blob(), progress, controller.signal);
    const done: OcrMessage = { stage: 'done', text: '通知', persisted: true, tiles: 1, dark: false };
    return { messages, created, terminate, progress, controller, recognize, done };
  }

  it('首次按阶段反馈，第二张复用同一个 Worker', async () => {
    const { messages, recognize, created, progress, done } = await setup();
    messages.push({ stage: 'loading-models', detail: '模型' }, { stage: 'recognizing', detail: '识别', current: 1, total: 1 }, done);
    await expect(recognize()).resolves.toMatchObject({ text: '通知' });
    expect(progress.mock.calls.map(([stage]) => stage)).toEqual(['loading-engine', 'loading-models', 'recognizing', 'done']);
    messages.push(done);
    await recognize();
    expect(created).toHaveBeenCalledTimes(1);
  });
  it('模型失败时销毁实例，下次重建，无外部兜底请求', async () => {
    const { messages, recognize, created, terminate, done } = await setup();
    vi.stubGlobal('fetch', vi.fn());
    messages.push({ stage: 'error', detail: '本地 OCR 模型加载失败' });
    await expect(recognize()).rejects.toThrow('模型加载失败');
    expect(terminate).toHaveBeenCalledOnce();
    expect(fetch).not.toHaveBeenCalled();
    messages.push(done);
    await expect(recognize()).resolves.toMatchObject({ text: '通知' });
    expect(created).toHaveBeenCalledTimes(2);
  });
  it('拒绝重复执行，取消时终止推理', async () => {
    const { recognize, controller, terminate } = await setup();
    const pending = recognize();
    await expect(recognize()).rejects.toThrow('等待');
    controller.abort();
    await expect(pending).rejects.toThrow('已取消');
    expect(terminate).toHaveBeenCalledOnce();
  });
});
