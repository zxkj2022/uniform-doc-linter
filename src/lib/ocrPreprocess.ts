const TILE_HEIGHT = 1400;
const OVERLAP = 180;

export interface OcrTile {
  y: number;
  height: number;
  sourceY: number;
  sourceHeight: number;
}

export function planOcrTiles(width: number, height: number) {
  if (width <= 0 || height <= 0) throw new Error('截图尺寸无效');
  const scale = width < 900 ? Math.min(2, Math.max(1.5, 1200 / width)) : Math.min(1, 2200 / width);
  const w = Math.round(width * scale);
  const h = Math.max(1, Math.round(height * scale));
  const long = height / width > 2.2 || Math.max(height, h) > 2000;
  const tiles: OcrTile[] = [];
  let y = 0;
  while (y < h) {
    const remaining = h - y;
    let size = remaining;
    if (long && remaining > TILE_HEIGHT) {
      // 避免最后一块只剩重叠带和一两行文字。
      size = Math.min(TILE_HEIGHT, Math.ceil((remaining + OVERLAP) / 2));
    }
    tiles.push({ y, height: size, sourceY: y * height / h, sourceHeight: size * height / h });
    if (size === remaining) break;
    y += size - OVERLAP;
  }
  return { width: w, height: h, tiles };
}

export function isDarkScreenshot(rgba: Uint8ClampedArray): boolean {
  let sum = 0;
  for (let i = 0; i < rgba.length; i += 4) {
    const luminance = 0.299 * rgba[i] + 0.587 * rgba[i + 1] + 0.114 * rgba[i + 2];
    sum += 255 - (255 - luminance) * rgba[i + 3] / 255;
  }
  return sum < 95 * (rgba.length / 4);
}

export function invertDarkPixels(rgba: Uint8ClampedArray) {
  for (let i = 0; i < rgba.length; i += 4) {
    for (let c = i; c < i + 3; c++) rgba[c] = (127.5 - rgba[c]) * 1.25 + 127.5;
  }
}

/** 先采样全图确定一次底色，再逐片渲染。长图不分配等高的 Canvas。 */
export function preprocessScreenshot(bitmap: ImageBitmap) {
  const plan = planOcrTiles(bitmap.width, bitmap.height);
  const canvas = new OffscreenCanvas(64, 64);
  const ctx = canvas.getContext('2d', { willReadFrequently: true });
  if (!ctx) throw new Error('无法创建画布');
  ctx.drawImage(bitmap, 0, 0, 64, 64);
  const dark = isDarkScreenshot(ctx.getImageData(0, 0, 64, 64).data);

  function* slices(ctx: OffscreenCanvasRenderingContext2D) {
    for (const tile of plan.tiles) {
      canvas.width = plan.width;
      canvas.height = tile.height;
      ctx.imageSmoothingEnabled = true;
      ctx.imageSmoothingQuality = 'high';
      ctx.fillStyle = 'white';
      ctx.fillRect(0, 0, plan.width, tile.height);
      ctx.drawImage(bitmap, 0, tile.sourceY, bitmap.width, tile.sourceHeight, 0, 0, plan.width, tile.height);
      const imageData = ctx.getImageData(0, 0, plan.width, tile.height);
      if (dark) {
        invertDarkPixels(imageData.data);
        ctx.putImageData(imageData, 0, 0);
      }
      yield { tile, imageData, canvas };
    }
  }
  return { ...plan, dark, slices: slices(ctx) };
}
