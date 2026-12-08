/**
 * noticeCardExport.ts — 一键保存「本院自查通知卡片」PNG（原生 Canvas 2D）.
 *
 * 2x 高清 DPR、零跨域外链依赖：所有图形都由 Canvas 2D 现画，二维码来自本机
 * 生成的 SVG 字符串（转成 data: URL 后 drawImage），因此导出过程不需要联网，
 * 也不会触发任何 CORS 污染。
 */
import { generateQrSvg } from './qrCode';

export interface NoticeCardInput {
  /** 学院 / 部门标题，如「机电学院学工办 · 提交前自查规范」。 */
  title: string;
  /** 场景名称，如「奖助学金申请表」。 */
  scenario: string;
  /** 当前生效的 3–4 条核心规范摘要。 */
  rules: string[];
  /** 专属自查链接（带 `#rule=`）。 */
  url: string;
  /** 底部安全承诺文案。 */
  promise?: string;
}

export interface NoticeCardResult {
  blob: Blob;
  fileName: string;
  /** 逻辑尺寸（不含 DPR），便于 UI 预览。 */
  width: number;
  height: number;
}

const DPR = 2;
const CARD_WIDTH = 720;
const PADDING = 44;

const COLORS = {
  canvas: '#F8F8F6',
  surface: '#FFFFFF',
  ink: '#18181B',
  muted: '#52525B',
  line: '#E7E5E4',
  accent: '#1E3A5F',
  accentSoft: '#F1F4F8',
  lemon: '#1E3A5F',
  pass: '#15803D',
  passSoft: '#F1F7F3',
  passText: '#15803D',
};

const FONT_SANS =
  '"Helvetica Neue", "Segoe UI", "PingFang SC", "Hiragino Sans GB", "Noto Sans SC", "Microsoft YaHei", sans-serif';
const FONT_MONO = '"JetBrains Mono", "IBM Plex Mono", Menlo, Consolas, monospace';

function roundRectPath(
  ctx: CanvasRenderingContext2D,
  x: number,
  y: number,
  width: number,
  height: number,
  radius: number,
): void {
  const r = Math.min(radius, width / 2, height / 2);
  ctx.beginPath();
  ctx.moveTo(x + r, y);
  ctx.arcTo(x + width, y, x + width, y + height, r);
  ctx.arcTo(x + width, y + height, x, y + height, r);
  ctx.arcTo(x, y + height, x, y, r);
  ctx.arcTo(x, y, x + width, y, r);
  ctx.closePath();
}

function fillRoundRect(
  ctx: CanvasRenderingContext2D,
  x: number,
  y: number,
  width: number,
  height: number,
  radius: number,
  fill: string,
): void {
  roundRectPath(ctx, x, y, width, height, radius);
  ctx.fillStyle = fill;
  ctx.fill();
}

function strokeRoundRect(
  ctx: CanvasRenderingContext2D,
  x: number,
  y: number,
  width: number,
  height: number,
  radius: number,
  stroke: string,
): void {
  roundRectPath(ctx, x, y, width, height, radius);
  ctx.strokeStyle = stroke;
  ctx.lineWidth = 1;
  ctx.stroke();
}

/** 按字符折行，兼容中文与长英文串。 */
function wrapText(ctx: CanvasRenderingContext2D, text: string, maxWidth: number): string[] {
  const lines: string[] = [];
  for (const paragraph of text.split('\n')) {
    let line = '';
    for (const char of paragraph) {
      const candidate = line + char;
      if (line !== '' && ctx.measureText(candidate).width > maxWidth) {
        lines.push(line);
        line = char;
        continue;
      }
      line = candidate;
    }
    lines.push(line);
  }
  return lines.length > 0 ? lines : [''];
}

/** 给 SVG 补上显式宽高，避免浏览器用 300×150 默认尺寸导致二维码发虚。 */
function withExplicitSize(svg: string, size: number): string {
  if (/<svg[^>]*\swidth=/.test(svg)) return svg;
  return svg.replace('<svg', `<svg width="${size}" height="${size}"`);
}

function svgToImage(svg: string, size: number): Promise<HTMLImageElement> {
  const image = new Image();
  const url = `data:image/svg+xml;charset=utf-8,${encodeURIComponent(withExplicitSize(svg, size))}`;
  return new Promise<HTMLImageElement>((resolve, reject) => {
    image.onload = () => resolve(image);
    image.onerror = () => reject(new Error('二维码图像渲染失败'));
    image.src = url;
  });
}

interface Layout {
  titleLines: string[];
  ruleLines: string[][];
  urlLines: string[];
  promiseLines: string[];
  height: number;
}

const RULE_LINE_HEIGHT = 26;
const RULE_GAP = 14;
const TITLE_LINE_HEIGHT = 40;
const QR_SIZE = 232;

function measure(ctx: CanvasRenderingContext2D, input: NoticeCardInput): Layout {
  const contentWidth = CARD_WIDTH - PADDING * 2;

  ctx.font = `700 30px ${FONT_SANS}`;
  const titleLines = wrapText(ctx, input.title, contentWidth);

  ctx.font = `400 17px ${FONT_SANS}`;
  const ruleLines = input.rules.map((rule) => wrapText(ctx, rule, contentWidth - 52));

  ctx.font = `400 13px ${FONT_MONO}`;
  const urlLines = wrapText(ctx, input.url, contentWidth - 40);

  ctx.font = `600 15px ${FONT_SANS}`;
  const promiseLines = wrapText(
    ctx,
    input.promise ?? '扫码或点击链接即可自查 · 纯浏览器本地运行，文件不出本机',
    contentWidth - 40,
  );

  const rulesHeight = ruleLines.reduce(
    (sum, lines) => sum + lines.length * RULE_LINE_HEIGHT + RULE_GAP,
    0,
  );
  const titleHeight = titleLines.length * TITLE_LINE_HEIGHT;
  const promiseHeight = promiseLines.length * 22 + 28;
  const urlHeight = urlLines.length * 20 + 16;

  const height =
    PADDING +
    8 + // 品牌条
    24 +
    titleHeight +
    18 +
    40 + // 场景胶囊
    26 +
    28 + // 小节标题
    rulesHeight +
    10 +
    QR_SIZE +
    48 + // 二维码白底卡片
    18 +
    34 + // 扫码提示
    urlHeight +
    24 +
    promiseHeight +
    PADDING;

  return { titleLines, ruleLines, urlLines, promiseLines, height: Math.ceil(height) };
}

/**
 * 用 Canvas 2D 画一张 Neo-Campus 原色风格的通知卡片。
 * 返回的 canvas 已经是 2x 像素尺寸，直接 `toBlob` 即可导出高清 PNG。
 */
export async function renderNoticeCard(input: NoticeCardInput): Promise<HTMLCanvasElement> {
  const qrSvg = await generateQrSvg(input.url, { margin: 1 });
  const qrImage = await svgToImage(qrSvg, QR_SIZE * DPR);

  const canvas = document.createElement('canvas');
  const ctx = canvas.getContext('2d');
  if (!ctx) throw new Error('当前浏览器不支持 Canvas 2D，无法生成通知卡片');

  const layout = measure(ctx, input);
  canvas.width = CARD_WIDTH * DPR;
  canvas.height = layout.height * DPR;
  ctx.scale(DPR, DPR);

  // 画布底色 + 极淡点阵，呼应站点视觉。
  ctx.fillStyle = COLORS.canvas;
  ctx.fillRect(0, 0, CARD_WIDTH, layout.height);
  ctx.fillStyle = 'rgba(37, 99, 235, 0.09)';
  for (let y = 12; y < layout.height; y += 22) {
    for (let x = 12; x < CARD_WIDTH; x += 22) {
      ctx.fillRect(x, y, 1.4, 1.4);
    }
  }

  let cursorY = PADDING;
  const left = PADDING;
  const contentWidth = CARD_WIDTH - PADDING * 2;

  // 品牌条：克莱因蓝 + 柠檬黄点缀。
  fillRoundRect(ctx, left, cursorY, 56, 8, 4, COLORS.accent);
  fillRoundRect(ctx, left + 62, cursorY, 16, 8, 4, COLORS.lemon);
  cursorY += 8 + 24;

  // 标题。
  ctx.fillStyle = COLORS.ink;
  ctx.font = `700 30px ${FONT_SANS}`;
  ctx.textBaseline = 'top';
  for (const line of layout.titleLines) {
    ctx.fillText(line, left, cursorY);
    cursorY += TITLE_LINE_HEIGHT;
  }
  cursorY += 18;

  // 场景胶囊。
  ctx.font = `600 16px ${FONT_SANS}`;
  const chipText = input.scenario;
  const chipWidth = ctx.measureText(chipText).width + 32;
  fillRoundRect(ctx, left, cursorY, chipWidth, 40, 20, COLORS.accentSoft);
  ctx.fillStyle = COLORS.accent;
  ctx.fillText(chipText, left + 16, cursorY + 11);
  cursorY += 40 + 26;

  // 规范摘要。
  ctx.fillStyle = COLORS.muted;
  ctx.font = `600 14px ${FONT_SANS}`;
  ctx.fillText('提交前必看 · 核心规范', left, cursorY);
  cursorY += 28;

  ctx.font = `400 17px ${FONT_SANS}`;
  layout.ruleLines.forEach((lines, index) => {
    const blockHeight = lines.length * RULE_LINE_HEIGHT;
    // 序号徽标。
    fillRoundRect(ctx, left, cursorY + 2, 26, 22, 11, COLORS.accent);
    ctx.fillStyle = '#FFFFFF';
    ctx.font = `700 13px ${FONT_SANS}`;
    ctx.fillText(String(index + 1), left + 9, cursorY + 6);

    ctx.font = `400 17px ${FONT_SANS}`;
    ctx.fillStyle = COLORS.ink;
    lines.forEach((line, lineIndex) => {
      ctx.fillText(line, left + 40, cursorY + lineIndex * RULE_LINE_HEIGHT + 3);
    });
    cursorY += blockHeight + RULE_GAP;
  });
  cursorY += 10;

  // 二维码白底卡片（居中）。
  const qrBoxWidth = QR_SIZE + 48;
  const qrBoxX = (CARD_WIDTH - qrBoxWidth) / 2;
  fillRoundRect(ctx, qrBoxX, cursorY, qrBoxWidth, QR_SIZE + 48, 24, COLORS.surface);
  strokeRoundRect(ctx, qrBoxX, cursorY, qrBoxWidth, QR_SIZE + 48, 24, COLORS.line);
  ctx.drawImage(qrImage, qrBoxX + 24, cursorY + 24, QR_SIZE, QR_SIZE);
  cursorY += QR_SIZE + 48 + 18;

  // 扫码提示。
  ctx.fillStyle = COLORS.ink;
  ctx.font = `600 18px ${FONT_SANS}`;
  ctx.textAlign = 'center';
  ctx.fillText('扫码即可自查 · 3 秒定位哪一格写错', CARD_WIDTH / 2, cursorY);
  ctx.textAlign = 'left';
  cursorY += 34;

  // 链接（等宽小字，自动折行）。
  fillRoundRect(ctx, left, cursorY, contentWidth, layout.urlLines.length * 20 + 16, 12, COLORS.surface);
  strokeRoundRect(ctx, left, cursorY, contentWidth, layout.urlLines.length * 20 + 16, 12, COLORS.line);
  ctx.fillStyle = COLORS.muted;
  ctx.font = `400 13px ${FONT_MONO}`;
  layout.urlLines.forEach((line, index) => {
    ctx.fillText(line, left + 20, cursorY + 8 + index * 20);
  });
  cursorY += layout.urlLines.length * 20 + 16 + 24;

  // 安全承诺条。
  const promiseBoxHeight = layout.promiseLines.length * 22 + 28;
  fillRoundRect(ctx, left, cursorY, contentWidth, promiseBoxHeight, 16, COLORS.passSoft);
  strokeRoundRect(ctx, left, cursorY, contentWidth, promiseBoxHeight, 16, 'rgba(16, 185, 129, 0.3)');
  ctx.fillStyle = COLORS.passText;
  ctx.font = `600 15px ${FONT_SANS}`;
  layout.promiseLines.forEach((line, index) => {
    ctx.fillText(line, left + 20, cursorY + 14 + index * 22);
  });

  return canvas;
}

function canvasToBlob(canvas: HTMLCanvasElement): Promise<Blob> {
  return new Promise<Blob>((resolve, reject) => {
    canvas.toBlob((blob) => {
      if (blob) resolve(blob);
      else reject(new Error('通知卡片导出失败'));
    }, 'image/png');
  });
}

export function noticeCardFileName(scenario: string, now: Date = new Date()): string {
  const stamp = now.toISOString().slice(0, 10).replace(/-/g, '');
  const safeScenario = scenario.replace(/[\\/:*?"<>|\s]/g, '');
  return `UniForm-自查通知卡片-${safeScenario || '本院'}-${stamp}.png`;
}

/** 生成并打包成 PNG Blob。 */
export async function exportNoticeCard(input: NoticeCardInput): Promise<NoticeCardResult> {
  const canvas = await renderNoticeCard(input);
  const blob = await canvasToBlob(canvas);
  return {
    blob,
    fileName: noticeCardFileName(input.scenario),
    width: canvas.width / DPR,
    height: canvas.height / DPR,
  };
}
