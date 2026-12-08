/**
 * qrCode.ts — 真实可扫的 SVG 二维码（纯前端生成，零后端）.
 *
 * 底层使用 `qrcode` 的 SVG 渲染器：不依赖 canvas、不依赖任何网络资源，Node 与
 * 浏览器行为一致，因此单元测试可以直接断言产出的 SVG 里存在有效模块路径。
 *
 * 容错率默认 `M`（15%）：专属链接带 `#rule=` Hash 时长度偏长，`M` 能在
 * 「可扫性」与「模块密度」之间取得平衡；超过容量时自动降级到 `L`。
 */
import type { QRCodeErrorCorrectionLevel, QRCodeToStringOptions } from 'qrcode';

export type QrErrorCorrectionLevel = 'L' | 'M' | 'Q' | 'H';

export interface QrSvgOptions {
  /** 容错率，默认 `M`。 */
  errorCorrectionLevel?: QrErrorCorrectionLevel;
  /** 静区（模块数），默认 2。 */
  margin?: number;
  /** 前景色（深色模块）。 */
  dark?: string;
  /** 背景色。 */
  light?: string;
}

/** 链接过长时依次尝试的容错率，从高到低。 */
const LEVEL_FALLBACK: QrErrorCorrectionLevel[] = ['M', 'L'];

type QrModule = typeof import('qrcode');

let qrModulePromise: Promise<QrModule> | null = null;

/**
 * `qrcode` 同样按需懒加载：只有真正生成二维码（学工部专属链接区）时才拉取，
 * 首屏主入口体积不受影响。
 */
function loadQrModule(): Promise<QrModule> {
  if (!qrModulePromise) qrModulePromise = import('qrcode');
  return qrModulePromise;
}

async function renderSvg(
  text: string,
  options: QrSvgOptions,
  level: QrErrorCorrectionLevel,
): Promise<string> {
  const qrcode = await loadQrModule();
  const params: QRCodeToStringOptions = {
    type: 'svg',
    errorCorrectionLevel: level as QRCodeErrorCorrectionLevel,
    margin: options.margin ?? 2,
    color: { dark: options.dark ?? '#0B1220', light: options.light ?? '#FFFFFF' },
  };
  return qrcode.toString(text, params);
}

/**
 * 把任意文本（通常是带 `#rule=` 的完整专属链接）渲染为高清晰度 SVG 二维码。
 * 内容过长导致 `M` 级编码失败时自动降级到 `L`，仍失败才抛错。
 */
export async function generateQrSvg(text: string, options: QrSvgOptions = {}): Promise<string> {
  const trimmed = text.trim();
  if (trimmed === '') throw new Error('二维码内容为空');

  const levels: QrErrorCorrectionLevel[] = options.errorCorrectionLevel
    ? [options.errorCorrectionLevel]
    : LEVEL_FALLBACK;

  let lastError: unknown = null;
  for (const level of levels) {
    try {
      return await renderSvg(trimmed, options, level);
    } catch (error) {
      lastError = error;
    }
  }
  throw lastError instanceof Error ? lastError : new Error('二维码生成失败');
}

/**
 * 校验一段 SVG 是否真的是可扫二维码：必须含 `viewBox`、白色底板路径与深色模块
 * 路径。用于单元测试与「二维码渲染失败」的兜底判断。
 */
export function isValidQrSvg(svg: string): boolean {
  if (!svg.includes('<svg')) return false;
  if (!/viewBox="0 0 \d+ \d+"/.test(svg)) return false;
  const paths = svg.match(/<path[^>]*\sd="([^"]+)"/g) ?? [];
  if (paths.length < 2) return false;
  // 模块路径必须包含真实的横竖笔画，而不是空 path。
  return paths.some((path) => /d="[^"]*[hH]\d/.test(path) && /d="[^"]*[mM]/.test(path));
}
