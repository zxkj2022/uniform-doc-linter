/**
 * photoEmbedder.ts — 一寸 / 二寸证件照「本地 5:7 裁剪 + 防撑爆无损嵌表」.
 *
 * 纯前端：照片只在浏览器本地 Canvas 上裁剪，学生证件照绝不上传。
 * 写回遵循 `.trae/skills/docx-ooxml-engine`：
 *  - 新增 `word/media/uniform_photo_<n>.png`；
 *  - `[Content_Types].xml` 补 `png` 默认类型；
 *  - `word/_rels/document.xml.rels` 追加唯一 `rId`；
 *  - 目标 `<w:tc>` 内清空占位文字、插入合法 `<w:drawing><wp:inline>`（唯一 `wp:docPr id`）；
 *  - 输出前强制过 `verifyPackage()`。
 */
import type JSZip from 'jszip';
import {
  PHOTO_PLACEHOLDER_TEXT,
  cellNetBoxTwips,
  parseDocx,
  rebuildDocx,
  verifyPackage,
  type CellNetBox,
} from './docxEngine';
import { createW, descendantElements, parseXml, serializeXml } from './dom';
import type { AppliedFix } from '../types';

export const WP_NS = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
export const A_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main';
export const PIC_NS = 'http://schemas.openxmlformats.org/drawingml/2006/picture';
const R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

/** 一寸证件照的标准宽高比与像素输出。 */
export const ID_PHOTO_RATIO = 5 / 7;
export const ID_PHOTO_PIXELS = { width: 295, height: 413 } as const;

/** 嵌表安全上限（EMU）：宽 900000 ≈ 2.5cm，高 1260000 ≈ 3.5cm，绝不撑爆跨页。 */
export const MAX_PHOTO_EMU = { cx: 900000, cy: 1260000 } as const;

/** 1 twip = 635 EMU（914400 EMU / 1440 twips）。 */
export const EMU_PER_TWIP = 635;

export interface PhotoCropOptions {
  /** 轻缩放，1 为原始大小。 */
  zoom?: number;
  /** 归一化位置微调，-1 ~ 1。 */
  offsetX?: number;
  offsetY?: number;
}

export interface RenderedPhoto {
  bytes: Uint8Array;
  width: number;
  height: number;
}

export interface PhotoEmbedRequest {
  tableIndex: number;
  row: number;
  col: number;
  png: Uint8Array;
  pixelWidth: number;
  pixelHeight: number;
}

export interface PhotoEmbedOutcome {
  buffer: ArrayBuffer;
  mediaPart: string;
  relationshipId: string;
  emu: { cx: number; cy: number };
  applied: AppliedFix[];
}

function toArrayBuffer(bytes: Uint8Array): ArrayBuffer {
  const copy = new Uint8Array(bytes.byteLength);
  copy.set(bytes);
  return copy.buffer;
}

/**
 * 等比锁死 5:7 的安全 EMU 尺寸：
 * 先按单元格净宽 / 行高收敛，再叠加全局上限，最后强制回到 5:7。
 */
export function computePhotoEmu(box: CellNetBox | null): { cx: number; cy: number } {
  let cx: number = MAX_PHOTO_EMU.cx;
  let cy: number = MAX_PHOTO_EMU.cy;

  if (box) {
    const maxWidth = Math.max(1, Math.round(box.widthTwips * EMU_PER_TWIP));
    cx = Math.min(cx, maxWidth);
    cy = Math.round(cx / ID_PHOTO_RATIO);
    if (box.heightTwips !== null) {
      const maxHeight = Math.max(1, Math.round(box.heightTwips * EMU_PER_TWIP));
      if (cy > maxHeight) {
        cy = maxHeight;
        cx = Math.round(cy * ID_PHOTO_RATIO);
      }
    }
  }

  if (cx > MAX_PHOTO_EMU.cx) {
    cx = MAX_PHOTO_EMU.cx;
    cy = Math.round(cx / ID_PHOTO_RATIO);
  }
  if (cy > MAX_PHOTO_EMU.cy) {
    cy = MAX_PHOTO_EMU.cy;
    cx = Math.round(cy * ID_PHOTO_RATIO);
  }

  return { cx: Math.max(1, cx), cy: Math.max(1, cy) };
}

/**
 * 浏览器本地裁剪：默认按 5:7 居中裁剪，输出 295 × 413 PNG。
 * 只在浏览器里可用（Node 测试直接喂 PNG 字节给 `embedPhotoLossless`）。
 */
export async function renderIdPhotoPng(
  source: Blob,
  options: PhotoCropOptions = {},
): Promise<RenderedPhoto> {
  const bitmap = await createImageBitmap(source);
  const zoom = Math.min(3, Math.max(0.5, options.zoom ?? 1));
  const offsetX = Math.min(1, Math.max(-1, options.offsetX ?? 0));
  const offsetY = Math.min(1, Math.max(-1, options.offsetY ?? 0));

  const canvas = document.createElement('canvas');
  canvas.width = ID_PHOTO_PIXELS.width;
  canvas.height = ID_PHOTO_PIXELS.height;
  const context = canvas.getContext('2d');
  if (!context) throw new Error('当前浏览器不支持 Canvas，无法在本地裁剪照片');

  context.fillStyle = '#FFFFFF';
  context.fillRect(0, 0, canvas.width, canvas.height);

  // 取原图的 5:7 中心窗口，再按 zoom / offset 微调。
  const sourceRatio = bitmap.width / bitmap.height;
  let cropWidth = bitmap.width;
  let cropHeight = bitmap.height;
  if (sourceRatio > ID_PHOTO_RATIO) {
    cropWidth = Math.round(bitmap.height * ID_PHOTO_RATIO);
  } else {
    cropHeight = Math.round(bitmap.width / ID_PHOTO_RATIO);
  }
  cropWidth = Math.max(1, Math.round(cropWidth / zoom));
  cropHeight = Math.max(1, Math.round(cropHeight / zoom));

  const slackX = (bitmap.width - cropWidth) / 2;
  const slackY = (bitmap.height - cropHeight) / 2;
  const sx = Math.max(0, Math.round(slackX + slackX * offsetX));
  const sy = Math.max(0, Math.round(slackY + slackY * offsetY));

  context.drawImage(bitmap, sx, sy, cropWidth, cropHeight, 0, 0, canvas.width, canvas.height);
  bitmap.close?.();

  const blob = await new Promise<Blob>((resolve, reject) => {
    canvas.toBlob((result) => {
      if (result) resolve(result);
      else reject(new Error('照片裁剪失败，请换一张图片重试'));
    }, 'image/png');
  });

  return {
    bytes: new Uint8Array(await blob.arrayBuffer()),
    width: canvas.width,
    height: canvas.height,
  };
}

/* ------------------------------------------------------------------ */
/* 无损嵌表                                                            */
/* ------------------------------------------------------------------ */

function createNs(document: Document, ns: string, qualified: string): Element {
  return document.createElementNS(ns, qualified);
}

function setAttrs(el: Element, attrs: Record<string, string>): void {
  for (const [name, value] of Object.entries(attrs)) el.setAttribute(name, value);
}

function nextDocPrId(root: Element): number {
  let max = 0;
  for (const docPr of descendantElements(root, 'docPr')) {
    const id = Number.parseInt(docPr.getAttribute('id') ?? '', 10);
    if (Number.isFinite(id)) max = Math.max(max, id);
  }
  return max + 1;
}

function buildDrawing(
  document: Document,
  relationshipId: string,
  emu: { cx: number; cy: number },
  docPrId: number,
): Element {
  const drawing = createW(document, 'drawing');
  const inline = createNs(document, WP_NS, 'wp:inline');
  setAttrs(inline, { distT: '0', distB: '0', distL: '0', distR: '0' });

  const extent = createNs(document, WP_NS, 'wp:extent');
  setAttrs(extent, { cx: String(emu.cx), cy: String(emu.cy) });
  inline.appendChild(extent);

  const effect = createNs(document, WP_NS, 'wp:effectExtent');
  setAttrs(effect, { l: '0', t: '0', r: '0', b: '0' });
  inline.appendChild(effect);

  const docPr = createNs(document, WP_NS, 'wp:docPr');
  setAttrs(docPr, { id: String(docPrId), name: `证件照 ${docPrId}` });
  inline.appendChild(docPr);

  const frame = createNs(document, WP_NS, 'wp:cNvGraphicFramePr');
  const locks = createNs(document, A_NS, 'a:graphicFrameLocks');
  locks.setAttribute('noChangeAspect', '1');
  frame.appendChild(locks);
  inline.appendChild(frame);

  const graphic = createNs(document, A_NS, 'a:graphic');
  const graphicData = createNs(document, A_NS, 'a:graphicData');
  graphicData.setAttribute('uri', PIC_NS);

  const pic = createNs(document, PIC_NS, 'pic:pic');
  const nvPicPr = createNs(document, PIC_NS, 'pic:nvPicPr');
  const cNvPr = createNs(document, PIC_NS, 'pic:cNvPr');
  setAttrs(cNvPr, { id: String(docPrId), name: 'uniform_photo.png' });
  nvPicPr.appendChild(cNvPr);
  nvPicPr.appendChild(createNs(document, PIC_NS, 'pic:cNvPicPr'));
  pic.appendChild(nvPicPr);

  const blipFill = createNs(document, PIC_NS, 'pic:blipFill');
  const blip = createNs(document, A_NS, 'a:blip');
  blip.setAttributeNS(R_NS, 'r:embed', relationshipId);
  blipFill.appendChild(blip);
  const stretch = createNs(document, A_NS, 'a:stretch');
  stretch.appendChild(createNs(document, A_NS, 'a:fillRect'));
  blipFill.appendChild(stretch);
  pic.appendChild(blipFill);

  const spPr = createNs(document, PIC_NS, 'pic:spPr');
  const xfrm = createNs(document, A_NS, 'a:xfrm');
  const off = createNs(document, A_NS, 'a:off');
  setAttrs(off, { x: '0', y: '0' });
  const ext = createNs(document, A_NS, 'a:ext');
  setAttrs(ext, { cx: String(emu.cx), cy: String(emu.cy) });
  xfrm.appendChild(off);
  xfrm.appendChild(ext);
  spPr.appendChild(xfrm);
  const prstGeom = createNs(document, A_NS, 'a:prstGeom');
  prstGeom.setAttribute('prst', 'rect');
  prstGeom.appendChild(createNs(document, A_NS, 'a:avLst'));
  spPr.appendChild(prstGeom);
  pic.appendChild(spPr);

  graphicData.appendChild(pic);
  graphic.appendChild(graphicData);
  inline.appendChild(graphic);
  drawing.appendChild(inline);
  return drawing;
}

function nextMediaPart(zip: JSZip): string {
  let index = 1;
  while (zip.file(`word/media/uniform_photo_${index}.png`)) index += 1;
  return `word/media/uniform_photo_${index}.png`;
}

function nextRelationshipId(relsXml: string): string {
  let max = 0;
  for (const match of relsXml.matchAll(/Id="rId(\d+)"/g)) {
    max = Math.max(max, Number.parseInt(match[1], 10));
  }
  return `rId${max + 1}`;
}

async function ensurePngContentType(zip: JSZip): Promise<void> {
  const file = zip.file('[Content_Types].xml');
  if (!file) throw new Error('文件缺少 [Content_Types].xml');
  const xml = await file.async('string');
  if (/<Default[^>]*Extension="png"/i.test(xml)) return;
  const patched = xml.replace(
    /(<Types[^>]*>)/,
    '$1<Default Extension="png" ContentType="image/png"/>',
  );
  if (patched === xml) throw new Error('无法在 [Content_Types].xml 中登记 png 类型');
  zip.file('[Content_Types].xml', patched);
}

async function appendImageRelationship(zip: JSZip, mediaPart: string): Promise<string> {
  const name = 'word/_rels/document.xml.rels';
  const file = zip.file(name);
  const xml = file ? await file.async('string') : '';
  const relationshipId = nextRelationshipId(xml);
  const doc = xml
    ? parseXml(xml)
    : parseXml(
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>',
      );
  const rel = doc.createElementNS(
    'http://schemas.openxmlformats.org/package/2006/relationships',
    'Relationship',
  );
  rel.setAttribute('Id', relationshipId);
  rel.setAttribute(
    'Type',
    'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image',
  );
  rel.setAttribute('Target', mediaPart.replace(/^word\//, ''));
  doc.documentElement.appendChild(rel);
  zip.file(name, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n${serializeXml(doc)}`);
  return relationshipId;
}

/** 清空照片格里的模板占位文字（贴照片处 / 一寸免冠照片 …）。 */
function clearPhotoPlaceholderText(tc: Element): number {
  let cleared = 0;
  for (const p of descendantElements(tc, 'p')) {
    const text = p.textContent ?? '';
    if (!PHOTO_PLACEHOLDER_TEXT.test(text)) continue;
    for (const t of descendantElements(p, 't')) {
      t.textContent = '';
      t.removeAttributeNS('http://www.w3.org/XML/1998/namespace', 'space');
      cleared += 1;
    }
  }
  return cleared;
}

function removeExistingImages(tc: Element): number {
  let removed = 0;
  for (const name of ['drawing', 'pict']) {
    for (const node of descendantElements(tc, name)) {
      node.parentNode?.removeChild(node);
      removed += 1;
    }
  }
  return removed;
}

/**
 * 把一张已经裁好比例的 PNG 无损嵌进照片格。
 * 只新增 media 部件 / 关系 / 单元格内的 drawing，其余 OPC 部件字节一致。
 */
export async function embedPhotoLossless(
  buffer: ArrayBuffer,
  request: PhotoEmbedRequest,
): Promise<PhotoEmbedOutcome> {
  const parsed = await parseDocx(buffer, 'photo-embed.docx');
  const table = parsed.tables.find((item) => item.index === request.tableIndex);
  const cell = table?.rows[request.row - 1]?.find(
    (item) => !item.continuation && item.col === request.col,
  );
  if (!table || !cell) throw new Error('找不到目标照片格，请重新体检后再试');

  const document = parsed.document;
  const body = descendantElements(document.documentElement, 'body')[0];
  if (!body) throw new Error('文档缺少 <w:body> 主体结构');

  const emu = computePhotoEmu(cellNetBoxTwips(parsed, request.tableIndex, request.row, request.col));
  const mediaPart = nextMediaPart(parsed.zip);
  parsed.zip.file(mediaPart, request.png);
  await ensurePngContentType(parsed.zip);
  const relationshipId = await appendImageRelationship(parsed.zip, mediaPart);

  const before = cell.text;
  const cleared = clearPhotoPlaceholderText(cell.tc);
  const replaced = removeExistingImages(cell.tc);

  const paragraphs = descendantElements(cell.tc, 'p');
  let target = paragraphs[0];
  if (!target) {
    target = createW(document, 'p');
    cell.tc.appendChild(target);
  }
  const run = createW(document, 'r');
  run.appendChild(
    buildDrawing(document, relationshipId, emu, nextDocPrId(document.documentElement)),
  );
  target.appendChild(run);

  const bytes = await rebuildDocx(parsed);
  const problems = await verifyPackage(bytes);
  if (problems.length > 0) {
    throw new Error(`照片贴入后包结构校验未通过：${problems.join('；')}`);
  }

  const applied: AppliedFix[] = [
    {
      code: 'PHOTO_MISSING',
      title: '证件照',
      coordinate: `Table ${request.tableIndex} · R${request.row}C${request.col}`,
      before: before || '（空）',
      after: `已贴入 5:7 证件照（${emu.cx} × ${emu.cy} EMU）`,
    },
  ];
  if (cleared > 0 || replaced > 0) {
    applied.push({
      code: 'PHOTO_PLACEHOLDER_CLEARED',
      title: '照片格占位文字',
      coordinate: `Table ${request.tableIndex} · R${request.row}C${request.col}`,
      before: '模板占位提示语',
      after: `已清空（占位文字 ${cleared} 处、旧图 ${replaced} 张）`,
    });
  }

  return { buffer: toArrayBuffer(bytes), mediaPart, relationshipId, emu, applied };
}

/** 供 UI 展示：照片格当前是否还留着占位文字。 */
export function hasPhotoPlaceholderText(text: string): boolean {
  return PHOTO_PLACEHOLDER_TEXT.test(text);
}

/** 预览用：把 ZIP 内的图片部件读成 Blob URL。 */
export async function readImagePartUrl(zip: JSZip, partPath: string): Promise<string | null> {
  const file = zip.file(partPath);
  if (!file) return null;
  const blob = await file.async('blob');
  return URL.createObjectURL(blob);
}
