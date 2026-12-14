/**
 * demoGenerator.ts — in-browser factory for legal OOXML demo forms.
 *
 * Every sample is a real `.docx` package (OPC parts + `word/document.xml`)
 * with genuine `<w:gridSpan>` / `<w:vMerge>` merges, so the engine is
 * exercised on the same structures Word and WPS produce.
 */
import JSZip from 'jszip';
import type { RawFile } from './batch';
import { DOCX_MIME } from './docxEngine';

/* ------------------------------------------------------------------ */
/* Specs                                                               */
/* ------------------------------------------------------------------ */

export interface DemoValues {
  name: string;
  gender: string;
  birth: string;
  ethnic: string;
  studentId: string;
  political: string;
  idCard: string;
  phone: string;
  college: string;
  /** 专业班级 / 行政班 — the class token of the naming template. */
  className: string;
  /** 入学时间 cell — the second year-month field. */
  enrollment: string;
  /** Paragraphs of the 申请理由 cell. */
  reason: string[];
  /** Paragraphs of the 主要事迹 cell. */
  deeds: string[];
  award: string;
  counselorOpinion: string;
}

export interface DemoSpec {
  fileName: string;
  title: string;
  values: DemoValues;
  dateFormat?: 'YYYY.MM' | 'YYYY年MM月';
  /** Fragment values across several `<w:r><w:t>` runs, like Word does. */
  splitRuns?: boolean;
  /** Extra font used by the 姓名 value cell (font-whitelist demo). */
  offenderFont?: string;
  pageBreak?: { kind: 'rendered' | 'manual'; target: 'reason' | 'deeds' | 'body' };
  /** Lock a long-text row to a fixed height that cannot fit its text. */
  clipRisk?: { target: 'reason' | 'deeds'; exactTwips: number };
  /**
   * 证件照格状态。默认 `ok`（已贴 5:7 一寸照）；`distorted` 拉成 1:1；
   * `missing` 连图片都没有，只剩「粘贴一寸免冠近照」提示语。
   */
  photo?: { mode: 'ok' | 'distorted' | 'missing' };
  /** Extra label/value rows appended below 获奖情况 — used by the v1.4 雷区样表. */
  extraRows?: { label: string; value: string }[];
}

export interface DemoSampleMeta {
  id: string;
  fileName: string;
  /** Short label for the UI list. */
  label: string;
  /** One-line description of what is wrong. */
  summary: string;
  issues: string[];
  spec: DemoSpec;
}

/* ------------------------------------------------------------------ */
/* ID card helper (GB 11643-1999)                                      */
/* ------------------------------------------------------------------ */

const ID_WEIGHTS = [7, 9, 10, 5, 8, 4, 2, 1, 6, 3, 7, 9, 10, 5, 8, 4, 2];
const ID_CHECK_CHARS = ['1', '0', 'X', '9', '8', '7', '6', '5', '4', '3', '2'];

/** Build a checksum-valid 18-digit ID. `seq` last digit decides the gender. */
export function makeIdCard(
  region: string,
  year: number,
  month: number,
  day: number,
  seq: number,
): string {
  const body =
    region +
    String(year) +
    String(month).padStart(2, '0') +
    String(day).padStart(2, '0') +
    String(seq).padStart(3, '0');
  let sum = 0;
  for (let i = 0; i < 17; i += 1) sum += Number.parseInt(body[i], 10) * ID_WEIGHTS[i];
  return body + ID_CHECK_CHARS[sum % 11];
}

/* ------------------------------------------------------------------ */
/* XML building blocks                                                 */
/* ------------------------------------------------------------------ */

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const R = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
const WP = 'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"';
const A = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"';
const PIC = 'xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"';

/** Relationship id of the embedded 证件照 image. */
const PHOTO_REL_ID = 'rId4';
const PHOTO_PART = 'word/media/image1.png';

/** A valid 1×1 PNG — the engine only ever inspects the drawing's EMU extent. */
const PHOTO_PNG = new Uint8Array([
  0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0x00, 0x00, 0x00, 0x0d, 0x49, 0x48, 0x44, 0x52,
  0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x01, 0x08, 0x06, 0x00, 0x00, 0x00, 0x1f, 0x15, 0xc4,
  0x89, 0x00, 0x00, 0x00, 0x0a, 0x49, 0x44, 0x41, 0x54, 0x78, 0x9c, 0x63, 0x00, 0x01, 0x00, 0x00,
  0x05, 0x00, 0x01, 0x0d, 0x0a, 0x2d, 0xb4, 0x00, 0x00, 0x00, 0x00, 0x49, 0x45, 0x4e, 0x44, 0xae,
  0x42, 0x60, 0x82,
]);

/** 5:7 一寸证件照（EMU）。 */
const PHOTO_CX = 1080000;
const PHOTO_CY = 1512000;

/** An inline picture run — the only shape the photo probe needs to recognise. */
function photoDrawing(distorted: boolean): string {
  const cx = distorted ? PHOTO_CY : PHOTO_CX;
  const cy = PHOTO_CY;
  return (
    `<w:drawing>` +
    `<wp:inline distT="0" distB="0" distL="0" distR="0">` +
    `<wp:extent cx="${cx}" cy="${cy}"/>` +
    `<wp:effectExtent l="0" t="0" r="0" b="0"/>` +
    `<wp:docPr id="1" name="证件照"/>` +
    `<wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr>` +
    `<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">` +
    `<pic:pic>` +
    `<pic:nvPicPr><pic:cNvPr id="1" name="photo.png"/><pic:cNvPicPr/></pic:nvPicPr>` +
    `<pic:blipFill><a:blip r:embed="${PHOTO_REL_ID}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>` +
    `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm>` +
    `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>` +
    `</pic:pic>` +
    `</a:graphicData></a:graphic>` +
    `</wp:inline>` +
    `</w:drawing>`
  );
}

function esc(value: string): string {
  return value
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

interface RunOptions {
  font?: string;
  size?: number;
  bold?: boolean;
  /** Emit the text as several runs, optionally separated by `<w:proofErr/>`. */
  split?: boolean;
  /** Prefix the run with a page-break marker. */
  breakMark?: 'rendered' | 'manual';
}

function rPr(font: string, size: number, bold: boolean): string {
  return (
    `<w:rPr><w:rFonts w:ascii="${esc(font)}" w:eastAsia="${esc(font)}" w:hAnsi="${esc(font)}" w:cs="${esc(font)}"/>` +
    (bold ? '<w:b/><w:bCs/>' : '') +
    `<w:sz w:val="${size}"/><w:szCs w:val="${size}"/></w:rPr>`
  );
}

function run(text: string, options: RunOptions = {}): string {
  const font = options.font ?? '宋体';
  const size = options.size ?? 21;
  const props = rPr(font, size, options.bold ?? false);
  const mark =
    options.breakMark === 'rendered'
      ? '<w:lastRenderedPageBreak/>'
      : options.breakMark === 'manual'
        ? '<w:br w:type="page"/>'
        : '';

  if (!options.split || text.length < 2) {
    return `<w:r>${props}${mark}<w:t xml:space="preserve">${esc(text)}</w:t></w:r>`;
  }

  // Word-like fragmentation: split in the middle and interleave proofErr.
  const cut = Math.ceil(text.length / 2);
  const head = text.slice(0, cut);
  const tail = text.slice(cut);
  return (
    `<w:r>${props}${mark}<w:t xml:space="preserve">${esc(head)}</w:t></w:r>` +
    `<w:proofErr w:type="spellStart"/>` +
    `<w:r>${props}<w:t xml:space="preserve">${esc(tail)}</w:t></w:r>` +
    `<w:proofErr w:type="spellEnd"/>`
  );
}

interface ParagraphOptions {
  align?: 'center' | 'left' | 'both';
  size?: number;
  bold?: boolean;
  font?: string;
  spacing?: { before?: number; after?: number; line?: number };
  indentFirstLine?: number;
}

function paragraph(runs: string, options: ParagraphOptions = {}): string {
  const spacing = options.spacing ?? { before: 0, after: 0, line: 280 };
  const pPr =
    `<w:pPr>` +
    `<w:spacing w:before="${spacing.before ?? 0}" w:after="${spacing.after ?? 0}" w:line="${spacing.line ?? 280}" w:lineRule="auto"/>` +
    (options.indentFirstLine ? `<w:ind w:firstLine="${options.indentFirstLine}"/>` : '') +
    `<w:jc w:val="${options.align ?? 'left'}"/>` +
    `<w:rPr>${rPr(options.font ?? '宋体', options.size ?? 21, options.bold ?? false).replace(/^<w:rPr>|<\/w:rPr>$/g, '')}</w:rPr>` +
    `</w:pPr>`;
  return `<w:p>${pPr}${runs}</w:p>`;
}

interface CellOptions {
  width: number;
  span?: number;
  vMerge?: 'restart' | 'continue';
  shade?: string;
  align?: 'center' | 'left' | 'both';
  valign?: 'center' | 'top';
}

function cell(paragraphs: string[], options: CellOptions): string {
  const tcPr =
    `<w:tcPr>` +
    `<w:tcW w:w="${options.width}" w:type="dxa"/>` +
    (options.span && options.span > 1 ? `<w:gridSpan w:val="${options.span}"/>` : '') +
    (options.vMerge === 'restart'
      ? '<w:vMerge w:val="restart"/>'
      : options.vMerge === 'continue'
        ? '<w:vMerge/>'
        : '') +
    (options.shade ? `<w:shd w:val="clear" w:color="auto" w:fill="${options.shade}"/>` : '') +
    `<w:vAlign w:val="${options.valign ?? 'center'}"/>` +
    `</w:tcPr>`;

  const body =
    paragraphs.length > 0
      ? paragraphs.join('')
      : paragraph('', { align: options.align ?? 'center' });

  return `<w:tc>${tcPr}${body}</w:tc>`;
}

function labelCell(text: string, width: number, options: CellOptions): string {
  return cell([paragraph(run(text, { bold: true, size: 21 }), { align: 'center' })], {
    ...options,
    width,
    shade: options.shade ?? 'F1F5F9',
  });
}

function valueCell(
  runs: string,
  width: number,
  options: CellOptions & { align?: 'center' | 'left' | 'both'; breakMark?: 'rendered' | 'manual' },
): string {
  return cell([paragraph(runs, { align: options.align ?? 'center' })], { ...options, width });
}

function row(cells: string[], height = 520, exact = false): string {
  const hRule = exact ? ' w:hRule="exact"' : '';
  return `<w:tr><w:trPr><w:cantSplit/><w:trHeight w:val="${height}"${hRule}/></w:trPr>${cells.join('')}</w:tr>`;
}

const BORDERS =
  '<w:tblBorders>' +
  '<w:top w:val="single" w:sz="6" w:space="0" w:color="0F172A"/>' +
  '<w:left w:val="single" w:sz="6" w:space="0" w:color="0F172A"/>' +
  '<w:bottom w:val="single" w:sz="6" w:space="0" w:color="0F172A"/>' +
  '<w:right w:val="single" w:sz="6" w:space="0" w:color="0F172A"/>' +
  '<w:insideH w:val="single" w:sz="4" w:space="0" w:color="64748B"/>' +
  '<w:insideV w:val="single" w:sz="4" w:space="0" w:color="64748B"/>' +
  '</w:tblBorders>';

function table(gridWidths: number[], rows: string[]): string {
  const grid = gridWidths.map((w) => `<w:gridCol w:w="${w}"/>`).join('');
  const total = gridWidths.reduce((sum, w) => sum + w, 0);
  return (
    `<w:tbl>` +
    `<w:tblPr>` +
    `<w:tblW w:w="${total}" w:type="dxa"/>` +
    `<w:jc w:val="center"/>` +
    BORDERS +
    `<w:tblLayout w:type="fixed"/>` +
    `<w:tblCellMar><w:top w:w="40" w:type="dxa"/><w:left w:w="60" w:type="dxa"/><w:bottom w:w="40" w:type="dxa"/><w:right w:w="60" w:type="dxa"/></w:tblCellMar>` +
    `</w:tblPr>` +
    `<w:tblGrid>${grid}</w:tblGrid>` +
    rows.join('') +
    `</w:tbl>`
  );
}

/* ------------------------------------------------------------------ */
/* Document body                                                       */
/* ------------------------------------------------------------------ */

const GRID_MAIN = [1000, 1350, 1050, 1400, 1100, 900, 650, 950, 600];
/** Single-line values are set one half-point smaller so numbers never wrap. */
const VALUE_SIZE = 20;
const GRID_OPINION = [1800, 2700, 1500, 3000];

function sumWidths(from: number, count: number): number {
  return GRID_MAIN.slice(from, from + count).reduce((sum, w) => sum + w, 0);
}

function buildDocumentXml(spec: DemoSpec): string {
  const v = spec.values;
  const split = spec.splitRuns ?? false;
  const offender = spec.offenderFont;

  const photoMode = spec.photo?.mode ?? 'ok';
  const photoCell = (mode: 'restart' | 'continue'): string => {
    if (mode === 'continue') {
      return cell([paragraph('', { align: 'center' })], {
        width: GRID_MAIN[8],
        vMerge: mode,
        shade: 'FFFFFF',
      });
    }
    const paragraphs =
      photoMode === 'missing'
        ? [paragraph(run('粘贴一寸免冠近照', { size: 18 }), { align: 'center' })]
        : [
            paragraph(run('一寸照片', { size: 18 }), { align: 'center' }),
            paragraph(run('（近期免冠）', { size: 16 }), { align: 'center' }),
          ];
    if (photoMode !== 'missing') {
      paragraphs.push(
        `<w:p><w:pPr><w:jc w:val="center"/></w:pPr>` +
          `<w:r>${rPr('宋体', 21, false)}${photoDrawing(photoMode === 'distorted')}</w:r>` +
          `</w:p>`,
      );
    }
    return cell(paragraphs, { width: GRID_MAIN[8], vMerge: 'restart', shade: 'FFFFFF' });
  };

  const reasonBreak = spec.pageBreak?.target === 'reason' ? spec.pageBreak.kind : undefined;
  const deedsBreak = spec.pageBreak?.target === 'deeds' ? spec.pageBreak.kind : undefined;
  const clipReason = spec.clipRisk?.target === 'reason';
  const clipDeeds = spec.clipRisk?.target === 'deeds';

  const reasonParagraphs = v.reason.map((text, index) =>
    paragraph(
      run(text, {
        size: 21,
        breakMark: index === 0 ? reasonBreak : undefined,
      }),
      { align: 'both', indentFirstLine: 420 },
    ),
  );

  const deedsParagraphs = v.deeds.map((text, index) =>
    paragraph(
      run(text, {
        size: 21,
        breakMark: index === 0 ? deedsBreak : undefined,
      }),
      { align: 'both', indentFirstLine: 420 },
    ),
  );

  const mainRows = [
    row([
      labelCell('姓名', GRID_MAIN[0], { width: GRID_MAIN[0] }),
      valueCell(run(v.name, { split, size: VALUE_SIZE, font: offender ?? '宋体' }), GRID_MAIN[1], {
        width: GRID_MAIN[1],
      }),
      labelCell('性别', GRID_MAIN[2], { width: GRID_MAIN[2] }),
      valueCell(run(v.gender, { split, size: VALUE_SIZE }), GRID_MAIN[3], { width: GRID_MAIN[3] }),
      labelCell('出生年月', GRID_MAIN[4], { width: GRID_MAIN[4] }),
      valueCell(run(v.birth, { split, size: VALUE_SIZE }), GRID_MAIN[5], { width: GRID_MAIN[5] }),
      labelCell('民族', GRID_MAIN[6], { width: GRID_MAIN[6] }),
      valueCell(run(v.ethnic, { split, size: VALUE_SIZE }), GRID_MAIN[7], { width: GRID_MAIN[7] }),
      photoCell('restart'),
    ]),
    row([
      labelCell('学号', GRID_MAIN[0], { width: GRID_MAIN[0] }),
      valueCell(run(v.studentId, { split, size: VALUE_SIZE }), GRID_MAIN[1], {
        width: GRID_MAIN[1],
      }),
      labelCell('政治面貌', GRID_MAIN[2], { width: GRID_MAIN[2] }),
      valueCell(run(v.political, { split, size: VALUE_SIZE }), GRID_MAIN[3], {
        width: GRID_MAIN[3],
      }),
      labelCell('身份证号', GRID_MAIN[4], { width: GRID_MAIN[4] }),
      valueCell(run(v.idCard, { split, size: VALUE_SIZE }), sumWidths(5, 3), {
        width: sumWidths(5, 3),
        span: 3,
      }),
      photoCell('continue'),
    ]),
    row([
      labelCell('联系电话', GRID_MAIN[0], { width: GRID_MAIN[0] }),
      valueCell(run(v.phone, { split, size: VALUE_SIZE }), sumWidths(1, 2), {
        width: sumWidths(1, 2),
        span: 2,
      }),
      labelCell('入学时间', GRID_MAIN[3], { width: GRID_MAIN[3] }),
      valueCell(run(v.enrollment, { split, size: VALUE_SIZE }), sumWidths(4, 4), {
        width: sumWidths(4, 4),
        span: 4,
      }),
      photoCell('continue'),
    ]),
    row([
      labelCell('所属学院', GRID_MAIN[0], { width: GRID_MAIN[0] }),
      valueCell(run(v.college, { size: VALUE_SIZE }), sumWidths(1, 3), {
        width: sumWidths(1, 3),
        span: 3,
      }),
      labelCell('班级', GRID_MAIN[4], { width: GRID_MAIN[4] }),
      valueCell(run(v.className, { size: VALUE_SIZE }), sumWidths(5, 4), {
        width: sumWidths(5, 4),
        span: 4,
      }),
    ]),
    row(
      [
        labelCell('申请理由', GRID_MAIN[0], { width: GRID_MAIN[0], valign: 'top' }),
        cell(reasonParagraphs, {
          width: sumWidths(1, 8),
          span: 8,
          valign: 'top',
          align: 'both',
        }),
      ],
      clipReason ? spec.clipRisk!.exactTwips : 1500,
      clipReason,
    ),
    row(
      [
        labelCell('主要事迹', GRID_MAIN[0], { width: GRID_MAIN[0], valign: 'top' }),
        cell(deedsParagraphs, {
          width: sumWidths(1, 8),
          span: 8,
          valign: 'top',
          align: 'both',
        }),
      ],
      clipDeeds ? spec.clipRisk!.exactTwips : 1500,
      clipDeeds,
    ),
    row([
      labelCell('获奖情况', GRID_MAIN[0], { width: GRID_MAIN[0] }),
      cell([paragraph(run(v.award), { align: 'both' })], {
        width: sumWidths(1, 8),
        span: 8,
        align: 'both',
      }),
    ]),
    ...(spec.extraRows ?? []).map((extra) =>
      row([
        labelCell(extra.label, GRID_MAIN[0], { width: GRID_MAIN[0] }),
        cell([paragraph(run(extra.value), { align: 'both' })], {
          width: sumWidths(1, 8),
          span: 8,
          align: 'both',
        }),
      ]),
    ),
  ];

  const opinionRows = [
    row([
      labelCell('辅导员意见', GRID_OPINION[0], { width: GRID_OPINION[0], valign: 'top' }),
      cell(
        [paragraph(run(v.counselorOpinion), { align: 'both', indentFirstLine: 420 })],
        { width: GRID_OPINION[1] + GRID_OPINION[2] + GRID_OPINION[3], span: 3, valign: 'top' },
      ),
    ], 1100),
    row([
      labelCell('辅导员签字', GRID_OPINION[0], { width: GRID_OPINION[0] }),
      valueCell('', GRID_OPINION[1], { width: GRID_OPINION[1] }),
      labelCell('日期', GRID_OPINION[2], { width: GRID_OPINION[2] }),
      valueCell('', GRID_OPINION[3], { width: GRID_OPINION[3] }),
    ]),
  ];

  const bodyBreak = spec.pageBreak?.target === 'body' ? spec.pageBreak.kind : undefined;

  const body = [
    paragraph(run(spec.title, { bold: true, size: 32 }), {
      align: 'center',
      spacing: { before: 0, after: 120, line: 320 },
    }),
    paragraph(
      run(`填表说明：请用黑色签字笔或宋体小四号字如实填写，日期统一使用 ${spec.dateFormat ?? 'YYYY.MM'} 格式。`, {
        size: 18,
      }),
      { align: 'left', spacing: { before: 0, after: 160, line: 260 } },
    ),
    table(GRID_MAIN, mainRows),
    paragraph(
      run(
        bodyBreak
          ? '注：本表一式两份，辅导员与院系各留存一份。'
          : '注：本表一式两份，辅导员与院系各留存一份。',
        { size: 18, breakMark: bodyBreak },
      ),
      { align: 'left', spacing: { before: 160, after: 160, line: 260 } },
    ),
    table(GRID_OPINION, opinionRows),
    paragraph(run('申请人承诺：以上内容真实有效。', { size: 18 }), {
      align: 'left',
      spacing: { before: 160, after: 0, line: 260 },
    }),
    '<w:sectPr>' +
      '<w:pgSz w:w="11906" w:h="16838"/>' +
      '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="851" w:footer="992" w:gutter="0"/>' +
      '<w:cols w:space="425"/>' +
      '<w:docGrid w:type="lines" w:linePitch="312"/>' +
      '</w:sectPr>',
  ].join('');

  return (
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n` +
    `<w:document ${W} ${R} ${WP} ${A} ${PIC}><w:body>${body}</w:body></w:document>`
  );
}

/* ------------------------------------------------------------------ */
/* Static package parts                                                */
/* ------------------------------------------------------------------ */

const CONTENT_TYPES = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="png" ContentType="image/png"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
  <Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>
  <Override PartName="/word/fontTable.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.fontTable+xml"/>
  <Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
  <Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>
</Types>`;

const ROOT_RELS = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>
</Relationships>`;

const DOCUMENT_RELS = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/fontTable" Target="fontTable.xml"/>
  <Relationship Id="${PHOTO_REL_ID}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image1.png"/>
</Relationships>`;

const STYLES = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles ${W}>
  <w:docDefaults>
    <w:rPrDefault>
      <w:rPr>
        <w:rFonts w:ascii="Times New Roman" w:eastAsia="宋体" w:hAnsi="Times New Roman" w:cs="Times New Roman"/>
        <w:sz w:val="21"/>
        <w:szCs w:val="21"/>
        <w:lang w:val="en-US" w:eastAsia="zh-CN"/>
      </w:rPr>
    </w:rPrDefault>
    <w:pPrDefault>
      <w:pPr><w:spacing w:after="0" w:line="280" w:lineRule="auto"/></w:pPr>
    </w:pPrDefault>
  </w:docDefaults>
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal">
    <w:name w:val="Normal"/>
    <w:qFormat/>
  </w:style>
  <w:style w:type="table" w:default="1" w:styleId="TableNormal">
    <w:name w:val="Normal Table"/>
    <w:tblPr>
      <w:tblInd w:w="0" w:type="dxa"/>
      <w:tblCellMar>
        <w:top w:w="0" w:type="dxa"/>
        <w:left w:w="108" w:type="dxa"/>
        <w:bottom w:w="0" w:type="dxa"/>
        <w:right w:w="108" w:type="dxa"/>
      </w:tblCellMar>
    </w:tblPr>
  </w:style>
</w:styles>`;

const SETTINGS = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:settings ${W}>
  <w:zoom w:percent="100"/>
  <w:defaultTabStop w:val="420"/>
  <w:characterSpacingControl w:val="compressPunctuation"/>
  <w:compat>
    <w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/>
  </w:compat>
</w:settings>`;

const FONT_TABLE = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:fonts ${W}>
  <w:font w:name="宋体">
    <w:altName w:val="SimSun"/>
    <w:charset w:val="86"/>
    <w:family w:val="auto"/>
    <w:pitch w:val="variable"/>
  </w:font>
  <w:font w:name="Times New Roman">
    <w:charset w:val="00"/>
    <w:family w:val="roman"/>
    <w:pitch w:val="variable"/>
  </w:font>
  <w:font w:name="仿宋">
    <w:altName w:val="FangSong"/>
    <w:charset w:val="86"/>
    <w:family w:val="auto"/>
    <w:pitch w:val="variable"/>
  </w:font>
  <w:font w:name="黑体">
    <w:altName w:val="SimHei"/>
    <w:charset w:val="86"/>
    <w:family w:val="auto"/>
    <w:pitch w:val="variable"/>
  </w:font>
</w:fonts>`;

function coreProps(title: string): string {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
  <dc:title>${esc(title)}</dc:title>
  <dc:creator/>
  <cp:lastModifiedBy/>
  <dcterms:created xsi:type="dcterms:W3CDTF">2026-09-01T08:00:00Z</dcterms:created>
  <dcterms:modified xsi:type="dcterms:W3CDTF">2026-09-01T08:00:00Z</dcterms:modified>
</cp:coreProperties>`;
}

const APP_PROPS = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">
  <Application>UniForm · 格度</Application>
  <Company>UniForm Demo Factory</Company>
</Properties>`;

/* ------------------------------------------------------------------ */
/* Package assembly                                                    */
/* ------------------------------------------------------------------ */

export async function buildDemoDocx(spec: DemoSpec): Promise<Uint8Array> {
  const zip = new JSZip();
  zip.file('[Content_Types].xml', CONTENT_TYPES);
  zip.file('_rels/.rels', ROOT_RELS);
  zip.file('docProps/core.xml', coreProps(spec.title));
  zip.file('docProps/app.xml', APP_PROPS);
  zip.file('word/document.xml', buildDocumentXml(spec));
  zip.file('word/_rels/document.xml.rels', DOCUMENT_RELS);
  zip.file('word/styles.xml', STYLES);
  zip.file('word/settings.xml', SETTINGS);
  zip.file('word/fontTable.xml', FONT_TABLE);
  zip.file(PHOTO_PART, PHOTO_PNG);

  return zip.generateAsync({
    type: 'uint8array',
    compression: 'DEFLATE',
    compressionOptions: { level: 6 },
    mimeType: DOCX_MIME,
  });
}

/* ------------------------------------------------------------------ */
/* The seven demo samples                                              */
/* ------------------------------------------------------------------ */

const LONG_REASON = [
  '本人自入学以来始终把专业学习放在首位，连续两学年学业成绩排名专业前 5%，先后通过大学英语六级与全国计算机等级考试三级，并在《管理科学学报》本科生专栏发表论文一篇。',
  '在班级工作中担任学习委员，协助辅导员完成学业预警与学习帮扶，累计组织期末复习分享会 12 场，覆盖同学 160 余人次，班级平均绩点较上一学年提升 0.21。',
  '科研方面，作为第二主持人参与校级大学生创新训练项目《县域数字治理的协同机制研究》，已完成 3 个乡镇的实地调研与 420 份问卷回收，项目中期考核获评优秀。',
];

/**
 * 批审演示去噪校准：普通正常同学各自独立表述，**不再共用同一段套话**。
 *
 * 此前 7 份样表全部复用 `LONG_REASON`，跨文件查重会误报 15 对雷同；
 * 现在只有 `周予安` 刻意抄袭 `林清扬`（演示雷同预警），其余各写各的。
 */
const REASON_LU_ZHIXING = [
  '进入大学后我把重心放在算法与系统能力的训练上，程序设计课程设计获评优秀，独立完成了基于 Spark 的校园一卡通消费数据清洗与可视化分析系统。',
  '担任学院 ACM 集训队副队长，协助组织每周两次的算法专题训练与新生入门讲座，队伍在省赛中获得银奖，团队代码仓库累计提交 1800 余次。',
  '课余时间在学院实验中心担任助研，参与国家自然科学基金面上项目的分布式存储子课题，完成了 2 篇会议论文的实验复现与图表整理工作。',
];

const REASON_ZHOU_YUAN = [
  '本人自入学以来始终把专业学习放在首位，连续两学年学业成绩排名专业前 5%，先后通过大学英语六级与全国计算机等级考试三级，并在《管理科学学报》本科生专栏发表论文一篇。',
  '在班级工作中担任学习委员，协助辅导员完成学业预警与学习帮扶，累计组织期末复习分享会 12 场，覆盖同学 160 余人次，班级平均绩点较上一学年提升 0.21。',
  '科研方面，作为第二主持人参与校级大学生创新训练项目《县域数字治理的协同机制研究》，已完成 3 个乡镇的实地调研与 420 份问卷回收，项目中期考核获评优秀。',
  '此外我还利用寒暑假参与了家乡所在街道办事处的便民服务窗口志愿引导工作，累计服务 36 小时。',
];

const REASON_SHEN_YANZHOU = [
  '大二起我转入电子信息工程专业学习，补修了信号与系统、数字信号处理两门核心课程，成绩分别达到 91 分与 88 分，专业排名由年级中游提升至前 15%。',
  '作为项目负责人完成了基于 STM32 的智能农业环境监测装置设计与田间测试，作品在学院科技文化节获一等奖，相关代码已整理为开源仓库。',
  '在校期间连续两个学期担任实验室开放日讲解员，协助 40 余名低年级同学完成基础焊接与示波器使用训练。',
];

const REASON_XU_TINGLAN = [
  '我的专业方向是新闻传播学，三年来累计在省级以上媒体发表深度报道 11 篇，其中 2 篇获中国高校校报好新闻奖，另有 3 篇被地方党报转载。',
  '担任学院记者团团长期间，带领 24 名成员完成校运动会、毕业典礼等大型活动报道 30 余场，运营的院媒公众号一年内新增关注 1.2 万。',
  '2025 年暑期参与县级融媒体中心实习，独立完成 6 个乡镇的产业振兴主题采访，形成 4 万字调研报告并获优秀实习生称号。',
];

const REASON_GU_XINGYE = [
  '数学专业的基础课难度较大，我坚持每天在图书馆完成 3 小时以上的习题训练，数学分析与高等代数两门课程均取得 95 分以上成绩。',
  '参加全国大学生数学建模竞赛获得省级一等奖，担任队长负责建模与论文撰写，赛后将模型整理为可复用的 Python 工具包分享给学弟学妹。',
  '连续三学期担任高等数学课程助教，累计答疑 200 余人次，批改作业 3000 余份，教学评价位于学院助教前列。',
];

const LONG_DEEDS = [
  '2024 年 10 月带队参加全国大学生市场调查与分析大赛，获省级一等奖并晋级全国总决赛，最终取得国家级三等奖。',
  '2025 年暑期参加“三下乡”社会实践活动，在贵州黔东南开展为期 21 天的乡村教育帮扶，团队事迹被当地媒体报道，获校级优秀实践团队称号。',
];

const SHORT_REASON = ['学习努力，成绩优良。'];

const COUNSELOR_OPINION =
  '该生思想积极向上，学习成绩优异，担任学生干部期间工作认真负责，同意推荐其申请国家奖学金。';

function baseValues(overrides: Partial<DemoValues> = {}): DemoValues {
  return {
    name: '林清扬',
    gender: '女',
    birth: '2005.03',
    ethnic: '汉族',
    studentId: '2024010101',
    political: '共青团员',
    idCard: makeIdCard('330106', 2005, 3, 15, 42),
    phone: '13905718842',
    college: '公共管理学院',
    className: '公共管理2401班',
    enrollment: '2024.09',
    reason: LONG_REASON,
    deeds: LONG_DEEDS,
    award: '2024—2025 学年校级一等奖学金、优秀学生干部',
    counselorOpinion: COUNSELOR_OPINION,
    ...overrides,
  };
}

const FORM_TITLE = '××大学 2025—2026 学年国家奖学金申请表';

export const DEMO_SAMPLES: DemoSampleMeta[] = [
  {
    id: 'compliant',
    fileName: '2024010101-林清扬-国家奖学金申请表.docx',
    label: '标准合规样表',
    summary: '全部字段与排版均符合规范，可直接报送。',
    issues: [],
    spec: {
      fileName: '2024010101-林清扬-国家奖学金申请表.docx',
      title: FORM_TITLE,
      values: baseValues(),
      splitRuns: true,
    },
  },
  {
    id: 'naming-ethnic',
    fileName: '新建 Word 文档.docx',
    label: '命名 + 民族 + 政治面貌 + 出生年月',
    summary: '文件名未按规范命名；民族只写“汉”；政治面貌写“团员”；出生年月用斜杠且多写了日“2005/9/15”。',
    issues: ['文件命名', '民族缺“族”字', '政治面貌简称', '出生年月格式'],
    spec: {
      fileName: '新建 Word 文档.docx',
      title: FORM_TITLE,
      dateFormat: 'YYYY年MM月',
      values: baseValues({
        name: '陆知行',
        gender: '男',
        birth: '2005/9/15',
        enrollment: '2024年09月',
        ethnic: '汉',
        studentId: '2024010102',
        political: '团员',
        idCard: makeIdCard('110108', 2005, 9, 15, 131),
        phone: '13711223344',
        college: '计算机科学与技术学院',
        className: '计算机科学与技术2402班',
        reason: REASON_LU_ZHIXING,
      }),
      splitRuns: true,
    },
  },
  {
    id: 'gender-conflict',
    fileName: '2024010103-周予安-国家奖学金申请表.docx',
    label: '身份证性别矛盾 + 手机号缺位',
    summary: '身份证第 17 位推算为男，与表内“女”矛盾；手机号只有 10 位；出生年月写成“2005-03-12”。',
    issues: ['性别与身份证矛盾', '手机号缺位', '出生年月格式'],
    spec: {
      fileName: '2024010103-周予安-国家奖学金申请表.docx',
      title: FORM_TITLE,
      values: baseValues({
        name: '周予安',
        gender: '女',
        birth: '2005-03-12',
        ethnic: '满族',
        studentId: '2024010103',
        political: '中共党员',
        idCard: makeIdCard('310104', 2005, 3, 15, 217),
        phone: '1381234567',
        college: '经济学院',
        className: '经济学2401班',
        // 刻意保留的高雷同抄袭样本：整段照搬林清扬的申请理由。
        reason: REASON_ZHOU_YUAN,
      }),
    },
  },
  {
    id: 'birth-conflict',
    fileName: '2024010104-陈知夏-评优评先申请表.docx',
    label: '身份证年月矛盾 + 申请理由过短',
    summary: '身份证推算年月为 2004.11，与表内“2005.03”矛盾；民族只写“回”；申请理由不足 30 字。',
    issues: ['出生年月与身份证矛盾', '民族缺“族”字', '申请理由过短'],
    spec: {
      fileName: '2024010104-陈知夏-评优评先申请表.docx',
      title: '××大学 2025—2026 学年评优评先申请表',
      values: baseValues({
        name: '陈知夏',
        gender: '女',
        birth: '2005.03',
        ethnic: '回',
        studentId: '2024010104',
        political: '群众',
        idCard: makeIdCard('440106', 2004, 11, 8, 62),
        phone: '13600112233',
        college: '外国语学院',
        className: '英语2403班',
        reason: SHORT_REASON,
      }),
      splitRuns: true,
    },
  },
  {
    id: 'pagination-font',
    fileName: '2024010105-沈砚舟-国家奖学金申请表.docx',
    label: '串页标记 + 异常字体',
    summary: '申请理由单元格内含分页标记（疑似串页）；姓名单元格使用微软雅黑；政治面貌写“预备党员”。',
    issues: ['表格跨页串页', '白名单外字体', '政治面貌简称'],
    spec: {
      fileName: '2024010105-沈砚舟-国家奖学金申请表.docx',
      title: FORM_TITLE,
      values: baseValues({
        name: '沈砚舟',
        gender: '男',
        birth: '2004.12',
        ethnic: '汉族',
        studentId: '2024010105',
        political: '预备党员',
        idCard: makeIdCard('320102', 2004, 12, 20, 153),
        phone: '13512345678',
        college: '电子科学与工程学院',
        className: '电子信息2401班',
        reason: REASON_SHEN_YANZHOU,
      }),
      offenderFont: '微软雅黑',
      pageBreak: { kind: 'rendered', target: 'reason' },
    },
  },
  {
    id: 'manual-break',
    fileName: '2024010106-许听澜-国家奖学金申请表.docx',
    label: '表格内手动分页符 + 手机号缺位',
    summary: '主要事迹单元格内插入手动分页符；手机号缺位；民族只写“维吾尔”；出生年月写成“2005.3”。',
    issues: ['表格内手动分页符', '手机号缺位', '民族缺“族”字', '出生年月格式'],
    spec: {
      fileName: '2024010106-许听澜-国家奖学金申请表.docx',
      title: FORM_TITLE,
      values: baseValues({
        name: '许听澜',
        gender: '女',
        birth: '2005.3',
        ethnic: '维吾尔',
        studentId: '2024010106',
        political: '共青团员',
        idCard: makeIdCard('650102', 2005, 3, 2, 84),
        phone: '1351234567',
        college: '新闻与传播学院',
        className: '新闻学2402班',
        reason: REASON_XU_TINGLAN,
      }),
      pageBreak: { kind: 'manual', target: 'deeds' },
    },
  },
  {
    id: 'enrollment-clip',
    fileName: '2024010107-顾星野-国家奖学金申请表.docx',
    label: '入学时间多写日期 + 固定行高裁切',
    summary:
      '入学时间写成“2024年9月1日”，表格仅要求年月；申请理由行被锁定为 24 pt 固定行高，长文本会被裁切。',
    issues: ['入学时间多写日期', '固定行高裁切风险'],
    spec: {
      fileName: '2024010107-顾星野-国家奖学金申请表.docx',
      title: FORM_TITLE,
      values: baseValues({
        name: '顾星野',
        gender: '男',
        birth: '2005.03',
        ethnic: '汉族',
        studentId: '2024010107',
        political: '共青团员',
        idCard: makeIdCard('330106', 2005, 3, 15, 131),
        phone: '13712345678',
        college: '数学科学学院',
        className: '数学与应用数学2401班',
        enrollment: '2024年9月1日',
        reason: REASON_GU_XINGYE,
      }),
      clipRisk: { target: 'reason', exactTwips: 480 },
    },
  },
];

export interface GeneratedSample {
  meta: DemoSampleMeta;
  fileName: string;
  bytes: Uint8Array;
}

/* ------------------------------------------------------------------ */
/* v1.4 · 隐形雷区演示样表                                              */
/* ------------------------------------------------------------------ */

/**
 * 覆盖「占位废话 + 证件照缺失/变形 + 未勾选 □ 框」的典型样本。
 *
 * 独立于 `DEMO_SAMPLES`，避免改动既有 7 份样表的契约。
 */
export const V14_DEMO_SAMPLES: DemoSampleMeta[] = [
  {
    id: 'v14-hidden-traps',
    fileName: '2024010108-苏念安-家庭经济困难认定表.docx',
    label: '占位废话 + 证件照拉扁 + 勾选框没勾',
    summary:
      '获奖情况还留着「（此处简述获奖情况）」；证件照被拉成 1:1；困难类型三个方框一个都没勾。',
    issues: ['模板占位废话', '证件照比例变形', '勾选框未勾选'],
    spec: {
      fileName: '2024010108-苏念安-家庭经济困难认定表.docx',
      title: '××大学 2025—2026 学年家庭经济困难认定表',
      values: baseValues({
        name: '苏念安',
        gender: '女',
        studentId: '2024010108',
        idCard: makeIdCard('330106', 2005, 3, 15, 42),
        college: '公共管理学院',
        className: '公共管理2401班',
        award: '2024—2025 学年校级三等奖（此处简述获奖情况，如：2024—2025 学年校级一等奖学金）',
      }),
      photo: { mode: 'distorted' },
      extraRows: [
        { label: '家庭经济困难类型', value: '□特别困难 □一般困难 □不困难' },
      ],
    },
  },
  {
    id: 'v14-photo-missing',
    fileName: '2024010109-江屿白-家庭经济困难认定表.docx',
    label: '证件照没贴 + 占位符 XXX',
    summary: '照片格只剩「粘贴一寸免冠近照」；班级栏还留着 XXX 占位符。',
    issues: ['证件照缺失', '模板占位废话'],
    spec: {
      fileName: '2024010109-江屿白-家庭经济困难认定表.docx',
      title: '××大学 2025—2026 学年家庭经济困难认定表',
      values: baseValues({
        name: '江屿白',
        gender: '男',
        studentId: '2024010109',
        idCard: makeIdCard('110108', 2005, 3, 15, 131),
        college: '公共管理学院',
        className: 'XXX',
      }),
      photo: { mode: 'missing' },
      extraRows: [
        { label: '家庭经济困难类型', value: '□特别困难 □一般困难' },
      ],
    },
  },
];

export async function generateV14DemoSample(index: number): Promise<GeneratedSample> {
  const meta = V14_DEMO_SAMPLES[index];
  if (!meta) throw new Error(`v1.4 演示样表不存在：#${index}`);
  const bytes = await buildDemoDocx(meta.spec);
  return { meta, fileName: meta.fileName, bytes };
}

export async function generateAllV14DemoSamples(): Promise<GeneratedSample[]> {
  return Promise.all(V14_DEMO_SAMPLES.map((_, index) => generateV14DemoSample(index)));
}

export async function generateDemoSample(index: number): Promise<GeneratedSample> {
  const meta = DEMO_SAMPLES[index];
  if (!meta) throw new Error(`演示样表不存在：#${index}`);
  const bytes = await buildDemoDocx(meta.spec);
  return { meta, fileName: meta.fileName, bytes };
}

export async function generateAllDemoSamples(): Promise<GeneratedSample[]> {
  return Promise.all(DEMO_SAMPLES.map((_, index) => generateDemoSample(index)));
}

const CLASS_DEMO_SUBMISSIONS = [
  { studentId: '2024010101', name: '林清扬', deeds: [LONG_DEEDS[0]] },
  {
    studentId: '2024010102', name: '陆知行', fileName: '新建 Word 文档.docx',
    gender: '男', ethnic: '汉', birth: '2005/9/15',
    idCard: makeIdCard('110108', 2005, 9, 15, 131), phone: '13711223344',
    reason: REASON_LU_ZHIXING,
    deeds: ['带领队员分析校园一卡通消费记录，为食堂调整午间窗口开放时间提供了数据依据。'],
  },
  {
    studentId: '2024010103', name: '周予安', ethnic: '满族', birth: '2005.06',
    idCard: makeIdCard('310104', 2005, 6, 12, 218), phone: '13812345678',
    reason: [
      '在公共政策分析课上，我选择社区图书馆的开放时间作为研究题目。连续八周记录读者到馆时间后，我发现许多双职工家庭只能在闭馆前赶到，孩子很难有机会参加阅读活动。',
      '我和馆员商量试行周三晚间开放，招募了十二名志愿者轮班，并用借阅记录评估试点效果。期末提交的评估报告获得课程最高分，馆方也决定长期保留这个时段。',
    ],
    deeds: ['主持社区亲子共读活动十六场，为三所小学整理分年级的课外阅读书单。'],
  },
  {
    studentId: '2024010104', name: '陈思远', fileName: '新建 Word 文档 (2).docx',
    gender: '男', ethnic: '回', birth: '2004/11/8',
    idCard: makeIdCard('440106', 2004, 11, 8, 63), phone: '13600112233',
    reason: [
      '本学年我在统计学和城市管理两门课上都取得了九十分以上的成绩。为了弄清早高峰校门口公交车排队过长的原因，我和同伴分站点记录乘客上下车人数，绘制了沿线客流变化图。',
      '我们把课程中学到的抽样方法用于出行调查，走访附近四个小区，结合居民意见向公交公司提出区间车方案。方案试行后，学生平均候车时间缩短了六分钟。',
    ],
    deeds: ['负责校学生会出行调研小组，编制新校区公交换乘指南并组织迎新期间的站点引导。'],
  },
  {
    studentId: '2024010105', name: '唐小禾', birth: '2005.08',
    idCard: makeIdCard('320102', 2005, 5, 20, 152), phone: '13512345678',
    reason: [
      '我在街道实习时负责接待前来办理养老待遇认证的居民。几次遇到老人因看不清手机上的提示而反复往返，我便把办理步骤画成大字版流程图，请不同年龄的居民试用后逐页修改。',
      '围绕老年人使用线上政务服务的困难，我访谈了二十位独居老人，梳理出适合保留人工窗口的事项。调研成果在学院的社会保障案例竞赛中获一等奖。',
    ],
    deeds: ['在社区开设手机操作小课堂，培训志愿者上门帮助行动不便的居民办理业务。'],
  },
  {
    studentId: '2024010106', name: '王雨欣', birth: '2005.02',
    idCard: makeIdCard('650102', 2005, 2, 2, 84), phone: '13900112233',
    reason: [],
    deeds: ['发起宿舍旧物交换活动，联合后勤部门为毕业生设置教材回收点，累计回收教材六百余册。'],
  },
  { studentId: '2024010107', name: '李明轩', damaged: true },
];

/** 全班花名册，含缺交的赵文博，供模拟包与名单 OCR 复用。 */
export const CLASS_DEMO_ROSTER: string = [...CLASS_DEMO_SUBMISSIONS, { studentId: '2024010108', name: '赵文博' }]
  .map(({ studentId, name }) => `${studentId} ${name}`)
  .join('\n');

export async function generateClassDemo(scenario: 'standard' | 'perspective' = 'standard'): Promise<{ files: RawFile[]; roster: string }> {
  const files = await Promise.all(CLASS_DEMO_SUBMISSIONS.map(async ({ fileName, damaged, ...student }) => {
    const name = fileName ?? `${student.studentId}-${student.name}-国家奖学金申请表.docx`;
    const values = baseValues(student);
    if (scenario === 'perspective') {
      values.college = student.name === '陆知行' ? '机电学院' : '机电工程学院';
      values.className = '机械工程2401班';
      if (student.name === '周予安') {
        values.reason = [LONG_REASON[0], LONG_REASON[1].replace('学习委员', '班长'), LONG_REASON[2], '我还参与了校内设备维护志愿服务。'];
      }
    }
    // 文件头不含 ZIP 魔数，仍可从规范文件名对账。
    const bytes = damaged ? new Uint8Array(40) : await buildDemoDocx({
      fileName: name, title: FORM_TITLE, values, splitRuns: true,
    });
    return { name, bytes };
  }));
  if (scenario === 'perspective') files.push({ name: '~$陆知行-奖学金申请表.docx', bytes: new Uint8Array() });
  return { files, roster: CLASS_DEMO_ROSTER };
}

/* ------------------------------------------------------------------ */
/* v1.5.1 · 综合深度雷区 + 盲审泄密演示样表                             */
/* ------------------------------------------------------------------ */

const COMMENTS_TYPE =
  'application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml';
const HEADER_TYPE =
  'application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml';

/** `<w:sym w:font="Wingdings 2">` 勾选框（未选 00A3，已选 0052）。 */
function symCheckboxRun(char: string, label: string): string {
  const props = rPr('宋体', 21, false);
  return (
    `<w:r>${props}<w:sym w:font="Wingdings 2" w:char="${char}"/></w:r>` +
    `<w:r>${props}<w:t xml:space="preserve">${esc(label)}</w:t></w:r>`
  );
}

/** 红字填表说明。 */
function redHintRun(text: string): string {
  return (
    `<w:r><w:rPr><w:rFonts w:ascii="宋体" w:eastAsia="宋体" w:hAnsi="宋体" w:cs="宋体"/>` +
    `<w:color w:val="FF0000"/><w:sz w:val="18"/><w:szCs w:val="18"/></w:rPr>` +
    `<w:t xml:space="preserve">${esc(text)}</w:t></w:r>`
  );
}

async function buildPackage(parts: Record<string, string | Uint8Array>): Promise<Uint8Array> {
  const zip = new JSZip();
  for (const [name, content] of Object.entries(parts)) zip.file(name, content);
  return zip.generateAsync({
    type: 'uint8array',
    compression: 'DEFLATE',
    compressionOptions: { level: 6 },
    mimeType: DOCX_MIME,
  });
}

const SECT_PR =
  '<w:sectPr>' +
  '<w:pgSz w:w="11906" w:h="16838"/>' +
  '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="851" w:footer="992" w:gutter="0"/>' +
  '<w:cols w:space="425"/>' +
  '<w:docGrid w:type="lines" w:linePitch="312"/>' +
  '</w:sectPr>';

function wrapDocument(body: string): string {
  return (
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n` +
    `<w:document ${W} ${R} ${WP} ${A} ${PIC}><w:body>${body}</w:body></w:document>`
  );
}

function contentTypesWith(extraOverrides: string): string {
  return CONTENT_TYPES.replace('</Types>', `  ${extraOverrides}\n</Types>`);
}

function documentRelsWith(extraRelationships: string): string {
  return DOCUMENT_RELS.replace('</Relationships>', `  ${extraRelationships}\n</Relationships>`);
}

/** 样表 A：综合深度雷区（符号勾选框 / 文末空行 / 修订 / 批注 / 红字 / 断档 / 预算加总）。 */
async function buildV151DeepDocx(): Promise<Uint8Array> {
  const grid = [1400, 2200, 1400, 2200];
  const span3 = grid[1] + grid[2] + grid[3];

  const mainRows = [
    row([
      labelCell('姓名', grid[0], { width: grid[0] }),
      valueCell(run('裴知微', { size: VALUE_SIZE }), grid[1], { width: grid[1] }),
      labelCell('学号', grid[2], { width: grid[2] }),
      valueCell(run('2024010110', { size: VALUE_SIZE }), grid[3], { width: grid[3] }),
    ]),
    row([
      labelCell('联系电话', grid[0], { width: grid[0] }),
      valueCell(run('13905718842', { size: VALUE_SIZE }), grid[1], { width: grid[1] }),
      labelCell('身份证号', grid[2], { width: grid[2] }),
      valueCell(run(makeIdCard('330106', 2005, 3, 15, 42), { size: VALUE_SIZE }), grid[3], {
        width: grid[3],
      }),
    ]),
    row(
      [
        labelCell('申请理由', grid[0], { width: grid[0], valign: 'top' }),
        cell([paragraph(run(LONG_REASON.join('')), { align: 'both', indentFirstLine: 420 })], {
          width: span3,
          span: 3,
          valign: 'top',
          align: 'both',
        }),
      ],
      1500,
    ),
    row([
      labelCell('申请类型', grid[0], { width: grid[0] }),
      cell(
        [
          paragraph(
            symCheckboxRun('00A3', '博士') + symCheckboxRun('00A3', '硕士'),
            { align: 'left' },
          ),
        ],
        { width: span3, span: 3, align: 'left' },
      ),
    ]),
  ];

  const resumeGrid = [1800, 3000, 2400];
  const resumeRows = [
    row([
      labelCell('起止时间', resumeGrid[0], { width: resumeGrid[0] }),
      labelCell('学校或单位', resumeGrid[1], { width: resumeGrid[1] }),
      labelCell('职务', resumeGrid[2], { width: resumeGrid[2] }),
    ]),
    row([
      valueCell(run('2023.09-2024.01'), resumeGrid[0], { width: resumeGrid[0] }),
      valueCell(run('公共管理学院'), resumeGrid[1], { width: resumeGrid[1] }),
      valueCell(run('学习委员'), resumeGrid[2], { width: resumeGrid[2] }),
    ]),
    row([
      valueCell(run('2024.08-2025.01'), resumeGrid[0], { width: resumeGrid[0] }),
      valueCell(run('公共管理学院'), resumeGrid[1], { width: resumeGrid[1] }),
      valueCell('', resumeGrid[2], { width: resumeGrid[2] }),
    ]),
  ];

  const budgetGrid = [4000, 3200];
  const budgetRows = [
    row([
      labelCell('项目名称', budgetGrid[0], { width: budgetGrid[0] }),
      labelCell('金额', budgetGrid[1], { width: budgetGrid[1] }),
    ]),
    row([
      valueCell(run('调研差旅'), budgetGrid[0], { width: budgetGrid[0] }),
      valueCell(run('2000'), budgetGrid[1], { width: budgetGrid[1] }),
    ]),
    row([
      valueCell(run('问卷印刷'), budgetGrid[0], { width: budgetGrid[0] }),
      valueCell(run('500'), budgetGrid[1], { width: budgetGrid[1] }),
    ]),
    row([
      valueCell(run('数据处理'), budgetGrid[0], { width: budgetGrid[0] }),
      valueCell(run('800'), budgetGrid[1], { width: budgetGrid[1] }),
    ]),
    row([
      labelCell('合计', budgetGrid[0], { width: budgetGrid[0] }),
      valueCell(run('3000'), budgetGrid[1], { width: budgetGrid[1] }),
    ]),
  ];

  const revisionParagraph =
    '<w:p><w:pPr><w:spacing w:before="160" w:after="0" w:line="260" w:lineRule="auto"/></w:pPr>' +
    `<w:r>${rPr('宋体', 21, false)}<w:t xml:space="preserve">本人承诺：</w:t></w:r>` +
    '<w:ins w:id="10" w:author="裴知微" w:date="2026-09-01T08:00:00Z">' +
    `<w:r>${rPr('宋体', 21, false)}<w:t xml:space="preserve">以上情况属实</w:t></w:r>` +
    '</w:ins>' +
    '<w:del w:id="11" w:author="裴知微" w:date="2026-09-01T08:00:00Z">' +
    `<w:r>${rPr('宋体', 21, false)}<w:delText xml:space="preserve">旧的承诺内容</w:delText></w:r>` +
    '</w:del>' +
    '</w:p>';

  const commentedParagraph =
    '<w:p><w:pPr><w:spacing w:before="120" w:after="0" w:line="260" w:lineRule="auto"/></w:pPr>' +
    '<w:commentRangeStart w:id="1"/>' +
    `<w:r>${rPr('宋体', 18, false)}<w:t xml:space="preserve">注：本表一式两份。</w:t></w:r>` +
    '<w:commentRangeEnd w:id="1"/>' +
    `<w:r>${rPr('宋体', 18, false)}<w:commentReference w:id="1"/></w:r>` +
    '</w:p>';

  const body = [
    paragraph(run('××大学 2025—2026 学年评优评先申请表', { bold: true, size: 32 }), {
      align: 'center',
      spacing: { before: 0, after: 120, line: 320 },
    }),
    paragraph(redHintRun('填表说明：请按实际情况填写，如：2024年X月X日，不超过 300 字。'), {
      align: 'left',
      spacing: { before: 0, after: 160, line: 260 },
    }),
    table(grid, mainRows),
    paragraph(run('个人简历', { bold: true, size: 24 }), {
      align: 'left',
      spacing: { before: 200, after: 80, line: 260 },
    }),
    table(resumeGrid, resumeRows),
    paragraph(run('经费预算', { bold: true, size: 24 }), {
      align: 'left',
      spacing: { before: 200, after: 80, line: 260 },
    }),
    table(budgetGrid, budgetRows),
    revisionParagraph,
    commentedParagraph,
    // 文末隐藏空行 + 无意义分页符（多打一张白纸）。
    '<w:p><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr></w:p>',
    '<w:p><w:r><w:br w:type="page"/></w:r></w:p>',
    '<w:p/>',
    SECT_PR,
  ].join('');

  return buildPackage({
    '[Content_Types].xml': contentTypesWith(
      `<Override PartName="/word/comments.xml" ContentType="${COMMENTS_TYPE}"/>`,
    ),
    '_rels/.rels': ROOT_RELS,
    'docProps/core.xml': coreProps('评优评先申请表'),
    'docProps/app.xml': APP_PROPS,
    'word/document.xml': wrapDocument(body),
    'word/_rels/document.xml.rels': documentRelsWith(
      '<Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="comments.xml"/>',
    ),
    'word/styles.xml': STYLES,
    'word/settings.xml': SETTINGS,
    'word/fontTable.xml': FONT_TABLE,
    'word/comments.xml':
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n` +
      `<w:comments ${W}><w:comment w:id="1" w:author="辅导员" w:date="2026-09-01T08:00:00Z">` +
      `<w:p><w:r><w:t>这里请补充获奖证明复印件</w:t></w:r></w:p></w:comment></w:comments>`,
    [PHOTO_PART]: PHOTO_PNG,
  });
}

/** 样表 B：盲审泄密演示表（正文 / 页眉 / core.xml 都藏着身份信息）。 */
async function buildV151BlindDocx(): Promise<Uint8Array> {
  const grid = [1800, 2600, 1800, 2600];
  const span3 = grid[1] + grid[2] + grid[3];

  const rows = [
    row([
      labelCell('论文题目', grid[0], { width: grid[0] }),
      cell([paragraph(run('县域数字治理的协同机制研究'), { align: 'left' })], {
        width: span3,
        span: 3,
        align: 'left',
      }),
    ]),
    row([
      labelCell('学科专业', grid[0], { width: grid[0] }),
      valueCell(run('公共管理'), grid[1], { width: grid[1] }),
      labelCell('研究方向', grid[2], { width: grid[2] }),
      valueCell(run('数字治理'), grid[3], { width: grid[3] }),
    ]),
    row(
      [
        labelCell('内容摘要', grid[0], { width: grid[0], valign: 'top' }),
        cell(
          [
            paragraph(
              run(
                '本文以县域数字治理为对象，梳理多部门协同的运行机制，回收有效问卷 420 份，访谈基层干部 18 人，提出三条可操作的协同路径。',
              ),
              { align: 'both', indentFirstLine: 420 },
            ),
          ],
          { width: span3, span: 3, valign: 'top', align: 'both' },
        ),
      ],
      1500,
    ),
  ];

  const body = [
    paragraph(run('××大学 2026 届本科毕业论文（设计）盲审表', { bold: true, size: 32 }), {
      align: 'center',
      spacing: { before: 0, after: 120, line: 320 },
    }),
    // 正文里藏着姓名 / 学号 / 导师。
    paragraph(
      run('本论文由林清扬（学号 2024010101）在导师王思远教授指导下完成。', { size: 18 }),
      { align: 'left', spacing: { before: 0, after: 160, line: 260 } },
    ),
    table(grid, rows),
    '<w:sectPr>' +
      '<w:headerReference w:type="default" r:id="rId5"/>' +
      '<w:pgSz w:w="11906" w:h="16838"/>' +
      '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="851" w:footer="992" w:gutter="0"/>' +
      '<w:cols w:space="425"/>' +
      '<w:docGrid w:type="lines" w:linePitch="312"/>' +
      '</w:sectPr>',
  ].join('');

  return buildPackage({
    '[Content_Types].xml': contentTypesWith(
      `<Override PartName="/word/header1.xml" ContentType="${HEADER_TYPE}"/>`,
    ),
    '_rels/.rels': ROOT_RELS,
    'docProps/core.xml':
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n` +
      '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">' +
      '<dc:title>毕业论文盲审表</dc:title>' +
      '<dc:creator>林清扬</dc:creator>' +
      '<cp:lastModifiedBy>王思远</cp:lastModifiedBy>' +
      '</cp:coreProperties>',
    'docProps/app.xml': APP_PROPS,
    'word/document.xml': wrapDocument(body),
    'word/_rels/document.xml.rels': documentRelsWith(
      '<Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>',
    ),
    'word/styles.xml': STYLES,
    'word/settings.xml': SETTINGS,
    'word/fontTable.xml': FONT_TABLE,
    'word/header1.xml':
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n` +
      `<w:hdr ${W}><w:p><w:r><w:t>公共管理学院 · 林清扬 · 2024010101</w:t></w:r></w:p></w:hdr>`,
    [PHOTO_PART]: PHOTO_PNG,
  });
}

export interface V151DemoSample {
  id: string;
  fileName: string;
  label: string;
  summary: string;
  issues: string[];
  bytes: Uint8Array;
}

export const V151_DEMO_SAMPLES: readonly Omit<V151DemoSample, 'bytes'>[] = [
  {
    id: 'v151-deep-traps',
    fileName: '2024010110-裴知微-评优评先申请表.docx',
    label: '综合深度雷区',
    summary:
      'Wingdings 2 符号勾选框一个没勾、文末隐藏空行、未接受修订、残留批注、红字填表说明、简历断档、经费合计加总错。',
    issues: [
      '符号勾选框未勾选',
      '文末隐藏空行',
      '修订痕迹未接受',
      '残留批注',
      '模板红字说明',
      '简历时间断档',
      '经费合计不符',
    ],
  },
  {
    id: 'v151-blind-leak',
    fileName: '毕业论文盲审表-送审版.docx',
    label: '盲审泄密演示表',
    summary: '正文、页眉与文档作者元数据里都藏着姓名 / 学号 / 导师信息，可一键演示盲审脱敏。',
    issues: ['正文泄露姓名学号', '页眉泄露身份', 'core.xml 作者痕迹'],
  },
];

export async function generateV151DemoSample(index: number): Promise<V151DemoSample> {
  const meta = V151_DEMO_SAMPLES[index];
  if (!meta) throw new Error(`v1.5.1 演示样表不存在：#${index}`);
  const bytes = index === 0 ? await buildV151DeepDocx() : await buildV151BlindDocx();
  return { ...meta, bytes };
}

export async function generateAllV151DemoSamples(): Promise<V151DemoSample[]> {
  return Promise.all(V151_DEMO_SAMPLES.map((_, index) => generateV151DemoSample(index)));
}

/**
 * 批审一键演示的跨文件风控样本：
 * 两份不同姓名的文档手机号完全相同（拿室友旧表改漏了），且申请理由高度雷同。
 */
export async function generateV151CrossFileDemoFiles(): Promise<RawFileLike[]> {
  // 刻意与 `LONG_REASON` / `REASON_*` 完全无关的独立文案：
  // 批审演示大盘只应出现「这一对」+「周予安 抄 林清扬」两对雷同，绝不连坐。
  const sharedReason = [
    '我来自西部一个县级中学，大一入学时英语口语基础薄弱，因此坚持每天清晨在操场朗读四十分钟，并报名参加学院英语角。',
    '两年下来我的英语综合成绩由入学的六十八分提升到九十一分，连续两个学期获得学院学业进步奖学金。',
    '同时我在校医院担任导诊志愿者，累计服务两百一十小时，协助编写了新生体检流程指引手册。',
  ];
  const secondReason = [
    '我来自西部一个县级中学，大一入学时英语口语基础薄弱，因此坚持每天清晨在操场朗读四十分钟，并报名参加学院英语角。',
    '两年下来我的英语综合成绩由入学的六十八分提升到九十一分，连续两个学期获得学院学业进步奖学金。',
    '同时我在校医院担任导诊志愿者，累计服务两百一十小时，协助编写了新生体检流程指引手册，另附服务证明。',
  ];

  const first = await buildDemoDocx({
    fileName: '2024010111-唐予安-国家奖学金申请表.docx',
    title: FORM_TITLE,
    values: baseValues({
      name: '唐予安',
      gender: '男',
      studentId: '2024010111',
      idCard: makeIdCard('330106', 2005, 3, 15, 131),
      phone: '13905718842',
      college: '公共管理学院',
      className: '公共管理2401班',
      reason: sharedReason,
    }),
  });

  const second = await buildDemoDocx({
    fileName: '2024010112-苏砚白-国家奖学金申请表.docx',
    title: FORM_TITLE,
    values: baseValues({
      name: '苏砚白',
      gender: '女',
      studentId: '2024010112',
      idCard: makeIdCard('310104', 2005, 3, 15, 217),
      phone: '13905718842',
      college: '经济学院',
      className: '经济学2401班',
      reason: secondReason,
    }),
  });

  return [
    { name: '2024010111-唐予安-国家奖学金申请表.docx', bytes: first },
    { name: '2024010112-苏砚白-国家奖学金申请表.docx', bytes: second },
  ];
}

export interface RawFileLike {
  name: string;
  bytes: Uint8Array;
}
