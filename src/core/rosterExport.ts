/**
 * rosterExport.ts — 「批量 Word 一键抽成《学工汇总花名册》」.
 *
 * 纯前端生成原生 SpreadsheetML（`.xlsx`）与带 UTF-8 BOM 的 `.csv`：
 *  - `.xlsx` 直接复用已有的 `jszip` 手工拼装 OPC 部件，不引入任何第三方表格库；
 *  - 单元格一律使用 `inlineStr` + 严谨 XML 转义，微软 Excel / WPS 零警告直开；
 *  - 表头加粗 + 浅底色，并按内容给出合理的 `<cols>` 列宽；
 *  - 「公示脱敏模式」会把身份证号与手机号打星号，方便直接张贴公示。
 */
import JSZip from 'jszip';
import { collectRejectIssues, describeIssue, downloadBlob, extractNameFromFileName } from './batch';
import type { BatchItem } from './batch';
import { escapeCsvCell, UTF8_BOM } from './csvExport';
import type { RulePack } from '../types';

/* ------------------------------------------------------------------ */
/* 可勾选导出列                                                        */
/* ------------------------------------------------------------------ */

export type RosterColumnKey =
  | 'name'
  | 'studentId'
  | 'gender'
  | 'ethnic'
  | 'political'
  | 'birthYearMonth'
  | 'enrollmentDate'
  | 'college'
  | 'className'
  | 'idCard'
  | 'phone'
  | 'score'
  | 'status'
  | 'rejectSummary'
  | 'fileName';

export interface RosterColumn {
  key: RosterColumnKey;
  label: string;
  /** Excel 列宽（字符数）。 */
  width: number;
  /** 公示脱敏模式下需要打码的列。 */
  sensitive?: 'idCard' | 'phone';
}

export const ROSTER_COLUMNS: readonly RosterColumn[] = [
  { key: 'name', label: '姓名', width: 12 },
  { key: 'studentId', label: '学号', width: 16 },
  { key: 'gender', label: '性别', width: 8 },
  { key: 'ethnic', label: '民族', width: 10 },
  { key: 'political', label: '政治面貌', width: 14 },
  { key: 'birthYearMonth', label: '出生年月', width: 12 },
  { key: 'enrollmentDate', label: '入学时间', width: 12 },
  { key: 'college', label: '学院', width: 20 },
  { key: 'className', label: '班级', width: 20 },
  { key: 'idCard', label: '身份证号', width: 22, sensitive: 'idCard' },
  { key: 'phone', label: '联系电话', width: 15, sensitive: 'phone' },
  { key: 'score', label: '合规评分', width: 10 },
  { key: 'status', label: '审核状态', width: 14 },
  { key: 'rejectSummary', label: '未通过原因摘要', width: 40 },
  { key: 'fileName', label: '源文件名', width: 36 },
];

export const DEFAULT_ROSTER_COLUMNS: readonly RosterColumnKey[] = ROSTER_COLUMNS.map(
  (column) => column.key,
);

/* ------------------------------------------------------------------ */
/* 公示脱敏                                                            */
/* ------------------------------------------------------------------ */

/** `360102200503151234` → `360102********1234`；长度不足时保留首尾各 4 位。 */
export function maskIdCard(value: string): string {
  const text = value.trim();
  if (text === '') return '';
  if (text.length < 9) return '*'.repeat(text.length);
  const head = text.slice(0, 6);
  const tail = text.slice(-4);
  return `${head}${'*'.repeat(text.length - 10)}${tail}`;
}

/** `13812345678` → `138****5678`。 */
export function maskPhone(value: string): string {
  const text = value.trim();
  if (text === '') return '';
  if (text.length < 8) return '*'.repeat(text.length);
  return `${text.slice(0, 3)}${'*'.repeat(text.length - 7)}${text.slice(-4)}`;
}

/* ------------------------------------------------------------------ */
/* 行数据                                                              */
/* ------------------------------------------------------------------ */

export interface RosterExportOptions {
  /** 要导出的列；缺省导出全部。 */
  columns?: readonly RosterColumnKey[];
  /** 公示脱敏模式：身份证号与手机号打星号。 */
  mask?: boolean;
}

const MAX_SUMMARY_ISSUES = 3;

function fieldValue(item: BatchItem, key: string): string {
  return item.result?.fields[key]?.value.trim() ?? '';
}

function studentName(item: BatchItem): string {
  return fieldValue(item, 'name') || extractNameFromFileName(item.fileName);
}

function rejectSummary(item: BatchItem): string {
  const result = item.result;
  if (!result) return item.error ?? '文件无法解析';
  const issues = collectRejectIssues(result);
  if (issues.length === 0) return '';
  const headline = issues
    .slice(0, MAX_SUMMARY_ISSUES)
    .map((diagnostic) => describeIssue(diagnostic))
    .join('；');
  return issues.length > MAX_SUMMARY_ISSUES
    ? `${headline}；等 ${issues.length} 项`
    : headline;
}

function cellOf(item: BatchItem, column: RosterColumn, mask: boolean): string {
  const result = item.result;
  switch (column.key) {
    case 'name':
      return studentName(item);
    case 'score':
      return result ? String(result.score) : '0';
    case 'status': {
      if (!result) return '无法解析';
      return collectRejectIssues(result).length === 0 ? '通过' : '需退回修改';
    }
    case 'rejectSummary':
      return rejectSummary(item);
    case 'fileName':
      return item.fileName;
    default: {
      const raw = fieldValue(item, column.key);
      if (!mask || !column.sensitive) return raw;
      return column.sensitive === 'idCard' ? maskIdCard(raw) : maskPhone(raw);
    }
  }
}

/** 选中的列定义（保持 `ROSTER_COLUMNS` 的声明顺序）。 */
export function resolveColumns(columns?: readonly RosterColumnKey[]): RosterColumn[] {
  const wanted = new Set(columns && columns.length > 0 ? columns : DEFAULT_ROSTER_COLUMNS);
  return ROSTER_COLUMNS.filter((column) => wanted.has(column.key));
}

/** 表头行。 */
export function buildRosterHeader(columns: readonly RosterColumnKey[]): string[] {
  return resolveColumns(columns).map((column) => column.label);
}

/** 生成花名册数据行（不含表头）。 */
export function buildRosterRows(
  items: BatchItem[],
  options: RosterExportOptions = {},
): string[][] {
  const columns = resolveColumns(options.columns);
  const mask = options.mask === true;
  return items.map((item) => columns.map((column) => cellOf(item, column, mask)));
}

/* ------------------------------------------------------------------ */
/* CSV                                                                 */
/* ------------------------------------------------------------------ */

/** 生成完整 `.csv` 文本（UTF-8 BOM + CRLF）。 */
export function buildRosterCsv(items: BatchItem[], options: RosterExportOptions = {}): string {
  const columns = resolveColumns(options.columns);
  const lines = [
    columns.map((column) => escapeCsvCell(column.label)).join(','),
    ...buildRosterRows(items, options).map((row) => row.map(escapeCsvCell).join(',')),
  ];
  return `${UTF8_BOM}${lines.join('\r\n')}\r\n`;
}

/* ------------------------------------------------------------------ */
/* XLSX（SpreadsheetML）                                               */
/* ------------------------------------------------------------------ */

const XLSX_MIME = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

/** XML 文本转义 + 剔除 XML 1.0 非法控制字符。 */
export function escapeXml(value: string): string {
  return value
    // eslint-disable-next-line no-control-regex
    .replace(/[\x00-\x08\x0B\x0C\x0E-\x1F]/g, '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

/** `0 → A`，`26 → AA`。 */
export function columnLetter(index: number): string {
  let n = index + 1;
  let out = '';
  while (n > 0) {
    const rest = (n - 1) % 26;
    out = String.fromCharCode(65 + rest) + out;
    n = Math.floor((n - 1) / 26);
  }
  return out;
}

const CONTENT_TYPES = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
</Types>`;

const ROOT_RELS = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>`;

const WORKBOOK_RELS = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>`;

/** 表头样式 `s="1"`：加粗 + 浅灰蓝底色。 */
const STYLES = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="2">
    <font><sz val="11"/><color theme="1"/><name val="宋体"/><charset val="86"/></font>
    <font><b/><sz val="11"/><color theme="1"/><name val="宋体"/><charset val="86"/></font>
  </fonts>
  <fills count="3">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFF1F5F9"/><bgColor indexed="64"/></patternFill></fill>
  </fills>
  <borders count="1">
    <border><left/><right/><top/><bottom/><diagonal/></border>
  </borders>
  <cellStyleXfs count="1">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
  </cellStyleXfs>
  <cellXfs count="2">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
    <xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1">
      <alignment vertical="center"/>
    </xf>
  </cellXfs>
  <cellStyles count="1">
    <cellStyle name="Normal" xfId="0" builtinId="0"/>
  </cellStyles>
</styleSheet>`;

function workbookXml(sheetName: string): string {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="${escapeXml(sheetName)}" sheetId="1" r:id="rId1"/>
  </sheets>
</workbook>`;
}

function sheetXml(columns: RosterColumn[], rows: string[][]): string {
  const cols = columns
    .map(
      (column, index) =>
        `<col min="${index + 1}" max="${index + 1}" width="${column.width}" customWidth="1"/>`,
    )
    .join('');

  const headerCells = columns
    .map(
      (column, index) =>
        `<c r="${columnLetter(index)}1" t="inlineStr" s="1"><is><t xml:space="preserve">${escapeXml(
          column.label,
        )}</t></is></c>`,
    )
    .join('');

  const bodyRows = rows
    .map((row, rowIndex) => {
      const cells = row
        .map(
          (value, colIndex) =>
            `<c r="${columnLetter(colIndex)}${rowIndex + 2}" t="inlineStr"><is><t xml:space="preserve">${escapeXml(
              value,
            )}</t></is></c>`,
        )
        .join('');
      return `<row r="${rowIndex + 2}">${cells}</row>`;
    })
    .join('');

  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <cols>${cols}</cols>
  <sheetData>
    <row r="1" ht="22" customHeight="1">${headerCells}</row>
    ${bodyRows}
  </sheetData>
</worksheet>`;
}

export interface RosterWorkbook {
  bytes: Uint8Array;
  /** 生成的 `xl/worksheets/sheet1.xml` 原文，供测试与预览核对。 */
  sheetXml: string;
}

/** 组装一个可被 Excel / WPS 零警告打开的 `.xlsx` 包。 */
export async function buildRosterXlsx(
  items: BatchItem[],
  options: RosterExportOptions = {},
): Promise<RosterWorkbook> {
  const columns = resolveColumns(options.columns);
  const rows = buildRosterRows(items, options);
  const sheet = sheetXml(columns, rows);

  const zip = new JSZip();
  zip.file('[Content_Types].xml', CONTENT_TYPES);
  zip.file('_rels/.rels', ROOT_RELS);
  zip.file('xl/workbook.xml', workbookXml('学工汇总花名册'));
  zip.file('xl/_rels/workbook.xml.rels', WORKBOOK_RELS);
  zip.file('xl/styles.xml', STYLES);
  zip.file('xl/worksheets/sheet1.xml', sheet);

  const bytes = await zip.generateAsync({
    type: 'uint8array',
    compression: 'DEFLATE',
    compressionOptions: { level: 6 },
    mimeType: XLSX_MIME,
  });

  return { bytes, sheetXml: sheet };
}

/* ------------------------------------------------------------------ */
/* 下载入口                                                            */
/* ------------------------------------------------------------------ */

export function rosterExportFileName(
  pack: RulePack,
  extension: 'xlsx' | 'csv',
  mask: boolean,
  now: Date = new Date(),
): string {
  const stamp = now.toISOString().slice(0, 10).replace(/-/g, '');
  const suffix = mask ? '-公示脱敏' : '';
  return `UniForm-学工汇总花名册-${pack.id}-${stamp}${suffix}.${extension}`;
}

export async function downloadRosterXlsx(
  items: BatchItem[],
  pack: RulePack,
  options: RosterExportOptions = {},
): Promise<string> {
  const { bytes } = await buildRosterXlsx(items, options);
  const fileName = rosterExportFileName(pack, 'xlsx', options.mask === true);
  downloadBlob(new Blob([bytes as unknown as BlobPart], { type: XLSX_MIME }), fileName);
  return fileName;
}

export function downloadRosterCsv(
  items: BatchItem[],
  pack: RulePack,
  options: RosterExportOptions = {},
): string {
  const csv = buildRosterCsv(items, options);
  const fileName = rosterExportFileName(pack, 'csv', options.mask === true);
  downloadBlob(new Blob([csv], { type: 'text/csv;charset=utf-8' }), fileName);
  return fileName;
}
