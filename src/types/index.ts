/**
 * Shared type contracts for UniForm · 格度.
 * Engine, rule pack and UI all speak these types — no `any` leaks.
 */
import type JSZip from 'jszip';

/* ------------------------------------------------------------------ */
/* Rule pack (JSON-serialisable, import / export friendly)              */
/* ------------------------------------------------------------------ */

export type Severity = 'error' | 'warning' | 'pass';

/** `off` lets a rule pack disable a dimension without deleting it. */
export type RuleSeverity = Severity | 'off';

/** Year-month output styles used by 高校申报表 templates. */
export type DateTargetFormat = 'YYYY.MM' | 'YYYY年MM月' | 'YYYY-MM';

export type FieldKind =
  | 'text'
  | 'studentId'
  | 'gender'
  | 'ethnic'
  | 'political'
  | 'yearMonth'
  | 'idCard'
  | 'phone'
  | 'longText';

export interface FieldRule {
  key: string;
  label: string;
  /** Header texts that identify this field inside the form table. */
  aliases: string[];
  required: boolean;
  kind: FieldKind;
  /** `gender` / `political`: canonical values. */
  allowedValues?: string[];
  /** `political`: colloquial form -> canonical full name. */
  aliasMap?: Record<string, string>;
  /** `ethnic`: suffix that must be present (e.g. `族`). */
  requiredSuffix?: string;
  /** `yearMonth`: whether a parseable value may be rewritten losslessly. */
  autoFix?: boolean;
  /** `longText`: minimum length + severity of a shortfall. */
  minLength?: number;
  minLengthSeverity?: Severity;
}

/**
 * Segments a 文件命名模板 can be assembled from. Every token maps to a field
 * the engine already extracts, so a template change never needs new plumbing.
 */
export type FileNameToken = 'college' | 'className' | 'studentId' | 'name' | 'docTitle';

export type FileNameSeparator = '-' | '_';

export type PageBreakSeverity = 'error' | 'warning';

export type CrossCheckKind = 'idGender' | 'idBirthYearMonth';

export interface CrossRule {
  id: string;
  kind: CrossCheckKind;
  /** Source field key (must be an `idCard` field). */
  from: string;
  /** Target field key (`gender` or `birthYearMonth`). */
  to: string;
  severity: Severity;
  enabled: boolean;
}

export interface RulePack {
  id: string;
  name: string;
  version: string;
  description: string;
  updatedAt: string;
  fileName: {
    /** JS-compatible regular expression source. */
    pattern: string;
    patternDescription: string;
    example: string;
    /** `{学号}` / `{姓名}` / `{表名}` placeholders. */
    renameTemplate: string;
    defaultFormName: string;
    /**
     * Structured naming template. `pattern`, `patternDescription`,
     * `renameTemplate` and `example` are all derived from these two fields, so
     * switching a template is a single data change.
     */
    templateTokens: FileNameToken[];
    separator: FileNameSeparator;
  };
  fonts: {
    whitelist: string[];
    severity: RuleSeverity;
  };
  /**
   * Global pagination strictness. `'error'` is the "严禁跨页 / 必须一页内"
   * mode and upgrades every page-break finding; `'warning'` keeps the granular
   * severities declared in `pagination`.
   */
  layout: {
    pageBreakSeverity: PageBreakSeverity;
  };
  /** Year-month target style shared by every `yearMonth` field. */
  dates: {
    targetFormat: DateTargetFormat;
    locked?: boolean;
  };
  /** Legal length of the 学号 field, in digits. */
  studentId: {
    minDigits: number;
    maxDigits: number;
    patternDescription: string;
  };
  pagination: {
    renderedPageBreakSeverity: RuleSeverity;
    manualBreakInTableSeverity: RuleSeverity;
    manualBreakInBodySeverity: RuleSeverity;
  };
  idCard: {
    /** Valid two-digit province prefixes (GB/T 2260). */
    provinceCodes: string[];
    minYear: number;
    maxYear: number;
  };
  phone: {
    pattern: string;
    patternDescription: string;
  };
  ethnicGroups: string[];
  fields: FieldRule[];
  crossChecks: CrossRule[];
  scoring: {
    base: number;
    errorPenalty: number;
    warningPenalty: number;
  };
  /**
   * 场景专属深度校验开关。未声明时全部关闭，规则包向后兼容。
   */
  features?: RulePackFeatures;
}

/** 场景专属深度校验开关（v1.5.1）。 */
export interface RulePackFeatures {
  /** 盲审反向隐私合规校验（BLIND_REVIEW_LEAK）。 */
  blindReview?: boolean;
  /** 毕业论文全流程：封面/表内题目一致性、阶段日期先后。 */
  thesis?: boolean;
  /** 教务与学籍异动：审批签字栏误填检测。 */
  academic?: boolean;
  /** 毕业实习：起止日期区间与时长校验。 */
  internshipRange?: boolean;
  /** 毕业登记：生源地精度、学制跨度、党员入党时间交叉。 */
  graduateDeep?: boolean;
}

/* ------------------------------------------------------------------ */
/* Document model                                                      */
/* ------------------------------------------------------------------ */

export interface CellModel {
  /** 1-based logical row. */
  row: number;
  /** 1-based logical column of the cell's left edge. */
  col: number;
  colSpan: number;
  rowSpan: number;
  text: string;
  /** Live `<w:tc>` element — the write-back target. */
  tc: Element;
  /** Fonts referenced by runs inside this cell. */
  fonts: string[];
  /** True for the lower cells of a vertical merge (no own content). */
  continuation: boolean;
}

/**
 * A table row locked to a fixed height (`<w:trHeight w:hRule="exact">`) whose
 * content is estimated to need more room than the row allows.
 */
export interface RowHeightRisk {
  /** 1-based logical row. */
  row: number;
  /** The cell that drives the requirement (1-based logical column). */
  col: number;
  /** Fixed height declared by `w:trHeight`, in twips. */
  exactTwips: number;
  /** Estimated minimum height the content needs, in twips. */
  requiredTwips: number;
  /** Largest font size found in the row, in half-points. */
  fontHalfPoints: number;
}

export interface TableModel {
  /** 1-based table ordinal inside the document. */
  index: number;
  rows: CellModel[][];
  /** Dense logical matrix; merged continuations point at their origin cell. */
  matrix: (CellModel | null)[][];
  columnCount: number;
  /** `<w:gridCol w:w>` values in twips, used for a faithful preview. */
  colWidths: number[];
  /** Rows whose fixed height is likely to clip their text. */
  rowHeightRisks: RowHeightRisk[];
  /** 本表真实所在 Section 的页宽 / 页边距 / 方向（分节横向页边界）。 */
  pageGeometry: PageGeometry;
  tbl: Element;
}

/** Body content in document order, so the preview keeps paragraphs and tables interleaved. */
export type BodyBlock =
  | { kind: 'paragraph'; text: string }
  | { kind: 'table'; tableIndex: number };

export interface PageBreakMark {
  kind: 'rendered' | 'manual';
  /** True when the mark sits inside a table (the usual 串页 symptom). */
  inTable: boolean;
  tableIndex: number | null;
  /** 1-based logical row when inside a table. */
  row: number | null;
  col: number | null;
  /** Owning paragraph text, truncated for display. */
  context: string;
  element: Element;
}

/** Real page geometry read from `<w:sectPr>` — never assume A4 portrait. */
export interface PageGeometry {
  sizeDeclared?: boolean;
  marginsDeclared?: boolean;
  widthTwips: number;
  heightTwips: number;
  orientation: 'portrait' | 'landscape';
  marginLeft: number;
  marginRight: number;
  marginTop: number;
  marginBottom: number;
  /** Page width minus left + right margins. */
  usableWidthTwips: number;
  /** Page height minus top + bottom margins. */
  usableHeightTwips: number;
}

/**
 * The three checkbox encodings real 高校 templates use.
 *  - `unicode`  `□ / ☑ / ■ / √` inside a `<w:t>`
 *  - `sym`      `<w:sym w:font="Wingdings 2" w:char="00A3"/>`
 *  - `field`    `<w:ffData><w:checkBox>` or `<w14:checkbox>` content control
 */
export type CheckboxTrack = 'unicode' | 'sym' | 'field';

export interface CheckboxItem {
  /** 0-based order inside the owning cell, in document order. */
  index: number;
  track: CheckboxTrack;
  /** Option text that follows the box (may be empty for a bare box grid). */
  label: string;
  checked: boolean;
  /** Readable logical glyph: `□` unchecked, `☑` checked. */
  glyph: '□' | '☑';
  tableIndex: number;
  row: number;
  col: number;
  /**
   * Write-back anchor: the `<w:t>` (unicode), `<w:sym>` (sym) or
   * `<w:checkBox>` / `<w14:checkbox>` (field) element that owns this box.
   */
  node: Element | null;
  /** unicode track — offset of the box character inside the `<w:t>` text. */
  offset: number;
  /** sym track — original font name and character code. */
  font: string;
  char: string;
}

/** 一张已经嵌在单元格里的图片（证件照等），供预览实时渲染。 */
export interface CellImageRef {
  tableIndex: number;
  row: number;
  col: number;
  /** ZIP 内路径，如 `word/media/uniform_photo_1.png`。 */
  partPath: string;
  /** `<wp:extent>` 声明的 EMU 尺寸。 */
  cx: number;
  cy: number;
}

export interface TemplateBaseline {
  fileName: string;
  fonts: string[];
  tables: {
    rowCount: number;
    columnCount: number;
    mergeLayout: string[];
    pageStatus?: string;
    nativeMarks?: Record<string, string[]>;
    headers: { row: number; col: number; text: string }[];
    exactRows: { row: number; twips: number; requiredTwips: number }[];
  }[];
}

export interface ParsedDocx {
  fileName: string;
  zip: JSZip;
  document: Document;
  tables: TableModel[];
  /** Body-level paragraph texts (table content excluded). */
  paragraphs: string[];
  /** `<w:p>` elements behind `paragraphs`, same order — the write-back target. */
  paragraphNodes: Element[];
  /** Paragraphs and tables in document order. */
  blocks: BodyBlock[];
  fonts: string[];
  pageBreaks: PageBreakMark[];
  /** Real page geometry of the final `<w:sectPr>`. */
  page: PageGeometry;
  /** `word/_rels/document.xml.rels`：`rId` → 已解析的 ZIP 内路径。 */
  relationships: Record<string, string>;
  /** 正文实际引用的图片，按部件去重统计解压后的字节数。 */
  images: { partPath: string; byteLength: number; cx: number; cy: number; location?: Diagnostic['location'] }[];
}

/**
 * Package-level lossless operations. Every one of them is applied through the
 * DOM / OPC parts and the result is audited by `verifyPackage()`.
 */
export type DocxOperation =
  /** 删除文末多余空段，只留一个压扁到 1pt 的 `<w:p>`，并剥离无意义分页符。 */
  | { kind: 'compressTrailingEmptyParagraphs' }
  /** 接受全部修订：`<w:ins>` 去外壳保留内容，`<w:del>` 整体删除。 */
  | { kind: 'acceptRevisions' }
  /** 彻底剥离批注：正文引用、`word/comments.xml`、关系项与 Content_Type。 */
  | { kind: 'stripComments' }
  /** 只清空 core.xml 的创建者和最后修改者，不替换正文。 */
  | { kind: 'clearAuthorMetadata' }
  /** 只移除含用户或设备标识的 WPS 保存记录属性。 */
  | { kind: 'clearWpsSaveRecord' }
  | { kind: 'cleanBlindLayer'; part: string; layer: 'header' | 'footer' | 'textbox' | 'app' | 'custom'; terms: string[] }
  | { kind: 'protectRow'; tableIndex: number; row: number; flag: 'tblHeader' | 'cantSplit' }
  | { kind: 'cleanPaste'; tableIndex: number; row: number; col: number; numeric: boolean; keep: string[] }
  /** 清理模板红字填表说明 / 占位提示。 */
  | { kind: 'clearRedTemplateHints' }
  /** 盲审脱敏：正文 / 表格 / 页眉页脚命中词替换为 `***`，并清空 core.xml 作者痕迹。 */
  | { kind: 'blindDesensitize'; terms: string[] }
  /** 表外抬头段落原地补填。 */
  | { kind: 'setParagraphText'; paragraphIndex: number; newText: string };

export interface FieldExtraction {
  key: string;
  label: string;
  value: string;
  /** `Table 1 · R2C4` */
  coordinate: string;
  tableIndex: number;
  row: number;
  col: number;
  tc: Element | null;
  fonts: string[];
}

/* ------------------------------------------------------------------ */
/* Diagnostics                                                         */
/* ------------------------------------------------------------------ */

export type DiagnosticLayer = 'file' | 'layout' | 'field' | 'cross';

export interface TextChange {
  start: number;
  before: string;
  after: string;
}

export type FixAction =
  | { type: 'cellText'; fieldKey: string; newValue: string }
  | {
      /** Coordinate-addressed write-back for cells that are not rule-pack fields. */
      type: 'cellTextAt';
      tableIndex: number;
      row: number;
      col: number;
      newValue: string;
    }
  | { type: 'rename'; newFileName: string }
  /** Offsets in the original cell text (diagnostic.location) or body paragraph. */
  | { type: 'textRanges'; paragraphIndex?: number; changes: TextChange[] }
  /** Package-level lossless operation (净表 / 脱敏 / 抬头补填). */
  | { type: 'docxOp'; op: DocxOperation };

/** Where a change came from — shown in the 修改明细对照 panel. */
export type EditSource =
  | '自动修复'
  | '手动补填'
  | '档案预填'
  | '冲突裁决'
  | '勾选点选'
  | '占位清理'
  | '日期更新'
  | '合计更正'
  | '净表清理'
  | '盲审脱敏'
  | '照片贴入'
  | '表格改字'
  | '抬头补填';

/** One lossless write-back request addressed by logical cell coordinate. */
export interface CellEditPatch {
  tableIndex: number;
  row: number;
  col: number;
  newValue: string;
  /** Field name / label used in the change history. */
  label: string;
  source: EditSource;
  /**
   * 三轨勾选框定点改写：命中时忽略 `newValue`，只翻转第 `index` 个勾选框节点，
   * 原字体（`Wingdings 2` / 表单域）与排版一律保持不变。
   */
  checkbox?: { index: number; checked: boolean };
}

/** One entry of the 逐项修改对照 history. */
export interface EditDiffEntry {
  /** 字段名 / 坐标标签。 */
  field: string;
  /** `Table 1 · R2C4` */
  coordinate: string;
  before: string;
  after: string;
  source: EditSource;
}

export type EvidenceLayer = 'header' | 'footer' | 'textbox' | 'core' | 'app' | 'custom' | 'body' | 'link' | 'comment' | 'table';
export type DiagnosticEvidence =
  | { type: 'formula' | 'timeline'; text: string }
  | { type: 'layer'; layer: EvidenceLayer; text: string; count?: number };

export interface Diagnostic {
  id: string;
  evidence?: DiagnosticEvidence;
  code: string;
  layer: DiagnosticLayer;
  severity: Severity;
  /** Field display name, e.g. `民族`. */
  title: string;
  fieldKey?: string;
  /** `Table 1 · R2C4` — empty for file-level findings. */
  coordinate: string;
  location?: { tableIndex: number; row: number; col: number };
  originalValue: string;
  /** What the standard requires. */
  expected: string;
  message: string;
  autoFixable: boolean;
  fix?: FixAction;
}

export interface ValidationResult {
  fileName: string;
  rulePackId: string;
  diagnostics: Diagnostic[];
  fields: Record<string, FieldExtraction>;
  score: number;
  errorCount: number;
  warningCount: number;
  passCount: number;
  autoFixableCount: number;
  /** No errors at all — the file can be submitted as-is. */
  passed: boolean;
  suggestedFileName: string;
  durationMs: number;
}

export interface AppliedFix {
  code: string;
  title: string;
  coordinate: string;
  before: string;
  after: string;
}

/** A file loaded into the workbench (upload, demo sample, or batch hand-off). */
export interface SourceFile {
  fileName: string;
  bytes: Uint8Array;
  origin: 'upload' | 'demo' | 'batch';
  /** 有预填内容的版本只留在内存中，禁止写入 IndexedDB 草稿。 */
  profileKeys?: string[];
  /** Human label for demo samples. */
  label?: string;
  /** 真实制式练习只使用本次载入的规则与虚构敏感词。 */
  practice?: { pack: RulePack; blindTerms: string[] };
}

/* ------------------------------------------------------------------ */
/* Binary format guard (magic bytes)                                   */
/* ------------------------------------------------------------------ */

export type BinaryFormatCode =
  | 'OK'
  | 'LEGACY_DOC_FORMAT'
  | 'ENCRYPTED_DOCX'
  | 'FAKE_DOCX_FORMAT'
  | 'INVALID_OOXML_ARCHIVE'
  | 'PDF_FORMAT';

export type BinaryMagic = 'zip' | 'ole2' | 'pdf' | 'unknown';

export interface BinaryFormatInspection {
  code: BinaryFormatCode;
  /** True only for a real OOXML (ZIP) package. */
  ok: boolean;
  /** Lower-cased extension including the dot, e.g. `.docx`. */
  extension: string;
  magic: BinaryMagic;
  /** Short headline for the guidance card / batch row. */
  title: string;
  /** One sentence explaining what is actually inside the file. */
  message: string;
  /** Ordered, concrete steps the student can follow. */
  steps: string[];
}

/* ------------------------------------------------------------------ */
/* Notice → rule pack compilation                                      */
/* ------------------------------------------------------------------ */

export type RuleChangeDimension =
  | 'fileNameTemplate'
  | 'dateFormat'
  | 'longTextMinLength'
  | 'pageBreakSeverity'
  | 'studentIdDigits'
  | 'fonts';

/** A declarative, serialisable patch — never a closure, so it can be previewed. */
export type RulePatch =
  | { kind: 'fileNameTemplate'; tokens: FileNameToken[]; separator: FileNameSeparator }
  | { kind: 'dateFormat'; targetFormat: DateTargetFormat }
  | { kind: 'longTextMinLength'; fieldKey: string; label: string; minLength: number }
  | { kind: 'pageBreakSeverity'; severity: PageBreakSeverity }
  | { kind: 'studentIdDigits'; digits: number }
  | { kind: 'fonts'; add: string[]; remove: string[] };

export interface RuleChangeItem {
  id: string;
  dimension: RuleChangeDimension;
  /** 规则维度标签, e.g. `文件命名模板`. */
  label: string;
  /** The exact notice fragment this change was derived from. */
  matchedSnippet: string;
  beforeValue: string;
  afterValue: string;
  /** Individually checkable in the compiler UI. */
  enabled: boolean;
  patch: RulePatch;
}
