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

export interface ParsedDocx {
  fileName: string;
  zip: JSZip;
  document: Document;
  tables: TableModel[];
  /** Body-level paragraph texts (table content excluded). */
  paragraphs: string[];
  /** Paragraphs and tables in document order. */
  blocks: BodyBlock[];
  fonts: string[];
  pageBreaks: PageBreakMark[];
}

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
  | { type: 'rename'; newFileName: string };

/** Where a change came from — shown in the 修改明细对照 panel. */
export type EditSource =
  | '自动修复'
  | '手动补填'
  | '冲突裁决'
  | '勾选点选'
  | '占位清理'
  | '日期更新';

/** One lossless write-back request addressed by logical cell coordinate. */
export interface CellEditPatch {
  tableIndex: number;
  row: number;
  col: number;
  newValue: string;
  /** Field name / label used in the change history. */
  label: string;
  source: EditSource;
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

export interface Diagnostic {
  id: string;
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
  /** Human label for demo samples. */
  label?: string;
}

/* ------------------------------------------------------------------ */
/* Binary format guard (magic bytes)                                   */
/* ------------------------------------------------------------------ */

export type BinaryFormatCode =
  | 'OK'
  | 'LEGACY_DOC_FORMAT'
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
