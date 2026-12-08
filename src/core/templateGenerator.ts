/**
 * templateGenerator.ts — 6 大高校场景「标准干净空表」纯前端 .docx 工厂.
 *
 * 目标：手里暂时没带文件的同学也能直接带走一份规范空表，填完拖回本工具即可
 * 被 `parseDocx()` 100% 精准识别（表头用词与各场景规则包的 `aliases` 完全对齐）。
 *
 * 质量底线（遵循 `.trae/skills/docx-ooxml-engine`）：
 *  - 合规 OPC 包：`[Content_Types].xml` / `_rels/.rels` / `word/document.xml` /
 *    `word/_rels/document.xml.rels` / `styles` / `settings` / `fontTable` / `docProps`；
 *  - 规范公文字体：标题黑体、表头宋体、说明与长文仿宋，全部在字体白名单内；
 *  - 自动行高：`<w:trHeight>` 一律不写 `w:hRule`，即 Word 默认的「最小值」，
 *    杜绝 `exact` 固定行高把文字裁掉的隐患；
 *  - 合并单元格：`gridSpan` 与 `vMerge` 严格成对，每行 span 之和恒等于
 *    `<w:tblGrid>` 的列数；每个 `<w:tc>` 都以 `<w:p>` 结尾。
 */
import JSZip from 'jszip';
import { DOCX_MIME } from './docxEngine';

/* ------------------------------------------------------------------ */
/* 场景定义                                                            */
/* ------------------------------------------------------------------ */

export type TemplateScenarioId =
  | 'scholarship'
  | 'aid'
  | 'merit'
  | 'party'
  | 'graduate'
  | 'internship'
  | 'thesis'
  | 'blind'
  | 'academic';

export interface BlankTemplateMeta {
  id: TemplateScenarioId;
  /** 对应的内置规则预设 ID —— 点「用此场景开始质检」时切换。 */
  presetId: string;
  /** 场景名（弹窗左侧列表）。 */
  scenario: string;
  /** 表名，文件名与表头标题都用它。 */
  formName: string;
  /** 下载文件名。 */
  fileName: string;
  /** 文档首行标题。 */
  headerTitle: string;
  /** 表头下方的填表说明（正文段落，不参与占位扫描）。 */
  instructions: string[];
  /** 表格下方的注脚。 */
  footnote: string;
}

const COMMON_INSTRUCTIONS = [
  '一、请用黑色签字笔或宋体小四号字如实填写，字迹清楚，不得涂改。',
  '二、日期统一写到年月；身份证号须与身份证原件逐位核对。',
  '三、本表所有栏目均为必填，无内容时填「无」，不得留空。',
];

export const BLANK_TEMPLATES: readonly BlankTemplateMeta[] = [
  {
    id: 'scholarship',
    presetId: 'cn-uni-scholarship-v1',
    scenario: '奖助学金申请表',
    formName: '国家奖学金申请表',
    fileName: '标准空表-奖助学金申请表.docx',
    headerTitle: '××大学 2025—2026 学年国家奖学金申请表',
    instructions: [
      ...COMMON_INSTRUCTIONS,
      '四、申请理由须写清学业成绩、科研竞赛与社会服务实绩，不少于 120 字。',
    ],
    footnote: '注：本表一式两份，学生本人与所在学院各留存一份。',
  },
  {
    id: 'aid',
    presetId: 'cn-uni-aid-v1',
    scenario: '家庭经济困难认定表',
    formName: '家庭经济困难认定表',
    fileName: '标准空表-家庭经济困难认定表.docx',
    headerTitle: '××大学 2025—2026 学年家庭经济困难学生认定表',
    instructions: [
      ...COMMON_INSTRUCTIONS,
      '四、家庭人口与人均年收入须与户口簿、收入证明口径一致，认定类型只能勾选一项。',
    ],
    footnote: '注：本表须附家庭经济情况证明材料，随认定结果一并归档。',
  },
  {
    id: 'merit',
    presetId: 'cn-uni-merit-v1',
    scenario: '评优评先申报表',
    formName: '三好学生评优表',
    fileName: '标准空表-评优评先申报表.docx',
    headerTitle: '××大学 2025—2026 学年三好学生评优评先申报表',
    instructions: [
      ...COMMON_INSTRUCTIONS,
      '四、主要事迹须写具体时间、奖项级别与本人承担的工作，不少于 150 字。',
    ],
    footnote: '注：命名须带班级，命名格式为「班级-学号-姓名-表名.docx」。',
  },
  {
    id: 'party',
    presetId: 'cn-uni-party-v1',
    scenario: '入党 / 推优考察表',
    formName: '入党推优考察表',
    fileName: '标准空表-入党推优考察表.docx',
    headerTitle: '××大学 2025—2026 学年入党积极分子推优考察表',
    instructions: [
      ...COMMON_INSTRUCTIONS,
      '四、个人自传须按时间顺序写清思想成长脉络，不少于 200 字，全表严禁跨页。',
    ],
    footnote: '注：本表为党团材料，时间线不得断档，日期统一写「YYYY年MM月」。',
  },
  {
    id: 'graduate',
    presetId: 'cn-uni-graduate-v1',
    scenario: '毕业生登记与就业推荐表',
    formName: '毕业生登记表',
    fileName: '标准空表-毕业生登记与就业推荐表.docx',
    headerTitle: '××大学 2026 届毕业生登记表',
    instructions: [
      ...COMMON_INSTRUCTIONS,
      '四、生源地须精确到地级市（如「浙江省杭州市」），专业须写教育部专业全称。',
    ],
    footnote: '注：本表进入个人档案，严禁串页，个人鉴定不少于 150 字。',
  },
  {
    id: 'internship',
    presetId: 'cn-uni-internship-v1',
    scenario: '毕业实习与大创申报表',
    formName: '实习鉴定表',
    fileName: '标准空表-毕业实习与大创申报表.docx',
    headerTitle: '××大学 2025—2026 学年毕业实习鉴定表',
    instructions: [
      ...COMMON_INSTRUCTIONS,
      '四、实习单位须写单位全称，实习总结须写具体岗位工作与成果，不少于 150 字。',
    ],
    footnote: '注：大创项目申报可复用本表结构，项目名称填在「实习单位」栏。',
  },
  {
    id: 'thesis',
    presetId: 'cn-uni-thesis-v1',
    scenario: '毕业论文（设计）全流程表',
    formName: '毕业论文开题报告',
    fileName: '标准空表-毕业论文全流程表.docx',
    headerTitle: '××大学 2026 届本科毕业论文（设计）开题报告',
    instructions: [
      ...COMMON_INSTRUCTIONS,
      '四、论文题目须与封面完全一致，研究内容不少于 150 字，开题、中期、答辩时间须依次推进。',
    ],
    footnote: '注：命名格式为「学号-姓名-毕业论文开题报告.docx」。',
  },
  {
    id: 'blind',
    presetId: 'cn-uni-blind-review-v1',
    scenario: '盲审表强制脱敏专检',
    formName: '毕业论文盲审表',
    fileName: '标准空表-毕业论文盲审表.docx',
    headerTitle: '××大学 2026 届本科毕业论文（设计）盲审表',
    instructions: [
      '一、本表为盲审材料，全文（含页眉页脚、批注与文档属性）不得出现本人姓名、学号、导师姓名与学院简称。',
      '二、论文题目、学科专业与研究方向须与送审论文完全一致。',
      '三、内容摘要不少于 150 字，不得出现致谢、作者简介等可识别信息。',
    ],
    footnote: '注：送审前请在本工具的盲审专检中填入敏感词并一键脱敏。',
  },
  {
    id: 'academic',
    presetId: 'cn-uni-academic-v1',
    scenario: '教务与学籍异动申请表',
    formName: '教务异动申请表',
    fileName: '标准空表-教务与学籍异动申请表.docx',
    headerTitle: '××大学 教务与学籍异动申请表',
    instructions: [
      ...COMMON_INSTRUCTIONS,
      '四、课程代码与学分须与教务系统一致；任课教师、学院与教务处意见栏由老师填写，学生不得代填。',
    ],
    footnote: '注：附件证明材料须在「附件证明」栏如实勾选并随表提交。',
  },
];

export function getBlankTemplateMeta(id: TemplateScenarioId): BlankTemplateMeta {
  const meta = BLANK_TEMPLATES.find((item) => item.id === id);
  if (!meta) throw new Error(`未知场景空表：${id}`);
  return meta;
}

/* ------------------------------------------------------------------ */
/* 轻量分组（首页与模板库按组筛选，避免 9 个场景挤成一排）             */
/* ------------------------------------------------------------------ */

export type ScenarioGroupId = 'merit-aid' | 'graduation' | 'academic';

export interface ScenarioGroup {
  id: ScenarioGroupId;
  label: string;
  scenarios: TemplateScenarioId[];
}

export const SCENARIO_GROUPS: readonly ScenarioGroup[] = [
  {
    id: 'merit-aid',
    label: '评优资助',
    scenarios: ['scholarship', 'aid', 'merit', 'party'],
  },
  {
    id: 'graduation',
    label: '毕业实践',
    scenarios: ['graduate', 'internship', 'thesis'],
  },
  {
    id: 'academic',
    label: '学业深造',
    scenarios: ['blind', 'academic'],
  },
];

export function scenarioGroupOf(id: TemplateScenarioId): ScenarioGroupId {
  return SCENARIO_GROUPS.find((group) => group.scenarios.includes(id))?.id ?? 'merit-aid';
}

export function scenarioGroupOfPreset(presetId: string): ScenarioGroupId {
  const meta = BLANK_TEMPLATES.find((item) => item.presetId === presetId);
  return meta ? scenarioGroupOf(meta.id) : 'merit-aid';
}

/* ------------------------------------------------------------------ */
/* XML building blocks                                                 */
/* ------------------------------------------------------------------ */

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const R = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';

/** 公文字体：标题黑体、表格宋体、说明与长文仿宋。 */
const FONT_TITLE = '黑体';
const FONT_TABLE = '宋体';
const FONT_NOTE = '仿宋';

function esc(value: string): string {
  return value
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function rPr(font: string, size: number, bold: boolean): string {
  return (
    `<w:rPr><w:rFonts w:ascii="${esc(font)}" w:eastAsia="${esc(font)}" w:hAnsi="${esc(font)}" w:cs="${esc(font)}"/>` +
    (bold ? '<w:b/><w:bCs/>' : '') +
    `<w:sz w:val="${size}"/><w:szCs w:val="${size}"/></w:rPr>`
  );
}

function run(text: string, font: string, size: number, bold = false): string {
  return `<w:r>${rPr(font, size, bold)}<w:t xml:space="preserve">${esc(text)}</w:t></w:r>`;
}

interface ParagraphOptions {
  align?: 'center' | 'left' | 'both';
  font?: string;
  size?: number;
  bold?: boolean;
  spacing?: { before?: number; after?: number; line?: number };
  indentFirstLine?: number;
}

function paragraph(text: string, options: ParagraphOptions = {}): string {
  const spacing = options.spacing ?? { before: 0, after: 0, line: 280 };
  const font = options.font ?? FONT_TABLE;
  const size = options.size ?? 21;
  const bold = options.bold ?? false;
  const pPr =
    `<w:pPr>` +
    `<w:spacing w:before="${spacing.before ?? 0}" w:after="${spacing.after ?? 0}" w:line="${spacing.line ?? 280}" w:lineRule="auto"/>` +
    (options.indentFirstLine ? `<w:ind w:firstLine="${options.indentFirstLine}"/>` : '') +
    `<w:jc w:val="${options.align ?? 'left'}"/>` +
    `<w:rPr>${rPr(font, size, bold).replace(/^<w:rPr>|<\/w:rPr>$/g, '')}</w:rPr>` +
    `</w:pPr>`;
  return `<w:p>${pPr}${run(text, font, size, bold)}</w:p>`;
}

interface CellOptions {
  width: number;
  span?: number;
  vMerge?: 'restart' | 'continue';
  shade?: string;
  align?: 'center' | 'left' | 'both';
  valign?: 'center' | 'top';
}

/** 一个单元格：永远以 `<w:p>` 结尾，`gridSpan` 与 `vMerge` 写在 `tcPr` 内。 */
function cell(text: string, options: CellOptions): string {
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

  const body = paragraph(text, {
    align: options.align ?? 'center',
    font: FONT_TABLE,
    size: 21,
  });
  return `<w:tc>${tcPr}${body}</w:tc>`;
}

const LABEL_SHADE = 'F1F5F9';

function labelCell(text: string, width: number, options: CellOptions): string {
  return cell(text, { ...options, width, shade: options.shade ?? LABEL_SHADE });
}

function valueCell(text: string, width: number, options: CellOptions): string {
  return cell(text, { ...options, width, shade: 'FFFFFF' });
}

/** 自动行高：只声明「最小值」，绝不锁死 `exact`。 */
function row(cells: string[], minHeight: number): string {
  return `<w:tr><w:trPr><w:cantSplit/><w:trHeight w:val="${minHeight}"/></w:trPr>${cells.join('')}</w:tr>`;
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
/* 表格结构                                                            */
/* ------------------------------------------------------------------ */

/** 9 列网格，合计 9000 twips（A4 去掉左右页边距后的可用宽度）。 */
const GRID = [1000, 1250, 950, 1250, 1050, 1100, 750, 850, 800];
const GRID_COLUMNS = GRID.length;

/** 一行里的一格：`label` 为表头格，`value` 为待填格。 */
interface CellDef {
  kind: 'label' | 'value';
  text: string;
  span: number;
  vMerge?: 'restart' | 'continue';
  valign?: 'center' | 'top';
}

interface RowDef {
  cells: CellDef[];
  /** 最小行高（twips），自动行高不会小于它。 */
  minHeight: number;
}

function spanWidth(span: number): number {
  if (span < 1 || span > GRID_COLUMNS) throw new Error(`非法列宽跨度：${span}`);
  return GRID.slice(0, span).reduce((sum, w) => sum + w, 0);
}

function renderRow(def: RowDef): string {
  const total = def.cells.reduce((sum, item) => sum + item.span, 0);
  if (total !== GRID_COLUMNS) {
    throw new Error(`行跨度之和为 ${total}，应等于 ${GRID_COLUMNS} 列`);
  }

  let col = 0;
  const cells = def.cells.map((item) => {
    const width = spanWidth(item.span);
    const options: CellOptions = {
      width,
      span: item.span > 1 ? item.span : undefined,
      vMerge: item.vMerge,
      valign: item.valign,
      align: item.kind === 'label' ? 'center' : 'center',
    };
    col += item.span;
    return item.kind === 'label'
      ? labelCell(item.text, width, options)
      : valueCell(item.text, width, options);
  });
  return row(cells, def.minHeight);
}

const L = (text: string, span = 1): CellDef => ({ kind: 'label', text, span });
const V = (text = '', span = 1, vMerge?: 'restart' | 'continue'): CellDef => ({
  kind: 'value',
  text,
  span,
  vMerge,
});

/** 长文本栏：表头格顶对齐，正文格留足最小行高。 */
function longTextRow(label: string, minHeight: number): RowDef {
  return {
    cells: [
      { kind: 'label', text: label, span: 1, valign: 'top' },
      { kind: 'value', text: '', span: GRID_COLUMNS - 1, valign: 'top' },
    ],
    minHeight,
  };
}

/** 照片格：跨前 3 行纵向合并。 */
function photoCell(mode: 'restart' | 'continue'): CellDef {
  return V(mode === 'restart' ? '一寸免冠证件照' : '', 1, mode);
}

/** 6 大场景共用的大学生基本信息栏（前 4 行）。 */
function identityRows(): RowDef[] {
  return [
    {
      cells: [
        L('姓名'),
        V('', 1),
        L('性别'),
        V('', 1),
        L('出生年月'),
        V('', 1),
        L('民族'),
        V('', 1),
        photoCell('restart'),
      ],
      minHeight: 520,
    },
    {
      cells: [
        L('学号'),
        V('', 1),
        L('政治面貌'),
        V('', 1),
        L('身份证号'),
        V('', 3),
        photoCell('continue'),
      ],
      minHeight: 520,
    },
    {
      cells: [L('联系电话'), V('', 2), L('入学时间'), V('', 4), photoCell('continue')],
      minHeight: 520,
    },
    {
      cells: [L('学院'), V('', 3), L('班级'), V('', 4)],
      minHeight: 520,
    },
  ];
}

/** 意见 / 签字栏：签字行整行不参与内容扫描。 */
function closingRows(id: TemplateScenarioId): RowDef[] {
  if (id === 'blind') {
    return [
      longTextRow('评审专家意见', 1200),
      {
        cells: [L('评审专家签字'), V('', 3), L('评审日期'), V('', 4)],
        minHeight: 520,
      },
    ];
  }
  if (id === 'academic') {
    return [
      longTextRow('任课教师意见', 900),
      longTextRow('学院意见', 900),
      longTextRow('教务处意见', 900),
      {
        cells: [L('申请人签字'), V('', 2), L('日期'), V('', 5)],
        minHeight: 520,
      },
    ];
  }
  return [
    longTextRow('辅导员意见', 1100),
    {
      cells: [L('申请人签字'), V('', 2), L('日期'), V('', 5)],
      minHeight: 520,
    },
  ];
}

/** 各场景独有的栏位，字段名与规则包 `aliases` 逐字对齐。 */
function scenarioRows(id: TemplateScenarioId): RowDef[] {
  switch (id) {
    case 'scholarship':
      return [
        longTextRow('申请理由', 1900),
        longTextRow('主要事迹', 1500),
        longTextRow('获奖情况', 700),
      ];
    case 'aid':
      return [
        {
          cells: [L('家庭人口'), V('', 2), L('人均年收入'), V('', 5)],
          minHeight: 520,
        },
        longTextRow('认定类型', 620),
        longTextRow('资助申请理由', 1700),
      ];
    case 'merit':
      return [longTextRow('主要事迹', 1900), longTextRow('获奖情况', 700)];
    case 'party':
      return [
        {
          cells: [L('入团时间'), V('', 2), L('培养联系人'), V('', 5)],
          minHeight: 520,
        },
        longTextRow('个人自传', 2100),
      ];
    case 'graduate':
      return [
        {
          cells: [L('生源地'), V('', 2), L('专业'), V('', 5)],
          minHeight: 520,
        },
        {
          cells: [L('毕业时间'), V('', 2), L('学位'), V('', 5)],
          minHeight: 520,
        },
        {
          cells: [L('学制'), V('', 2), L('入党时间'), V('', 5)],
          minHeight: 520,
        },
        longTextRow('个人鉴定', 1900),
      ];
    case 'internship':
      return [
        {
          cells: [L('实习单位'), V('', 3), L('指导教师'), V('', 4)],
          minHeight: 520,
        },
        {
          cells: [L('实习开始时间'), V('', 2), L('实习结束时间'), V('', 5)],
          minHeight: 520,
        },
        {
          cells: [L('实习起止日期'), V('', 8)],
          minHeight: 520,
        },
        longTextRow('实习总结', 1900),
      ];
    case 'thesis':
      return [
        {
          cells: [L('论文题目'), V('', 8)],
          minHeight: 560,
        },
        {
          cells: [L('指导教师'), V('', 3), L('开题日期'), V('', 4)],
          minHeight: 520,
        },
        {
          cells: [L('中期日期'), V('', 3), L('答辩日期'), V('', 4)],
          minHeight: 520,
        },
        longTextRow('研究内容', 2100),
      ];
    case 'blind':
      return [
        {
          cells: [L('论文题目'), V('', 8)],
          minHeight: 560,
        },
        {
          cells: [L('学科专业'), V('', 4), L('研究方向'), V('', 3)],
          minHeight: 520,
        },
        longTextRow('内容摘要', 2100),
      ];
    case 'academic':
      return [
        {
          cells: [L('申请类型'), V('', 3), L('课程代码'), V('', 4)],
          minHeight: 520,
        },
        {
          cells: [L('学分'), V('', 2), L('附件证明'), V('', 5)],
          minHeight: 520,
        },
        longTextRow('申请理由', 1700),
      ];
    default:
      return [];
  }
}

/** 盲审表不含任何身份信息行——这正是盲审的意义。 */
function identityRowsFor(id: TemplateScenarioId): RowDef[] {
  return id === 'blind' ? [] : identityRows();
}

function buildDocumentXml(meta: BlankTemplateMeta): string {
  const rows = [
    ...identityRowsFor(meta.id),
    ...scenarioRows(meta.id),
    ...closingRows(meta.id),
  ].map(renderRow);

  const body = [
    paragraph(meta.headerTitle, {
      align: 'center',
      font: FONT_TITLE,
      size: 32,
      bold: true,
      spacing: { before: 0, after: 160, line: 320 },
    }),
    ...meta.instructions.map((text) =>
      paragraph(text, {
        align: 'left',
        font: FONT_NOTE,
        size: 18,
        spacing: { before: 0, after: 60, line: 260 },
      }),
    ),
    paragraph('', { align: 'left', spacing: { before: 0, after: 120, line: 260 } }),
    table(GRID, rows),
    paragraph(meta.footnote, {
      align: 'left',
      font: FONT_NOTE,
      size: 18,
      spacing: { before: 160, after: 160, line: 260 },
    }),
    paragraph('申请人承诺：以上内容真实有效，如有虚假愿承担相应责任。', {
      align: 'left',
      font: FONT_NOTE,
      size: 18,
      spacing: { before: 0, after: 0, line: 260 },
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
    `<w:document ${W} ${R}><w:body>${body}</w:body></w:document>`
  );
}

/* ------------------------------------------------------------------ */
/* 静态包部件                                                          */
/* ------------------------------------------------------------------ */

const CONTENT_TYPES = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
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

const FONT_TABLE_XML = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:fonts ${W}>
  <w:font w:name="宋体">
    <w:altName w:val="SimSun"/>
    <w:charset w:val="86"/>
    <w:family w:val="auto"/>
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
  <w:font w:name="Times New Roman">
    <w:charset w:val="00"/>
    <w:family w:val="roman"/>
    <w:pitch w:val="variable"/>
  </w:font>
</w:fonts>`;

function coreProps(title: string): string {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
  <dc:title>${esc(title)}</dc:title>
  <dc:creator>UniForm · 格度 标准空表库</dc:creator>
  <cp:lastModifiedBy>UniForm · 格度</cp:lastModifiedBy>
  <dcterms:created xsi:type="dcterms:W3CDTF">2026-09-01T08:00:00Z</dcterms:created>
  <dcterms:modified xsi:type="dcterms:W3CDTF">2026-09-01T08:00:00Z</dcterms:modified>
</cp:coreProperties>`;
}

const APP_PROPS = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">
  <Application>UniForm · 格度</Application>
  <Company>UniForm 标准空表库</Company>
</Properties>`;

/* ------------------------------------------------------------------ */
/* 包组装                                                              */
/* ------------------------------------------------------------------ */

export interface GeneratedTemplate {
  meta: BlankTemplateMeta;
  fileName: string;
  bytes: Uint8Array;
}

/** 生成一份标准干净空表的 `.docx` 字节流。 */
export async function buildBlankTemplate(id: TemplateScenarioId): Promise<Uint8Array> {
  const meta = getBlankTemplateMeta(id);
  const zip = new JSZip();
  zip.file('[Content_Types].xml', CONTENT_TYPES);
  zip.file('_rels/.rels', ROOT_RELS);
  zip.file('docProps/core.xml', coreProps(meta.headerTitle));
  zip.file('docProps/app.xml', APP_PROPS);
  zip.file('word/document.xml', buildDocumentXml(meta));
  zip.file('word/_rels/document.xml.rels', DOCUMENT_RELS);
  zip.file('word/styles.xml', STYLES);
  zip.file('word/settings.xml', SETTINGS);
  zip.file('word/fontTable.xml', FONT_TABLE_XML);

  return zip.generateAsync({
    type: 'uint8array',
    compression: 'DEFLATE',
    compressionOptions: { level: 6 },
    mimeType: DOCX_MIME,
  });
}

export async function generateBlankTemplate(id: TemplateScenarioId): Promise<GeneratedTemplate> {
  const meta = getBlankTemplateMeta(id);
  return { meta, fileName: meta.fileName, bytes: await buildBlankTemplate(id) };
}

export async function generateAllBlankTemplates(): Promise<GeneratedTemplate[]> {
  return Promise.all(BLANK_TEMPLATES.map((meta) => generateBlankTemplate(meta.id)));
}
