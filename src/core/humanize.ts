/**
 * humanize.ts — 把引擎的技术语言翻译成大学生能一眼看懂的人话.
 *
 * 前台只呈现「哪一格 · 错在哪 · 怎么改」三件事；原始坐标（`Table 1 · R2C4`）
 * 与错误码（`DATE_STYLE_MISMATCH`）折叠进「技术详情」，留给技术评委验货。
 *
 * 纯函数、零依赖：不改动任何诊断数据，只做展示层翻译。
 */
import { countMeaningfulChars, yearMonthExample } from './ruleEngine';
import type { Diagnostic, RulePack } from '../types';

/** 人话化之后的一条诊断：前台卡片直接消费这个结构。 */
export interface HumanizedDiagnostic {
  /** 定位词，如 `第 2 行 ·「民族」格`；文件级问题为 `整个文件`。 */
  location: string;
  /** 一句话人话标题，替代生硬的技术标题。 */
  headline: string;
  /** 通俗说明：到底错在哪。 */
  explanation: string;
  /** 明确怎么改。 */
  howToFix: string;
  /** 原始坐标 + 错误码，供「技术详情」展开。 */
  tech: string;
}

const COORDINATE_CELL = /Table\s*(\d+)\s*·\s*R(\d+)C(\d+)/;
const COORDINATE_TABLE = /^Table\s*(\d+)$/;

/** 错误码 → 是否有专属人话映射（测试用它校验覆盖完整性）。 */
export const HUMANIZED_CODES: readonly string[] = [
  'FILE_NAME_INVALID',
  'FILE_NAME_OK',
  'FONT_NOT_ALLOWED',
  'FONT_OK',
  'PAGE_BREAK_IN_TABLE',
  'MANUAL_BREAK_IN_TABLE',
  'MANUAL_BREAK_IN_BODY',
  'PAGINATION_OK',
  'ROW_HEIGHT_CLIP_RISK',
  'TEMPLATE_TABLE_COUNT',
  'TEMPLATE_DIMENSIONS',
  'TEMPLATE_MERGES',
  'TEMPLATE_HEADER_CHANGED',
  'FIELD_NOT_FOUND',
  'FIELD_REQUIRED',
  'FIELD_OK',
  'STUDENT_ID_INVALID',
  'STUDENT_ID_LENGTH_OUTLIER',
  'GENDER_INVALID',
  'ETHNIC_MISSING_SUFFIX',
  'ETHNIC_ALIAS',
  'PASTE_SHADING',
  'PASTE_CHARACTERS',
  'FLOATING_TEXTBOX',
  'ETHNIC_UNKNOWN',
  'POLITICAL_ALIAS',
  'POLITICAL_INVALID',
  'DATE_STYLE_MISMATCH',
  'DATE_IRREGULAR',
  'DATE_UNPARSEABLE',
  'DATE_OUT_OF_RANGE',
  'SIGNATURE_DATE_SPACE_MISSING',
  'SIGNATURE_DATE_TAB_REVIEW',
  'ID_LENGTH',
  'ID_FORMAT',
  'ID_REGION',
  'ID_DATE',
  'ID_CHECKSUM',
  'ID_INVALID',
  'PHONE_INVALID',
  'LONG_TEXT_TOO_SHORT',
  'LONG_TEXT_PUNCTUATION_STYLE',
  'SIGNATURE_LABEL_EXTRA_DOTS',
  'ACADEMIC_YEAR_DASH_MIXED',
  'CROSS_GENDER_MISMATCH',
  'CROSS_BIRTH_MISMATCH',
  'CROSS_OK',
  'PHOTO_MISSING',
  'PHOTO_ASPECT_DISTORTED',
  'PHOTO_TOO_LARGE',
  'PHOTO_SIZE_ABNORMAL',
  'PLACEHOLDER_RESIDUAL',
  'CHECKBOX_UNSELECTED',
  'TIMELINE_INCONSISTENT',
  'STALE_APPLICATION_DATE',
  /* v1.5.1 · 净表黑科技 */
  'TRAILING_EMPTY_PARAGRAPHS',
  'TRACK_CHANGES_UNACCEPTED',
  'COMMENTS_RESIDUAL',
  'AUTHOR_METADATA_RESIDUAL',
  'CUSTOM_METADATA_TRACKING',
  'RED_TEMPLATE_HINT_RESIDUAL',
  /* v1.5.1 · 复杂结构 */
  'OUTER_HEADER_UNFILLED',
  'SUBTABLE_ROW_INCOMPLETE',
  'TIMELINE_GAP_WARNING',
  'BUDGET_SUM_MISMATCH',
  /* v1.5.1 · 场景深度校验 */
  'BLIND_REVIEW_LEAK',
  'APPROVAL_SECTION_MISFILLED',
  'THESIS_TITLE_MISMATCH',
  'THESIS_DATE_ORDER',
  'INTERNSHIP_RANGE_INVALID',
  'INTERNSHIP_TOO_SHORT',
  'HOMETOWN_PRECISION',
  'STUDY_SPAN_MISMATCH',
  'PARTY_JOIN_DATE_MISSING',
  /* v1.5.1 · 跨文件风控 */
  'CROSS_FILE_ID_COLLISION',
  'TEXT_PLAGIARISM_RISK',
  'PHOTO_PLACEHOLDER_CLEARED',
  'ENCRYPTED_DOCX',
  'LEGACY_DOC_FORMAT',
  'FAKE_DOCX_FORMAT',
  'INVALID_OOXML_ARCHIVE',
];

/**
 * `Table 1 · R2C4` → `第 2 行 ·「民族」格`.
 *
 * 传入 `cellLabel` 时用字段名代替列号，学生不需要数第几列。
 */
export function humanizeCoordinate(coordinate: string, cellLabel?: string | null): string {
  const cell = coordinate.match(COORDINATE_CELL);
  if (cell) {
    const row = Number.parseInt(cell[2], 10);
    const col = Number.parseInt(cell[3], 10);
    return cellLabel ? `第 ${row} 行 ·「${cellLabel}」格` : `第 ${row} 行 · 第 ${col} 列`;
  }
  const table = coordinate.match(COORDINATE_TABLE);
  if (table) return `第 ${table[1]} 个表格`;
  return '整个文件';
}

/** 交叉核验的标题形如 `性别 · 身份证交叉核验`，取前半段才是字段名。 */
function cellLabelOf(diagnostic: Diagnostic): string | null {
  if (!diagnostic.fieldKey) return null;
  const head = diagnostic.title.split('·')[0]?.trim() ?? '';
  return head === '' ? null : head;
}

function quoted(value: string): string {
  return value.trim() === '' ? '（空）' : `「${value}」`;
}

/** 身份证类错误码共用的「怎么改」。 */
const ID_HOW_TO_FIX = '回表里逐位核对身份证号；如果是复制粘贴带进了空格或换行，删掉即可';

/**
 * 把一条诊断翻译成人话。
 *
 * @param pack 当前规则包——日期写法示例等文案需要跟随规则实时变化。
 */
export function humanizeDiagnostic(diagnostic: Diagnostic, pack: RulePack): HumanizedDiagnostic {
  const location = humanizeCoordinate(diagnostic.coordinate, cellLabelOf(diagnostic));
  const tech = diagnostic.coordinate
    ? `${diagnostic.coordinate} · ${diagnostic.code}`
    : diagnostic.code;

  const build = (
    headline: string,
    explanation: string,
    howToFix: string,
  ): HumanizedDiagnostic => ({ location, headline, explanation, howToFix, tech });

  switch (diagnostic.code) {
    /* ---------------- 文件层 ---------------- */
    case 'FILE_NAME_INVALID': {
      const rename = diagnostic.fix?.type === 'rename' ? diagnostic.fix.newFileName : null;
      return build(
        '文件名没按学院要求起',
        `学院要求文件名长这样：${diagnostic.expected}；你现在交的是${quoted(diagnostic.originalValue)}`,
        rename
          ? `点一下「一键修复」，系统会按表里的学号姓名自动改成「${rename}」`
          : `先把表里的学号、姓名补全，再把文件名改成 ${diagnostic.expected} 的样子`,
      );
    }

    /* ---------------- 排版层 ---------------- */
    case 'FONT_NOT_ALLOWED':
      return build(
        '用了学院没允许的字体',
        `${quoted(diagnostic.originalValue)}不在允许清单里，换台电脑或打印时可能被悄悄换成别的字形`,
        `回到 Word 里把这一处字体改成：${diagnostic.expected}`,
      );

    case 'PAGE_BREAK_IN_TABLE':
      return build(
        '表格被拆到两页了（串页）',
        '这一格中间出现了分页，整张表被 Word 拆成两页，打印出来会断成两截',
        '删掉表格里的手动分页符，或压缩表格前后的空行，让整张表回到同一页',
      );

    case 'MANUAL_BREAK_IN_TABLE':
      return build(
        '表格里被插了手动分页符',
        '分页符直接插在表格中间，会把表格版式撕裂',
        '在 Word 里打开「显示/隐藏编辑标记」，把表格里的「分页符」删掉',
      );

    case 'MANUAL_BREAK_IN_BODY':
      return build(
        '正文里有手动分页符',
        '正文被强制分页，如果不是有意分页，会多出半页空白',
        '确认是不是有意分页；不需要就删掉它',
      );

    case 'TEMPLATE_TABLE_COUNT':
    case 'TEMPLATE_DIMENSIONS':
    case 'TEMPLATE_MERGES':
    case 'TEMPLATE_HEADER_CHANGED':
      return build(diagnostic.title, diagnostic.message, '确认校准空表选对后，按原表恢复表头和行列结构');

    case 'ROW_HEIGHT_CLIP_RISK':
      return build(
        '这格行高被锁死了',
        '这格行高被锁死了，字可能被切掉半截，打印会缺字',
        '在 Word 里选中这一行 → 表格属性 → 行 → 把「固定值」改成「最小值」',
      );

    /* ---------------- 字段层 ---------------- */
    case 'FIELD_NOT_FOUND':
      return build(
        `表里找不到「${diagnostic.title}」这一栏`,
        '你用的可能不是学院发的标准模板，或者这一栏的表头文字被改过',
        `换用学院最新模板，或把表头文字改回「${diagnostic.title}」`,
      );

    case 'FIELD_REQUIRED':
      return build(
        `「${diagnostic.title}」还没填`,
        '这一栏是必填的，空着交上去会被直接退回',
        `在${location}里把「${diagnostic.title}」补上`,
      );

    case 'STUDENT_ID_INVALID':
      return build(
        '学号位数不对',
        `学号应该是 ${diagnostic.expected}，你现在填的是${quoted(diagnostic.originalValue)}`,
        '回表里核对学号，删掉多敲的数字或补齐漏掉的数字',
      );

    case 'STUDENT_ID_LENGTH_OUTLIER':
      return build(
        '学号位数和全班不一样',
        '这个学号位数和班里大多数同学不一样，快核对一下是不是多敲/漏敲了数字',
        '找学委核对花名册上的学号，确认是全班都这样写，还是你多敲/漏敲了',
      );

    case 'GENDER_INVALID':
      return build(
        '性别填的不是「男」或「女」',
        `这一栏只允许填 男 / 女，你现在填的是${quoted(diagnostic.originalValue)}`,
        '把它改成「男」或「女」',
      );

    case 'ETHNIC_ALIAS':
      return build('民族要写全称', diagnostic.message, `点「一键修复」改为「${diagnostic.expected}」`);

    case 'ETHNIC_MISSING_SUFFIX':
      return build(
        '民族少写了一个「族」字',
        `你写的是${quoted(diagnostic.originalValue)}，学院要求写全称「${diagnostic.expected}」`,
        '点一下「一键修复」自动补全，或手动改成全称',
      );

    case 'ETHNIC_UNKNOWN':
      return build(
        '民族不在 56 个民族名单里',
        `${quoted(diagnostic.originalValue)}不是规范写法`,
        '改成规范全称，例如 汉族、回族、维吾尔族',
      );

    case 'POLITICAL_ALIAS':
      return build(
        '政治面貌写的是简称',
        `${quoted(diagnostic.originalValue)}是简称，学院要求写标准全称「${diagnostic.expected}」`,
        '点一下「一键修复」自动换成全称',
      );

    case 'POLITICAL_INVALID':
      return build(
        '政治面貌不在允许范围内',
        diagnostic.message,
        diagnostic.expected.startsWith('请') ? diagnostic.expected : `改成下列之一：${diagnostic.expected}`,
      );

    case 'DATE_STYLE_MISMATCH':
      if (diagnostic.expected.endsWith('月') && diagnostic.originalValue.includes('/')) {
        return build('出生年月多写了具体日期', `你写的是「${diagnostic.originalValue}」，这一栏只需写到月份`,
          diagnostic.autoFixable
            ? `点一下「一键修复」，会统一成「${diagnostic.expected}」`
            : `此日期包含具体日，系统不会自动删除；请人工确认是否只保留年月`);
      }
      return build(
        '日期写法和其他人不一样',
        `格式和学院要求不统一（当前要求如 ${yearMonthExample(
          pack.dates.targetFormat,
        )}），点一键修复即可统一`,
        `点一下「一键修复」，会统一成「${diagnostic.expected}」`,
      );

    case 'DATE_IRREGULAR':
      return build(
        '日期写得不规范',
        diagnostic.autoFixable
          ? `你写的是${quoted(diagnostic.originalValue)}，这一栏只要求写到年月，而且不能夹空格或用斜杠`
          : `你写的是${quoted(diagnostic.originalValue)}，里面有已填写的具体日；自动改成年月会丢失信息`,
        diagnostic.autoFixable
          ? `点一下「一键修复」，会改成「${diagnostic.expected}」`
          : '请对照原始材料人工确认日期精度后再修改，系统不会自动删除具体日',
      );

    case 'DATE_UNPARSEABLE':
      return build(
        '这一格写的不是日期',
        `${quoted(diagnostic.originalValue)}认不出是哪年哪月`,
        `改成 ${diagnostic.expected}`,
      );

    case 'DATE_OUT_OF_RANGE':
      return build(
        '日期里的年份或月份不合法',
        `${quoted(diagnostic.originalValue)}里的年份或月份超出了正常范围`,
        `核对后改成 ${diagnostic.expected}`,
      );

    case 'SIGNATURE_DATE_SPACE_MISSING':
      return build(
        '落款日期未留手写空位',
        '签名、推荐或意见栏的日期中“年、月、日”间隔不足，打印后可能没有手写填写位置',
        '请在 Word 中调整日期间距，并检查打印预览，确保年月日之间留有手写空位',
      );

    case 'SIGNATURE_DATE_TAB_REVIEW':
      return build(
        '落款日期请检查打印预览',
        '这处日期用制表符排版，文本检查无法判断实际打印后的留白是否足够',
        '打开打印预览，确认年月日之间留有手写填写位置；本项不会自动修改',
      );

    case 'ID_LENGTH':
      return build(
        '身份证号位数不对',
        '身份证号应该是 18 位，你填的位数不对',
        ID_HOW_TO_FIX,
      );

    case 'ID_FORMAT':
      return build(
        '身份证号里有不该出现的字符',
        '身份证号前 17 位必须是数字，最后一位是数字或 X',
        ID_HOW_TO_FIX,
      );

    case 'ID_REGION':
      return build(
        '身份证号开头的地区码不对',
        '开头两位不属于真实的省级行政区',
        ID_HOW_TO_FIX,
      );

    case 'ID_DATE':
      return build(
        '身份证号里的出生日期不存在',
        '身份证号中间那段不是真实存在的日期',
        ID_HOW_TO_FIX,
      );

    case 'ID_CHECKSUM':
    case 'ID_INVALID':
      return build(
        '身份证号校验不通过',
        `按 GB 11643-1999 计算，${diagnostic.message}`,
        ID_HOW_TO_FIX,
      );

    case 'PHONE_INVALID':
      return build(
        '手机号格式不对',
        `${quoted(diagnostic.originalValue)}不是 11 位手机号`,
        `改成 ${diagnostic.expected}`,
      );

    case 'LONG_TEXT_TOO_SHORT':
      return build(
        `「${diagnostic.title}」字数不够`,
        `学院要求「${diagnostic.title}」${diagnostic.expected}，你现在写得还不够长`,
        '回到这一格把内容写足；别套模板，写自己的真实经历更容易过',
      );

    case 'LONG_TEXT_PUNCTUATION_STYLE':
      return build(
        `「${diagnostic.title}」的标点请核对`,
        `该字段中发现英文逗号 ${diagnostic.punctuationCounts?.comma ?? 0} 处、英文感叹号 ${diagnostic.punctuationCounts?.exclamation ?? 0} 处，请确认是否符合填写要求`,
        '人工检查英文逗号和感叹号是否应改为中文标点；系统不会自动修改正文',
      );

    case 'SIGNATURE_LABEL_EXTRA_DOTS':
      return build(
        '签名标签前的间隔号过多',
        '签名栏标签前出现多个连续间隔号，请人工确认是否符合模板排版',
        '人工核对签名栏排版，按模板保留合适的间隔；系统不会自动改动',
      );

    case 'ACADEMIC_YEAR_DASH_MIXED':
      return build(
        '学年连字符格式不统一',
        '正文或表格标题中的同一学年范围混用了全角与半角连字符，请人工核对并统一格式',
        '人工核对正文和表格标题中的学年写法，统一使用全角或半角连字符；系统不会自动改动',
      );

    /* ---------------- 交叉核验 ---------------- */
    case 'CROSS_GENDER_MISMATCH':
      return build(
        '性别和身份证号对不上',
        `按身份证号推算，性别应该是「${diagnostic.expected}」，但表里写的是${quoted(
          diagnostic.originalValue,
        )}`,
        '先确认身份证号有没有输错；都没错的话，把性别改成正确值',
      );

    case 'CROSS_BIRTH_MISMATCH':
      return build(
        '出生年月和身份证号对不上',
        `按身份证号推算，出生年月应该是「${diagnostic.expected}」，但表里写的是${quoted(
          diagnostic.originalValue,
        )}`,
        '先确认身份证号有没有输错；都没错的话，把出生年月改成正确值',
      );

    /* ---------------- v1.4 · 隐形雷区 ---------------- */
    case 'PHOTO_MISSING':
      return build(
        '照片格还没贴证件照',
        '右上角照片格是空的，还留着「粘贴一寸免冠近照」这类提示语，交上去会被当成没贴照片',
        '在 Word 里把光标放进照片格 → 插入 → 图片 → 选一张一寸免冠近照，把提示文字删掉',
      );

    case 'PHOTO_TOO_LARGE':
      return build(diagnostic.title, diagnostic.message, '在 Word 或 WPS 的「图片格式」中压缩图片，建议单张不超过 1 MB');

    case 'PHOTO_SIZE_ABNORMAL':
      return build(diagnostic.title, diagnostic.message, `在「图片格式」中锁定纵横比后调整大小，${diagnostic.expected}`);

    case 'PHOTO_ASPECT_DISTORTED':
      return build(
        '证件照被拉变形了',
        `照片的${diagnostic.originalValue}，一寸证件照应该是 5:7 左右，现在这样打印出来人会被拉扁或拉长`,
        '删掉这张照片，按 5:7 的一寸比例重新插入一张（宽 25mm × 高 35mm）',
      );

    case 'PLACEHOLDER_RESIDUAL':
      return build(
        '模板里的提示语没删干净',
        `这一格还留着模板自带的占位内容：${quoted(diagnostic.originalValue)}`,
        diagnostic.autoFixable
          ? '点「一键清理占位废话」把提示语删掉，再补上自己的真实内容'
          : '把占位提示整段删掉，换成自己的真实内容',
      );

    case 'CHECKBOX_UNSELECTED':
      return build(
        '方框一个都没勾',
        `请${diagnostic.expected}，否则审核时会被视为未填写。`,
        diagnostic.location ? '点击下方符合实际情况的选项即可勾选' : '请在原文中勾选符合实际情况的一项',
      );

    case 'TIMELINE_INCONSISTENT':
      return build(
        '时间线对不上',
        `${quoted(diagnostic.originalValue)} 比出生年月还早太多，明显是年份敲错了`,
        '回表里核对这一格的年份，改成符合真实经历的时间',
      );

    case 'STALE_APPLICATION_DATE':
      return build(
        '落款日期还是旧的',
        `${quoted(diagnostic.originalValue)} 不是今年的日期，多半是拿学长的旧表改的时候漏了底部年份`,
        `点一下「更新为当前年月」，改成「${diagnostic.expected}」`,
      );

    /* ---------------- v1.5.1 · 净表黑科技 ---------------- */
    case 'TRAILING_EMPTY_PARAGRAPHS':
      return build(
        '文末藏着空行，会多打一张白纸',
        `${diagnostic.originalValue}，打印时会在最后多出一张空白页，装订和页数都对不上`,
        '点「一键压扁文末空行」：多余的空段落直接删掉，只留一个压到 1pt 的段落',
      );

    case 'TRACK_CHANGES_UNACCEPTED':
      return build(
        '文档里还留着修订痕迹',
        `${diagnostic.originalValue}，老师打开就能看到你删掉过的内容，非常社死`,
        '点「一键接受全部修订」：插入的内容保留，删除的内容彻底消失',
      );

    case 'COMMENTS_RESIDUAL':
      return build(
        '文档里还留着批注',
        `${diagnostic.originalValue}，批注会暴露谁在什么时候提了什么意见`,
        '点「一键剥离全部批注」：批注、关系项与类型声明一起清干净，不留悬空引用',
      );

    case 'AUTHOR_METADATA_RESIDUAL':
      return build(
        '文档属性里还留着作者信息',
        `${diagnostic.originalValue}有记录，别人查看文件属性时就能看到身份信息`,
        '点「一键清空作者信息」，只清空文档属性中的作者和最后修改者，保留正文和其他属性',
      );

    case 'CUSTOM_METADATA_TRACKING':
      return build(
        '自定义属性里有账户或设备标记',
        `${diagnostic.originalValue}，可能包含软件账户或设备追踪信息；不会展示具体值`,
        '请在 Word/WPS 文件属性中人工确认是否需要保留；不要直接删除，以免影响其他自定义属性',
      );

    case 'RED_TEMPLATE_HINT_RESIDUAL':
      return build(
        '模板里的红字填表说明没删',
        `还有红字说明没删干净：${quoted(diagnostic.originalValue)}，交上去像没填完`,
        '点「一键清理红字说明」，只删红字提示语，不动你自己写的内容',
      );

    /* ---------------- v1.5.1 · 复杂结构 ---------------- */
    case 'OUTER_HEADER_UNFILLED':
      return build(
        `表外抬头「${diagnostic.title.replace('表外抬头 · ', '')}」还没填`,
        '表格外面那几行（学校 / 年级 / 班级 / 填表日期）还留着下划线或空白年月日',
        '在卡片里直接补全，系统会原地写回那一段，不会动表格',
      );

    case 'SUBTABLE_ROW_INCOMPLETE':
      return build(
        '明细表里有半截记录',
        `${diagnostic.message}，审核时会当成信息不完整`,
        '回到这一格把空着的关键列补上；如果确实没有，写「无」也比空着强',
      );

    case 'TIMELINE_GAP_WARNING':
      return build(
        '简历时间线断档太久',
        diagnostic.message,
        '核对这两行的时间；如果确实有间隔，在下一行补一句说明或把经历写全',
      );

    case 'BUDGET_SUM_MISMATCH':
      return build(
        '经费合计和分项对不上',
        `${diagnostic.message}，财务审核会直接退回`,
        `核对分项金额后，点「一键更正合计」把合计改成 ${diagnostic.expected}`,
      );

    /* ---------------- v1.5.1 · 场景深度校验 ---------------- */
    case 'BLIND_REVIEW_LEAK':
      return build(
        '盲审材料里泄露了身份信息',
        `${diagnostic.message}，盲审一旦被认出作者就作废`,
        '在上方填入姓名 / 学号 / 导师 / 学院简称后点「一键无损全文档盲审脱敏」',
      );

    case 'APPROVAL_SECTION_MISFILLED':
      return build(
        '审批栏被你自己填了',
        `${diagnostic.message}，代填审批意见属于违规`,
        '把这一格清空，留给任课教师 / 学院 / 教务处填写',
      );

    case 'THESIS_TITLE_MISMATCH':
      return build(
        '封面和表内的论文题目不一致',
        `${diagnostic.originalValue}，答辩材料核对时会被直接退回`,
        '把封面与表内的题目改成完全一致（一个字都不能差）',
      );

    case 'THESIS_DATE_ORDER':
      return build(
        '论文阶段时间顺序错了',
        `${diagnostic.message}，流程上说不通`,
        '核对开题、中期、答辩三个时间，改成依次推进',
      );

    case 'INTERNSHIP_RANGE_INVALID':
      return build(
        '实习结束日期早于开始日期',
        `你填的是${quoted(diagnostic.originalValue)}，结束时间比开始时间还早`,
        '回表里核对起止日期，改成「开始在前、结束在后」',
      );

    case 'INTERNSHIP_TOO_SHORT':
      return build(
        '实习时长明显过短',
        `${diagnostic.message}，学院一般要求不少于 2 周`,
        '核对起止日期；确实只有这么短，就在实习总结里说明原因',
      );

    case 'HOMETOWN_PRECISION':
      return build(
        '生源地只写到了省',
        `${quoted(diagnostic.originalValue)}只到省级，档案转递需要精确到地级市`,
        '改成「省 + 市」的写法，例如 浙江省杭州市',
      );

    case 'STUDY_SPAN_MISMATCH':
      return build(
        '入学到毕业的跨度与学制不符',
        `${diagnostic.message}，核对时会当成填写错误`,
        '核对入学时间、毕业时间与学制，改成三者互相吻合',
      );

    case 'PARTY_JOIN_DATE_MISSING':
      return build(
        '政治面貌是党员但没填入党时间',
        `${diagnostic.message}，组织关系转接时会被退回`,
        '在「入党时间」栏补上年月（写到你入党的那一年那一月）',
      );

    /* ---------------- v1.5.1 · 跨文件风控 ---------------- */
    case 'CROSS_FILE_ID_COLLISION':
      return build(
        '和别人的号码完全一样',
        `${diagnostic.message}，典型是拿室友旧表改漏了`,
        '核对自己的号码；如果确实填错，改成自己的真实号码后重新提交',
      );

    case 'TEXT_PLAGIARISM_RISK':
      return build(
        '申请理由和别人高度雷同',
        `${diagnostic.message}，老师一眼就能看出是互相抄的`,
        '用自己的话重写：写清具体时间、事情和你的真实做法',
      );

    case 'PHOTO_PLACEHOLDER_CLEARED':
      return build('照片格里的占位文字已清空', diagnostic.message, '不用改');

    /* ---------------- 格式防呆 ---------------- */
    case 'ENCRYPTED_DOCX':
      return build(diagnostic.title, diagnostic.message, '另存为未加密的 .docx 后再交');

    case 'LEGACY_DOC_FORMAT':
    case 'FAKE_DOCX_FORMAT':
      return build(
        '这个文件不是真正的 .docx',
        '这是老版 .doc（或硬改后缀的伪 .docx），请在 WPS/Word 里点“另存为 .docx”再交',
        '用 Word 或 WPS 打开 → 文件 → 另存为 → 选「Word 文档 (*.docx)」→ 重新上传',
      );

    case 'INVALID_OOXML_ARCHIVE':
      return build(
        '这个文件打不开',
        '它既不是 .docx 也不是旧版 .doc，可能是下载中断或被别的软件改坏了',
        '回原来那台电脑重新导出一次 .docx，再上传',
      );

    /* ---------------- 通过项 ---------------- */
    case 'FILE_NAME_OK':
    case 'FIELD_OK':
    case 'FONT_OK':
    case 'PAGINATION_OK':
    case 'CROSS_OK':
      return build('这一项没问题', diagnostic.message, '不用改');

    default:
      return build(
        diagnostic.title,
        diagnostic.message,
        diagnostic.expected ? `规范要求：${diagnostic.expected}` : '请按学院要求修改',
      );
  }
}

/** 一句话汇总，供班级群清单与台账摘要使用。 */
export function humanizeSummary(diagnostic: Diagnostic, pack: RulePack): string {
  const human = humanizeDiagnostic(diagnostic, pack);
  return `${human.headline}（${human.location}）`;
}

/* ------------------------------------------------------------------ */
/* 已通过项：具体规则名 + 精简核验结果（替代千篇一律的「这一项没问题」）      */
/* ------------------------------------------------------------------ */

/** 一条已通过项的可读摘要。 */
export interface PassSummary {
  /** 具体规则名，如 `民族规范` / `身份证校验码`。 */
  rule: string;
  /** 精简核验结果，如 `汉族` / `18 位校验通过`。 */
  result: string;
}

function compactValue(value: string, max = 18): string {
  const flat = value.replace(/\s+/g, ' ').trim();
  if (flat === '') return '（空）';
  return flat.length > max ? `${flat.slice(0, max)}…` : flat;
}

const FIELD_KIND_RULE: Record<string, string> = {
  text: '已填写',
  studentId: '学号位数',
  gender: '性别取值',
  ethnic: '民族规范',
  political: '政治面貌全称',
  yearMonth: '日期格式',
  idCard: '身份证校验码',
  phone: '手机号格式',
  longText: '字数达标',
};

function fieldPassSummary(diagnostic: Diagnostic, pack: RulePack): PassSummary {
  const field = pack.fields.find((item) => item.key === diagnostic.fieldKey);
  const label = field?.label ?? diagnostic.title;
  const kind = field?.kind ?? 'text';
  const value = diagnostic.originalValue.trim();

  switch (kind) {
    case 'idCard':
      return { rule: '身份证校验码', result: '18 位校验通过' };
    case 'studentId':
      return { rule: '学号位数', result: `${value.replace(/\s/g, '').length} 位纯数字` };
    case 'yearMonth':
      return { rule: `${label}格式`, result: compactValue(value) };
    case 'longText':
      return { rule: `${label}字数`, result: `${countMeaningfulChars(value)} 字` };
    case 'phone':
      return { rule: '手机号格式', result: compactValue(value) };
    case 'gender':
    case 'ethnic':
    case 'political':
      return { rule: FIELD_KIND_RULE[kind], result: compactValue(value) };
    default:
      return { rule: `${label}已填写`, result: compactValue(value) };
  }
}

/**
 * 把一条 `pass` 诊断压成「具体规则名 · 精简核验结果」。
 *
 * 展开「已通过 N 项规范核验」后，列表不再重复「这一项没问题」，
 * 而是直接告诉学生到底哪条规范通过了、核验结果是什么。
 */
export function passSummaryOf(diagnostic: Diagnostic, pack: RulePack): PassSummary {
  switch (diagnostic.code) {
    case 'FIELD_OK':
      return fieldPassSummary(diagnostic, pack);
    case 'FONT_OK':
      return { rule: '公文字体规范', result: compactValue(diagnostic.originalValue) };
    case 'FILE_NAME_OK':
      return { rule: '文件命名', result: compactValue(diagnostic.originalValue, 32) };
    case 'PAGINATION_OK':
      return { rule: '分页与串页', result: '整表未跨页' };
    case 'CROSS_OK':
      return { rule: '身份证交叉核验', result: compactValue(diagnostic.expected) };
    default:
      return {
        rule: diagnostic.title,
        result: compactValue(diagnostic.originalValue || diagnostic.expected),
      };
  }
}

/** `民族规范 · 汉族` —— 单行摘要文案。 */
export function formatPassSummary(diagnostic: Diagnostic, pack: RulePack): string {
  const summary = passSummaryOf(diagnostic, pack);
  return `${summary.rule} · ${summary.result}`;
}
