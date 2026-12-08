/**
 * presets.ts — 内置场景预设规则包（大一到大四 · 6 大高校高频表格）.
 *
 * Every preset is plain data validated by `validateRulePack`. Switching a preset
 * is a pure data swap: the same document is immediately re-judged by another
 * standard, no re-upload and no network.
 */
import { withNamingTemplate } from '../core/fileNaming';
import type { FieldRule, RulePack } from '../types';
import { ETHNIC_GROUPS, PROVINCE_CODES, scholarshipRulePack } from './scholarshipRulePack';

export interface ScenarioPreset {
  id: string;
  /** Compact label for the top-bar switcher. */
  shortLabel: string;
  /** Full scenario name shown in the rule drawer. */
  scenario: string;
  pack: RulePack;
}

/** Fields shared by every preset — the parts of a 申请表 that never change. */
const IDENTITY_FIELDS: FieldRule[] = [
  {
    key: 'name',
    label: '姓名',
    aliases: ['姓名', '学生姓名', '申请人姓名'],
    required: true,
    kind: 'text',
  },
  {
    key: 'gender',
    label: '性别',
    aliases: ['性别'],
    required: true,
    kind: 'gender',
    allowedValues: ['男', '女'],
  },
  {
    key: 'studentId',
    label: '学号',
    aliases: ['学号', '学生学号'],
    required: true,
    kind: 'studentId',
  },
  {
    key: 'ethnic',
    label: '民族',
    aliases: ['民族'],
    required: true,
    kind: 'ethnic',
    requiredSuffix: '族',
  },
  {
    key: 'political',
    label: '政治面貌',
    aliases: ['政治面貌', '政治面目'],
    required: true,
    kind: 'political',
    allowedValues: ['中共党员', '中共预备党员', '共青团员', '群众', '民主党派'],
    aliasMap: {
      党员: '中共党员',
      预备党员: '中共预备党员',
      团员: '共青团员',
      共青团: '共青团员',
      中共党员: '中共党员',
    },
  },
  {
    key: 'birthYearMonth',
    label: '出生年月',
    aliases: ['出生年月', '出生日期'],
    required: true,
    kind: 'yearMonth',
    autoFix: true,
  },
  {
    key: 'enrollmentDate',
    label: '入学时间',
    aliases: ['入学时间', '入学年月', '入校时间'],
    required: true,
    kind: 'yearMonth',
    autoFix: true,
  },
  {
    key: 'idCard',
    label: '身份证号',
    aliases: ['身份证号', '身份证号码', '居民身份证号'],
    required: true,
    kind: 'idCard',
  },
  {
    key: 'phone',
    label: '联系电话',
    aliases: ['联系电话', '手机号码', '手机号'],
    required: true,
    kind: 'phone',
  },
  {
    key: 'college',
    label: '学院',
    aliases: ['学院', '院系', '所在学院', '二级学院', '所属学院'],
    required: false,
    kind: 'text',
  },
];

const CLASS_FIELD: FieldRule = {
  key: 'className',
  label: '班级',
  aliases: ['班级', '专业班级', '所在班级', '行政班'],
  required: true,
  kind: 'text',
};

const CROSS_CHECKS: RulePack['crossChecks'] = [
  { id: 'id-gender', kind: 'idGender', from: 'idCard', to: 'gender', severity: 'error', enabled: true },
  {
    id: 'id-birth',
    kind: 'idBirthYearMonth',
    from: 'idCard',
    to: 'birthYearMonth',
    severity: 'error',
    enabled: true,
  },
];

const STUDENT_ID_BOUNDS: RulePack['studentId'] = {
  minDigits: 8,
  maxDigits: 16,
  patternDescription: '8–16 位纯数字',
};

const ID_CARD_BOUNDS: RulePack['idCard'] = {
  provinceCodes: PROVINCE_CODES,
  minYear: 1900,
  maxYear: 2026,
};

/** 预设 1：国奖 / 国家助学金申请表 — the v1.1 tuned configuration, unchanged. */
const scholarshipPreset: RulePack = scholarshipRulePack;

/** 预设 2：优秀团员 / 三好学生评优表 — 评优评先 场景。 */
const meritPack: RulePack = withNamingTemplate(
  {
    ...scholarshipRulePack,
    id: 'cn-uni-merit-v1',
    name: '高校优秀团员 / 三好学生评优评先表规范',
    version: '1.0.0',
    description:
      '适用于优秀团员、三好学生、优秀学生干部等评优评先材料：命名须带班级，主要事迹与个人总结不少于 150 字，政治面貌与班级字段从严校验。',
    updatedAt: '2026-12-08',
    fileName: {
      ...scholarshipRulePack.fileName,
      defaultFormName: '三好学生评优表',
    },
    dates: { targetFormat: 'YYYY.MM' },
    studentId: STUDENT_ID_BOUNDS,
    layout: { pageBreakSeverity: 'warning' },
    idCard: ID_CARD_BOUNDS,
    ethnicGroups: ETHNIC_GROUPS,
    fields: [
      ...IDENTITY_FIELDS,
      {
        key: 'className',
        label: '班级',
        aliases: ['班级', '专业班级', '所在班级', '行政班'],
        required: true,
        kind: 'text',
      },
      {
        key: 'deeds',
        label: '主要事迹',
        aliases: ['主要事迹', '个人总结', '先进事迹', '主要事迹/个人总结'],
        required: true,
        kind: 'longText',
        minLength: 150,
        minLengthSeverity: 'warning',
      },
    ],
    crossChecks: CROSS_CHECKS,
  },
  ['className', 'studentId', 'name', 'docTitle'],
  '-',
);

/** 预设 3：入党积极分子 / 推优考察表 — 党团材料严谨排版场景。 */
const partyPack: RulePack = withNamingTemplate(
  {
    ...scholarshipRulePack,
    id: 'cn-uni-party-v1',
    name: '高校入党积极分子 / 推优考察表规范',
    version: '1.0.0',
    description:
      '适用于入党积极分子、推优考察等党团材料：命名固定为「学号-姓名-入党推优考察表」，日期统一为 YYYY年MM月，严禁跨页，个人自传不少于 200 字。',
    updatedAt: '2026-12-08',
    fileName: {
      ...scholarshipRulePack.fileName,
      defaultFormName: '入党推优考察表',
    },
    dates: { targetFormat: 'YYYY年MM月' },
    studentId: STUDENT_ID_BOUNDS,
    layout: { pageBreakSeverity: 'error' },
    idCard: ID_CARD_BOUNDS,
    ethnicGroups: ETHNIC_GROUPS,
    fields: [
      ...IDENTITY_FIELDS,
      {
        key: 'className',
        label: '班级',
        aliases: ['班级', '专业班级', '所在班级', '行政班'],
        required: false,
        kind: 'text',
      },
      {
        key: 'leagueJoinDate',
        label: '入团时间',
        aliases: ['入团时间', '入团年月', '加入共青团时间'],
        required: false,
        kind: 'yearMonth',
        autoFix: true,
      },
      {
        key: 'autobiography',
        label: '个人自传',
        aliases: ['个人自传', '自传', '思想汇报', '个人自传/思想汇报'],
        required: true,
        kind: 'longText',
        minLength: 200,
        minLengthSeverity: 'warning',
      },
    ],
    crossChecks: CROSS_CHECKS,
  },
  ['studentId', 'name', 'docTitle'],
  '-',
);

/** 预设 4：家庭经济困难认定表 — 资助认定高频表，空项与勾选项从严。 */
const aidPack: RulePack = withNamingTemplate(
  {
    ...scholarshipRulePack,
    id: 'cn-uni-aid-v1',
    name: '高校家庭经济困难学生认定表规范',
    version: '1.0.0',
    description:
      '适用于家庭经济困难认定与各类资助申请材料：命名固定为「学号-姓名-家庭经济困难认定表」，家庭人口与人均年收入不得空缺，资助申请理由不少于 100 字，认定类型等勾选项须填写。',
    updatedAt: '2026-12-08',
    fileName: {
      ...scholarshipRulePack.fileName,
      defaultFormName: '家庭经济困难认定表',
    },
    dates: { targetFormat: 'YYYY.MM' },
    studentId: STUDENT_ID_BOUNDS,
    layout: { pageBreakSeverity: 'warning' },
    idCard: ID_CARD_BOUNDS,
    ethnicGroups: ETHNIC_GROUPS,
    fields: [
      ...IDENTITY_FIELDS,
      CLASS_FIELD,
      {
        key: 'familySize',
        label: '家庭人口',
        aliases: ['家庭人口', '家庭人口数', '家庭人数'],
        required: true,
        kind: 'text',
      },
      {
        key: 'perCapitaIncome',
        label: '人均年收入',
        aliases: ['人均年收入', '家庭人均年收入', '人均收入'],
        required: true,
        kind: 'text',
      },
      {
        key: 'hardshipType',
        label: '认定类型',
        aliases: ['认定类型', '困难类型', '家庭经济困难类型', '认定等级'],
        required: true,
        kind: 'text',
      },
      {
        key: 'aidReason',
        label: '资助申请理由',
        aliases: ['资助申请理由', '申请理由', '家庭经济情况说明', '资助申请理由/家庭情况'],
        required: true,
        kind: 'longText',
        minLength: 100,
        minLengthSeverity: 'warning',
      },
    ],
    crossChecks: CROSS_CHECKS,
  },
  ['studentId', 'name', 'docTitle'],
  '-',
);

/** 预设 5：毕业生登记表 / 就业推荐表 / 制式简历表 — 档案装订场景。 */
const graduatePack: RulePack = withNamingTemplate(
  {
    ...scholarshipRulePack,
    id: 'cn-uni-graduate-v1',
    name: '高校毕业生登记与就业推荐表规范',
    version: '1.0.0',
    description:
      '适用于《毕业生登记表》《毕业生就业推荐表》及校发制式 Word《个人简历表》：生源地与专业须写全称，毕业时间与出生年月格式统一，严禁串页破坏档案装订，个人鉴定不少于 150 字。',
    updatedAt: '2026-12-08',
    fileName: {
      ...scholarshipRulePack.fileName,
      defaultFormName: '毕业生登记表',
    },
    dates: { targetFormat: 'YYYY年MM月' },
    studentId: STUDENT_ID_BOUNDS,
    layout: { pageBreakSeverity: 'error' },
    idCard: ID_CARD_BOUNDS,
    ethnicGroups: ETHNIC_GROUPS,
    fields: [
      ...IDENTITY_FIELDS,
      CLASS_FIELD,
      {
        key: 'hometown',
        label: '生源地',
        aliases: ['生源地', '生源所在地', '籍贯', '生源地/籍贯'],
        required: true,
        kind: 'text',
      },
      {
        key: 'major',
        label: '专业',
        aliases: ['专业', '专业名称', '专业全称', '所学专业'],
        required: true,
        kind: 'text',
      },
      {
        key: 'graduationDate',
        label: '毕业时间',
        aliases: ['毕业时间', '毕业年月', '预计毕业时间'],
        required: true,
        kind: 'yearMonth',
        autoFix: true,
      },
      {
        key: 'selfEvaluation',
        label: '个人鉴定',
        aliases: ['个人鉴定', '自我评价', '个人鉴定/自我评价', '个人总结'],
        required: true,
        kind: 'longText',
        minLength: 150,
        minLengthSeverity: 'warning',
      },
    ],
    crossChecks: CROSS_CHECKS,
  },
  ['studentId', 'name', 'docTitle'],
  '-',
);

/** 预设 6：毕业实习鉴定表 / 大创项目申报书 — 实践环节材料。 */
const internshipPack: RulePack = withNamingTemplate(
  {
    ...scholarshipRulePack,
    id: 'cn-uni-internship-v1',
    name: '高校毕业实习鉴定与大创申报表规范',
    version: '1.0.0',
    description:
      '适用于《毕业实习鉴定表》与《大创项目申报书》：命名须带班级，实习单位 / 项目名称与指导教师不得空缺，实习总结或项目简介不少于 150 字，日期统一为 YYYY-MM。',
    updatedAt: '2026-12-08',
    fileName: {
      ...scholarshipRulePack.fileName,
      defaultFormName: '实习鉴定表',
    },
    dates: { targetFormat: 'YYYY-MM' },
    studentId: STUDENT_ID_BOUNDS,
    layout: { pageBreakSeverity: 'warning' },
    idCard: ID_CARD_BOUNDS,
    ethnicGroups: ETHNIC_GROUPS,
    fields: [
      ...IDENTITY_FIELDS,
      CLASS_FIELD,
      {
        key: 'organization',
        label: '实习单位',
        aliases: ['实习单位', '实习单位名称', '项目名称', '实习单位/项目名称'],
        required: true,
        kind: 'text',
      },
      {
        key: 'supervisor',
        label: '指导教师',
        aliases: ['指导教师', '指导老师', '校内指导教师'],
        required: true,
        kind: 'text',
      },
      {
        key: 'internshipStart',
        label: '实习开始时间',
        aliases: ['实习开始时间', '实习起始时间', '项目起始时间'],
        required: false,
        kind: 'yearMonth',
        autoFix: true,
      },
      {
        key: 'summary',
        label: '实习总结',
        aliases: ['实习总结', '项目简介', '实习总结/项目简介', '实习内容'],
        required: true,
        kind: 'longText',
        minLength: 150,
        minLengthSeverity: 'warning',
      },
    ],
    crossChecks: CROSS_CHECKS,
  },
  ['className', 'studentId', 'name', 'docTitle'],
  '-',
);

export const SCENARIO_PRESETS: ScenarioPreset[] = [
  {
    id: scholarshipPreset.id,
    shortLabel: '国奖/助学金',
    scenario: '国奖 / 国家助学金申请表',
    pack: scholarshipPreset,
  },
  {
    id: meritPack.id,
    shortLabel: '评优评先',
    scenario: '优秀团员 / 三好学生评优表',
    pack: meritPack,
  },
  {
    id: partyPack.id,
    shortLabel: '入党推优',
    scenario: '入党积极分子 / 推优考察表',
    pack: partyPack,
  },
  {
    id: aidPack.id,
    shortLabel: '困难认定',
    scenario: '家庭经济困难认定表',
    pack: aidPack,
  },
  {
    id: graduatePack.id,
    shortLabel: '毕业登记',
    scenario: '毕业生登记与就业推荐表',
    pack: graduatePack,
  },
  {
    id: internshipPack.id,
    shortLabel: '实习大创',
    scenario: '毕业实习鉴定与大创申报表',
    pack: internshipPack,
  },
];

/* ------------------------------------------------------------------ */
/* 场景矩阵（展示页第 3 屏 / 学生端空状态卡片）                        */
/* ------------------------------------------------------------------ */

export type MatrixTone = 'blue' | 'lemon' | 'indigo' | 'orange' | 'mint' | 'coral';

export interface ScenarioMatrixEntry {
  presetId: string;
  /** 大一 / 大二 / 大三 / 大四。 */
  grade: string;
  /** 卡片标题（人话）。 */
  title: string;
  /** 一句话说明这表是干什么的。 */
  tagline: string;
  /** 最易踩坑点——卡片上的高亮标签。 */
  pitfall: string;
  /** 卡片色标。 */
  tone: MatrixTone;
}

/** 按大一到大四排序的 6 大高频表格。 */
export const SCENARIO_MATRIX: ScenarioMatrixEntry[] = [
  {
    presetId: aidPack.id,
    grade: '大一',
    title: '家庭经济困难认定表',
    tagline: '入学第一件事，认定通过才能拿各类资助',
    pitfall: '家庭人口、人均年收入空着直接被退回',
    tone: 'mint',
  },
  {
    presetId: scholarshipPreset.id,
    grade: '大一 / 大二',
    title: '奖助学金申请表',
    tagline: '国奖、国励、助学金都用同一张表',
    pitfall: '申请理由字数不够，评审直接刷掉',
    tone: 'blue',
  },
  {
    presetId: meritPack.id,
    grade: '大二',
    title: '评优评先申报表',
    tagline: '三好学生、优秀团员、优秀学生干部',
    pitfall: '命名漏了班级，班委没法归档',
    tone: 'lemon',
  },
  {
    presetId: partyPack.id,
    grade: '大三',
    title: '入党 / 推优考察表',
    tagline: '党团材料，格式要求最严',
    pitfall: '表格跨页被拆成两截，直接不合规',
    tone: 'indigo',
  },
  {
    presetId: internshipPack.id,
    grade: '大三',
    title: '毕业实习与大创申报表',
    tagline: '实习鉴定表 + 大创项目申报书',
    pitfall: '指导教师或实习单位漏填',
    tone: 'orange',
  },
  {
    presetId: graduatePack.id,
    grade: '大四',
    title: '毕业生登记与就业推荐表',
    tagline: '进档案的表，错了改起来最麻烦',
    pitfall: '生源地写简称、串页影响装订',
    tone: 'coral',
  },
];

export const DEFAULT_PRESET_ID = scholarshipPreset.id;

export function getPresetById(id: string): ScenarioPreset | undefined {
  return SCENARIO_PRESETS.find((preset) => preset.id === id);
}

export function getDefaultPreset(): ScenarioPreset {
  const preset = getPresetById(DEFAULT_PRESET_ID);
  if (!preset) throw new Error('默认场景预设缺失');
  return preset;
}

export { scholarshipPreset, meritPack, partyPack, aidPack, graduatePack, internshipPack };
