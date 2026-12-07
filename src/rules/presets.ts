/**
 * presets.ts — 内置场景预设规则包.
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
    studentId: {
      minDigits: 8,
      maxDigits: 16,
      patternDescription: '8–16 位纯数字',
    },
    layout: { pageBreakSeverity: 'warning' },
    idCard: {
      provinceCodes: PROVINCE_CODES,
      minYear: 1900,
      maxYear: 2026,
    },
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
    studentId: {
      minDigits: 8,
      maxDigits: 16,
      patternDescription: '8–16 位纯数字',
    },
    layout: { pageBreakSeverity: 'error' },
    idCard: {
      provinceCodes: PROVINCE_CODES,
      minYear: 1900,
      maxYear: 2026,
    },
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

export { scholarshipPreset, meritPack, partyPack };
