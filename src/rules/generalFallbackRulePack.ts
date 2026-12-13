/**
 * generalFallbackRulePack.ts — 通用公文基础兜底规则包（`cn-uni-general-v1`）.
 *
 * 用途：自动识别处于「低置信度」时（复学申请表、学术交流表、志愿者登记表等
 * 冷门 / 非标高校表格）回退使用，**只校验普适规范与真实雷区，绝不误报**。
 *
 * 铁律：
 *  - 不加入现有 9 套 `PRESETS` 数组，保证完全向后兼容；
 *  - 自身必须通过 `validateRulePack` 校验；
 *  - 所有字段一律 `required: false` —— 表里没这一栏就完全跳过，绝不报「缺项」；
 *  - 不声明任何场景专属字段（申请理由字数 / 入团时间 / 生源地 / 实习周数 / 严格表名后缀）；
 *  - 文件命名只要求「是个 .docx」，不强制任何命名模板后缀。
 */
import type { RulePack } from '../types';
import { ETHNIC_GROUPS, PROVINCE_CODES, scholarshipRulePack } from './scholarshipRulePack';

/** 通用公文常用字体白名单：命中白名单即视为规范，不做「必须用某一种」的强求。 */
const GENERAL_FONT_WHITELIST = [
  '宋体',
  'SimSun',
  '仿宋',
  'FangSong',
  '仿宋_GB2312',
  '黑体',
  'SimHei',
  '楷体',
  'KaiTi',
  '楷体_GB2312',
  '等线',
  'DengXian',
  '微软雅黑',
  'Microsoft YaHei',
  'Times New Roman',
  'Arial',
  'Calibri',
  'Cambria',
];

export const GENERAL_FALLBACK_RULE_PACK: RulePack = {
  id: 'cn-uni-general-v1',
  name: '通用公文基础校验',
  version: '1.0.0',
  description:
    '面向冷门 / 非标高校表格的通用兜底规则：只校验身份证校验码、日期格式内部一致性、公文字体白名单、固定行高裁切、文末空行、修订批注残留、模板占位废话、未勾选方框与证件照等普适规范，不强求任何场景专属字段。',
  updatedAt: '2026-12-09',
  fileName: {
    // 派生自 `templateTokens: ['docTitle']` → `^.+\.docx$`：任何 .docx 文件名都算合规。
    pattern: '^.+\\.docx$',
    patternDescription: '任意 .docx 文件名（通用兜底不强制命名模板）',
    example: '复学申请表.docx',
    renameTemplate: '{表名}.docx',
    defaultFormName: '申请表',
    templateTokens: ['docTitle'],
    separator: '-',
  },
  fonts: {
    whitelist: GENERAL_FONT_WHITELIST,
    // 通用兜底只用警告级别：字体不在白名单时提示风险，不直接判「必须改」。
    severity: 'warning',
  },
  layout: {
    // 冷门表常常天然跨页，绝不套用「必须一页内」的严格口径。
    pageBreakSeverity: 'warning',
  },
  dates: {
    targetFormat: 'YYYY.MM',
  },
  studentId: {
    // 兜底包不声明学号字段，这里的位数只用于派生命名正则（不会被触发）。
    minDigits: 4,
    maxDigits: 20,
    patternDescription: '学号位数（通用兜底不做要求）',
  },
  pagination: {
    renderedPageBreakSeverity: 'warning',
    manualBreakInTableSeverity: 'warning',
    manualBreakInBodySeverity: 'off',
  },
  idCard: {
    provinceCodes: PROVINCE_CODES,
    minYear: 1900,
    maxYear: 2026,
  },
  phone: {
    pattern: '^1[3-9]\\d{9}$',
    patternDescription: '11 位手机号，以 13–19 开头',
  },
  ethnicGroups: ETHNIC_GROUPS,
  fields: [
    {
      key: 'name',
      label: '姓名',
      aliases: ['姓名', '学生姓名', '申请人姓名', '申请人'],
      required: false,
      kind: 'text',
    },
    {
      key: 'idCard',
      label: '身份证号',
      aliases: ['身份证号', '身份证号码', '居民身份证号', '证件号码', '身份证'],
      // 仅在表内确实填写时校验 18 位校验码；空着不算错。
      required: false,
      kind: 'idCard',
    },
    {
      key: 'gender',
      label: '性别',
      aliases: ['性别', '学生性别'],
      required: false,
      // 通用表也可能用勾选项，只对明确的男、女进行交叉核验。
      kind: 'text',
    },
    {
      key: 'birthYearMonth',
      label: '出生年月',
      aliases: ['出生年月', '出生日期', '出生时间'],
      required: false,
      kind: 'yearMonth',
      autoFix: true,
    },
  ],
  crossChecks: scholarshipRulePack.crossChecks.map((rule) => ({ ...rule })),
  scoring: {
    base: 100,
    errorPenalty: 10,
    warningPenalty: 3,
  },
  // 场景专属深度校验一律关闭（blindReview / thesis / academic / internshipRange / graduateDeep）。
  features: {},
};
