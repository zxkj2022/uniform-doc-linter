/**
 * Default rule pack: 高校国家奖学金 / 评优评先申请表通用规范.
 *
 * The pack is plain data — the engine never hard-codes a rule. Swap the JSON
 * and the same document is judged by a different standard.
 */
import type { RulePack } from '../types';

/** GB/T 2260 province prefixes accepted by the ID card check. */
const PROVINCE_CODES = [
  '11', '12', '13', '14', '15',
  '21', '22', '23',
  '31', '32', '33', '34', '35', '36', '37',
  '41', '42', '43', '44', '45', '46',
  '50', '51', '52', '53', '54',
  '61', '62', '63', '64', '65',
  '71', '81', '82', '83',
];

/** The 56 ethnic groups of China, canonical full names. */
const ETHNIC_GROUPS = [
  '汉族', '蒙古族', '回族', '藏族', '维吾尔族', '苗族', '彝族', '壮族',
  '布依族', '朝鲜族', '满族', '侗族', '瑶族', '白族', '土家族', '哈尼族',
  '哈萨克族', '傣族', '黎族', '傈僳族', '佤族', '畲族', '高山族', '拉祜族',
  '水族', '东乡族', '纳西族', '景颇族', '柯尔克孜族', '土族', '达斡尔族', '仫佬族',
  '羌族', '布朗族', '撒拉族', '毛南族', '仡佬族', '锡伯族', '阿昌族', '普米族',
  '塔吉克族', '怒族', '乌孜别克族', '俄罗斯族', '鄂温克族', '德昂族', '保安族', '裕固族',
  '京族', '塔塔尔族', '独龙族', '鄂伦春族', '赫哲族', '门巴族', '珞巴族', '基诺族',
];

export const scholarshipRulePack: RulePack = {
  id: 'cn-uni-scholarship-v1',
  name: '高校国家奖学金 / 评优评先申请表通用规范',
  version: '1.4.0',
  description:
    '适用于高校国家奖学金、评优评先、三好学生等学工申请表的格式质检：文件命名、排版串页、字体白名单、必填字段与身份证交叉核验。',
  updatedAt: '2026-12-08',
  fileName: {
    pattern: '^\\d{8,16}-[^-\\s]{2,10}-.+\\.docx$',
    patternDescription: '学号-姓名-表名.docx',
    example: '2024010101-林清扬-国家奖学金申请表.docx',
    renameTemplate: '{学号}-{姓名}-{表名}.docx',
    defaultFormName: '国家奖学金申请表',
    templateTokens: ['studentId', 'name', 'docTitle'],
    separator: '-',
  },
  layout: {
    pageBreakSeverity: 'warning',
  },
  fonts: {
    whitelist: [
      '宋体',
      'SimSun',
      '仿宋',
      '仿宋_GB2312',
      'FangSong',
      'Times New Roman',
      '方正小标宋简体',
      'FZXiaoBiaoSong-B05S',
      '华文中宋',
      'STZhongsong',
      '黑体',
      'SimHei',
      '楷体',
      '楷体_GB2312',
      'KaiTi',
      'KaiTi_GB2312',
    ],
    severity: 'warning',
  },
  dates: {
    targetFormat: 'YYYY.MM',
  },
  studentId: {
    minDigits: 8,
    maxDigits: 16,
    patternDescription: '8–16 位纯数字',
  },
  pagination: {
    renderedPageBreakSeverity: 'warning',
    manualBreakInTableSeverity: 'error',
    manualBreakInBodySeverity: 'warning',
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
      aliases: ['学号', '学生学号', '学籍号'],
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
      aliases: ['身份证号', '身份证号码', '居民身份证号', '身份证件号码'],
      required: true,
      kind: 'idCard',
    },
    {
      key: 'phone',
      label: '联系电话',
      aliases: ['联系电话', '手机号码', '手机号', '移动电话', '联系方式'],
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
    {
      key: 'className',
      label: '班级',
      aliases: ['班级', '专业班级', '所在班级', '行政班'],
      required: false,
      kind: 'text',
    },
    {
      key: 'reason',
      label: '申请理由',
      aliases: ['申请理由', '主要事迹', '申请理由/主要事迹', '个人实习小结', '个人总结'],
      required: true,
      kind: 'longText',
      minLength: 120,
      minLengthSeverity: 'warning',
    },
  ],
  crossChecks: [
    {
      id: 'id-gender',
      kind: 'idGender',
      from: 'idCard',
      to: 'gender',
      severity: 'error',
      enabled: true,
    },
    {
      id: 'id-birth',
      kind: 'idBirthYearMonth',
      from: 'idCard',
      to: 'birthYearMonth',
      severity: 'error',
      enabled: true,
    },
  ],
  scoring: {
    base: 100,
    errorPenalty: 12,
    warningPenalty: 4,
  },
};

export const ETHNIC_GROUP_COUNT = ETHNIC_GROUPS.length;
export { ETHNIC_GROUPS, PROVINCE_CODES };
