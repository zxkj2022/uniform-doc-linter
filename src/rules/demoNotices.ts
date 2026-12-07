/**
 * demoNotices.ts — 2 份内置演示群通知.
 *
 * Realistic 高校 QQ / 微信群 wording, written so the deterministic compiler has
 * something meaningful to extract. Shared by the modal and the test suite.
 */

export interface DemoNotice {
  id: string;
  /** Button label in the compiler modal. */
  buttonLabel: string;
  /** Short scenario name. */
  title: string;
  text: string;
}

export const DEMO_NOTICES: DemoNotice[] = [
  {
    id: 'scholarship-office',
    buttonLabel: '填入：学工办助学金群通知',
    title: '学工办助学金群通知',
    text: [
      '【学工办通知】2025—2026 学年国家助学金申请材料提交要求：',
      '1. 电子版统一命名为 班级-学号-姓名-表名，例如 公共管理2401班-2024010101-林清扬-国家助学金申请表。',
      '2. 出生年月和入学时间统一用 2005年04月 这种写法，不要写到具体日期。',
      '3. 申请理由不少于 200 字，请如实撰写，不要套用模板。',
      '4. 表格严禁跨页，务必控制在一页内。',
      '5. 学号统一为 12 位学号，提交前请核对。',
      '6. 正文统一用宋体，不要使用微软雅黑。',
      '截止时间：本周五 18:00 前交班长汇总，逾期不再受理。',
    ].join('\n'),
  },
  {
    id: 'league-party',
    buttonLabel: '填入：团委入党推优通知',
    title: '团委入党推优通知',
    text: [
      '【团委通知】关于做好 2026 年上半年入党积极分子推优工作的通知：',
      '1. 报送材料统一命名为 学号_姓名_推优表，例如 2024010101_林清扬_推优表。',
      '2. 表内所有日期用 2005-04 格式填写，不要写成 2005.4。',
      '3. 个人自传至少 300 字，需结合个人成长经历撰写。',
      '4. 必须控制在一页纸内，不得跨页。',
      '5. 正文统一使用仿宋_GB2312，标题严禁使用黑体。',
      '请各班团支书于下周一前汇总报送。',
    ].join('\n'),
  },
];
