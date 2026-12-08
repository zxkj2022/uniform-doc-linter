/**
 * demoCatalog.ts — 演示集合的**静态契约**（数量与份数）.
 *
 * 刻意与 `demoGenerator.ts`（重型 OOXML 工厂）分离：
 *  - 顶栏 / 上传区按钮要显示「一键载入全班 N 份演示样表」，N 必须与实际载入的
 *    演示集合长度严格一致，绝不能再硬编码「7 份」；
 *  - 但演示工厂按需动态 `import()` 加载，按钮文案不能为了一个数字把整个
 *    工厂拖进首屏主包。
 *
 * `tests/v152.test.ts` 会断言这里的每个数字与真实集合长度一一对应。
 */

/** `DEMO_SAMPLES` —— 经典 7 份翻车 / 合规样表。 */
export const DEMO_SAMPLE_COUNT = 7;

/** `V14_DEMO_SAMPLES` —— 校园隐形雷区样表。 */
export const V14_DEMO_SAMPLE_COUNT = 2;

/** `V151_DEMO_SAMPLES` —— 净表黑科技 / 盲审泄密样表。 */
export const V151_DEMO_SAMPLE_COUNT = 2;

/** `generateV151CrossFileDemoFiles()` —— 跨文件撞号 + 雷同演示对。 */
export const CROSS_FILE_DEMO_FILE_COUNT = 2;

/** 班委批审 / 学工部「一键载入」实际落盘的总份数。 */
export const BATCH_DEMO_FILE_COUNT = DEMO_SAMPLE_COUNT + CROSS_FILE_DEMO_FILE_COUNT;

/** 「一键载入全班 N 份演示样表」按钮文案。 */
export function batchDemoButtonLabel(): string {
  return `一键载入全班 ${BATCH_DEMO_FILE_COUNT} 份演示样表`;
}
