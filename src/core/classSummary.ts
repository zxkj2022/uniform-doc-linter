/** 全班规范归档汇总 CSV：RFC 4180 quoting + Excel 文本保护。 */
import { escapeCsvCell, UTF8_BOM } from './csvExport';

export interface ClassSummaryRow {
  序号: string | number;
  原文件名: string;
  归档文件名: string;
  姓名: string;
  学号: string;
  性别: string;
  民族: string;
  政治面貌: string;
  出生年月: string;
  入学时间: string;
  身份证号: string;
  联系电话: string;
  所属学院: string;
  班级: string;
  代修前评分: string | number;
  代修后评分: string | number;
  自动代修项数: string | number;
  核验状态: string;
  剩余需处理项: string;
}

export const CLASS_SUMMARY_HEADERS: readonly (keyof ClassSummaryRow)[] = [
  '序号', '原文件名', '归档文件名', '姓名', '学号', '性别', '民族', '政治面貌',
  '出生年月', '入学时间', '身份证号', '联系电话', '所属学院', '班级', '代修前评分',
  '代修后评分', '自动代修项数', '核验状态', '剩余需处理项',
];

function safeCell(value: string | number): string {
  const text = String(value ?? '');
  if (/^(?:\d{11,}|0\d+)$/.test(text)) return escapeCsvCell(`="${text}"`);
  const safe = /^[=+\-@]/.test(text) ? `'${text}` : text;
  return escapeCsvCell(safe);
}

export function buildClassSummaryCsv(rows: ClassSummaryRow[]): string {
  const lines = [
    CLASS_SUMMARY_HEADERS.map((header) => escapeCsvCell(header)).join(','),
    ...rows.map((row) => CLASS_SUMMARY_HEADERS.map((header) => safeCell(row[header])).join(',')),
  ];
  return `${UTF8_BOM}${lines.join('\r\n')}\r\n`;
}
