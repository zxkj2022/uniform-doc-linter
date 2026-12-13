export const CHECKLIST_GROUPS = [
  { key: 'dates', short: 't', label: '关键时间节点', limit: 8 },
  { key: 'eligibility', short: 'q', label: '申报资格红线', limit: 8 },
  { key: 'paper', short: 'p', label: '纸质材料与装袋顺序', limit: 12 },
  { key: 'electronic', short: 'e', label: '电子版材料', limit: 6 },
  { key: 'other', short: 'm', label: '其他交付要求', limit: 5 },
] as const;

export type ChecklistKey = typeof CHECKLIST_GROUPS[number]['key'];
export type NoticeChecklist = Record<ChecklistKey, string[]>;

export function emptyChecklist(): NoticeChecklist {
  return { dates: [], eligibility: [], paper: [], electronic: [], other: [] };
}
