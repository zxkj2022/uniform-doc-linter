import { ChevronDown, SlidersHorizontal } from 'lucide-react';
import { SCENARIO_PRESETS } from '../rules/presets';
import { BrandLogo } from './BrandLogo';

export type WorkbenchMode = 'single' | 'batch';

/** 三段式核心工作台导航（首页由品牌 Logo 承担）。 */
export type NavKey = 'home' | 'student' | 'monitor' | 'affairs';

export const NAV_ITEMS: {
  key: Exclude<NavKey, 'home'>;
  label: string;
  shortLabel: string;
}[] = [
  { key: 'student', label: '学生自查', shortLabel: '自查' },
  { key: 'monitor', label: '班委批审', shortLabel: '班委' },
  { key: 'affairs', label: '学工部工作台', shortLabel: '学工部' },
];

export interface TopBarProps {
  nav: NavKey;
  onNavChange: (nav: NavKey) => void;
  /** 打开右侧「场景 / 规则包」抽屉。 */
  onOpenRules?: () => void;
  /** 顶栏场景按钮上显示的一行紧凑文案。 */
  sceneLabel: string;
  /** 是否处于「自动识别（推荐）」。 */
  sceneAuto: boolean;
}

export function TopBar({ nav, onNavChange, onOpenRules, sceneLabel, sceneAuto }: TopBarProps) {
  return (
    <header id="app-header" className="sticky top-0 z-30 border-b border-line bg-surface/95 backdrop-blur">
      {/*
        移动端：品牌 + 场景入口占第一行，3 个核心 Tab 独占第二行（绝不相互挤压）；
        桌面端：三组元素收敛在同一行。
      */}
      <div className="mx-auto grid max-w-[1440px] grid-cols-[auto_minmax(0,1fr)] items-center gap-x-3 gap-y-2 px-4 py-2 sm:px-6 md:grid-cols-[minmax(0,1fr)_auto_minmax(0,1fr)] md:py-3">
        <button
          type="button"
          onClick={() => onNavChange('home')}
          aria-label="格度 UniForm，返回首页"
          className="flex items-center justify-self-start gap-2 overflow-visible rounded-[7px] border-0 bg-transparent py-1 text-left shadow-none focus:outline-none focus-visible:ring-2 focus-visible:ring-accent/40"
          title="回到首页概览"
        >
          <BrandLogo size={28} />
          <span className="whitespace-nowrap text-base font-extrabold tracking-[-0.02em] text-ink">格度</span>
          <span className="whitespace-nowrap font-mono text-2xs text-muted">UniForm</span>
        </button>

        <nav
          aria-label="主导航"
          className="order-last col-span-2 flex gap-1 overflow-visible rounded-[10px] bg-slate-100/90 p-1 md:order-none md:col-span-1"
        >
          {NAV_ITEMS.map((item) => (
            <button
              key={item.key}
              type="button"
              aria-current={item.key === nav ? 'page' : undefined}
              onClick={() => onNavChange(item.key)}
              className="h-8 flex-1 overflow-visible whitespace-nowrap rounded-[7px] border-0 px-3 text-[13px] text-muted hover:text-ink focus:outline-none focus-visible:ring-2 focus-visible:ring-accent/40 aria-[current=page]:bg-white aria-[current=page]:font-medium aria-[current=page]:text-ink aria-[current=page]:shadow-[0_1px_3px_rgba(15,23,42,0.10)] md:flex-none lg:px-4"
            >
              <span className="hidden sm:inline">{item.label}</span>
              <span className="sm:hidden">{item.shortLabel}</span>
            </button>
          ))}
        </nav>

        {/* 合并后的单入口：场景 / 规则包 */}
        {!onOpenRules ? (
          <span className="max-w-full justify-self-end truncate text-xs font-medium text-muted" title={sceneLabel}>
            <span className="sm:hidden">制式练习</span>
            <span className="hidden sm:inline">{sceneLabel}</span>
          </span>
        ) : <button
          type="button"
          onClick={onOpenRules}
          title="切换表格场景或查看本表检查标准"
          className="inline-flex max-w-full items-center justify-self-end gap-1.5 rounded-[10px] border border-slate-200 bg-surface px-2.5 py-1.5 text-xs font-medium text-ink transition-transform duration-150 hover:border-accent/40 hover:bg-accent/[0.04] active:scale-[0.98]"
        >
          <SlidersHorizontal className="h-3.5 w-3.5 text-subtle" strokeWidth={1.75} aria-hidden />
          <span className="max-w-[132px] truncate sm:max-w-[168px]">{sceneLabel}</span>
          {sceneAuto && (
            <span className="hidden items-center gap-1 rounded-md bg-signal-soft px-1.5 py-0.5 text-2xs text-signal-ink sm:inline-flex">
              <span className="h-1 w-1 rounded-full bg-signal" aria-hidden />
              自动
            </span>
          )}
          <ChevronDown className="h-3.5 w-3.5 text-subtle" strokeWidth={1.75} aria-hidden />
        </button>}
      </div>
    </header>
  );
}

/** 场景菜单（供 RuleDrawer 复用）：自动识别 + 9 套预设。 */
export const SCENE_MODE_AUTO = 'auto';

export function sceneModeLabel(mode: string, detectedPresetId?: string | null): string {
  if (mode !== SCENE_MODE_AUTO) {
    return SCENARIO_PRESETS.find((preset) => preset.id === mode)?.shortLabel ?? '自定义标准';
  }
  const detected = SCENARIO_PRESETS.find((preset) => preset.id === detectedPresetId);
  return detected ? `自动 · ${detected.shortLabel}` : '自动识别（推荐）';
}
