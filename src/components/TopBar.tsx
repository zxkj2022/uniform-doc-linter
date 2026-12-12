import { useCallback, useEffect, useLayoutEffect, useRef, useState } from 'react';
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
  onOpenRules: () => void;
  /** 顶栏场景按钮上显示的一行紧凑文案。 */
  sceneLabel: string;
  /** 是否处于「自动识别（推荐）」。 */
  sceneAuto: boolean;
}

/**
 * 顶栏瘦身 50%：只保留 3 组极简元素。
 *  - 左：品牌 Logo + 名称（点击回首页概览）；
 *  - 中：3 个核心工作台 Tab + 150ms–200ms 平滑滑动底部指示条；
 *  - 右：合并后的单入口「场景 / 规则包」紧凑按钮。
 */
export function TopBar({ nav, onNavChange, onOpenRules, sceneLabel, sceneAuto }: TopBarProps) {
  const headerRef = useRef<HTMLElement>(null);
  const tabRefs = useRef(new Map<string, HTMLButtonElement>());
  const listRef = useRef<HTMLDivElement>(null);
  const [indicator, setIndicator] = useState<{ left: number; width: number; visible: boolean }>({
    left: 0,
    width: 0,
    visible: false,
  });

  const measure = useCallback((): void => {
    const node = tabRefs.current.get(nav);
    if (!node) {
      setIndicator((prev) => ({ ...prev, visible: false }));
      return;
    }
    setIndicator({ left: node.offsetLeft, width: node.offsetWidth, visible: true });
  }, [nav]);

  useLayoutEffect(measure, [measure]);

  useLayoutEffect(() => {
    const header = headerRef.current;
    if (!header) return;
    const updateHeight = (): void => {
      document.documentElement.style.setProperty('--app-header-height', `${header.getBoundingClientRect().height}px`);
    };
    updateHeight();
    const observer = new ResizeObserver(updateHeight);
    observer.observe(header);
    return () => observer.disconnect();
  }, []);

  useEffect(() => {
    window.addEventListener('resize', measure);
    return () => window.removeEventListener('resize', measure);
  }, [measure]);

  return (
    <header ref={headerRef} className="sticky top-0 z-30 border-b border-line bg-surface/95 backdrop-blur">
      {/*
        移动端：品牌 + 场景入口占第一行，3 个核心 Tab 独占第二行（绝不相互挤压）；
        桌面端：三组元素收敛在同一行。
      */}
      <div className="mx-auto flex max-w-[1440px] flex-wrap items-center gap-x-3 gap-y-1 px-4 py-2 sm:px-6">
        <button
          type="button"
          onClick={() => onNavChange('home')}
          aria-label="格度 UniForm，返回首页"
          className="flex shrink-0 items-center gap-2 rounded px-1 py-1 text-left transition-transform duration-150 active:scale-[0.98]"
          title="回到首页概览"
        >
          <BrandLogo size={28} />
          <span className="whitespace-nowrap text-base font-extrabold tracking-[-0.02em] text-ink">格度</span>
          <span className="whitespace-nowrap font-mono text-2xs text-muted">UniForm</span>
        </button>

        {/* 3 个核心工作台 Tab + 平滑滑动底部指示条 */}
        <nav
          aria-label="主导航"
          className="order-3 w-full overflow-hidden sm:order-none sm:min-w-0 sm:w-auto sm:flex-1"
        >
          <div ref={listRef} className="relative flex items-center gap-1">
            {NAV_ITEMS.map((item) => {
              const active = item.key === nav;
              return (
                <button
                  key={item.key}
                  ref={(node) => {
                    if (node) tabRefs.current.set(item.key, node);
                    else tabRefs.current.delete(item.key);
                  }}
                  type="button"
                  aria-current={active ? 'page' : undefined}
                  onClick={() => onNavChange(item.key)}
                  className={`relative whitespace-nowrap px-2.5 py-1.5 text-xs font-medium transition-colors duration-150 sm:px-3 ${
                    active ? 'text-ink' : 'text-muted hover:text-ink'
                  }`}
                >
                  <span className="hidden sm:inline">{item.label}</span>
                  <span className="sm:hidden">{item.shortLabel}</span>
                </button>
              );
            })}
            <span
              aria-hidden
              className="pointer-events-none absolute bottom-0 h-[2px] rounded-full bg-accent transition-transform duration-150 ease-out"
              style={{
                width: indicator.width,
                transform: `translateX(${indicator.left}px)`,
                opacity: indicator.visible ? 1 : 0,
              }}
            />
          </div>
        </nav>

        {/* 合并后的单入口：场景 / 规则包 */}
        <button
          type="button"
          onClick={onOpenRules}
          title="切换表格场景或查看本表检查标准"
          className="ml-auto inline-flex shrink-0 items-center gap-1.5 rounded-full border border-line bg-surface px-2.5 py-1.5 text-xs font-medium text-ink transition-transform transition-colors duration-150 hover:border-accent/40 hover:bg-accent/[0.04] active:scale-[0.98] sm:ml-0"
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
        </button>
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
