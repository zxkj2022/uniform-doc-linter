import { useEffect, useState } from 'react';
import { Landmark, Moon, SlidersHorizontal, Sun, UserRoundCheck, UsersRound } from 'lucide-react';
import { SCENARIO_PRESETS } from '../rules/presets';
import { BrandLogo } from './BrandLogo';

export type WorkbenchMode = 'single' | 'batch';
export type NavKey = 'home' | 'student' | 'monitor' | 'affairs';

export const NAV_ITEMS = [
  { key: 'student', label: '学生自查', shortLabel: '自查', Icon: UserRoundCheck },
  { key: 'monitor', label: '班委批审', shortLabel: '班委', Icon: UsersRound },
  { key: 'affairs', label: '学工部工作台', shortLabel: '学工部', Icon: Landmark },
] as const;

export interface TopBarProps {
  nav: NavKey;
  onNavChange: (nav: NavKey) => void;
  onOpenRules?: () => void;
  inlineStandard?: boolean;
  sceneLabel: string;
}

function ThemeSwitch() {
  const [dark, setDark] = useState(() => document.documentElement.dataset.theme === 'dark');
  const label = dark ? '切换到冷白实验室' : '切换到暗夜实验室';
  const Icon = dark ? Sun : Moon;

  function toggle() {
    const theme = dark ? 'light' : 'dark';
    document.documentElement.dataset.theme = theme;
    document.querySelector('meta[name="theme-color"]')?.setAttribute('content', dark ? '#F7F9FC' : '#0B1120');
    setDark(!dark);
    try {
      localStorage.setItem('uniform-theme', theme);
    } catch { /* 仅在当前页面使用选定主题。 */ }
  }

  return (
    <button type="button" aria-label={label} title={label} onClick={toggle}
      className="grid size-9 shrink-0 place-items-center rounded-lg border border-line bg-surface text-ink transition-colors hover:border-accent/40 hover:text-signal-ink">
      <Icon className="size-[17px]" strokeWidth={1.75} aria-hidden />
    </button>
  );
}

export function TopBar({ nav, onNavChange, onOpenRules, sceneLabel, inlineStandard = false }: TopBarProps) {
  const [compact, setCompact] = useState(false);

  useEffect(() => {
    const mobile = window.matchMedia('(max-width: 767px)');
    let lastY = window.scrollY;
    function onScroll() {
      const y = Math.max(0, window.scrollY);
      if (y !== lastY) setCompact(y > 80 && y > lastY);
      lastY = y;
    }
    function listen() {
      lastY = window.scrollY;
      setCompact(false);
      if (mobile.matches) window.addEventListener('scroll', onScroll, { passive: true });
      else window.removeEventListener('scroll', onScroll);
    }
    listen();
    mobile.addEventListener('change', listen);
    return () => {
      mobile.removeEventListener('change', listen);
      window.removeEventListener('scroll', onScroll);
    };
  }, []);

  return (
    <header id="app-header" data-compact={compact}
      className="sticky top-0 z-30 border-b border-line bg-surface/85 backdrop-blur-md">
      <div className="mx-auto grid max-w-[1248px] grid-cols-[auto_minmax(0,1fr)] grid-rows-[52px_48px] items-center gap-x-2 px-4 sm:px-6 md:grid-cols-[minmax(0,1fr)_auto_minmax(0,1fr)] md:grid-rows-[68px]">
        <button type="button" onClick={() => onNavChange('home')} aria-label="格度 UniForm，返回首页" title="回到首页概览"
          className="flex items-center gap-1.5 justify-self-start whitespace-nowrap rounded-md text-ink sm:gap-2">
          <BrandLogo size={32} />
          <span className="text-lg font-bold tracking-tight">格度</span>
          <span className="font-mono text-[13px] font-medium tracking-tight text-muted max-[350px]:hidden">UniForm</span>
        </button>

        <nav aria-label="主导航" className="segments relative isolate order-last col-span-2 grid grid-cols-3 rounded-lg bg-instrument p-1 md:order-none md:col-span-1">
          <span aria-hidden className="nav-pill pointer-events-none absolute inset-y-1 left-1 -z-10 rounded-md border border-line bg-surface shadow-sm"
            style={{ opacity: nav === 'home' ? 0 : 1, transform: `translateX(${Math.max(0, NAV_ITEMS.findIndex(item => item.key === nav)) * 100}%)` }} />
          {NAV_ITEMS.map(({ key, label, shortLabel, Icon }) => (
            <button key={key} type="button" aria-current={key === nav ? 'page' : undefined}
              onClick={() => onNavChange(key)}
              className="relative z-[1] inline-flex h-8 flex-1 items-center justify-center gap-1.5 whitespace-nowrap rounded-md px-2 text-[13px] font-medium text-ink/70 transition-colors hover:text-ink dark:text-muted dark:hover:text-ink md:flex-none lg:gap-2 lg:px-4">
              <Icon className="size-4" strokeWidth={1.7} aria-hidden />
              <span className="hidden sm:inline">{label}</span>
              <span className="sm:hidden">{shortLabel}</span>
            </button>
          ))}
        </nav>

        <div className="flex min-w-0 max-w-full items-center justify-self-end gap-2 sm:gap-3">
          {onOpenRules ? (
            <button type="button" aria-label={inlineStandard ? '本表检查标准' : `切换表格场景：${sceneLabel}`} onClick={onOpenRules} title="切换表格场景或查看本表检查标准"
              className={`inline-flex h-9 min-w-0 items-center gap-2 rounded-lg text-xs transition-colors ${inlineStandard
                ? 'px-1 text-muted hover:bg-instrument hover:text-ink'
                : 'border border-line bg-surface px-2.5 font-medium text-ink hover:border-accent/40 hover:bg-accent/[0.04] lg:px-3'}`}>
              <SlidersHorizontal className="size-3.5 shrink-0 text-muted" strokeWidth={1.75} aria-hidden />
              <span className="truncate">{inlineStandard ? `本表：${sceneLabel}` : `标准：${sceneLabel}`}</span>
            </button>
          ) : (
            <span className="truncate text-xs font-medium text-muted" title={sceneLabel}>
              <span className="sm:hidden">制式练习</span><span className="hidden sm:inline">{sceneLabel}</span>
            </span>
          )}
          <ThemeSwitch />
        </div>
      </div>
    </header>
  );
}

/** 场景菜单（供 RuleDrawer 复用）：自动识别 + 9 套预设。 */
export const SCENE_MODE_AUTO = 'auto';

export function sceneModeLabel(mode: string): string {
  if (mode === SCENE_MODE_AUTO) return '自动识别';
  return SCENARIO_PRESETS.find((preset) => preset.id === mode)?.shortLabel ?? '自定义标准';
}
