import { useEffect, useRef, useState } from 'react';
import { ChevronDown, Eye, EyeOff, Grid3x3, Lock, SlidersHorizontal } from 'lucide-react';
import { SCENARIO_PRESETS } from '../rules/presets';

export type WorkbenchMode = 'single' | 'batch';

/** 四段式导航：首页概览 / 学生自查 / 班委批审 / 学工部工作台。 */
export type NavKey = 'home' | 'student' | 'monitor' | 'affairs';

export const NAV_ITEMS: {
  key: NavKey;
  label: string;
  shortLabel: string;
  /** 角色强调色——切端时导航与工作台同步响应。 */
  activeClass: string;
  dotClass: string;
}[] = [
  {
    key: 'home',
    label: '首页概览',
    shortLabel: '首页',
    activeClass: 'bg-[#2563EB] text-white',
    dotClass: 'bg-[#2563EB]',
  },
  {
    key: 'student',
    label: '学生自查',
    shortLabel: '自查',
    activeClass: 'bg-[#2563EB] text-white',
    dotClass: 'bg-[#2563EB]',
  },
  {
    key: 'monitor',
    label: '班委批审',
    shortLabel: '班委',
    activeClass: 'bg-[#4F46E5] text-white',
    dotClass: 'bg-[#4F46E5]',
  },
  {
    key: 'affairs',
    label: '学工部工作台',
    shortLabel: '学工部',
    activeClass: 'bg-[#EA580C] text-white',
    dotClass: 'bg-[#EA580C]',
  },
];

interface TopBarProps {
  nav: NavKey;
  onNavChange: (nav: NavKey) => void;
  onOpenRules: () => void;
  rulePackName: string;
  rulePackVersion: string;
  /** Id of the preset in effect, or `null` once rules were compiled by hand. */
  activePresetId: string | null;
  onPresetChange: (presetId: string) => void;
  /** 全站「隐私打码演示模式」是否开启。 */
  privacyMasked: boolean;
  onTogglePrivacyMask: () => void;
}

export function TopBar({
  nav,
  onNavChange,
  onOpenRules,
  rulePackName,
  rulePackVersion,
  activePresetId,
  onPresetChange,
  privacyMasked,
  onTogglePrivacyMask,
}: TopBarProps) {
  const [menuOpen, setMenuOpen] = useState(false);
  const menuRef = useRef<HTMLDivElement>(null);

  useEffect(() => {
    if (!menuOpen) return;
    const onPointerDown = (event: MouseEvent): void => {
      if (!menuRef.current?.contains(event.target as Node)) setMenuOpen(false);
    };
    const onKey = (event: KeyboardEvent): void => {
      if (event.key === 'Escape') setMenuOpen(false);
    };
    window.addEventListener('mousedown', onPointerDown);
    window.addEventListener('keydown', onKey);
    return () => {
      window.removeEventListener('mousedown', onPointerDown);
      window.removeEventListener('keydown', onKey);
    };
  }, [menuOpen]);

  const currentPreset = SCENARIO_PRESETS.find((preset) => preset.id === activePresetId);

  return (
    <header className="border-b border-line bg-surface/90 backdrop-blur md:sticky md:top-0 md:z-30">
      <div className="mx-auto flex max-w-[1440px] flex-wrap items-center gap-x-3 gap-y-2 px-4 py-2.5 sm:px-6">
        <button
          type="button"
          onClick={() => onNavChange('home')}
          className="flex items-center gap-2 rounded-full px-1 py-1 text-left"
          title="回到首页概览"
        >
          <span className="inline-flex h-7 w-7 items-center justify-center rounded-xl bg-accent text-white">
            <Grid3x3 className="h-4 w-4" strokeWidth={1.75} aria-hidden />
          </span>
          <span className="text-sm font-semibold tracking-tight text-ink">
            UniForm <span className="text-muted">·</span> 格度
          </span>
        </button>

        {/* 四段式胶囊导航 */}
        <nav
          aria-label="主导航"
          className="order-3 grid w-full grid-cols-4 gap-1 rounded-full border border-line bg-canvas p-1 sm:order-none sm:ml-2 sm:w-auto sm:flex"
        >
          {NAV_ITEMS.map((item) => {
            const active = item.key === nav;
            return (
              <button
                key={item.key}
                type="button"
                aria-current={active ? 'page' : undefined}
                onClick={() => onNavChange(item.key)}
                className={`flex items-center justify-center gap-1.5 whitespace-nowrap rounded-full px-2 py-1.5 text-xs font-medium transition-colors duration-150 sm:px-3 ${
                  active ? `${item.activeClass} shadow-panel` : 'text-muted hover:text-ink'
                }`}
              >
                <span className="hidden sm:inline">{item.label}</span>
                <span className="sm:hidden">{item.shortLabel}</span>
              </button>
            );
          })}
        </nav>

        <div className="ml-auto flex items-center gap-2">
          {/* 快速切场景入口 */}
          <div ref={menuRef} className="relative">
            <button
              type="button"
              onClick={() => setMenuOpen((open) => !open)}
              aria-expanded={menuOpen}
              aria-haspopup="menu"
              title="切换表格场景预设"
              className="inline-flex items-center gap-1.5 rounded-full border border-line bg-canvas px-2.5 py-1.5 text-xs font-medium text-ink transition-colors duration-150 hover:border-accent/40"
            >
              <span className="hidden text-2xs text-muted lg:inline">场景</span>
              <span className="max-w-[92px] truncate sm:max-w-[120px]">
                {currentPreset?.shortLabel ?? '自定义标准'}
              </span>
              <ChevronDown
                className={`h-3.5 w-3.5 text-muted transition-transform duration-150 ${
                  menuOpen ? 'rotate-180' : ''
                }`}
                strokeWidth={1.75}
                aria-hidden
              />
            </button>

            {menuOpen && (
              <div
                role="menu"
                aria-label="表格场景预设"
                className="absolute right-0 z-40 mt-2 w-60 rounded-2xl border border-line bg-surface p-1.5 shadow-lift"
              >
                {SCENARIO_PRESETS.map((preset) => {
                  const active = preset.id === activePresetId;
                  return (
                    <button
                      key={preset.id}
                      type="button"
                      role="menuitemradio"
                      aria-checked={active}
                      onClick={() => {
                        onPresetChange(preset.id);
                        setMenuOpen(false);
                      }}
                      className={`flex w-full items-start gap-2 rounded-xl px-2.5 py-2 text-left transition-colors duration-150 ${
                        active ? 'bg-accent/[0.08]' : 'hover:bg-canvas'
                      }`}
                    >
                      <span
                        className={`mt-1 h-1.5 w-1.5 shrink-0 rounded-full ${
                          active ? 'bg-accent' : 'bg-line'
                        }`}
                        aria-hidden
                      />
                      <span className="min-w-0">
                        <span className="block text-xs font-medium text-ink">
                          {preset.shortLabel}
                        </span>
                        <span className="mt-0.5 block truncate text-2xs text-muted">
                          {preset.scenario}
                        </span>
                      </span>
                    </button>
                  );
                })}
                {activePresetId === null && (
                  <p className="px-2.5 py-2 text-2xs text-muted">
                    当前为自定义标准（由群通知或学工部链接生成）
                  </p>
                )}
              </div>
            )}
          </div>

          <span
            className="hidden items-center gap-1.5 rounded-full border border-pass/25 bg-pass/[0.08] px-2.5 py-1 text-2xs font-medium text-[#047857] xl:inline-flex"
            title="全部解析、校验与修复均在浏览器内存中完成"
          >
            <Lock className="h-3.5 w-3.5" strokeWidth={1.75} aria-hidden />
            本地离线 · 文件不出本机
          </span>
          <span
            className="inline-flex items-center gap-1 rounded-full border border-pass/25 bg-pass/[0.08] px-2 py-1 text-2xs font-medium text-[#047857] xl:hidden"
            title="全部解析、校验与修复均在浏览器内存中完成"
          >
            <Lock className="h-3.5 w-3.5" strokeWidth={1.75} aria-hidden />
            不出本机
          </span>

          <button
            type="button"
            onClick={onTogglePrivacyMask}
            aria-pressed={privacyMasked}
            title={
              privacyMasked
                ? '关闭隐私打码，恢复显示真实信息'
                : '开启隐私打码：截图、录屏、汇报时自动隐藏姓名与号码'
            }
            className={`inline-flex items-center gap-1.5 rounded-full border px-2.5 py-1.5 text-xs font-medium transition-colors duration-150 ${
              privacyMasked
                ? 'border-accent bg-accent text-white shadow-panel'
                : 'border-line bg-canvas text-ink hover:border-accent/40 hover:bg-accent/[0.04]'
            }`}
          >
            {privacyMasked ? (
              <EyeOff className="h-4 w-4" strokeWidth={1.75} aria-hidden />
            ) : (
              <Eye className="h-4 w-4" strokeWidth={1.75} aria-hidden />
            )}
            <span className="hidden sm:inline">{privacyMasked ? '打码中' : '隐私打码'}</span>
          </button>

          <button
            type="button"
            onClick={onOpenRules}
            className="inline-flex items-center gap-1.5 rounded-full border border-line bg-canvas px-2.5 py-1.5 text-xs font-medium text-ink transition-colors duration-150 hover:border-accent/40 hover:bg-accent/[0.04]"
            title={`当前规则包：${rulePackName} v${rulePackVersion}`}
          >
            <SlidersHorizontal className="h-4 w-4" strokeWidth={1.75} aria-hidden />
            <span className="hidden sm:inline">规则包</span>
          </button>
        </div>
      </div>
    </header>
  );
}
