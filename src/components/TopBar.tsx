import { FileCode2, Grid3x3, Lock, SlidersHorizontal } from 'lucide-react';
import { SCENARIO_PRESETS } from '../rules/presets';
import { Segmented } from './ui';

export type WorkbenchMode = 'single' | 'batch';

interface TopBarProps {
  mode: WorkbenchMode;
  onModeChange: (mode: WorkbenchMode) => void;
  onOpenRules: () => void;
  onOpenCompiler: () => void;
  rulePackName: string;
  rulePackVersion: string;
  /** Id of the preset in effect, or `null` once rules were compiled by hand. */
  activePresetId: string | null;
  onPresetChange: (presetId: string) => void;
}

export function TopBar({
  mode,
  onModeChange,
  onOpenRules,
  onOpenCompiler,
  rulePackName,
  rulePackVersion,
  activePresetId,
  onPresetChange,
}: TopBarProps) {
  const presetOptions = SCENARIO_PRESETS.map((preset) => ({
    value: preset.id,
    label: preset.shortLabel,
  }));

  return (
    <header className="border-b border-line bg-canvas/95 backdrop-blur md:sticky md:top-0 md:z-30">
      <div className="mx-auto flex max-w-[1440px] flex-wrap items-center gap-x-4 gap-y-2 px-4 py-2.5 sm:px-6">
        <div className="flex items-center gap-2">
          <Grid3x3 className="h-5 w-5 text-ink" strokeWidth={1.5} aria-hidden />
          <span className="text-sm font-semibold tracking-tight text-ink">
            UniForm <span className="text-muted">·</span> 格度
          </span>
        </div>

        <div className="order-3 w-full sm:order-none sm:ml-2 sm:w-auto">
          <Segmented<WorkbenchMode>
            ariaLabel="工作台模式"
            value={mode}
            onChange={onModeChange}
            options={[
              { value: 'single', label: '单人自查' },
              { value: 'batch', label: '班委批审' },
            ]}
          />
        </div>

        <div className="order-4 flex w-full min-w-0 items-center gap-2 sm:order-none sm:ml-2 sm:w-auto">
          <span className="shrink-0 text-2xs uppercase tracking-wide text-muted">场景预设</span>
          <div className="min-w-0 flex-1 sm:flex-initial">
            <Segmented<string>
              size="sm"
              ariaLabel="场景规则预设"
              value={activePresetId ?? 'custom'}
              onChange={(value) => {
                if (value !== 'custom') onPresetChange(value);
              }}
              options={[
                ...presetOptions,
                ...(activePresetId === null
                  ? [{ value: 'custom', label: '自定义编译' }]
                  : []),
              ]}
            />
          </div>
        </div>

        <div className="ml-auto flex items-center gap-2">
          <span
            className="hidden items-center gap-1.5 rounded-sm border border-line bg-surface px-2 py-1 text-2xs text-muted xl:inline-flex"
            title="全部解析、校验与修复均在浏览器内存中完成"
          >
            <Lock className="h-3.5 w-3.5 text-pass" strokeWidth={1.5} aria-hidden />
            本地离线引擎 · 文件不出本机
          </span>
          <span
            className="inline-flex items-center gap-1 rounded-sm border border-line bg-surface px-1.5 py-1 text-2xs text-muted xl:hidden"
            title="全部解析、校验与修复均在浏览器内存中完成"
          >
            <Lock className="h-3.5 w-3.5 text-pass" strokeWidth={1.5} aria-hidden />
            不出本机
          </span>

          <button
            type="button"
            onClick={onOpenCompiler}
            className="inline-flex items-center gap-1.5 rounded border border-accent bg-accent px-2.5 py-1.5 text-sm font-medium text-white transition-colors duration-150 hover:bg-accent/90"
            title="粘贴辅导员群通知，本地编译为可勾选的规则变更"
          >
            <FileCode2 className="h-4 w-4" strokeWidth={1.5} aria-hidden />
            <span className="hidden sm:inline">从群通知生成规则</span>
            <span className="sm:hidden">群通知</span>
          </button>

          <button
            type="button"
            onClick={onOpenRules}
            className="inline-flex items-center gap-1.5 rounded border border-line bg-canvas px-2.5 py-1.5 text-sm font-medium text-ink transition-colors duration-150 hover:border-ink/30 hover:bg-surface"
            title={`当前规则包：${rulePackName} v${rulePackVersion}`}
          >
            <SlidersHorizontal className="h-4 w-4" strokeWidth={1.5} aria-hidden />
            <span>规则包</span>
          </button>
        </div>
      </div>
    </header>
  );
}
