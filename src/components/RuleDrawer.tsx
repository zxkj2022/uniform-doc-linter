import { useEffect, useRef, useState } from 'react';
import { Download, FileCode2, RotateCcw, Upload, X } from 'lucide-react';
import { downloadBlob } from '../core/batch';
import { describeTemplate, resolveNaming } from '../core/fileNaming';
import {
  DATE_TARGET_FORMATS,
  parseRulePack,
  yearMonthExample,
} from '../core/ruleEngine';
import type { DateTargetFormat, FieldRule, RulePack, RuleSeverity } from '../types';
import { Button, Segmented, SeverityChip } from './ui';

interface RuleDrawerProps {
  open: boolean;
  onClose: () => void;
  pack: RulePack;
  onPackChange: (pack: RulePack) => void;
  onReset: () => void;
  onOpenCompiler: () => void;
}

type View = 'visual' | 'json';

const SEVERITY_TEXT: Record<RuleSeverity, string> = {
  error: 'Error',
  warning: 'Warning',
  pass: 'Pass',
  off: '已关闭',
};

function fieldRuleSummary(field: FieldRule, pack: RulePack): string {
  switch (field.kind) {
    case 'gender':
      return `取值：${(field.allowedValues ?? []).join(' / ')}`;
    case 'political':
      return `标准全称：${(field.allowedValues ?? []).join(' / ')}；简称映射 ${Object.keys(
        field.aliasMap ?? {},
      ).join('、')}`;
    case 'ethnic':
      return `须为 56 个民族全称，缺少“${field.requiredSuffix ?? '族'}”字可自动补全`;
    case 'studentId':
      return `须为 ${pack.studentId.patternDescription}，且与文件命名中的学号一致`;
    case 'yearMonth':
      return `统一规范为 ${pack.dates.targetFormat}（如 ${yearMonthExample(
        pack.dates.targetFormat,
      )}）；书写工整但风格不同记 Warning，多写日期或夹杂空格斜杠记 Error`;
    case 'idCard':
      return 'GB 11643-1999：长度 + 地区码 + 出生日期 + 第 18 位加权校验码';
    case 'phone':
      return '11 位手机号';
    case 'longText':
      return `不少于 ${field.minLength ?? 0} 字（不足为 ${
        field.minLengthSeverity === 'error' ? 'Error' : 'Warning'
      }）`;
    default:
      return '文本必填';
  }
}

export function RuleDrawer({
  open,
  onClose,
  pack,
  onPackChange,
  onReset,
  onOpenCompiler,
}: RuleDrawerProps) {
  const [view, setView] = useState<View>('visual');
  const [importError, setImportError] = useState<string | null>(null);
  const fileRef = useRef<HTMLInputElement>(null);
  const closeRef = useRef<HTMLButtonElement>(null);

  useEffect(() => {
    if (!open) return;
    closeRef.current?.focus();
    const onKey = (event: KeyboardEvent): void => {
      if (event.key === 'Escape') onClose();
    };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, [open, onClose]);

  if (!open) return null;

  const json = JSON.stringify(pack, null, 2);

  const handleExport = (): void => {
    downloadBlob(new Blob([json], { type: 'application/json' }), `${pack.id}.rulepack.json`);
  };

  const handleImport = async (file: File): Promise<void> => {
    try {
      const next = parseRulePack(await file.text());
      onPackChange(next);
      setImportError(null);
    } catch (error) {
      setImportError(error instanceof Error ? error.message : '规则包导入失败');
    }
  };

  return (
    <div className="fixed inset-0 z-50 flex justify-end">
      <div
        className="fixed inset-0 bg-ink/20"
        onClick={onClose}
        aria-hidden
      />
      <div
        role="dialog"
        aria-modal="true"
        aria-label="规则包检视"
        className="relative z-10 flex h-dvh w-full max-w-[560px] flex-col border-l border-line bg-canvas shadow-drawer"
      >
        <header className="flex items-start gap-3 border-b border-line px-4 py-3 sm:px-6">
          <div className="min-w-0">
            <h2 className="text-sm font-semibold text-ink">规则包</h2>
            <p className="mt-0.5 truncate text-xs text-muted">{pack.name}</p>
            <p className="mt-0.5 font-mono text-2xs text-muted">
              {pack.id}@{pack.version} · 更新于 {pack.updatedAt}
            </p>
          </div>
          <button
            ref={closeRef}
            type="button"
            onClick={onClose}
            aria-label="关闭规则包抽屉"
            className="ml-auto rounded border border-transparent p-1 text-muted transition-colors duration-150 hover:border-line hover:text-ink"
          >
            <X className="h-4 w-4" strokeWidth={1.5} aria-hidden />
          </button>
        </header>

        <div className="flex flex-wrap items-center gap-2 border-b border-line px-4 py-2 sm:px-6">
          <div className="inline-flex rounded border border-line bg-surface p-0.5">
            {(['visual', 'json'] as View[]).map((item) => (
              <button
                key={item}
                type="button"
                onClick={() => setView(item)}
                className={`rounded-sm px-2.5 py-1 text-xs transition-colors duration-150 ${
                  view === item ? 'bg-canvas text-ink shadow-panel ring-1 ring-line' : 'text-muted'
                }`}
              >
                {item === 'visual' ? '可视化' : '原始 JSON'}
              </button>
            ))}
          </div>
          <div className="flex flex-wrap items-center gap-2 sm:ml-auto">
            <Button
              size="sm"
              variant="primary"
              onClick={onOpenCompiler}
              icon={<FileCode2 className="h-3.5 w-3.5" strokeWidth={1.5} aria-hidden />}
            >
              从群通知生成规则
            </Button>
            <Button
              size="sm"
              onClick={handleExport}
              icon={<Download className="h-3.5 w-3.5" strokeWidth={1.5} aria-hidden />}
            >
              导出 .json
            </Button>
            <Button
              size="sm"
              onClick={() => fileRef.current?.click()}
              icon={<Upload className="h-3.5 w-3.5" strokeWidth={1.5} aria-hidden />}
            >
              导入
            </Button>
            <Button
              size="sm"
              variant="ghost"
              onClick={() => {
                onReset();
                setImportError(null);
              }}
              icon={<RotateCcw className="h-3.5 w-3.5" strokeWidth={1.5} aria-hidden />}
            >
              恢复默认
            </Button>
          </div>
          <input
            ref={fileRef}
            type="file"
            accept=".json,application/json"
            className="hidden"
            onChange={(event) => {
              const file = event.target.files?.[0];
              if (file) void handleImport(file);
              event.target.value = '';
            }}
          />
        </div>

        {importError && (
          <p role="alert" className="border-b border-line bg-error/5 px-4 py-2 text-xs text-error sm:px-6">
            {importError}
          </p>
        )}

        <div className="border-b border-line bg-surface/60 px-4 py-3 sm:px-6">
          <div className="flex flex-wrap items-baseline gap-x-3 gap-y-1">
            <h3 className="text-xs font-semibold text-ink">日期规范格式</h3>
            <span className="text-2xs text-muted">
              切换后立即对已载入的文档重新校验，无需重新上传
            </span>
          </div>
          <div className="mt-2">
            <Segmented<DateTargetFormat>
              size="sm"
              ariaLabel="日期规范格式"
              value={pack.dates.targetFormat}
              onChange={(targetFormat) =>
                onPackChange({ ...pack, dates: { ...pack.dates, targetFormat } })
              }
              options={DATE_TARGET_FORMATS.map((format) => ({
                value: format,
                label: `${format}（${yearMonthExample(format)}）`,
              }))}
            />
          </div>
        </div>

        <div className="thin-scroll min-h-0 flex-1 overflow-y-auto px-4 py-4 sm:px-6">
          {view === 'json' ? (
            <pre className="overflow-x-auto rounded border border-line bg-surface p-3 font-mono text-2xs leading-relaxed text-ink">
              {json}
            </pre>
          ) : (
            <div className="space-y-6">
              <section>
                <h3 className="text-xs font-semibold uppercase tracking-wide text-muted">
                  文件层
                </h3>
                <dl className="mt-2 grid grid-cols-[72px_1fr] gap-x-3 gap-y-1.5 text-xs">
                  <dt className="text-muted">命名规范</dt>
                  <dd className="text-ink">
                    {describeTemplate(resolveNaming(pack).tokens, resolveNaming(pack).separator)}
                  </dd>
                  <dt className="text-muted">模板字段</dt>
                  <dd className="font-mono text-2xs text-ink">
                    {resolveNaming(pack).tokens.join(' + ')} · 分隔符{' '}
                    {resolveNaming(pack).separator}
                  </dd>
                  <dt className="text-muted">正则</dt>
                  <dd className="break-all font-mono text-2xs text-ink">{pack.fileName.pattern}</dd>
                  <dt className="text-muted">示例</dt>
                  <dd className="break-all font-mono text-2xs text-ink">{pack.fileName.example}</dd>
                  <dt className="text-muted">重命名</dt>
                  <dd className="font-mono text-2xs text-ink">{pack.fileName.renameTemplate}</dd>
                </dl>
              </section>

              <section>
                <h3 className="text-xs font-semibold uppercase tracking-wide text-muted">
                  排版层
                </h3>
                <div className="mt-2 space-y-2 text-xs">
                  <div className="flex flex-wrap items-center gap-1.5">
                    <span className="text-muted">字体白名单</span>
                    {pack.fonts.whitelist.map((font) => (
                      <span
                        key={font}
                        className="rounded-sm border border-line bg-surface px-1.5 py-0.5 font-mono text-2xs text-ink"
                      >
                        {font}
                      </span>
                    ))}
                    <span className="ml-auto">
                      <SeverityChip severity={pack.fonts.severity === 'off' ? 'pass' : pack.fonts.severity} />
                    </span>
                  </div>
                  <div className="grid grid-cols-[1fr_auto] gap-y-1">
                    <span className="text-muted">跨页严格度（全局）</span>
                    <span className="font-mono text-2xs text-ink">
                      {pack.layout?.pageBreakSeverity === 'error' ? 'Error · 严禁跨页' : 'Warning'}
                    </span>
                    <span className="text-muted">表格内分页标记（疑似串页）</span>
                    <span className="font-mono text-2xs text-ink">
                      {SEVERITY_TEXT[pack.pagination.renderedPageBreakSeverity]}
                    </span>
                    <span className="text-muted">表格内手动分页符</span>
                    <span className="font-mono text-2xs text-ink">
                      {SEVERITY_TEXT[pack.pagination.manualBreakInTableSeverity]}
                    </span>
                    <span className="text-muted">正文手动分页符</span>
                    <span className="font-mono text-2xs text-ink">
                      {SEVERITY_TEXT[pack.pagination.manualBreakInBodySeverity]}
                    </span>
                  </div>
                </div>
              </section>

              <section>
                <h3 className="text-xs font-semibold uppercase tracking-wide text-muted">
                  字段层 · {pack.fields.length} 项
                </h3>
                <ul className="mt-2 divide-y divide-line border-y border-line">
                  {pack.fields.map((field) => (
                    <li key={field.key} className="py-2">
                      <div className="flex items-center gap-2">
                        <span className="text-sm font-medium text-ink">{field.label}</span>
                        <span className="font-mono text-2xs text-muted">{field.key}</span>
                        {field.required && (
                          <span className="ml-auto rounded-sm border border-line px-1 py-0.5 text-2xs text-muted">
                            必填
                          </span>
                        )}
                      </div>
                      <p className="mt-1 text-2xs leading-relaxed text-muted">
                        {fieldRuleSummary(field, pack)}
                      </p>
                      <p className="mt-0.5 font-mono text-2xs text-muted">
                        表头匹配：{field.aliases.join(' / ')}
                      </p>
                    </li>
                  ))}
                </ul>
              </section>

              <section>
                <h3 className="text-xs font-semibold uppercase tracking-wide text-muted">
                  交叉核验
                </h3>
                <ul className="mt-2 space-y-1.5 text-xs">
                  {pack.crossChecks.map((rule) => (
                    <li key={rule.id} className="flex items-center gap-2">
                      <span className="text-ink">
                        {rule.kind === 'idGender'
                          ? '身份证第 17 位奇偶 → 性别'
                          : '身份证第 7–12 位 → 出生年月'}
                      </span>
                      <span className="ml-auto">
                        {rule.enabled ? (
                          <SeverityChip severity={rule.severity} />
                        ) : (
                          <span className="font-mono text-2xs text-muted">已关闭</span>
                        )}
                      </span>
                    </li>
                  ))}
                </ul>
              </section>

              <section>
                <h3 className="text-xs font-semibold uppercase tracking-wide text-muted">
                  校验细节
                </h3>
                <dl className="mt-2 grid grid-cols-[72px_1fr] gap-x-3 gap-y-1.5 text-xs">
                  <dt className="text-muted">手机号</dt>
                  <dd className="font-mono text-2xs text-ink">{pack.phone.pattern}</dd>
                  <dt className="text-muted">地区码</dt>
                  <dd className="font-mono text-2xs text-ink">
                    {pack.idCard.provinceCodes.length} 个省级前缀 · 出生年份{' '}
                    {pack.idCard.minYear}–{pack.idCard.maxYear}
                  </dd>
                  <dt className="text-muted">评分</dt>
                  <dd className="font-mono text-2xs text-ink">
                    满分 {pack.scoring.base} · Error −{pack.scoring.errorPenalty} · Warning −
                    {pack.scoring.warningPenalty}
                  </dd>
                </dl>
              </section>

              <section>
                <h3 className="text-xs font-semibold uppercase tracking-wide text-muted">
                  民族字典 · {pack.ethnicGroups.length} 个
                </h3>
                <div className="mt-2 flex flex-wrap gap-1">
                  {pack.ethnicGroups.map((group) => (
                    <span
                      key={group}
                      className="rounded-sm border border-line bg-surface px-1.5 py-0.5 text-2xs text-ink"
                    >
                      {group}
                    </span>
                  ))}
                </div>
              </section>
            </div>
          )}
        </div>
      </div>
    </div>
  );
}
