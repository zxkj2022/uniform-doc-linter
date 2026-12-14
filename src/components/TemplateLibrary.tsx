import { useEffect, useRef, useState } from 'react';
import { ArrowLeft, Download, Ellipsis, Loader2, Search } from 'lucide-react';
import { downloadBlob } from '../core/batch';
import { extractTemplateBaseline, parseDocx, toDocxBlob } from '../core/docxEngine';
import { fetchTemplate, loadLibrary, type LibraryManifest, type LibraryTemplate } from '../core/templateLibrary';
import { GENERAL_FALLBACK_RULE_PACK } from '../rules/generalFallbackRulePack';
import type { ParsedDocx, TemplateBaseline } from '../types';
import { TablePreview } from './TablePreview';
import { Button } from './ui';

function formatSize(bytes: number) {
  return bytes >= 1024 * 1024 ? `${(bytes / 1024 ** 2).toFixed(2)} MB` : `${(bytes / 1024).toFixed(1)} KB`;
}

function title(item: LibraryTemplate) {
  return item.filename.replace(`${item.source}_`, '').replace(/\.docx$/i, '').replaceAll('_', ' ');
}

function matches(item: LibraryTemplate, words: string[]) {
  const fields = `${item.source} ${item.province} ${item.filename} ${item.scenario}`.toLowerCase();
  return words.every((word) => fields.includes(word) || word.replace(/(省|市|壮族自治区|回族自治区|维吾尔自治区|自治区)$/, '') === item.province);
}

export function TemplateLibrary({ onCalibrate, onLoad }: {
  onCalibrate: (baseline: TemplateBaseline) => void;
  onLoad?: (fileName: string, bytes: Uint8Array) => void;
}) {
  const [data, setData] = useState<LibraryManifest>();
  const [query, setQuery] = useState('');
  const [scenario, setScenario] = useState('');
  const [pending, setPending] = useState<string>();
  const [error, setError] = useState('');
  const [preview, setPreview] = useState<{ parsed: ParsedDocx; bytes: Uint8Array }>();
  const request = useRef<AbortController>();
  const lastTrigger = useRef<HTMLButtonElement | null>(null);
  const [menu, setMenu] = useState<{ id: string; above: boolean }>();

  useEffect(() => {
    if (!menu) return;
    function dismiss(event: Event) {
      if (!lastTrigger.current?.parentElement?.contains(event.target as Node)) setMenu(undefined);
    }
    document.addEventListener('pointerdown', dismiss);
    document.addEventListener('focusin', dismiss);
    return () => {
      document.removeEventListener('pointerdown', dismiss);
      document.removeEventListener('focusin', dismiss);
    };
  }, [menu]);

  function readIndex() {
    setError('');
    void loadLibrary().then(setData).catch(() => setError('空表目录加载失败，请检查网络后重试。'));
  }

  useEffect(() => {
    readIndex();
    return () => request.current?.abort();
  }, []);

  async function open(item: LibraryTemplate, action: 'preview' | 'download' | 'calibrate' | 'load') {
    setMenu(undefined);
    const controller = new AbortController();
    request.current = controller;
    setPending(item.arcname);
    setError('');
    try {
      const bytes = await fetchTemplate('template-library', item.arcname, controller.signal);
      if (bytes.length !== item.size_bytes) throw new Error('原表大小与目录不符，请刷新后重试。');
      if (controller.signal.aborted) return;
      if (action === 'load') {
        onLoad?.(item.filename, bytes);
      } else if (action === 'download') {
        downloadBlob(toDocxBlob(bytes), item.filename);
      } else {
        const parsed = await parseDocx(bytes, item.filename);
        if (controller.signal.aborted) return;
        if (action === 'calibrate') {
          if (!parsed.tables.length) throw new Error('这份文档没有表格，请换一份空表校准。');
          onCalibrate(extractTemplateBaseline(parsed));
        } else setPreview({ parsed, bytes });
      }
    } catch (cause) {
      if (!controller.signal.aborted) setError(cause instanceof Error ? cause.message : '空表加载失败，请重试。');
    } finally {
      if (!controller.signal.aborted) setPending(undefined);
    }
  }

  if (!data) {
    return <div className="flex items-center justify-center gap-3 py-12 text-sm text-muted" role="status">
      {error || '正在读取空表目录…'}
      {error && <Button size="sm" onClick={readIndex}>重新加载</Button>}
    </div>;
  }

  const words = query.trim().toLowerCase().split(/\s+/);
  const items = data.templates.filter((item) => (!scenario || item.scenario === scenario) && matches(item, words));
  const counts = Object.entries(data.scenario_counts);
  const filters: [string, number][] = [['', data.total_files], ...counts];

  return (
    <section aria-label="高校和省级标准空表" className="flex h-[68dvh] min-h-0 flex-col">
      {preview && (
        <div className="flex min-h-0 flex-1 flex-col">
          <div className="flex flex-wrap items-center gap-2 border-b border-line px-4 py-3">
            <button
              autoFocus
              type="button"
              onClick={() => {
                setPreview(undefined);
                requestAnimationFrame(() => lastTrigger.current?.focus());
              }}
              className="inline-flex items-center gap-1 rounded-md py-1 text-xs font-medium text-accent hover:underline"
            >
              <ArrowLeft className="h-3.5 w-3.5" aria-hidden />返回列表
            </button>
            <h3 className="order-last w-full break-words text-sm font-medium text-ink sm:order-none sm:min-w-0 sm:flex-1">
              {preview.parsed.fileName}
            </h3>
            {onLoad && <Button size="sm" variant="primary" onClick={() => onLoad(preview.parsed.fileName, preview.bytes)}>载入自查</Button>}
            <Button size="sm" disabled={!preview.parsed.tables.length} onClick={() => onCalibrate(extractTemplateBaseline(preview.parsed))}>设为校准空表</Button>
            <Button size="sm" className="ml-auto" onClick={() => downloadBlob(toDocxBlob(preview.bytes), preview.parsed.fileName)}>
              下载空表
            </Button>
          </div>
          <div className="min-h-0 flex-1 bg-canvas">
            <TablePreview parsed={preview.parsed} pack={GENERAL_FALLBACK_RULE_PACK} structureOnly
              diagnostics={[]} numbers={new Map()} activeId={null} flashNonce={0} onSelect={() => {}} />
          </div>
        </div>
      )}
      <div className={preview ? 'hidden' : 'flex min-h-0 flex-1 flex-col'}>
        <div className="shrink-0 space-y-3 border-b border-line px-4 py-3">
          <div className="relative flex items-center">
            <label className="relative flex min-w-0 flex-1 items-center">
              <Search className="pointer-events-none absolute left-3 h-4 w-4 text-muted" strokeWidth={1.75} aria-hidden />
              <input type="search" aria-label="搜索校名、省份或表名" placeholder="搜索校名、省份或表名"
                value={query} onChange={(event) => setQuery(event.target.value)}
                className="min-w-0 w-full rounded-md border border-line bg-surface py-2 pl-9 pr-24 text-sm text-ink placeholder:text-subtle max-sm:text-xs" />
            </label>
            <span role="status" className="pointer-events-none absolute right-3 font-mono text-2xs tabular-nums text-muted">{items.length} / {data.total_files} 份</span>
          </div>
          <nav aria-label="按场景筛选" className="hidden grid-cols-5 gap-1.5 sm:grid">
            {filters.map(([id, count]) => (
              <button type="button" key={id} onClick={() => setScenario(id)} aria-pressed={scenario === id}
                className="rounded-md border border-line px-1 py-1.5 text-xs text-muted hover:text-ink aria-pressed:border-accent/50 aria-pressed:bg-accent/[0.05] aria-pressed:text-accent">
                {id.slice(3) || '全部场景'} <span className="font-mono text-2xs tabular-nums">{count}</span>
              </button>
            ))}
          </nav>
          <select aria-label="按场景筛选" className="w-full rounded-md border border-line bg-canvas px-2 py-2 text-xs text-ink sm:hidden"
            value={scenario} onChange={(event) => setScenario(event.target.value)}>
            <option value="">全部场景</option>
            {counts.map(([id, count]) => <option key={id} value={id}>{id.slice(3)} · {count}</option>)}
          </select>
          {error && <p role="alert" className="text-xs text-error">{error}</p>}
        </div>
        <div className="relative min-h-0 flex-1 before:pointer-events-none before:absolute before:inset-x-0 before:top-0 before:z-10 before:h-3 before:bg-gradient-to-b before:from-white/90 before:to-transparent">
        <ul key={`${scenario}:${query}`} aria-label="原表列表" aria-busy={!!pending} className="thin-scroll h-full divide-y divide-line overflow-y-auto overscroll-contain"
          onKeyDown={event => {
            if (menu && event.key === 'Escape') {
              event.preventDefault();
              setMenu(undefined);
              lastTrigger.current?.focus();
            }
          }}>
          {items.map((item) => (
            <li key={item.arcname} className="flex flex-col gap-3 px-4 py-3 hover:bg-canvas sm:flex-row sm:items-center">
              <div className="min-w-0 flex-1">
                <h3 className="break-words text-sm font-medium text-ink" title={item.filename}>{title(item)}</h3>
                <div className="mt-1.5 flex flex-wrap items-center gap-x-2 gap-y-1 text-2xs text-muted">
                  <span className="rounded border border-line bg-canvas px-1.5 py-0.5">{item.scenario.slice(3)}</span>
                  <span>{item.province !== item.source && `${item.province} · `}{item.source}</span>
                  <span className="font-mono tabular-nums">{formatSize(item.size_bytes)}</span>
                  {item.form_type !== '纯空表' && <span>{item.form_type}</span>}
                </div>
              </div>
              <div role="group" aria-label="空表操作" className="flex shrink-0 items-center justify-end gap-2 whitespace-nowrap">
                <Button size="sm" className="min-h-8 max-sm:mr-auto" variant="primary" disabled={!!pending}
                  onClick={() => void open(item, onLoad ? 'load' : 'calibrate')}>
                  {onLoad ? '载入自查' : '设为校准空表'}
                </Button>
                <button type="button" disabled={!!pending} aria-label="下载空表" title="下载空表" onClick={() => void open(item, 'download')}
                  className="grid h-9 w-9 place-items-center rounded-lg border border-line text-slate-600 hover:bg-slate-100 sm:h-8 sm:w-8">
                  <Download className="h-4 w-4" strokeWidth={1.75} aria-hidden />
                </button>
                <div className="relative">
                  <button type="button" disabled={!!pending} aria-expanded={menu?.id === item.arcname} aria-label="更多操作" title="更多操作"
                    className="grid h-9 w-9 place-items-center rounded-lg text-slate-600 hover:bg-slate-100 aria-expanded:bg-slate-100 sm:h-8 sm:w-8"
                    onClick={({ currentTarget }) => {
                      lastTrigger.current = currentTarget;
                      const { bottom } = currentTarget.getBoundingClientRect();
                      const list = currentTarget.closest('ul')!.getBoundingClientRect();
                      setMenu(menu?.id === item.arcname ? undefined : { id: item.arcname, above: list.bottom - bottom < 100 });
                    }}>
                    {pending === item.arcname ? <Loader2 className="h-4 w-4 animate-spin" aria-label="加载中" /> : <Ellipsis className="h-5 w-5" aria-hidden />}
                  </button>
                  {menu?.id === item.arcname && <div className={`absolute right-0 z-20 flex w-36 flex-col rounded-xl border border-line bg-white p-1.5 text-xs shadow-lg [&>button]:rounded-md [&>button]:px-3 [&>button]:py-2.5 [&>button]:text-left [&>button:hover]:bg-slate-100 ${menu.above ? 'bottom-full mb-1' : 'top-full mt-1'}`}>
                    {onLoad && <button type="button" onClick={() => void open(item, 'calibrate')}>设为校准空表</button>}
                    <button type="button" onClick={() => void open(item, 'preview')}>预览结构</button>
                  </div>}
                </div>
              </div>
            </li>
          ))}
          {!items.length && <li className="space-y-3 px-4 py-12 text-center text-sm text-muted">
            <p>当前条件下没有匹配的空表</p>
            <Button size="sm" onClick={() => { setScenario(''); setQuery(''); }}>清除筛选</Button>
          </li>}
        </ul>
        </div>
      </div>
    </section>
  );
}
