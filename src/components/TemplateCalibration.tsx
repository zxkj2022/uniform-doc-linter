import { useEffect, useRef, useState } from 'react';
import { ScanLine } from 'lucide-react';
import { extractTemplateBaseline, parseDocx } from '../core/docxEngine';
import type { TemplateBaseline } from '../types';

export interface CalibrationProps {
  baseline?: TemplateBaseline;
  onChange: (baseline?: TemplateBaseline) => void;
  onOpenLibrary: () => void;
}

export function TemplateCalibration({ baseline, onChange, onOpenLibrary, compact, alignEnd }: CalibrationProps & { compact?: boolean; alignEnd?: boolean }) {
  const inToolsMenu = compact && !alignEnd;
  const placement = inToolsMenu ? 'max-sm:left-3 sm:right-0' : alignEnd ? 'right-0' : 'left-0';
  const root = useRef<HTMLDivElement>(null);
  const [open, setOpen] = useState(false);
  useEffect(() => {
    if (!open) return;
    const close = (e: PointerEvent) => { if (!root.current?.contains(e.target as Node)) setOpen(false); };
    document.addEventListener('pointerdown', close);
    return () => document.removeEventListener('pointerdown', close);
  }, [open]);
  const input = useRef<HTMLInputElement>(null);
  const [reading, setReading] = useState(false);
  const [error, setError] = useState('');

  async function upload(file: File) {
    setError('');
    setReading(true);
    try {
      const doc = await parseDocx(file, file.name);
      if (!doc.tables.length) throw new Error('文档中没有表格，请选择本校原版空表。');
      onChange(extractTemplateBaseline(doc));
    } catch (cause) {
      setError(cause instanceof Error ? cause.message : '无法读取空表，请检查文件。');
    } finally {
      setReading(false);
    }
  }

  return (
    <div ref={root} aria-label="空表校准" role="group" className={`${inToolsMenu ? 'sm:relative' : 'relative'} min-w-0 text-xs text-muted`}
      onKeyDown={event => { if (open && event.key === 'Escape') { event.stopPropagation(); setOpen(false); root.current?.querySelector('button')?.focus(); } }}>
      <button type="button" aria-expanded={open} aria-label={compact ? '基准校准' : '原版空表校准'} title={baseline ? `已校准 · ${baseline.fileName}` : '基准校准'}
        className="inline-flex min-h-8 items-center justify-center gap-1.5 rounded-lg px-2 font-medium text-slate-700 hover:bg-slate-100" onClick={() => setOpen(!open)}>
        <ScanLine aria-hidden className="h-4 w-4 shrink-0" />
        {compact ? <span className="sm:max-xl:sr-only">基准校准</span> : <span className="flex flex-wrap items-center gap-x-2">原版空表校准
          <span className="inline-flex items-center gap-1 text-2xs font-normal text-muted"><span className={`h-1.5 w-1.5 rounded-full ${baseline ? 'bg-pass' : 'bg-slate-300'}`} />{baseline ? '已就绪' : '未填写'}</span>
        </span>}
      </button>
      <div className={`${open ? 'flex' : 'hidden'} absolute top-full z-30 mt-1 w-56 flex-col items-start gap-1 rounded-xl border border-line bg-surface p-3 shadow-lg ${placement}`}>
      {baseline ? <>
        <span role="status" className="max-w-full truncate font-medium text-ink" title={baseline.fileName}>已校准 · {baseline.fileName}</span>
        <button type="button" className="rounded py-1 text-accent hover:underline" onClick={() => { setError(''); onChange(); }}>清除校准</button>
      </> : <>
        <button type="button" disabled={reading} className="rounded py-1 font-medium text-accent hover:underline" onClick={() => input.current?.click()}>
          {reading ? '正在读取空表…' : '上传本校原版空表校准'}
        </button>
        <input type="file" ref={input} className="hidden" aria-label="选择校准空表" accept=".docx,.doc" onChange={(event) => {
          const file = event.target.files?.[0];
          event.target.value = '';
          if (file) void upload(file);
        }} />
        <button type="button" disabled={reading} className="rounded py-1 text-accent hover:underline" onClick={() => { setError(''); onOpenLibrary(); }}>从模板库选择</button>
        {error && <span role="alert" className="w-full break-words text-error">{error}</span>}
      </>}
      </div>
    </div>
  );
}
