import { useRef, useState } from 'react';
import { extractTemplateBaseline, parseDocx } from '../core/docxEngine';
import type { TemplateBaseline } from '../types';

export interface CalibrationProps {
  baseline?: TemplateBaseline;
  onChange: (baseline?: TemplateBaseline) => void;
  onOpenLibrary: () => void;
}

export function TemplateCalibration({ baseline, onChange, onOpenLibrary }: CalibrationProps) {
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
    <div aria-label="空表校准" role="group" className="flex min-w-0 max-w-full flex-wrap items-center gap-x-3 gap-y-1 text-xs text-muted">
      {baseline ? <>
        <span role="status" className="max-w-full truncate font-medium text-ink sm:max-w-72" title={baseline.fileName}>已校准 · {baseline.fileName}</span>
        <button type="button" className="rounded py-1 text-accent hover:underline" onClick={() => { setError(''); onChange(); }}>清除校准</button>
      </> : <>
        <span>可选</span>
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
  );
}
