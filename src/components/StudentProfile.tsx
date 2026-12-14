import { useEffect, useMemo, useRef, useState } from 'react';
import { X } from 'lucide-react';
import { cleanProfile, DEMO_PROFILE, extractProfile, loadProfile, PROFILE_FIELDS, PROFILE_KEY, profileCells, profileEdits, type StudentProfile } from '../core/studentProfile';
import type { CellEditPatch, ParsedDocx } from '../types';
import { useToast } from './Toast';
import { Button } from './ui';

interface ProfileProps {
  parsed?: ParsedDocx | null;
  disabled?: boolean;
  onFill?: (edits: CellEditPatch[]) => void;
}

export function ProfileActions({ parsed, disabled, onFill }: ProfileProps) {
  const [profile, setProfile] = useState(loadProfile);
  const [draft, setDraft] = useState<StudentProfile | null>(null);
  const [error, setError] = useState('');
  const dialog = useRef<HTMLDialogElement>(null);
  const { toast } = useToast();
  const cells = useMemo(() => parsed ? profileCells(parsed) : [], [parsed]);
  const extracted = extractProfile(cells);
  const edits = profileEdits(cells, profile);

  useEffect(() => {
    const sync = (event: StorageEvent) => {
      if (!event.key || event.key === PROFILE_KEY) setProfile(loadProfile());
    };
    window.addEventListener('storage', sync);
    return () => window.removeEventListener('storage', sync);
  }, []);

  useEffect(() => {
    if (draft && !dialog.current?.open) dialog.current?.showModal();
  }, [draft]);

  function save(values: StudentProfile) {
    const next = cleanProfile(values);
    const count = Object.keys(next).length;
    try {
      if (count) localStorage.setItem(PROFILE_KEY, JSON.stringify(next));
      else localStorage.removeItem(PROFILE_KEY);
    } catch {
      const message = '无法写入本机档案，请检查浏览器的本地存储权限';
      if (dialog.current?.open) setError(message);
      else toast(message);
      return;
    }
    setProfile(next);
    dialog.current?.close();
    toast(count ? `已保存 ${count} 项基础信息到本机档案卡` : '已清空本机档案', 'success');
  }

  return <>
    <Button size="sm" onClick={() => {
      setError('');
      setDraft(profile);
    }}>个人档案卡</Button>
    {onFill && edits.length > 0 && <Button size="sm" variant="primary" disabled={disabled} onClick={() => onFill(edits)}>
      一键无损预填基础信息（可撤销）
    </Button>}
    {Object.keys(extracted).length > 0 && <button type="button" disabled={disabled} className="py-1 text-xs font-medium text-accent hover:underline" onClick={() => save({ ...profile, ...extracted })}>
      提取基础信息存为本机档案卡
    </button>}
    {draft && <dialog ref={dialog} aria-labelledby="student-profile-title" className="m-auto w-full max-w-[560px] overflow-hidden rounded-xl border border-line bg-surface p-0 text-ink shadow-drawer backdrop:bg-ink/25" onClose={() => setDraft(null)}>
      <form autoComplete="off" className="flex max-h-[90dvh] flex-col" onSubmit={event => { event.preventDefault(); save(draft); }}>
        <header className="flex items-center gap-3 border-b border-line px-4 py-3 sm:px-6">
          <div className="flex-1">
            <h2 id="student-profile-title" className="text-base font-semibold">个人档案卡</h2>
            <p className="mt-1 text-xs font-medium text-accent">仅存本机浏览器，零上传</p>
          </div>
          <button type="button" aria-label="关闭个人档案卡" onClick={() => dialog.current?.close()} className="rounded-md p-2 hover:bg-canvas"><X className="h-4 w-4" /></button>
        </header>
        <div className="thin-scroll grid grid-cols-2 gap-3 overflow-y-auto px-4 py-4 sm:px-6">
          <div className="col-span-2 flex flex-wrap items-center gap-x-3 gap-y-1 text-xs">
            <button type="button" onClick={() => { setError(''); setDraft(DEMO_PROFILE); }}
              className="rounded-md border border-line px-2.5 py-1.5 font-medium text-accent hover:bg-canvas">填入演示档案（陆知行）</button>
            <span className="text-muted">虚拟资料，仅供试用，保存后生效</span>
          </div>
          {PROFILE_FIELDS.map(([key, label]) => <label key={key} className={`min-w-0 text-xs font-medium ${key === 'idCard' ? 'col-span-2' : ''}`}>
            {label}
            <input type="text" autoComplete="off" spellCheck={false} maxLength={80} value={draft[key] ?? ''}
              onChange={event => setDraft({ ...draft, [key]: event.target.value })}
              placeholder={key === 'birthYearMonth' || key === 'enrollmentDate' ? 'YYYY.MM' : undefined}
              className="mt-1 w-full rounded-md border border-line bg-canvas px-3 py-2 text-sm font-normal tabular-nums focus:border-accent" />
          </label>)}
          {error && <p role="alert" className="col-span-2 text-xs text-error">{error}</p>}
        </div>
        <footer className="flex flex-wrap items-center justify-between gap-2 border-t border-line px-4 py-3 sm:px-6">
          <button type="button" className="py-2 text-xs text-error hover:underline" onClick={() => save({})}>清空本机档案</button>
          <Button variant="primary" type="submit">保存本机档案</Button>
        </footer>
      </form>
    </dialog>}
  </>;
}
