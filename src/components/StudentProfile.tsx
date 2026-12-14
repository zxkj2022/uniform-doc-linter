import { useEffect, useMemo, useRef, useState } from 'react';
import { createPortal } from 'react-dom';
import { ContactRound, ShieldCheck, X } from 'lucide-react';
import { cleanProfile, DEMO_PROFILE, extractProfile, loadProfile, PROFILE_FIELDS, PROFILE_KEY, profileCells, profileEdits, type StudentProfile } from '../core/studentProfile';
import type { CellEditPatch, DateTargetFormat, ParsedDocx } from '../types';
import { useToast } from './Toast';
import { Button } from './ui';

const identityKeys: (keyof StudentProfile)[] = ['name', 'gender', 'ethnic', 'political', 'idCard'];
const fieldGroups = [
  { title: '身份信息', fields: PROFILE_FIELDS.filter(([key]) => identityKeys.includes(key)) },
  { title: '学籍与联系信息', fields: PROFILE_FIELDS.filter(([key]) => !identityKeys.includes(key)) },
];

interface ProfileProps {
  dateFormat: DateTargetFormat;
  parsed?: ParsedDocx | null;
  disabled?: boolean;
  onFill?: (edits: CellEditPatch[]) => void;
  prefillTarget?: HTMLElement | null;
}

export function ProfileActions({ dateFormat, parsed, disabled, onFill, prefillTarget }: ProfileProps) {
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

  const ready = Object.keys(profile).length > 0;
  return <>
    <button type="button" aria-label="个人档案卡" title={`本地档案卡 · ${ready ? '已就绪' : '未填写'}`}
      className="inline-flex min-h-8 items-center justify-center gap-1.5 rounded-lg px-2 text-xs font-medium text-slate-700 hover:bg-slate-100"
      onClick={() => { setError(''); setDraft(profile); }}>
      <ContactRound aria-hidden className="h-4 w-4 shrink-0" />
      {onFill ? <span className="sm:max-xl:sr-only">档案卡</span> : <span className="flex flex-wrap items-center gap-x-2">本地档案卡
        <span className="inline-flex items-center gap-1 text-2xs font-normal text-muted"><span className={`h-1.5 w-1.5 rounded-full ${ready ? 'bg-pass' : 'bg-slate-300'}`} />{ready ? '已就绪' : '未填写'}</span>
      </span>}
    </button>
    {prefillTarget && onFill && edits.length > 0 && createPortal(
      <div className="flex items-center gap-2 border-b border-line bg-accent/[0.04] px-4 py-1.5 text-xs text-muted">
        <ContactRound aria-hidden className="h-4 w-4 shrink-0" />可填 {edits.length} 项
        <button type="button" className="ml-auto py-1 font-medium text-accent hover:underline" disabled={disabled} onClick={() => onFill(edits)}>
          一键无损预填基础信息（可撤销）
        </button>
      </div>, prefillTarget)}
    {draft && <dialog ref={dialog} aria-labelledby="student-profile-title" className="fixed inset-x-0 bottom-0 top-auto m-0 max-h-none w-full max-w-none overflow-hidden rounded-t-2xl bg-surface p-0 text-ink shadow-drawer backdrop:bg-ink/25 sm:inset-0 sm:m-auto sm:max-w-[560px] sm:rounded-xl sm:border sm:border-line" onClose={() => setDraft(null)}>
      <form autoComplete="off" className="flex max-h-[92dvh] flex-col" onSubmit={event => { event.preventDefault(); save(draft); }}>
        <header className="shrink-0 px-4 pt-3 sm:px-6 sm:pt-4">
          <div className="flex items-center justify-between">
            <h2 id="student-profile-title" className="text-base font-semibold">个人档案卡</h2>
            <button type="button" aria-label="关闭个人档案卡" onClick={() => dialog.current?.close()} className="rounded-md p-2 hover:bg-canvas"><X className="h-4 w-4" aria-hidden /></button>
          </div>
          <p className="mt-2 flex items-center gap-2 rounded-lg border border-teal-100 bg-teal-50 px-3 py-2 text-xs font-medium text-teal-800">
            <ShieldCheck className="h-4 w-4 shrink-0" aria-hidden />仅存本机浏览器，零上传
          </p>
        </header>
        <div className="thin-scroll min-h-0 space-y-4 overflow-y-auto overscroll-contain px-4 py-4 sm:px-6">
          <div className="flex flex-wrap items-center gap-x-3 gap-y-1 text-xs">
            {Object.keys(extracted).length > 0 && <button type="button" disabled={disabled} className="py-1 font-medium text-accent hover:underline" onClick={() => save({ ...profile, ...extracted })}>
              提取基础信息存为本机档案卡
            </button>}
            <button type="button" onClick={() => { setError(''); setDraft(DEMO_PROFILE); }}
              className="rounded-md border border-line px-2.5 py-1.5 font-medium text-accent hover:bg-canvas">填入演示档案（陆知行）</button>
            <span className="text-muted">虚拟资料，仅供试用，保存后生效</span>
          </div>
          {fieldGroups.map(({ title, fields }) => (
            <fieldset key={title} className="min-w-0">
              <legend className="mb-2 text-sm font-semibold">{title}</legend>
              <div className="grid grid-cols-1 gap-x-4 gap-y-2.5 sm:grid-cols-2">
                {fields.map(([key, label]) => <label key={key} className={`min-w-0 text-xs font-medium ${key === 'idCard' ? 'sm:col-span-2' : ''}`}>
                  {label}
                  <input type="text" autoComplete="off" spellCheck={false} maxLength={80} value={draft[key] ?? ''}
                    onChange={event => setDraft({ ...draft, [key]: event.target.value })}
                    placeholder={key === 'birthYearMonth' || key === 'enrollmentDate' ? dateFormat : undefined}
                    className="mt-1 block w-full rounded-md border border-line bg-canvas px-3 py-2 text-base font-normal tabular-nums focus:border-accent sm:text-sm" />
                </label>)}
              </div>
            </fieldset>
          ))}
          {error && <p role="alert" className="text-xs text-error">{error}</p>}
        </div>
        <footer className="flex shrink-0 items-center gap-2 border-t border-line px-4 py-3 pb-[max(0.75rem,env(safe-area-inset-bottom))] sm:px-6 max-sm:[&>button]:min-h-[42px]">
          <button type="button" className="mr-auto py-2 text-xs text-muted hover:text-error hover:underline" onClick={() => save({})}>清空本机档案</button>
          <Button onClick={() => dialog.current?.close()}>取消</Button>
          <Button variant="primary" type="submit">保存本机档案</Button>
        </footer>
      </form>
    </dialog>}
  </>;
}
