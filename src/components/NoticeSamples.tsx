import { useEffect, useRef, useState } from 'react';
import { SELECTION_NOTICE } from '../rules/demoNotices';

interface LibraryEntry {
  scenario: string;
  filename: string;
  txt_arcname: string;
}

const root = `${import.meta.env.BASE_URL}notice-library/`;

async function readAsset(path: string, signal: AbortSignal) {
  const response = await fetch(root + path.split('/').map(encodeURIComponent).join('/'), { signal });
  if (!response.ok || response.headers.get('content-type')?.includes('text/html')) {
    throw new Error('通知资源不可用');
  }
  return response;
}

export function NoticeSamples({ onLoad }: { onLoad: (text: string, publisher: string) => void }) {
  const [entries, setEntries] = useState<LibraryEntry[]>([]);
  const [error, setError] = useState('');
  const [loading, setLoading] = useState(false);
  const [retry, setRetry] = useState(0);
  const pending = useRef<AbortController | null>(null);

  useEffect(() => {
    const controller = new AbortController();
    readAsset('notices_manifest.json', controller.signal)
      .then((response) => response.json())
      .then(({ notices }) => setEntries(notices))
      .catch(() => { if (!controller.signal.aborted) setError('样例目录加载失败'); });
    return () => { controller.abort(); pending.current?.abort(); };
  }, [retry]);

  const load = async (entry: LibraryEntry) => {
    pending.current?.abort();
    const controller = new AbortController();
    pending.current = controller;
    setLoading(true);
    setError('');
    try {
      const text = await (await readAsset(entry.txt_arcname, controller.signal)).text();
      if (!controller.signal.aborted) onLoad(text, entry.filename.split('_')[0]);
    } catch {
      if (!controller.signal.aborted) setError('样例读取失败，请重新选择');
    } finally {
      if (!controller.signal.aborted) setLoading(false);
    }
  };

  const groups = [...new Set(entries.map((entry) => entry.scenario))];
  return (
    <div className="mt-3 space-y-2 text-xs">
      <label className="block font-medium text-slate-700" htmlFor="official-sample">载入真实官方通知样例（9 大场景 · 26 份）</label>
      <select id="official-sample" className="w-full min-w-0 rounded-lg border border-line bg-white px-2 py-2 text-ink focus:border-accent" value=""
        disabled={!entries.length} onChange={(event) => void load(entries[Number(event.target.value)])}>
        <option disabled value="">{loading ? '正在载入原文…' : '按场景选择高校 / 省厅通知'}</option>
        {groups.map((group) => (
          <optgroup key={group} label={group.replace('_', ' · ')}>
            {entries.map((entry, index) => entry.scenario === group && (
              <option key={entry.txt_arcname} value={index}>{entry.filename.split('_')[0]} · {group.split('_')[1]} ｜ {entry.filename.slice(entry.filename.indexOf('_') + 1).replace(/\.(docx|pdf)$/i, '')}</option>
            ))}
          </optgroup>
        ))}
      </select>
      <button type="button" className="rounded-md text-left font-medium text-accent hover:underline" onClick={() => {
        pending.current?.abort(); setLoading(false); onLoad(SELECTION_NOTICE, '机电学院');
      }}>载入真实评选通知样例（励志/助学金）</button>
      {error && <p role="alert" className="text-red-700">{error} {!entries.length && <button type="button" onClick={() => { setError(''); setRetry(retry + 1); }}>重试</button>}</p>}
    </div>
  );
}
