import { useEffect, useState } from 'react';
import { inspectBatch } from '../core/batch';
import type { BatchItem, RawFile } from '../core/batch';
import type { RulePack, TemplateBaseline } from '../types';

export interface BatchState {
  items: BatchItem[];
  busy: boolean;
}

/** Inspect every queued file; re-runs when the queue or rule pack changes. */
export function useBatch(files: RawFile[], pack: RulePack, baseline?: TemplateBaseline): BatchState {
  const [state, setState] = useState<BatchState>({ items: [], busy: files.length > 0 });

  useEffect(() => {
    if (files.length === 0) {
      setState({ items: [], busy: false });
      return;
    }

    let cancelled = false;
    setState({ items: [], busy: true });

    inspectBatch(files, pack, baseline)
      .then((items) => {
        if (!cancelled) setState({ items, busy: false });
      })
      .catch(() => {
        if (!cancelled) setState({ items: [], busy: false });
      });

    return () => {
      cancelled = true;
    };
  }, [files, pack, baseline]);

  return state;
}
