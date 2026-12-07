import { useEffect, useState } from 'react';
import { inspectBatch } from '../core/batch';
import type { BatchItem, RawFile } from '../core/batch';
import type { RulePack } from '../types';

export interface BatchState {
  items: BatchItem[];
  busy: boolean;
}

/** Inspect every queued file; re-runs when the queue or rule pack changes. */
export function useBatch(files: RawFile[], pack: RulePack): BatchState {
  const [state, setState] = useState<BatchState>({ items: [], busy: false });

  useEffect(() => {
    if (files.length === 0) {
      setState({ items: [], busy: false });
      return;
    }

    let cancelled = false;
    setState({ items: [], busy: true });

    inspectBatch(files, pack)
      .then((items) => {
        if (!cancelled) setState({ items, busy: false });
      })
      .catch(() => {
        if (!cancelled) setState({ items: [], busy: false });
      });

    return () => {
      cancelled = true;
    };
  }, [files, pack]);

  return state;
}
