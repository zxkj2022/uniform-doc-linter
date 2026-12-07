import { useEffect, useState } from 'react';
import { inspectBytes } from '../core/pipeline';
import type { ParsedDocx, RulePack, SourceFile, ValidationResult } from '../types';

export interface InspectionState {
  parsed: ParsedDocx | null;
  result: ValidationResult | null;
  busy: boolean;
  error: string | null;
}

/** Parse + validate a source file; re-runs whenever the file or rule pack changes. */
export function useInspection(source: SourceFile | null, pack: RulePack): InspectionState {
  const [state, setState] = useState<InspectionState>({
    parsed: null,
    result: null,
    busy: false,
    error: null,
  });

  useEffect(() => {
    if (!source) {
      setState({ parsed: null, result: null, busy: false, error: null });
      return;
    }

    let cancelled = false;
    setState((prev) => ({ ...prev, busy: true, error: null }));

    inspectBytes(source.bytes, source.fileName, pack)
      .then(({ parsed, result }) => {
        if (cancelled) return;
        setState({ parsed, result, busy: false, error: null });
      })
      .catch((error: unknown) => {
        if (cancelled) return;
        setState({
          parsed: null,
          result: null,
          busy: false,
          error: error instanceof Error ? error.message : '解析失败',
        });
      });

    return () => {
      cancelled = true;
    };
  }, [source, pack]);

  return state;
}
