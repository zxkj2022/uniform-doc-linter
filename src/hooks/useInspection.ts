import { useEffect, useState } from 'react';
import { BinaryFormatError } from '../core/docxEngine';
import { inspectBytes } from '../core/pipeline';
import type {
  BinaryFormatInspection,
  ParsedDocx,
  RulePack,
  SourceFile,
  ValidationResult,
} from '../types';

export interface InspectionState {
  parsed: ParsedDocx | null;
  result: ValidationResult | null;
  busy: boolean;
  error: string | null;
  /** Set when the magic-byte guard rejected the file — drives the guide card. */
  formatIssue: BinaryFormatInspection | null;
}

/** Parse + validate a source file; re-runs whenever the file or rule pack changes. */
export function useInspection(source: SourceFile | null, pack: RulePack): InspectionState {
  const [state, setState] = useState<InspectionState>({
    parsed: null,
    result: null,
    busy: false,
    error: null,
    formatIssue: null,
  });

  useEffect(() => {
    if (!source) {
      setState({ parsed: null, result: null, busy: false, error: null, formatIssue: null });
      return;
    }

    let cancelled = false;
    setState((prev) => ({ ...prev, busy: true, error: null, formatIssue: null }));

    inspectBytes(source.bytes, source.fileName, pack)
      .then(({ parsed, result }) => {
        if (cancelled) return;
        setState({ parsed, result, busy: false, error: null, formatIssue: null });
      })
      .catch((error: unknown) => {
        if (cancelled) return;
        if (error instanceof BinaryFormatError) {
          setState({
            parsed: null,
            result: null,
            busy: false,
            error: null,
            formatIssue: error.inspection,
          });
          return;
        }
        setState({
          parsed: null,
          result: null,
          busy: false,
          error: error instanceof Error ? error.message : '解析失败',
          formatIssue: null,
        });
      });

    return () => {
      cancelled = true;
    };
  }, [source, pack]);

  return state;
}
