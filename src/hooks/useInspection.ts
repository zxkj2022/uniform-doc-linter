import { useEffect, useState } from 'react';
import { BinaryFormatError } from '../core/docxEngine';
import { inspectBytesDeep } from '../core/pipeline';
import type {
  BinaryFormatInspection,
  ParsedDocx,
  RulePack,
  SourceFile,
  TemplateBaseline,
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

/**
 * Parse + deep-validate a source file; re-runs whenever the file, the rule pack
 * or the blind-review keyword list changes.
 */
export function useInspection(
  source: SourceFile | null,
  pack: RulePack,
  blindTerms: readonly string[] = [],
  baseline?: TemplateBaseline,
): InspectionState {
  const [state, setState] = useState<InspectionState>({
    parsed: null,
    result: null,
    busy: false,
    error: null,
    formatIssue: null,
  });

  const termsKey = blindTerms.join('|');

  useEffect(() => {
    if (!source) {
      setState({ parsed: null, result: null, busy: false, error: null, formatIssue: null });
      return;
    }

    let cancelled = false;
    setState((prev) => ({ ...prev, busy: true, error: null, formatIssue: null }));

    const inspection = source.practice
      ? import('../core/realDemos').then(({ inspectPractice }) =>
          inspectPractice(source.bytes, source.fileName, pack, blindTerms, baseline))
      : inspectBytesDeep(source.bytes, source.fileName, pack, { blindTerms, baseline });
    inspection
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
    // termsKey 让敏感词列表变化时重跑盲审扫描，而不重建解析副作用。
  }, [source, pack, termsKey, baseline]);

  return state;
}
