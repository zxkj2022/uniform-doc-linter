/**
 * pipeline.ts — orchestration shared by the single-file workbench and the
 * batch reviewer: parse → validate → lossless fix → repack.
 */
import { applyDiagnosticFixes, parseDocx, rebuildDocx, toDocxBlob } from './docxEngine';
import { auditDocumentDeep, validateDocument, withExtraDiagnostics } from './ruleEngine';
import type { AppliedFix, ParsedDocx, RulePack, ValidationResult } from '../types';

export interface Inspection {
  parsed: ParsedDocx;
  result: ValidationResult;
}

/**
 * Parse + validate one file. Throws `BinaryFormatError` (carrying a structured
 * inspection) for `.doc` / 伪 `.docx` / 非 OOXML 文件, so callers can render
 * guidance instead of a bare error string.
 */
export async function inspectBytes(
  bytes: Uint8Array | ArrayBuffer,
  fileName: string,
  pack: RulePack,
): Promise<Inspection> {
  const parsed = await parseDocx(bytes, fileName);
  const result = validateDocument(parsed, pack);
  return { parsed, result };
}

export interface DeepInspectionOptions {
  /** 盲审敏感词（仅盲审预设生效）。 */
  blindTerms?: readonly string[];
}

/**
 * 深度体检：在同步规则之外，追加需要读取其他 OPC 部件的审计
 * （残留批注 / 盲审反向隐私合规）。
 */
export async function inspectBytesDeep(
  bytes: Uint8Array | ArrayBuffer,
  fileName: string,
  pack: RulePack,
  options: DeepInspectionOptions = {},
): Promise<Inspection> {
  const inspection = await inspectBytes(bytes, fileName, pack);
  const extra = await auditDocumentDeep(inspection.parsed, pack, options);
  return {
    parsed: inspection.parsed,
    result: withExtraDiagnostics(inspection.result, extra, pack),
  };
}

export interface FixOutcome {
  bytes: Uint8Array;
  blob: Blob;
  fileName: string;
  applied: AppliedFix[];
}

/**
 * Apply every auto-fixable finding, repack, and rename the output when the
 * file name itself was the problem.
 */
export async function fixDocument(
  parsed: ParsedDocx,
  result: ValidationResult,
): Promise<FixOutcome> {
  const applied = applyDiagnosticFixes(result.fields, result.diagnostics, parsed);
  const bytes = await rebuildDocx(parsed);

  const renameFix = result.diagnostics.find((d) => d.fix?.type === 'rename');
  const fileName =
    renameFix?.fix?.type === 'rename' ? renameFix.fix.newFileName : result.fileName;

  if (renameFix) {
    applied.push({
      code: renameFix.code,
      title: renameFix.title,
      coordinate: '',
      before: result.fileName,
      after: fileName,
    });
  }

  return { bytes, blob: toDocxBlob(bytes), fileName, applied };
}
