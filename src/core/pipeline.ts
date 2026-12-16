/**
 * pipeline.ts — orchestration shared by the single-file workbench and the
 * batch reviewer: parse → validate → lossless fix → repack.
 */
import { applyDiagnosticFixes, applyDocxOperations, parseDocx, rebuildDocx, toDocxBlob } from './docxEngine';
import { auditDocumentDeep, validateDocument, withExtraDiagnostics } from './ruleEngine';
import type { AppliedFix, DocxOperation, ParsedDocx, RulePack, TemplateBaseline, ValidationResult } from '../types';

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
  baseline?: TemplateBaseline,
): Promise<Inspection> {
  const parsed = await parseDocx(bytes, fileName);
  const result = validateDocument(parsed, pack, baseline);
  return { parsed, result };
}

export interface DeepInspectionOptions {
  baseline?: TemplateBaseline;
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
  const inspection = await inspectBytes(bytes, fileName, pack, options.baseline);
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

function hiddenWordOperations(result: ValidationResult): DocxOperation[] {
  const operations: DocxOperation[] = [];
  for (const { autoFixable, fix } of result.diagnostics) {
    if (!autoFixable || fix?.type !== 'docxOp') continue;
    const { kind } = fix.op;
    if (kind === 'acceptRevisions' || kind === 'stripComments' || kind === 'clearAuthorMetadata' ||
        kind === 'clearWpsSaveRecord' || kind === 'cleanPaste' || kind === 'cleanBlindLayer') {
      operations.push(fix.op);
    }
  }
  return operations;
}

/** 默认只自动清理隐藏信息，全文敏感词替换须另行授权。 */
export async function fixDocument(
  parsed: ParsedDocx,
  result: ValidationResult,
  operations = hiddenWordOperations(result),
): Promise<FixOutcome> {
  const applied = applyDiagnosticFixes(result.fields, result.diagnostics, parsed);
  let bytes: Uint8Array;
  if (operations.length) {
    const outcome = await applyDocxOperations(parsed, operations, applied.length > 0);
    bytes = new Uint8Array(outcome.buffer);
    applied.push(...outcome.applied);
  } else {
    bytes = await rebuildDocx(parsed);
  }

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
