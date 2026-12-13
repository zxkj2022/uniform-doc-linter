import { FileWarning, ListOrdered, RotateCcw } from 'lucide-react';
import type { BinaryFormatInspection } from '../types';
import { Button } from './ui';

interface FormatGuardCardProps {
  fileName: string;
  inspection: BinaryFormatInspection;
  onReselect: () => void;
}

const CODE_TAG: Record<BinaryFormatInspection['code'], string> = {
  OK: 'OK',
  LEGACY_DOC_FORMAT: 'LEGACY_DOC_FORMAT',
  FAKE_DOCX_FORMAT: 'FAKE_DOCX_FORMAT',
  ENCRYPTED_DOCX_FORMAT: 'ENCRYPTED_DOCX_FORMAT',
  INVALID_OOXML_ARCHIVE: 'INVALID_OOXML_ARCHIVE',
  PDF_FORMAT: 'PDF_FORMAT',
};

/**
 * A structured guide instead of a cold error: the student sees exactly which
 * format the file really is and the concrete steps to convert it.
 */
export function FormatGuardCard({ fileName, inspection, onReselect }: FormatGuardCardProps) {
  return (
    <div className="mx-auto w-full max-w-[720px] px-4 py-10 sm:px-6 sm:py-14">
      <section
        aria-label="文件格式引导"
        className="card-surface overflow-hidden"
      >
        <header className="flex items-start gap-3 border-b border-line px-4 py-3 sm:px-6">
          <FileWarning className="mt-0.5 h-5 w-5 shrink-0 text-warning" strokeWidth={1.5} aria-hidden />
          <div className="min-w-0">
            <h2 className="text-sm font-semibold text-ink">{inspection.title}</h2>
            <p className="mt-0.5 truncate font-mono text-2xs text-muted">{fileName}</p>
          </div>
          <span className="ml-auto shrink-0 rounded-sm border border-line bg-surface px-1.5 py-0.5 font-mono text-2xs text-muted">
            {CODE_TAG[inspection.code]}
          </span>
        </header>

        <div className="px-4 py-4 sm:px-6">
          <p className="text-sm leading-relaxed text-ink">{inspection.message}</p>

          <dl className="mt-4 grid grid-cols-[88px_1fr] gap-x-3 gap-y-1.5 border-y border-line py-3 text-xs">
            <dt className="text-muted">文件后缀</dt>
            <dd className="font-mono text-ink">{inspection.extension || '（无后缀）'}</dd>
            <dt className="text-muted">实际文件头</dt>
            <dd className="font-mono text-ink">
              {inspection.magic === 'ole2'
                ? 'OLE2（旧版 Word 二进制）'
                : inspection.magic === 'zip'
                  ? 'ZIP（OOXML）'
                  : inspection.magic === 'pdf'
                    ? '%PDF-（PDF 终稿）'
                    : '未知（非 ZIP / 非 OLE2 / 非 PDF）'}
            </dd>
            <dt className="text-muted">引擎可读</dt>
            <dd className="text-ink">仅支持真正的 .docx（ZIP / OOXML 包）</dd>
          </dl>

          <h3 className="mt-4 flex items-center gap-1.5 text-xs font-semibold uppercase tracking-wide text-muted">
            <ListOrdered className="h-3.5 w-3.5" strokeWidth={1.5} aria-hidden />
            转换步骤
          </h3>
          <ol className="mt-2 space-y-1.5">
            {inspection.steps.map((step, index) => (
              <li key={step} className="flex items-start gap-2 text-xs leading-relaxed text-ink">
                <span className="tabular mt-0.5 inline-flex h-4 w-4 shrink-0 items-center justify-center rounded-sm border border-line font-mono text-2xs text-muted">
                  {index + 1}
                </span>
                <span>{step}</span>
              </li>
            ))}
          </ol>

          <div className="mt-5 flex flex-wrap items-center gap-3">
            <Button
              variant="primary"
              onClick={onReselect}
              icon={<RotateCcw className="h-4 w-4" strokeWidth={1.5} aria-hidden />}
            >
              重新选择文件
            </Button>
            <span className="text-2xs text-muted">
              文件始终在本机浏览器内处理，未上传任何服务器
            </span>
          </div>
        </div>
      </section>
    </div>
  );
}
