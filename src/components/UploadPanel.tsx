import { useRef, useState } from 'react';
import {
  FileCheck2,
  FileCode2,
  FileText,
  FolderArchive,
  Loader2,
  ScanSearch,
  Upload,
} from 'lucide-react';
import { DEMO_SAMPLES } from '../core/demoGenerator';
import type { WorkbenchMode } from './TopBar';
import { Button } from './ui';

interface UploadPanelProps {
  mode: WorkbenchMode;
  busy: boolean;
  error: string | null;
  onFiles: (files: File[]) => void;
  onLoadDemo: () => void;
  onLoadSample: (index: number) => void;
  onOpenCompiler: () => void;
}

export function UploadPanel({
  mode,
  busy,
  error,
  onFiles,
  onLoadDemo,
  onLoadSample,
  onOpenCompiler,
}: UploadPanelProps) {
  const inputRef = useRef<HTMLInputElement>(null);
  const [dragging, setDragging] = useState(false);

  // `.doc` is accepted on purpose so the magic-byte guard can explain it
  // instead of the browser silently filtering the file out.
  const accept = mode === 'batch' ? '.docx,.doc,.zip' : '.docx,.doc';
  const multiple = mode === 'batch';

  return (
    <div className="mx-auto w-full max-w-[1120px] px-4 py-8 sm:px-6 sm:py-12">
      <div className="grid gap-8 lg:grid-cols-12">
        <section className="lg:col-span-7">
          <p className="font-mono text-2xs tracking-wide text-muted">
            One Standard. Zero Rework. · 高校评优评先本地离线文档质检台
          </p>
          <h1 className="mt-2 text-2xl font-semibold tracking-tight text-ink sm:text-3xl">
            奖学金与评优申请表，一次填对、零返工
          </h1>
          <p className="mt-3 max-w-xl text-sm leading-relaxed text-muted">
            学生提交前 1 秒查出命名、串页与身份证逻辑矛盾并一键无损修复；班委拖入全班压缩包，自动生成退回修改清单与规范
            ZIP。纯浏览器内存运行，文件不出本机。
          </p>

          <div
            onDragOver={(event) => {
              event.preventDefault();
              setDragging(true);
            }}
            onDragLeave={() => setDragging(false)}
            onDrop={(event) => {
              event.preventDefault();
              setDragging(false);
              const files = Array.from(event.dataTransfer.files);
              if (files.length > 0) onFiles(files);
            }}
            className={`mt-6 rounded border border-dashed transition-colors duration-150 ${
              dragging ? 'border-accent bg-accent/5' : 'border-line bg-surface/60'
            }`}
          >
            <button
              type="button"
              onClick={() => inputRef.current?.click()}
              className="flex w-full flex-col items-center gap-2 px-6 py-10 text-center"
            >
              {mode === 'batch' ? (
                <FolderArchive className="h-6 w-6 text-ink" strokeWidth={1.5} aria-hidden />
              ) : (
                <Upload className="h-6 w-6 text-ink" strokeWidth={1.5} aria-hidden />
              )}
              <span className="text-sm font-medium text-ink">
                {mode === 'batch'
                  ? '拖入多份 .docx / .doc，或包含材料的 .zip 压缩包'
                  : '拖入 .docx 申请表，或点击选择文件'}
              </span>
              <span className="font-mono text-2xs text-muted">
                {mode === 'batch'
                  ? '支持 Word / WPS 导出的 .docx 与 .zip 打包材料；混入的 .doc 会进入退回清单'
                  : '支持 Word / WPS 导出的 .docx，单文件最大 20 MB；误传 .doc 会给出转换指引'}
              </span>
            </button>
            <input
              ref={inputRef}
              type="file"
              accept={accept}
              multiple={multiple}
              className="hidden"
              onChange={(event) => {
                const files = Array.from(event.target.files ?? []);
                if (files.length > 0) onFiles(files);
                event.target.value = '';
              }}
            />
          </div>

          <div className="mt-4 flex flex-wrap items-center gap-3">
            <Button
              variant="primary"
              onClick={onLoadDemo}
              disabled={busy}
              icon={
                busy ? (
                  <Loader2 className="h-4 w-4 animate-spin" strokeWidth={1.5} aria-hidden />
                ) : mode === 'batch' ? (
                  <ScanSearch className="h-4 w-4" strokeWidth={1.5} aria-hidden />
                ) : (
                  <FileCheck2 className="h-4 w-4" strokeWidth={1.5} aria-hidden />
                )
              }
            >
              {mode === 'batch'
                ? `一键载入全班 ${DEMO_SAMPLES.length} 份演示样表`
                : '一键载入典型翻车样表'}
            </Button>
            <Button
              onClick={onOpenCompiler}
              icon={<FileCode2 className="h-4 w-4" strokeWidth={1.5} aria-hidden />}
            >
              从群通知生成规则
            </Button>
            <span className="text-2xs text-muted">
              {mode === 'batch'
                ? '无需准备本地文件，直接体验批量退回清单与 ZIP 导出'
                : '无需准备本地文件，直接体验定位、修复与下载'}
            </span>
          </div>

          {error && (
            <p role="alert" className="mt-4 rounded border border-error/30 bg-error/5 px-3 py-2 text-sm text-error">
              {error}
            </p>
          )}
        </section>

        <aside className="lg:col-span-5">
          <h2 className="text-xs font-semibold uppercase tracking-wide text-muted">
            内置演示样表 · {DEMO_SAMPLES.length} 份
          </h2>
          <ul className="mt-3 divide-y divide-line border-y border-line">
            {DEMO_SAMPLES.map((sample, index) => {
              const compliant = sample.issues.length === 0;
              return (
                <li key={sample.id}>
                  <button
                    type="button"
                    onClick={() => onLoadSample(index)}
                    disabled={busy}
                    className="flex w-full items-start gap-3 px-1 py-3 text-left transition-colors duration-150 hover:bg-surface disabled:cursor-not-allowed disabled:opacity-60"
                  >
                    <FileText
                      className={`mt-0.5 h-4 w-4 shrink-0 ${compliant ? 'text-pass' : 'text-warning'}`}
                      strokeWidth={1.5}
                      aria-hidden
                    />
                    <span className="min-w-0 flex-1">
                      <span className="flex items-center gap-2">
                        <span className="text-sm font-medium text-ink">{sample.label}</span>
                        <span
                          className={`rounded-sm border px-1 py-0.5 text-2xs ${
                            compliant
                              ? 'border-pass/30 bg-pass/5 text-pass'
                              : 'border-warning/30 bg-warning/5 text-warning'
                          }`}
                        >
                          {compliant ? '合规' : `${sample.issues.length} 类问题`}
                        </span>
                      </span>
                      <span className="mt-1 block truncate font-mono text-2xs text-muted">
                        {sample.fileName}
                      </span>
                      <span className="mt-1 block text-2xs leading-relaxed text-muted">
                        {sample.summary}
                      </span>
                    </span>
                  </button>
                </li>
              );
            })}
          </ul>
          <p className="mt-3 text-2xs leading-relaxed text-muted">
            样表由内置工厂在浏览器中实时生成，包含真实的合并单元格与被 Word 拆分的文本碎片。
          </p>
        </aside>
      </div>
    </div>
  );
}
