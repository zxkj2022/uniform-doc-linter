import { useEffect, useMemo, useRef, useState, type ClipboardEvent } from 'react';
import {
  Archive,
  Check,
  Copy,
  FileSpreadsheet,
  ImagePlus,
  Loader2,
  RotateCcw,
  ShieldAlert,
  UserSearch,
  Users,
} from 'lucide-react';
import {
  auditBatchCrossFiles,
  batchFixToZip,
  buildPostFixRejectMessage,
  buildRejectMessage,
  computeStats,
  crossRiskMemberIds,
  downloadBlob,
  extractNameFromFileName,
  STUDENT_ID_OUTLIER_CODE,
  type BatchItem,
  type RawFile,
} from '../core/batch';
import { SENSITIVE_ID_LABEL } from '../core/crossFileAudit';
import { buildClassSummaryCsv, type ClassSummaryRow } from '../core/classSummary';
import { parseRosterFromOcrText } from '../core/rosterOcr';
import { inspectBytesDeep } from '../core/pipeline';
import { detectBatchMajorityPreset, type BatchMajorityResult } from '../core/autoDetectPreset';
import { DEMO_SAMPLES } from '../core/demoGenerator';
import {
  maskFileName,
  maskName,
  maskStudentId,
  maskValidationResult,
} from '../core/privacyMask';
import {
  buildMissingReminder,
  buildRosterDiff,
  DEMO_ROSTER_TEXT,
  parseRosterText,
  type RosterEntry,
} from '../core/rosterDiff';
import { useBatch } from '../hooks/useBatch';
import { usePrivacyMask } from '../hooks/usePrivacyMask';
import type { ParsedDocx, RulePack, SourceFile } from '../types';
import { RosterExportPanel } from './RosterExportPanel';
import { Button, Segmented, SeverityChip } from './ui';
import { CircularProgress } from './CircularProgress';
import { PrivacyMaskToggle } from './PrivacyMaskToggle';
import { useToast } from './Toast';
import { TemplateCalibration, type CalibrationProps } from './TemplateCalibration';

interface BatchWorkspaceProps {
  calibration: CalibrationProps;
  files: RawFile[];
  pack: RulePack;
  onFilesChange: (files: RawFile[]) => void;
  onInspect: (source: SourceFile) => void;
  /** 进入「逐份键盘快审流」：带上整份名单与当前序号。 */
  onStartReview?: (members: ReviewMember[], index: number) => void;
  onReset: () => void;
  /** 流 4：按本批文件的众数命中场景统一锁定尺子。 */
  onAutoDetect?: (result: BatchMajorityResult) => void;
}

/** 连审流成员：文件 + 是否一次通过（用于「仅看未通过」过滤）。 */
export interface ReviewMember {
  fileName: string;
  bytes: Uint8Array;
  passed: boolean;
}

type Filter = 'all' | 'failed';
type BatchTab = 'risk' | 'roster' | 'reject';

async function copyText(text: string): Promise<boolean> {
  try {
    await navigator.clipboard.writeText(text);
    return true;
  } catch {
    const area = document.createElement('textarea');
    area.value = text;
    area.setAttribute('readonly', 'true');
    area.style.position = 'fixed';
    area.style.opacity = '0';
    document.body.appendChild(area);
    area.select();
    const ok = document.execCommand('copy');
    area.remove();
    return ok;
  }
}

export function BatchWorkspace({
  calibration,
  files,
  pack,
  onFilesChange,
  onInspect,
  onStartReview,
  onReset,
  onAutoDetect,
}: BatchWorkspaceProps) {
  const { items, busy } = useBatch(files, pack, calibration.baseline);
  const { masked } = usePrivacyMask();
  const detectedRef = useRef<BatchItem[] | null>(null);

  /** 流 4：整批文件解析完成后做一次众数场景识别，统一锁定本批尺子。 */
  useEffect(() => {
    if (!onAutoDetect || items.length === 0) return;
    if (detectedRef.current === items) return;
    detectedRef.current = items;
    const docs = items
      .map((item) => item.parsed)
      .filter((doc): doc is ParsedDocx => doc !== null);
    onAutoDetect(detectBatchMajorityPreset(docs));
  }, [items, onAutoDetect]);
  const [filter, setFilter] = useState<Filter>('all');
  const [batchTab, setBatchTab] = useState<BatchTab>('risk');
  const [status, setStatus] = useState<string | null>(null);
  const [working, setWorking] = useState(false);
  const [rosterText, setRosterText] = useState('');
  const [rosterStatus, setRosterStatus] = useState<string | null>(null);
  const [ocrBusy, setOcrBusy] = useState(false);
  const [archiveGenerated, setArchiveGenerated] = useState(false);
  const [postFixRejectMessage, setPostFixRejectMessage] = useState<string | null>(null);
  const rosterFileRef = useRef<HTMLInputElement>(null);
  const [exportOpen, setExportOpen] = useState(false);
  const { toast } = useToast();

  const stats = useMemo(() => computeStats(items), [items]);

  /**
   * 展示层脱敏副本：仅用于预览与大盘；复制、修复、导出全部走真实 `items`，
   * 所以一键无损写回与归档 ZIP 一份都不会被星号污染。
   */
  const displayItems = useMemo<BatchItem[]>(() => {
    if (!masked) return items;
    return items.map((item) => {
      const realName =
        item.result?.fields.name?.value?.trim() || extractNameFromFileName(item.fileName);
      return {
        ...item,
        fileName: maskFileName(item.fileName, realName),
        result: item.result ? maskValidationResult(item.result) : null,
      };
    });
  }, [items, masked]);

  /** 跨文件撞号 + 理由雷同风控（纯前端本地比对）。 */
  const crossAudit = useMemo(() => auditBatchCrossFiles(items), [items]);
  const crossRisk = useMemo(() => crossRiskMemberIds(crossAudit), [crossAudit]);
  const displayCrossAudit = useMemo(() => auditBatchCrossFiles(displayItems), [displayItems]);
  const reviewMembers = useMemo<ReviewMember[]>(
    () =>
      items.map((item) => ({
        fileName: item.fileName,
        bytes: item.bytes,
        passed: item.result?.passed ?? false,
      })),
    [items],
  );

  const rejectMessage = useMemo(
    () => buildRejectMessage(items, crossAudit),
    [items, crossAudit],
  );
  const displayRejectMessage = useMemo(
    () => buildRejectMessage(displayItems, displayCrossAudit),
    [displayItems, displayCrossAudit],
  );

  const roster = useMemo(() => parseRosterText(rosterText), [rosterText]);
  const displayRoster = useMemo<RosterEntry[]>(
    () =>
      masked
        ? roster.map((entry) => ({
            ...entry,
            name: entry.name === '' ? '' : maskName(entry.name),
            studentId: entry.studentId === '' ? '' : maskStudentId(entry.studentId),
          }))
        : roster,
    [roster, masked],
  );
  const rosterDiff = useMemo(() => buildRosterDiff(items, roster), [items, roster]);
  const displayRosterDiff = useMemo(
    () => buildRosterDiff(displayItems, displayRoster),
    [displayItems, displayRoster],
  );
  /** 花名册已提交率（折叠条右侧 32px 微圆环）。 */
  const rosterSubmittedRate = useMemo(() => {
    const total = displayRosterDiff.rosterSize;
    if (total === 0) return 0;
    const submitted = total - displayRosterDiff.missing.length;
    return Math.round((submitted / total) * 100);
  }, [displayRosterDiff]);
  const reminder = useMemo(
    () =>
      buildMissingReminder(rosterDiff.missing, {
        formName: pack.fileName.defaultFormName,
      }),
    [rosterDiff, pack],
  );
  const displayReminder = useMemo(
    () =>
      buildMissingReminder(displayRosterDiff.missing, {
        formName: pack.fileName.defaultFormName,
      }),
    [displayRosterDiff, pack],
  );
  const visible = useMemo(
    () =>
      filter === 'all'
        ? displayItems
        : displayItems.filter((item) => !item.result || !item.result.passed),
    [displayItems, filter],
  );
  const fixableCount = useMemo(
    () => items.filter((item) => (item.result?.autoFixableCount ?? 0) > 0).length,
    [items],
  );
  /** 需退回本人补填的份数 = 需退回修改份数 - 可自动修复份数。 */
  const needManualCount = Math.max(0, stats.rejected - fixableCount);
  /** 三 Tab 的计数徽章：跨文件风控 / 花名册对账 / 群催改清单。 */
  const riskCount = displayCrossAudit.collisions.length + displayCrossAudit.plagiarism.length;
  const rosterIssueCount = displayRosterDiff.missing.length + displayRosterDiff.duplicates.length;

  const compactRejectMessage = postFixRejectMessage ?? rejectMessage;

  const handleCopy = async (): Promise<void> => {
    const message = archiveGenerated ? compactRejectMessage : rejectMessage;
    const ok = await copyText(message);
    const count = archiveGenerated ? items.filter((item) => item.result && item.result.errorCount > 0).length : stats.rejected;
    setStatus(
      ok
        ? `已复制${archiveGenerated ? '代修后催改' : '退回修改'}清单 · ${count} 人 · ${message.length} 字`
        : '复制失败，请检查浏览器剪贴板权限',
    );
    toast(ok ? `已复制群清单 · ${count} 人待改` : '复制失败，请检查剪贴板权限', ok ? 'success' : 'warning');
  };

  const handleCopyReminder = async (): Promise<void> => {
    const ok = await copyText(reminder);
    setRosterStatus(ok ? `已复制催交文案 · ${rosterDiff.missing.length} 人` : '复制失败，请手动选中复制');
    toast(ok ? `已复制催交文案 · ${rosterDiff.missing.length} 人缺交` : '复制失败，请手动选中复制', ok ? 'success' : 'warning');
  };

  /**
   * 演示闭环：填入全班名单，并在内置演示材料上补一份重复提交，
   * 让评委一眼看到「缺交 + 重交」两类预警。真实材料不会被改动。
   */
  const handleFillDemoRoster = (): void => {
    setRosterText(DEMO_ROSTER_TEXT);
    const allDemo =
      files.length > 0 && files.every((file) => DEMO_SAMPLES.some((s) => s.fileName === file.name));
    const hasDuplicate = rosterDiff.duplicates.length > 0;
    if (allDemo && !hasDuplicate) {
      const source = files[0];
      const duplicateName = source.name.replace(/\.docx$/i, '-重复提交.docx');
      onFilesChange([...files, { name: duplicateName, bytes: source.bytes }]);
      setRosterStatus(`已填入演示全班名单，并注入 1 份重复提交样例（${duplicateName}）`);
      return;
    }
    setRosterStatus('已填入演示全班名单');
  };

  const buildSummaryRows = async (archived: BatchItem[], sources: BatchItem[]): Promise<ClassSummaryRow[]> => {
    const archivedById = new Map(archived.map((item) => [item.id, item]));
    const checkedById = new Map<string, Awaited<ReturnType<typeof inspectBytesDeep>>>();
    await Promise.all(archived.map(async (item) => {
      if (!item.fixed) return;
      try {
        checkedById.set(item.id, await inspectBytesDeep(item.fixed.bytes, item.fixed.fileName, pack, { baseline: calibration.baseline }));
      } catch {
        // Export re-inspection below remains the source of truth for the reminder list.
      }
    }));
    return sources.map((item, index) => {
      const fixed = archivedById.get(item.id)?.fixed;
      const checked = checkedById.get(item.id)?.result;
      const result = checked ?? item.result;
      const fields = result?.fields ?? {};
      const remaining = result?.diagnostics.filter((diagnostic) => diagnostic.severity === 'error') ?? [];
      const manualRemaining = remaining.filter((diagnostic) => !diagnostic.autoFixable);
      const status = !result ? '无法解析'
        : manualRemaining.length > 0 ? '需本人补填'
          : result.autoFixableCount > 0 ? (fixed ? '代修后仍有待处理项' : '待一键代修')
            : fixed ? '代修后已归档' : '通过';
      return {
        序号: index + 1,
        原文件名: item.fileName,
        归档文件名: fixed?.fileName ?? result?.suggestedFileName ?? item.fileName,
        姓名: fields.name?.value ?? '',
        学号: fields.studentId?.value ?? '',
        性别: fields.gender?.value ?? '',
        民族: fields.ethnic?.value ?? '',
        政治面貌: fields.political?.value ?? '',
        出生年月: fields.birthYearMonth?.value ?? '',
        入学时间: fields.enrollmentDate?.value ?? '',
        身份证号: fields.idCard?.value ?? '',
        联系电话: fields.phone?.value ?? '',
        所属学院: fields.college?.value ?? '',
        班级: fields.className?.value ?? '',
        代修前评分: item.result?.score ?? 0,
        代修后评分: checked?.score ?? item.result?.score ?? 0,
        自动代修项数: fixed?.applied.length ?? item.result?.autoFixableCount ?? 0,
        核验状态: fixed?.conflict ? `${status}（重名冲突）` : status,
        剩余需处理项: remaining.map((diagnostic) => diagnostic.title).join('；') || '无',
      };
    });
  };

  const handleClassSummaryCsv = async (): Promise<void> => {
    const csv = buildClassSummaryCsv(await buildSummaryRows([], items));
    const stamp = new Date().toISOString().slice(0, 10).replace(/-/g, '');
    downloadBlob(new Blob([csv], { type: 'text/csv;charset=utf-8' }), `全班审核与上报汇总表-${stamp}.csv`);
    setStatus('已导出全班上报汇总表 CSV');
  };

  const handleRosterOcr = async (image: Blob): Promise<void> => {
    setOcrBusy(true);
    const controller = new AbortController();
    try {
      const { recognizeLocalScreenshot } = await import('../lib/localOcr');
      const result = await recognizeLocalScreenshot(image, (_stage, detail) => setRosterStatus(detail), controller.signal);
      const rows = parseRosterFromOcrText(result.text);
      const next = rows.map(({ studentId, name }) => [studentId, name].filter(Boolean).join(' ')).join('\\n');
      setRosterText((current) => [current.trim(), next].filter(Boolean).join('\\n'));
      setRosterStatus(`本地识别 ${rows.length} 行名单，请核对后自动比对缺交`);
    } catch (error) {
      setRosterStatus(error instanceof Error ? error.message : '截图识别失败');
    } finally {
      setOcrBusy(false);
    }
  };

  const handleRosterPaste = async (event: ClipboardEvent<HTMLTextAreaElement>): Promise<void> => {
    const image = [...event.clipboardData.items].find((item) => item.type.startsWith('image/'));
    if (!image) return;
    event.preventDefault();
    const blob = image.getAsFile();
    if (blob) await handleRosterOcr(blob);
  };

  const handleBatchFix = async (): Promise<void> => {
    setWorking(true);
    try {
      const { zipBytes, fixedItems, skipped, skippedPdfCount } = await batchFixToZip(
        items,
        async (archived, sources) => buildClassSummaryCsv(await buildSummaryRows(archived, sources)),
        true,
      );
      const stamp = new Date().toISOString().slice(0, 10).replace(/-/g, '');
      const zipName = `UniForm-班级材料-规范版-${stamp}.zip`;
      downloadBlob(new Blob([zipBytes as unknown as BlobPart], { type: 'application/zip' }), zipName);

      const byName = new Map(fixedItems.map((item) => [item.fileName, item.fixed]));
      onFilesChange(
        files.map((file) => {
          const fixed = byName.get(file.name);
          return fixed ? { name: fixed.fileName, bytes: fixed.bytes } : file;
        }),
      );
      const pdfNote =
        skippedPdfCount > 0 ? ` · 已跳过 ${skippedPdfCount} 份只读 PDF 文件` : '';
      const otherSkipped = skipped.filter((entry) => entry.reason !== '只读 PDF 终稿');
      const skipNote =
        otherSkipped.length > 0
          ? ` · 已跳过 ${otherSkipped.length} 份不可写回文件（${otherSkipped
              .map((entry) => entry.fileName)
              .join('、')}）`
          : '';
      const postFixItems = await Promise.all(items.map(async (item) => {
        const fixed = fixedItems.find((entry) => entry.id === item.id);
        const output = fixed?.fixed;
        if (!output) return item;
        try {
          const checked = await inspectBytesDeep(output.bytes, output.fileName, pack, { baseline: calibration.baseline });
          return { ...item, fileName: output.fileName, bytes: output.bytes, parsed: checked.parsed, result: checked.result, fixed: output };
        } catch {
          return { ...item, fileName: output.fileName, bytes: output.bytes, fixed: output, parsed: null, result: null, error: '代修后复核失败' };
        }
      }));
      setPostFixRejectMessage(buildPostFixRejectMessage(
        postFixItems,
        auditBatchCrossFiles(postFixItems),
        rosterDiff.missing,
      ));
      setArchiveGenerated(true);
      const remainingCount = postFixItems.filter((item) => !item.result || item.result.errorCount > 0).length + rosterDiff.missing.length;
      setStatus(`已无损代修并归档 ${fixedItems.length} 份，仅剩 ${remainingCount} 人需本人补填或补交${pdfNote}${skipNote}`);
      toast(`已导出全班规范归档 ZIP · ${fixedItems.length} 份`, 'success');
    } catch (error) {
      setStatus(error instanceof Error ? error.message : '批量修复失败');
      toast('批量修复失败', 'warning');
    } finally {
      setWorking(false);
    }
  };

  const inspectItem = (item: BatchItem): void => {
    onInspect({
      fileName: item.fileName,
      bytes: item.bytes,
      origin: 'batch',
    });
  };

  /** 进入连审流：保留当前过滤后的序号，键盘 ← / → 可直接切下一份。 */
  const startReview = (item: BatchItem): void => {
    if (!onStartReview) {
      inspectItem(item);
      return;
    }
    const index = reviewMembers.findIndex((member) => member.fileName === item.fileName);
    onStartReview(reviewMembers, index === -1 ? 0 : index);
  };

  return (
    <div className="mx-auto w-full max-w-[1440px] px-4 py-4 sm:px-6">
      <header className="mb-3 flex shrink-0 flex-wrap items-center gap-3">
        <span className="h-1.5 w-10 rounded-full bg-accent" aria-hidden />
        <h1 className="text-lg font-semibold tracking-tight text-ink sm:text-xl">班委批审</h1>
        <span className="text-2xs text-muted">
          拖进全班材料，秒揪假 .docx 与错学号，一键复制群催改清单
        </span>
        <TemplateCalibration {...calibration} />
      </header>

      <section aria-label="全班质检大盘" className="card-surface shrink-0 overflow-hidden">
        <div className="grid grid-cols-2 gap-4 px-4 py-4 sm:grid-cols-4 lg:grid-cols-5">
          <div>
            <span className="text-2xs uppercase tracking-wide text-subtle">总份数</span>
            <p className="tabular text-2xl font-semibold leading-tight text-ink">{stats.total}</p>
          </div>
          <div>
            <span className="text-2xs uppercase tracking-wide text-subtle">一次通过</span>
            <p className="tabular text-2xl font-semibold leading-tight text-pass">{stats.passed}</p>
          </div>
          <div>
            <span className="text-2xs uppercase tracking-wide text-subtle">需退回修改</span>
            <p className="tabular text-2xl font-semibold leading-tight text-error">
              {stats.rejected}
            </p>
          </div>
          <div className="flex items-center gap-3">
            <CircularProgress
              value={stats.complianceRate}
              size={52}
              strokeWidth={3}
              tone={stats.complianceRate >= 100 ? 'pass' : 'accent'}
              ariaLabel={`全班合规通过率 ${stats.complianceRate}%`}
            />
            <div>
              <span className="text-2xs uppercase tracking-wide text-subtle">合规通过率</span>
              <p className="mt-0.5 text-2xs text-subtle">全班合格占比</p>
            </div>
          </div>
          <div className="col-span-2 sm:col-span-4 lg:col-span-1">
            <span className="text-2xs uppercase tracking-wide text-subtle">高频错误 Top 3</span>
            {stats.topErrors.length === 0 ? (
              <p className="mt-1 text-2xs text-muted">暂无错误</p>
            ) : (
              <ol className="mt-2 space-y-2">
                {stats.topErrors.map((entry) => {
                  const max = stats.topErrors[0]?.count ?? 1;
                  const width = Math.max(6, Math.round((entry.count / max) * 100));
                  return (
                    <li key={entry.code} className="text-2xs">
                      <div className="flex items-baseline gap-2">
                        <span className="min-w-0 truncate text-ink">{entry.title}</span>
                        <span className="tabular ml-auto shrink-0 font-mono text-muted">
                          {entry.count}
                        </span>
                      </div>
                      <div className="mt-1 h-1.5 w-full rounded-full bg-line">
                        <div
                          className="h-1.5 rounded-full bg-accent"
                          style={{ width: `${width}%` }}
                        />
                      </div>
                    </li>
                  );
                })}
              </ol>
            )}
          </div>
        </div>

        <div className="flex flex-wrap items-center gap-2 border-t border-line px-4 py-2.5">
          <Button
            onClick={() => void handleBatchFix()}
            disabled={busy || working || items.length === 0}
            icon={
              working ? (
                <Loader2 className="h-4 w-4 animate-spin" strokeWidth={1.5} aria-hidden />
              ) : (
                <Archive className="h-4 w-4" strokeWidth={1.5} aria-hidden />
              )
            }
          >
            一键无损代修并打包（.zip）
            <span className="tabular font-mono text-2xs text-muted">（{fixableCount} 份含可修项）</span>
          </Button>
          {needManualCount > 0 && (
            <span className="text-2xs leading-relaxed text-warning">
              其余 {needManualCount} 份含占位废话 / 缺关键信息，需退回本人补填
            </span>
          )}
          <Button
            variant="ghost"
            onClick={onReset}
            icon={<RotateCcw className="h-4 w-4" strokeWidth={1.5} aria-hidden />}
          >
            重新选择材料
          </Button>
          <Button
            variant="secondary"
            onClick={() => void handleClassSummaryCsv()}
            disabled={busy || items.length === 0}
            icon={<FileSpreadsheet className="h-4 w-4" strokeWidth={1.5} aria-hidden />}
          >
            导出全班上报汇总表（.csv）
          </Button>
          <Button
            variant="primary"
            onClick={() => setExportOpen(true)}
            disabled={busy || items.length === 0}
            icon={<FileSpreadsheet className="h-4 w-4" strokeWidth={1.5} aria-hidden />}
          >
            一键汇总成花名册 (.xlsx / .csv)
          </Button>
          <PrivacyMaskToggle className="ml-auto" />
          {status && <span className="font-mono text-2xs text-muted">{status}</span>}
        </div>
      </section>

      {/* ---------------- 批审工具箱：跨文件风控 / 花名册对账 / 群催改清单 3 Tab ---------------- */}
      <section aria-label="批审工具箱" className="card-surface mt-4 shrink-0 overflow-hidden">
        <div className="border-b border-line px-4 py-2.5">
          <Segmented<BatchTab>
            size="sm"
            ariaLabel="批审工具箱切换"
            value={batchTab}
            onChange={setBatchTab}
            options={[
              { value: 'risk', label: '跨文件风控', count: riskCount },
              { value: 'roster', label: '花名册对账', count: rosterIssueCount },
              { value: 'reject', label: '群催改清单', count: stats.rejected },
            ]}
          />
        </div>

        {batchTab === 'risk' && (
          <div className="px-4 py-3">
            <p className="flex items-center gap-1.5 text-2xs text-muted">
              <ShieldAlert className="h-3.5 w-3.5 text-error" strokeWidth={1.5} aria-hidden />
              撞号查重 · 理由雷同 · 纯本地比对，不上传任何学生信息
            </p>
            {riskCount === 0 ? (
              <p className="mt-2 text-2xs text-muted">未发现跨文件撞号或申请理由雷同。</p>
            ) : (
              <div className="thin-scroll mt-2 max-h-[220px] space-y-2 overflow-y-auto">
                {displayCrossAudit.collisions.map((collision) => (
                  <div
                    key={`${collision.kind}-${collision.value}`}
                    className="rounded-lg border border-line border-l-2 border-l-error bg-surface px-3 py-2 text-2xs"
                  >
                    <p className="font-medium text-error">
                      撞号预警 · {SENSITIVE_ID_LABEL[collision.kind]}完全相同（{collision.value}）
                    </p>
                    <ul className="mt-1 space-y-0.5">
                      {collision.members.map((member) => (
                        <li key={member.id} className="break-all font-mono text-muted">
                          {member.name || '（未识别姓名）'} · {member.fileName}
                        </li>
                      ))}
                    </ul>
                  </div>
                ))}
                {displayCrossAudit.plagiarism.map((pair) => (
                  <div
                    key={`${pair.a.id}-${pair.b.id}`}
                    className="rounded-lg border border-line border-l-2 border-l-warning bg-surface px-3 py-2 text-2xs"
                  >
                    <p className="font-medium text-warning">
                      雷同预警 · 去噪后相似度 {Math.round(pair.similarity * 100)}%
                    </p>
                    <p className="mt-1 break-all font-mono text-muted">
                      {pair.a.name || pair.a.fileName} ↔ {pair.b.name || pair.b.fileName}
                    </p>
                    {pair.matchedSnippet && (
                      <p className="mt-1 border-l-2 border-line pl-2 leading-relaxed text-muted">
                        重合片段：{pair.matchedSnippet.slice(0, 60)}
                        {pair.matchedSnippet.length > 60 ? '…' : ''}
                      </p>
                    )}
                  </div>
                ))}
              </div>
            )}
          </div>
        )}

        {batchTab === 'roster' && (
          <div className="px-4 py-3">
            <div className="flex flex-wrap items-center gap-2">
              <CircularProgress
                value={rosterSubmittedRate}
                size={32}
                strokeWidth={2.5}
                tone={rosterSubmittedRate >= 100 ? 'pass' : 'accent'}
                ariaLabel={`花名册已提交率 ${rosterSubmittedRate}%`}
              />
              <span className="text-2xs text-muted">花名册已提交率（查缺交 / 重交）</span>
              <Button
                size="sm"
                className="ml-auto"
                onClick={handleFillDemoRoster}
                disabled={busy}
                icon={<Users className="h-3.5 w-3.5" strokeWidth={1.5} aria-hidden />}
              >
                一键填入演示全班名单
              </Button>
            </div>

            <label htmlFor="roster-paste" className="mt-3 block text-2xs text-muted">
              把班级名单整段粘进来（每行「学号 姓名」「姓名 学号」「学号,姓名」或纯姓名都行，表头和序号会自动跳过）
            </label>
            <div className="mt-2 flex flex-wrap items-center gap-2">
              <Button size="sm" variant="secondary" onClick={() => rosterFileRef.current?.click()} disabled={ocrBusy} icon={<ImagePlus className="h-3.5 w-3.5" strokeWidth={1.5} aria-hidden />}>
                {ocrBusy ? '本地 OCR 识别中…' : '截图导入名单（本地 OCR）'}
              </Button>
              <input ref={rosterFileRef} type="file" accept="image/*" className="hidden" onChange={(event) => { const image = event.target.files?.[0]; if (image) void handleRosterOcr(image); event.target.value = ''; }} />
              <span className="text-2xs text-muted">粘贴截图到名单框也可识别；未触发时不加载 OCR</span>
            </div>
            <textarea
              id="roster-paste"
              value={rosterText}
              onPaste={(event) => void handleRosterPaste(event)}
              onChange={(event) => setRosterText(event.target.value)}
              spellCheck={false}
              placeholder={'2024010101 林清扬\n2024010102 陆知行'}
              className="thin-scroll mt-2 min-h-[120px] w-full resize-y rounded-lg border border-line bg-canvas p-3 font-mono text-xs leading-relaxed text-ink placeholder:text-muted focus:border-accent focus:bg-surface"
            />

            <div className="mt-3 grid grid-cols-2 gap-3 sm:grid-cols-4">
              <div className="rounded-lg border border-line bg-canvas px-3 py-2.5">
                <span className="text-2xs text-muted">已交且通过</span>
                <p className="tabular mt-0.5 text-xl font-semibold text-pass">
                  {displayRosterDiff.submittedPassed.length}
                </p>
              </div>
              <div className="rounded-lg border border-line bg-canvas px-3 py-2.5">
                <span className="text-2xs text-muted">已交需修改</span>
                <p className="tabular mt-0.5 text-xl font-semibold text-warning">
                  {displayRosterDiff.submittedNeedsFix.length}
                </p>
              </div>
              <div className="rounded-lg border border-line bg-canvas px-3 py-2.5">
                <span className="text-2xs text-muted">未提交（缺交）</span>
                <p className="tabular mt-0.5 text-xl font-semibold text-error">
                  {displayRosterDiff.missing.length}
                </p>
              </div>
              <div className="rounded-lg border border-line bg-canvas px-3 py-2.5">
                <span className="text-2xs text-muted">疑似重复提交</span>
                <p className="tabular mt-0.5 text-xl font-semibold text-error">
                  {displayRosterDiff.duplicates.length}
                </p>
              </div>
            </div>

            {displayRosterDiff.missing.length > 0 && (
              <div className="mt-3">
                <div className="flex flex-wrap items-center gap-2">
                  <h3 className="text-xs font-semibold text-ink">缺交名单</h3>
                  <Button
                    size="sm"
                    variant="primary"
                    className="ml-auto"
                    onClick={() => void handleCopyReminder()}
                    icon={<Copy className="h-3.5 w-3.5" strokeWidth={1.5} aria-hidden />}
                  >
                    一键复制催交文案
                  </Button>
                </div>
                <ul className="mt-2 flex flex-wrap gap-1.5">
                  {displayRosterDiff.missing.map((entry) => (
                    <li
                      key={entry.studentId || entry.name}
                      className="rounded-full border border-error/30 bg-error/5 px-2.5 py-1 text-2xs text-error"
                    >
                      {entry.name || '（未识别姓名）'}
                      {entry.studentId && (
                        <span className="ml-1 font-mono text-muted">{entry.studentId}</span>
                      )}
                    </li>
                  ))}
                </ul>
                <pre className="thin-scroll mt-2 max-h-[160px] overflow-auto whitespace-pre-wrap break-words rounded-lg border border-line bg-canvas px-3 py-2 font-sans text-xs leading-relaxed text-ink">
                  {displayReminder}
                </pre>
              </div>
            )}

            {displayRosterDiff.duplicates.length > 0 && (
              <div className="mt-3">
                <h3 className="text-xs font-semibold text-ink">疑似重复提交</h3>
                <ul className="mt-2 space-y-1.5">
                  {displayRosterDiff.duplicates.map((group) => (
                    <li
                      key={`${group.studentId}-${group.name}`}
                      className="rounded-lg border border-warning/30 bg-warning/5 px-3 py-2 text-2xs"
                    >
                      <span className="font-medium text-ink">
                        {group.name || '（未识别姓名）'}
                      </span>
                      {group.studentId && (
                        <span className="ml-1 font-mono text-muted">{group.studentId}</span>
                      )}
                      <span className="ml-2 text-warning">提交了 {group.fileNames.length} 份</span>
                      <ul className="mt-1 space-y-0.5">
                        {group.fileNames.map((fileName) => (
                          <li key={fileName} className="break-all font-mono text-muted">
                            {fileName}
                          </li>
                        ))}
                      </ul>
                    </li>
                  ))}
                </ul>
              </div>
            )}

            {rosterStatus && <p className="mt-3 font-mono text-2xs text-muted">{rosterStatus}</p>}
          </div>
        )}

        {batchTab === 'reject' && (
          <div className="px-4 py-3">
            <div className="flex flex-wrap items-center gap-2">
              <span className="text-2xs text-muted">{archiveGenerated ? '代修后只列未解决必改项与无法解析文件；缺交名单见花名册对账' : '可直接复制发到班级群，逐人列出需修改项'}</span>
              <Button
                size="sm"
                variant="primary"
                className="ml-auto"
                onClick={() => void handleCopy()}
                disabled={busy || items.length === 0}
                icon={<Copy className="h-3.5 w-3.5" strokeWidth={1.5} aria-hidden />}
              >
                {archiveGenerated ? '一键复制催改清单（代修后未解决）' : '一键复制清单'}
              </Button>
            </div>
            <pre className="thin-scroll mt-2 max-h-[320px] overflow-auto whitespace-pre-wrap break-words font-sans text-xs leading-relaxed text-ink">
              {masked ? displayRejectMessage : archiveGenerated ? compactRejectMessage : rejectMessage}
            </pre>
          </div>
        )}
      </section>

      <section
        aria-label="全班成员核验明细"
        className="card-surface mt-4 shrink-0 overflow-hidden"
      >
        <div className="flex flex-wrap items-center gap-3 border-b border-line px-4 py-3">
          <h2 className="text-xs font-semibold uppercase tracking-wide text-muted">
            全班成员核验明细
          </h2>
          <div className="ml-auto">
            <Segmented<Filter>
              size="sm"
              ariaLabel="成员筛选"
              value={filter}
              onChange={setFilter}
              options={[
                { value: 'all', label: '全部', count: items.length },
                { value: 'failed', label: '仅看未通过', count: stats.rejected },
              ]}
            />
          </div>
        </div>

        <div className="hidden grid-cols-[minmax(0,1.6fr)_96px_96px_120px_140px] gap-2 border-b border-line bg-canvas px-4 py-2 text-2xs uppercase tracking-wide text-muted sm:grid">
          <span>成员 / 文件</span>
          <span>必须改</span>
          <span>建议改</span>
          <span>可自动修复</span>
          <span className="text-right">状态与操作</span>
        </div>

        {busy ? (
          <div className="flex items-center justify-center py-12 text-sm text-muted">
            <Loader2 className="mr-2 h-4 w-4 animate-spin" strokeWidth={1.5} aria-hidden />
            正在本地批量质检 {files.length} 份材料…
          </div>
        ) : (
          <ul className="divide-y divide-line">
            {visible.map((item) => {
              const result = item.result;
              const name =
                result?.fields.name?.value.trim() ||
                extractNameFromFileName(item.fileName) ||
                '（未填姓名）';
              const studentId = result?.fields.studentId?.value.trim() || '—';
              const outlier = result?.diagnostics.find(
                (d) => d.code === STUDENT_ID_OUTLIER_CODE,
              );

              return (
                <li
                  key={item.id}
                  className="grid gap-2 px-4 py-3 sm:grid-cols-[minmax(0,1.6fr)_96px_96px_120px_140px] sm:items-center"
                >
                  <div className="min-w-0">
                    <p className="flex items-center gap-2">
                      <span className="truncate text-sm font-medium text-ink">{name}</span>
                      <span className="font-mono text-2xs text-muted">{studentId}</span>
                    </p>
                    <p className="truncate font-mono text-2xs text-muted">{item.fileName}</p>
                    {outlier && (
                      <p className="mt-1 text-2xs text-warning">{outlier.message}</p>
                    )}
                    {crossRisk.collisions.has(item.id) && (
                      <p className="mt-1 text-2xs text-error">跨文件撞号：与他人号码完全相同</p>
                    )}
                    {crossRisk.plagiarism.has(item.id) && (
                      <p className="mt-1 text-2xs text-warning">申请理由与其他同学高度雷同</p>
                    )}
                    {item.formatIssue && (
                      <p className="mt-1 flex flex-wrap items-center gap-1.5 text-2xs text-error">
                        <span className="rounded-sm border border-error/30 bg-error/5 px-1 py-0.5 font-mono">
                          {item.formatIssue.code}
                        </span>
                        <span className="min-w-0 break-words">{item.formatIssue.title}</span>
                      </p>
                    )}
                    {item.readOnly && (
                      <p className="mt-1 flex flex-wrap items-center gap-1.5 text-2xs text-accent">
                        <span className="rounded-sm border border-accent/30 bg-accent/5 px-1 py-0.5 font-mono">
                          PDF 只读复核
                        </span>
                        {item.pdf && (
                          <span className="font-mono text-muted">
                            真实 {item.pdf.pageCount} 页
                          </span>
                        )}
                      </p>
                    )}
                  </div>

                  {item.error ? (
                    <p className="col-span-full text-2xs text-error sm:col-span-4">{item.error}</p>
                  ) : (
                    <>
                      <div className="flex flex-wrap items-center gap-3 sm:contents">
                        <span className="tabular font-mono text-2xs text-ink sm:text-sm">
                          <span className="text-muted sm:hidden">必须改 </span>
                          {result?.errorCount ?? 0}
                        </span>
                        <span className="tabular font-mono text-2xs text-ink sm:text-sm">
                          <span className="text-muted sm:hidden">建议改 </span>
                          {result?.warningCount ?? 0}
                        </span>
                        <span className="tabular font-mono text-2xs text-ink sm:text-sm">
                          <span className="text-muted sm:hidden">可自动修复 </span>
                          {result?.autoFixableCount ?? 0}
                        </span>
                      </div>

                      <div className="flex items-center gap-2 sm:justify-end">
                        {result?.passed ? (
                          <SeverityChip severity="pass" />
                        ) : (
                          <SeverityChip severity="error" />
                        )}
                        <button
                          type="button"
                          onClick={() => startReview(item)}
                          className="inline-flex items-center gap-1 rounded border border-line px-2 py-1 text-2xs font-medium text-ink transition-colors duration-150 hover:border-ink/30 hover:bg-surface"
                        >
                          <UserSearch className="h-3.5 w-3.5" strokeWidth={1.5} aria-hidden />
                          {onStartReview ? '连审' : '查看'}
                        </button>
                      </div>
                    </>
                  )}
                </li>
              );
            })}
            {visible.length === 0 && (
              <li className="flex items-center justify-center gap-2 px-4 py-10 text-sm text-muted">
                <Check className="h-4 w-4 text-pass" strokeWidth={1.5} aria-hidden />
                没有需要退回修改的材料
              </li>
            )}
          </ul>
        )}
      </section>

      {exportOpen && (
        <RosterExportPanel items={items} pack={pack} onClose={() => setExportOpen(false)} />
      )}
    </div>
  );
}
