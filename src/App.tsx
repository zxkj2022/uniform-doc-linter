import { useCallback, useMemo, useState } from 'react';
import { BatchWorkspace } from './components/BatchWorkspace';
import { NoticeCompilerModal } from './components/NoticeCompilerModal';
import { RuleDrawer } from './components/RuleDrawer';
import { SingleWorkspace } from './components/SingleWorkspace';
import { TopBar, type WorkbenchMode } from './components/TopBar';
import { UploadPanel } from './components/UploadPanel';
import { expandZip, type RawFile } from './core/batch';
import { DEMO_SAMPLES, generateAllDemoSamples, generateDemoSample } from './core/demoGenerator';
import { DEFAULT_PRESET_ID, getDefaultPreset, getPresetById } from './rules/presets';
import type { RulePack, SourceFile } from './types';

const DOCX_PATTERN = /\.docx$/i;
const DOC_PATTERN = /\.doc$/i;
const ZIP_PATTERN = /\.zip$/i;

export function App() {
  const [mode, setMode] = useState<WorkbenchMode>('single');
  const [pack, setPack] = useState<RulePack>(() => getDefaultPreset().pack);
  const [activePresetId, setActivePresetId] = useState<string | null>(DEFAULT_PRESET_ID);
  const [rulesOpen, setRulesOpen] = useState(false);
  const [compilerOpen, setCompilerOpen] = useState(false);

  const [singleSource, setSingleSource] = useState<SourceFile | null>(null);
  const [batchFiles, setBatchFiles] = useState<RawFile[]>([]);
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState<string | null>(null);

  /** A compiled pack no longer matches a preset, so the switcher shows 自定义编译. */
  const applyPack = useCallback((next: RulePack, presetId: string | null): void => {
    setPack(next);
    setActivePresetId(presetId);
  }, []);

  const handlePresetChange = useCallback(
    (presetId: string): void => {
      const preset = getPresetById(presetId);
      if (!preset) return;
      applyPack(preset.pack, preset.id);
    },
    [applyPack],
  );

  const handleResetToPreset = useCallback((): void => {
    const preset = getPresetById(activePresetId ?? DEFAULT_PRESET_ID) ?? getDefaultPreset();
    applyPack(preset.pack, preset.id);
  }, [activePresetId, applyPack]);

  const loadSingleSample = useCallback(async (index: number): Promise<void> => {
    setBusy(true);
    setError(null);
    try {
      const sample = await generateDemoSample(index);
      setSingleSource({
        fileName: sample.fileName,
        bytes: sample.bytes,
        origin: 'demo',
        label: sample.meta.label,
      });
    } catch (sampleError) {
      setError(sampleError instanceof Error ? sampleError.message : '演示样表生成失败');
    } finally {
      setBusy(false);
    }
  }, []);

  const loadBatchSamples = useCallback(async (): Promise<void> => {
    setBusy(true);
    setError(null);
    try {
      const samples = await generateAllDemoSamples();
      setBatchFiles(samples.map((sample) => ({ name: sample.fileName, bytes: sample.bytes })));
    } catch (sampleError) {
      setError(sampleError instanceof Error ? sampleError.message : '演示样表生成失败');
    } finally {
      setBusy(false);
    }
  }, []);

  const handleFiles = useCallback(
    async (files: File[]): Promise<void> => {
      setBusy(true);
      setError(null);
      try {
        if (mode === 'single') {
          // `.doc` is deliberately accepted so the magic-byte guard can guide
          // the student instead of the picker silently dropping the file.
          const docx = files.find((file) => DOCX_PATTERN.test(file.name));
          const doc = files.find((file) => DOC_PATTERN.test(file.name));
          const picked = docx ?? doc;
          if (!picked) {
            setError('请选择 .docx 文件（Word 或 WPS 导出的申请表）');
            return;
          }
          setSingleSource({
            fileName: picked.name,
            bytes: new Uint8Array(await picked.arrayBuffer()),
            origin: 'upload',
          });
          return;
        }

        const collected: RawFile[] = [];
        for (const file of files) {
          if (DOCX_PATTERN.test(file.name) || DOC_PATTERN.test(file.name)) {
            collected.push({ name: file.name, bytes: new Uint8Array(await file.arrayBuffer()) });
            continue;
          }
          if (ZIP_PATTERN.test(file.name)) {
            collected.push(...(await expandZip(new Uint8Array(await file.arrayBuffer()))));
          }
        }
        if (collected.length === 0) {
          setError('未找到材料，请拖入 .docx / .doc 文件或包含材料的 .zip 压缩包');
          return;
        }
        setBatchFiles(collected);
      } catch (uploadError) {
        setError(uploadError instanceof Error ? uploadError.message : '文件读取失败');
      } finally {
        setBusy(false);
      }
    },
    [mode],
  );

  const handleLoadDemo = useCallback((): void => {
    if (mode === 'batch') {
      void loadBatchSamples();
      return;
    }
    // 典型翻车样表：命名 + 民族 + 政治面貌 + 出生年月四类问题
    const index = DEMO_SAMPLES.findIndex((sample) => sample.id === 'naming-ethnic');
    void loadSingleSample(index === -1 ? 1 : index);
  }, [mode, loadBatchSamples, loadSingleSample]);

  const handleLoadSample = useCallback(
    (index: number): void => {
      if (mode === 'batch') {
        void loadBatchSamples();
        return;
      }
      void loadSingleSample(index);
    },
    [mode, loadBatchSamples, loadSingleSample],
  );

  const presetLabel = useMemo(
    () => getPresetById(activePresetId ?? '')?.shortLabel ?? '自定义编译',
    [activePresetId],
  );

  return (
    <div className="flex h-dvh flex-col bg-canvas">
      <TopBar
        mode={mode}
        onModeChange={(next) => {
          setMode(next);
          setError(null);
        }}
        onOpenRules={() => setRulesOpen(true)}
        onOpenCompiler={() => setCompilerOpen(true)}
        rulePackName={pack.name}
        rulePackVersion={pack.version}
        activePresetId={activePresetId}
        onPresetChange={handlePresetChange}
      />

      <main className="min-h-0 flex-1 overflow-y-auto">
        {mode === 'single' ? (
          singleSource ? (
            <SingleWorkspace
              source={singleSource}
              pack={pack}
              onSourceChange={setSingleSource}
            />
          ) : (
            <UploadPanel
              mode="single"
              busy={busy}
              error={error}
              onFiles={(files) => void handleFiles(files)}
              onLoadDemo={handleLoadDemo}
              onLoadSample={handleLoadSample}
              onOpenCompiler={() => setCompilerOpen(true)}
            />
          )
        ) : batchFiles.length > 0 ? (
          <BatchWorkspace
            files={batchFiles}
            pack={pack}
            onFilesChange={setBatchFiles}
            onInspect={(source) => {
              setSingleSource(source);
              setMode('single');
            }}
            onReset={() => {
              setBatchFiles([]);
              setError(null);
            }}
          />
        ) : (
          <UploadPanel
            mode="batch"
            busy={busy}
            error={error}
            onFiles={(files) => void handleFiles(files)}
            onLoadDemo={handleLoadDemo}
            onLoadSample={handleLoadSample}
            onOpenCompiler={() => setCompilerOpen(true)}
          />
        )}
      </main>

      <RuleDrawer
        open={rulesOpen}
        onClose={() => setRulesOpen(false)}
        pack={pack}
        onPackChange={(next) => applyPack(next, null)}
        onReset={handleResetToPreset}
        onOpenCompiler={() => {
          setRulesOpen(false);
          setCompilerOpen(true);
        }}
      />

      <NoticeCompilerModal
        open={compilerOpen}
        onClose={() => setCompilerOpen(false)}
        basePack={pack}
        activePresetId={activePresetId}
        onApply={(next) => applyPack(next, null)}
        onResetToPreset={handleResetToPreset}
        onSwitchPreset={handlePresetChange}
      />

      <span className="sr-only" aria-live="polite">
        当前场景预设：{presetLabel}
      </span>
    </div>
  );
}
