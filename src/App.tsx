import { useCallback, useState } from 'react';
import { BatchWorkspace } from './components/BatchWorkspace';
import { RuleDrawer } from './components/RuleDrawer';
import { SingleWorkspace } from './components/SingleWorkspace';
import { TopBar, type WorkbenchMode } from './components/TopBar';
import { UploadPanel } from './components/UploadPanel';
import { expandZip, type RawFile } from './core/batch';
import { DEMO_SAMPLES, generateAllDemoSamples, generateDemoSample } from './core/demoGenerator';
import { scholarshipRulePack } from './rules/scholarshipRulePack';
import type { RulePack, SourceFile } from './types';

const DOCX_PATTERN = /\.docx$/i;
const ZIP_PATTERN = /\.zip$/i;

export function App() {
  const [mode, setMode] = useState<WorkbenchMode>('single');
  const [pack, setPack] = useState<RulePack>(scholarshipRulePack);
  const [rulesOpen, setRulesOpen] = useState(false);

  const [singleSource, setSingleSource] = useState<SourceFile | null>(null);
  const [batchFiles, setBatchFiles] = useState<RawFile[]>([]);
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState<string | null>(null);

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
          const docx = files.find((file) => DOCX_PATTERN.test(file.name));
          if (!docx) {
            setError('请选择 .docx 文件（Word 或 WPS 导出的申请表）');
            return;
          }
          setSingleSource({
            fileName: docx.name,
            bytes: new Uint8Array(await docx.arrayBuffer()),
            origin: 'upload',
          });
          return;
        }

        const collected: RawFile[] = [];
        for (const file of files) {
          if (DOCX_PATTERN.test(file.name)) {
            collected.push({ name: file.name, bytes: new Uint8Array(await file.arrayBuffer()) });
            continue;
          }
          if (ZIP_PATTERN.test(file.name)) {
            collected.push(...(await expandZip(new Uint8Array(await file.arrayBuffer()))));
          }
        }
        if (collected.length === 0) {
          setError('未找到 .docx 材料，请拖入 .docx 文件或包含 .docx 的 .zip 压缩包');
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

  return (
    <div className="flex h-dvh flex-col bg-canvas">
      <TopBar
        mode={mode}
        onModeChange={(next) => {
          setMode(next);
          setError(null);
        }}
        onOpenRules={() => setRulesOpen(true)}
        rulePackName={pack.name}
        rulePackVersion={pack.version}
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
          />
        )}
      </main>

      <RuleDrawer
        open={rulesOpen}
        onClose={() => setRulesOpen(false)}
        pack={pack}
        onPackChange={setPack}
        onReset={() => setPack(scholarshipRulePack)}
      />
    </div>
  );
}
