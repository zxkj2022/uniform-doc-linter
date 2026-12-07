import { mkdir, writeFile } from 'node:fs/promises';
import { generateAllDemoSamples } from '../src/core/demoGenerator';
import { inspectBytes, fixDocument } from '../src/core/pipeline';
import { scholarshipRulePack } from '../src/rules/scholarshipRulePack';

const outDir = '/tmp/uniform-check';
await mkdir(outDir, { recursive: true });

const samples = await generateAllDemoSamples();
for (const sample of samples) {
  await writeFile(`${outDir}/raw-${sample.fileName}`, sample.bytes);
  const { parsed, result } = await inspectBytes(sample.bytes, sample.fileName, scholarshipRulePack);
  if (result.autoFixableCount > 0) {
    const outcome = await fixDocument(parsed, result);
    await writeFile(`${outDir}/fixed-${outcome.fileName}`, outcome.bytes);
  }
}
console.log('written to', outDir);
