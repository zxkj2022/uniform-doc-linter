import { createHash } from 'node:crypto';
import { mkdir, readFile, readdir, stat, writeFile } from 'node:fs/promises';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';

const root = fileURLToPath(new URL('../public/', import.meta.url));
const runtime = dirname(fileURLToPath(import.meta.resolve('onnxruntime-web')));
const models = join(root, 'ocr-models');
const wasm = join(root, 'ocr-wasm');
const maxSize = 25 * 1024 * 1024;
// @gutenye/ocr-models 1.4.2（PP-OCRv4 mobile）。同时拒绝下载错误页、LFS 指针和截断文件。
const hashes = {
  'ch_PP-OCRv4_det_infer.onnx': '30a86f5731181461d08021402766601e4302a9b9b9666be8aff402696339cdff',
  'ch_PP-OCRv4_rec_infer.onnx': '06b3e6af6c59a1ba5d53790ed8c2e4b2de389870b6cf5a97f349f3412cb269c0',
  'ppocr_keys_v1.txt': '28b2362ad4ab2dc38769aa72feb535e3a9ddb3fd2a7585a05920e6393b1dc7f7',
};
const digest = (bytes) => createHash('sha256').update(bytes).digest('hex');
async function validFile(path, hash) {
  try {
    if ((await stat(path)).size >= maxSize) return;
    const data = await readFile(path);
    if (digest(data) === hash) return data;
  } catch (error) {
    if (error.code !== 'ENOENT') throw error;
  }
}

async function getModel(name, hash) {
  // npm ci 已按锁文件下载官方资源包，正常安装和离线构建都不需要再联网。
  const packaged = await validFile(fileURLToPath(new URL(`../node_modules/@gutenye/ocr-models/assets/${name}`, import.meta.url)), hash);
  if (packaged) return packaged;
  const response = await fetch(`https://raw.githubusercontent.com/gutenye/ocr/main/packages/models/assets/${name}`, {
    signal: AbortSignal.timeout(60000),
  });
  if (!response.ok || /html/i.test(response.headers.get('content-type')) || Number(response.headers.get('content-length')) >= maxSize) {
    throw new Error(`${name} 下载失败 (${response.status})，请运行 npm ci 恢复官方模型包。`);
  }
  const bytes = Buffer.from(await response.arrayBuffer());
  if (digest(bytes) !== hash) throw new Error(`${name} SHA-256 校验失败，请运行 npm ci 后再执行 npm run sync:ocr。`);
  return bytes;
}

await Promise.all([models, wasm].map((dir) => mkdir(dir, { recursive: true })));
for (const [name, hash] of Object.entries(hashes)) {
  const target = join(models, name);
  if (!await validFile(target, hash)) await writeFile(target, await getModel(name, hash));
}
// ORT 1.22 的 SIMD 构建在 numThreads=1 下无需共享内存。不要复制 GPU/JSEP 后端。
for (const ext of ['mjs', 'wasm']) {
  const name = `ort-wasm-simd-threaded.${ext}`;
  const bytes = await readFile(join(runtime, name));
  if (!bytes.length || bytes.length >= maxSize) throw new Error(`${name} 体积异常`);
  if (!await validFile(join(wasm, name), digest(bytes))) await writeFile(join(wasm, name), bytes);
}
for (const dir of [models, wasm]) {
  for (const name of await readdir(dir, { recursive: true })) {
    const path = join(dir, name);
    const info = await stat(path);
    if (!info.isFile()) continue;
    if (!info.size || info.size >= maxSize) throw new Error(`${path} 必须非空且小于 25 MiB`);
    console.log(`${path.slice(root.length)}  ${info.size} B`);
  }
}
