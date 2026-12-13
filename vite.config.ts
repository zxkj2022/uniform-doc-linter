import { readFileSync } from 'node:fs';
import { createHash } from 'node:crypto';
import { defaultClientConditions, defineConfig } from 'vite';
import react from '@vitejs/plugin-react';

export default defineConfig({
  plugins: [react(), {
    name: 'ocr-offline-shell',
    apply: 'build',
    enforce: 'post',
    generateBundle(_, bundle) {
      // 只离线保存打开工作台和启动 OCR 所需的构建产物，不遍历用户访问过的 URL。
      const files = new Set(['./', 'favicon.svg', 'notice-library/notices_manifest.json']);
      function include(path: string) {
        if (files.has(path)) return;
        const chunk = bundle[path];
        if (!chunk) return;
        files.add(path);
        if (chunk.type === 'chunk') chunk.imports.forEach(include);
      }
      const workspace = ['AffairsWorkspace', 'RuleDrawer', 'NoticeCompilerModal', 'localOcr'];
      for (const entry of Object.values(bundle)) {
        const required = entry.type === 'chunk' && (entry.isEntry || workspace.includes(entry.name));
        if (required || /\.css$|\/ocr\.worker-.*\.js$/.test(entry.fileName)) include(entry.fileName);
      }
      const version = createHash('sha256').update(JSON.stringify([...files])).digest('hex').slice(0, 16);
      const script = readFileSync(new URL('./scripts/ocr-offline.js', import.meta.url), 'utf8');
      this.emitFile({ type: 'asset', fileName: 'ocr-offline.js',
        source: `const files = ${JSON.stringify([...files])};\nconst version = '${version}';\n${script}` });
    },
  }],
  optimizeDeps: {
    exclude: ['onnxruntime-web', 'ppu-paddle-ocr'],
  },
  worker: { format: 'es' },
  resolve: {
    // Worker 内只注册 WASM 后端，MJS 和 WASM 均走同源静态目录。
    alias: [{ find: /^onnxruntime-web$/, replacement: 'onnxruntime-web/wasm' }],
    conditions: [...defaultClientConditions, 'onnxruntime-web-use-extern-wasm'],
  },
  build: {
    target: 'es2022',
    chunkSizeWarningLimit: 900,
    rollupOptions: {
      output: {
        /**
         * 显式命名重型依赖 chunk，便于体积核验：
         * `pdfjs` / `qrcode` / 各工作台都必须独立拆包，绝不混进首屏主入口。
         */
        manualChunks(id) {
          if (id.includes('node_modules')) {
            if (id.includes('pdfjs-dist')) return 'pdfjs';
            if (id.includes('/qrcode/') || id.endsWith('/qrcode')) return 'qrcode';
          }
          return undefined;
        },
      },
    },
  },
});
