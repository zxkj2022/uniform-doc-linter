import { defaultClientConditions, defineConfig } from 'vite';
import react from '@vitejs/plugin-react';

export default defineConfig({
  plugins: [react()],
  optimizeDeps: {
    exclude: ['onnxruntime-web', '@gutenye/ocr-browser'],
    include: ['@techstark/opencv-js', 'js-clipper', 'tiny-invariant'],
  },
  resolve: {
    // 两个入口共享纯 WASM 后端，MJS 和 WASM 均走同源静态目录。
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
            if (id.includes('/onnxruntime-')) return 'ocr-ort';
            if (id.includes('/@gutenye/') || id.includes('/@techstark/')) return 'ocr-browser';
            if (id.includes('pdfjs-dist')) return 'pdfjs';
            if (id.includes('/qrcode/') || id.endsWith('/qrcode')) return 'qrcode';
          }
          return undefined;
        },
      },
    },
  },
});
