import { defineConfig } from 'vite';
import react from '@vitejs/plugin-react';

export default defineConfig({
  plugins: [react()],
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
