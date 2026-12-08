/**
 * pdfWorkerUrl.ts — 本地打包的 pdf.js Worker 静态资源地址.
 *
 * 通过 Vite 的 `?url` 静态资源导入，把 Worker 打进 `dist/assets/`，
 * **绝对不依赖任何公网 CDN**，Cloudflare Pages 国内直连零报错。
 */
import workerUrl from 'pdfjs-dist/build/pdf.worker.min.mjs?url';

export default workerUrl;
