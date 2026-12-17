import { defineConfig } from 'vite';
import react from '@vitejs/plugin-react';
import { resolve } from 'node:path';

// 任务窗格是一个多页入口（taskpane.html），构建产物输出到 dist/，由本机 HTTPS 服务托管。
export default defineConfig({
  plugins: [react()],
  build: {
    outDir: 'dist',
    emptyOutDir: true,
    rollupOptions: {
      input: resolve(import.meta.dirname, 'taskpane.html'),
    },
  },
});
