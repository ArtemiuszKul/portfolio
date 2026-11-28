import { defineConfig } from 'vite';
import react from '@vitejs/plugin-react';
import { fileURLToPath } from 'node:url';
import path from 'node:path';
const here = path.dirname(fileURLToPath(import.meta.url));
const RM = 'D:/Project School/reels-manager/src';
export default defineConfig({
  root: here,
  base: './',
  plugins: [
    react(),
    {
      name: 'auth-stub',
      enforce: 'pre',
      resolveId(id) {
        if (/context\/AuthContext(\.tsx?)?$/.test(id)) return path.join(here, 'auth-stub.tsx');
      },
    },
  ],
  resolve: { alias: { '@rm': RM } },
  build: {
    outDir: path.join(here, 'dist'),
    emptyOutDir: true,
    rollupOptions: { output: { entryFileNames: 'app.js', chunkFileNames: 'app-[name].js', assetFileNames: 'app.[ext]' } },
  },
});
