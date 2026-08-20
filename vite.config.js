import { defineConfig } from 'vite';
import react from '@vitejs/plugin-react';

export default defineConfig({
  plugins: [react()],
  server: {
    port: 5173,
    // During local development (npm run dev), forwards /api/* to the proxy
    // server in /server so the app works before IIS is even set up. In
    // production, IIS itself does this forwarding instead (see web.config
    // and SESSION_MEMORY.md for the two ways to wire that up).
    proxy: {
      '/api': {
        target: 'http://localhost:8787',
        changeOrigin: true,
      },
    },
  },
  build: {
    outDir: 'dist',
  },
});
