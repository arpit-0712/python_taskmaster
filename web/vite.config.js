import { defineConfig } from 'vite'
import react from '@vitejs/plugin-react'

// Point at a non-default backend with VITE_API_TARGET=http://127.0.0.1:9000
const apiTarget = process.env.VITE_API_TARGET || 'http://127.0.0.1:8000'

export default defineConfig({
  plugins: [react()],
  server: {
    port: 5173,
    proxy: { '/api': apiTarget },
  },
  preview: {
    port: 4173,
    proxy: { '/api': apiTarget },
  },
  build: {
    outDir: 'dist',
    emptyOutDir: true,
  },
})
