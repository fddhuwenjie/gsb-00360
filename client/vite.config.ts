import { defineConfig } from 'vite'
import react from '@vitejs/plugin-react'
import path from 'path'
import { fileURLToPath } from 'url'

const __dirname = path.dirname(fileURLToPath(import.meta.url))

export default defineConfig({
  plugins: [react()],
  resolve: {
    alias: {
      '@shared': path.resolve(__dirname, '../shared/src'),
    },
  },
  server: {
    port: 3360,
    proxy: {
      '/api': {
        target: 'http://localhost:8360',
        changeOrigin: true,
      },
      '/ws': {
        target: 'ws://localhost:8360',
        ws: true,
      },
    },
  },
})
