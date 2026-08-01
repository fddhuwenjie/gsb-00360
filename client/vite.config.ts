import { defineConfig } from 'vite'
import react from '@vitejs/plugin-react'

// https://vite.dev/config/
export default defineConfig({
  plugins: [react()],
  server: {
    port: 3360,
    proxy: {
      '/api': {
        target: 'http://localhost:8360',
        changeOrigin: true,
      },
    },
  },
})
