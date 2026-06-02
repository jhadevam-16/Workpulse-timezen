import { defineConfig } from 'vite'
import react from '@vitejs/plugin-react'

export default defineConfig({
  plugins: [react()],
  server: {
    host: true,
    allowedHosts: ['timezen.vglgroup.com'],
  },
  preview: {
    host: true,
    allowedHosts: ['timezen.vglgroup.com'],
  },
})