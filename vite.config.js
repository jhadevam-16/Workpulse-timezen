// vite.config.js
import { defineConfig } from 'vite'

export default defineConfig({
  server: {
    allowedHosts: ['timezen.vglgroup.com'],
  },
  preview: {
    allowedHosts: ['timezen.vglgroup.com'],
  },
})