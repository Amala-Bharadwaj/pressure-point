import { defineConfig } from 'vite'

export default defineConfig({
  base: '/pressure-point/',
  build: { chunkSizeWarningLimit: 1500 },
})
