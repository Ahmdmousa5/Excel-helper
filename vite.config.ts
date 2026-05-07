
import { defineConfig } from 'vite'
import react from '@vitejs/plugin-react'
import { nodePolyfills } from 'vite-plugin-node-polyfills'

// https://vitejs.dev/config/
export default defineConfig({
  plugins: [
    react(),
    nodePolyfills({
      include: ['stream', 'events', 'buffer', 'process', 'util', 'path', 'crypto', 'fs'],
    }),
  ],
  // IMPORTANT: This must match your GitHub repository name exactly.
  // If your repo is https://username.github.io/my-cool-tool/, this must be '/my-cool-tool/'
  base: '/Excel-helper/', 
  build: {
    outDir: 'dist',
  },
})
