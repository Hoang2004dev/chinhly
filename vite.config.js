import { defineConfig } from 'vite';
import { svelte } from '@sveltejs/vite-plugin-svelte';

export default defineConfig({
  base: './',
  plugins: [svelte()],
  clearScreen: false,
  server: {port: 5173, strictPort: true, watch: {ignored: ['**/src-tauri/**']}},
  worker: {format: 'es'},
  build: {target: ['es2022', 'safari16.4'], chunkSizeWarningLimit: 1100}
});
