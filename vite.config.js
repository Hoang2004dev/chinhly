import { defineConfig } from 'vite';
import { svelte } from '@sveltejs/vite-plugin-svelte';
import Icons from 'unplugin-icons/vite';

export default defineConfig({
  base: './',
  plugins: [svelte(), Icons({compiler: 'svelte'})],
  clearScreen: false,
  server: {port: 5173, strictPort: true, watch: {ignored: ['**/src-tauri/**', '**/.cache/**']}},
  worker: {format: 'es'},
  build: {target: ['es2022', 'safari16.4'], chunkSizeWarningLimit: 1100}
});
