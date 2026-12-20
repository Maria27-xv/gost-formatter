import { defineConfig } from 'vite';

export default defineConfig({
  base: '/gost-formatter/',
  server: {
    port: 5173,
    open: true,
  },
});