import { defineConfig } from 'vite';
import { fileURLToPath } from 'node:url';

export default defineConfig({
  base: '/embedded/sheets/',
  resolve: {
    alias: [
      { find: /^zod$/, replacement: fileURLToPath(new URL('./csp-zod.js', import.meta.url)) },
    ],
  },
  preview: {
    headers: {
      'Content-Security-Policy':
        "default-src 'none'; script-src 'self'; worker-src 'self'; style-src 'self'; img-src 'self' data:; connect-src 'self'; font-src 'self'; base-uri 'none'; object-src 'none'; frame-ancestors 'none'",
    },
  },
});
