import { defineConfig } from 'vite';
import react from '@vitejs/plugin-react';
import tailwindcss from '@tailwindcss/vite';

export default defineConfig({
  base: './',
  plugins: [react(), tailwindcss()],
  server: {
    port: 5195,
  },
  preview: {
    port: 4195,
  },
  worker: {
    format: 'es',
  },
  build: {
    rollupOptions: {
      output: {
        manualChunks: {
          'react-vendor': ['react', 'react-dom', 'lucide-react'],
          'pdf-vendor': ['jspdf'],
          'xlsx-vendor': ['fflate', 'fast-xml-parser'],
        },
      },
    },
  },
});
