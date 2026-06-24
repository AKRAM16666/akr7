import { defineConfig } from 'vite';

// base relatif pour fonctionner aussi bien en local (file/preview)
// que derrière un sous-chemin (GitHub Pages, etc.).
export default defineConfig({
  base: './',
  build: {
    outDir: 'dist',
    chunkSizeWarningLimit: 1500,
  },
});
