import { defineConfig } from 'vite';

export default defineConfig({
  server: {
    proxy: {
      '/api': {
        target: 'https://frascati.projectkeep.io',
        changeOrigin: true
      },
      '/hosting': {
        target: 'https://office.projectkeep.io',
        changeOrigin: true
      }
    }
  }
});
