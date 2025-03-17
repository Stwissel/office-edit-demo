import { defineConfig } from 'vite';

export default defineConfig({
  base: '/keepweb/officedit/',
  server: {
    proxy: {
      '/api': {
        target: 'https://frascati.projectkeep.io',
        changeOrigin: true
      }
    }
  }
});
