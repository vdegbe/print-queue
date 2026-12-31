import { defineConfig } from 'vite';

// Les trois pages sont compilées dans le même déploiement,
// tout en conservant leurs moteurs indépendants.
export default defineConfig({
  base: './',
  build: {
    rollupOptions: {
      input: ['index.html', 'semise.html', 'curage.html']
    }
  }
});
