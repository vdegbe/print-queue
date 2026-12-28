import { defineConfig } from 'vite';

// base relatif : fonctionne sur les domaines racine et les sous-chemins.
// Les deux pages sont compilées dans le même déploiement, sans fusionner leurs scripts.
export default defineConfig({
  base: './',
  build: {
    rollupOptions: {
      input: ['index.html', 'semise.html']
    }
  }
});
