# Avis de passage

Génère et imprime les avis de passage à partir de l'Excel d'un bailleur.
Tout se passe dans le navigateur : aucun fichier n'est envoyé en ligne.

1. **Bailleur** : un profil par bailleur (logos, modèles Word, horaires, noms de colonnes), enregistré dans le navigateur.
2. **Données** : import de l'Excel (même colonnes que `Avis_de_passage_V5`, ou colonnes réglables par bailleur).
3. **Avis** : le modèle Word est choisi selon le type d'intervention et le passage ; les signets sont remplis,
   les logos insérés, puis chaque avis est imprimé en autant d'exemplaires que « Nb Impressions », dans l'ordre du fichier.

## Développement
    npm install
    npm run dev

## Déploiement
GitHub Pages, automatique à chaque push sur `main` (`.github/workflows/pages.yml`).
