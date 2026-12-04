# File d'impression

Choisis un dossier : les fichiers Word (.docx) sont envoyés à l'impression dans l'ordre du dossier. Tout se passe dans le navigateur
(aucun fichier n'est envoyé sur un serveur).

## Lancer en local
    npm install
    npm run dev

## Déployer sur Cloudflare Pages
    npx wrangler login
    npm run deploy
(ou connecter le dépôt GitHub dans Cloudflare Pages : build `npm run build`, dossier `dist`)
