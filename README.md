# Agora — installation (front GitHub Pages + backend Apps Script + fichiers sur Drive)

## 1. Backend (Google Apps Script)
1. Crée un Google Sheets vide → **Extensions › Apps Script**.
2. Colle `Code.gs` dans le projet (aucun fichier HTML n'est nécessaire).
3. Lance la fonction `setup` **à la main** et accepte toutes les autorisations (Sheets, **Drive**, requêtes externes). Elle crée les onglets et le dossier Drive « Agora - médias ».
4. **Déployer › Nouveau déploiement › Application Web** : exécuter en tant que **Moi**, accès **Tout le monde**.
5. Copie l'URL `/exec`. Après chaque modification de `Code.gs` : Déployer › Gérer les déploiements › Modifier › **Nouvelle version**.
6. Mise à jour depuis une ancienne version : la colonne `extras` et l'onglet `Medias` sont ajoutés automatiquement ; relance `setup` pour autoriser Drive.

## 2. Front (GitHub Pages)
1. Dans `index.html`, remplace `API_URL` (haut du script) par l'URL `/exec`.
2. Mets `index.html` à la racine du dépôt → Settings › Pages › Deploy from a branch.

## Application installable (PWA)
- Fichiers à publier **ensemble** à la racine du dépôt : `index.html`, `manifest.webmanifest`, `sw.js`, dossier `icons/` (le service worker et le manifest exigent HTTPS : OK sur GitHub Pages).
- Android / ordinateur (Chrome, Edge) : bouton **Installer** en haut de l'app, ou menu du navigateur › Installer l'application.
- iPhone (Safari) : Partager › **Sur l'écran d'accueil**.
- Après une mise à jour, incrémente `V` dans `sw.js` (`agora-v2`…) pour forcer le rafraîchissement du cache.
- Hors ligne : l'interface s'ouvre, mais les données nécessitent une connexion.

## Fonctionnalités
- **Barre de rédaction** fixe en bas : bouton gauche = ajouter un champ texte, bouton droit = joindre des fichiers (5 max, 50 Mo chacun, hors exécutables), bouton rond = envoyer (Ctrl+Entrée aussi).
- **Fil** : seul le texte principal est visible ; la bordure gauche indique le statut ; des icônes signalent champs supplémentaires, fichiers et commentaires. Un clic déroule (animation) le détail complet ; un clic sur une miniature l'ouvre en grand avec téléchargement.
- **Mode focus** : une proposition à la fois (flèches, glissement, boutons), clic pour afficher le détail. Échap pour quitter.
- Filtre **Mes propositions**, tri, filtre par statut.
- Bouton **?** : aide ; affichée automatiquement à la première visite.
- Les auteurs modifient/complètent leurs propositions (texte, champs, fichiers) tant que la session est ouverte ; le maître peut tout modifier.

## Fichiers : fonctionnement et confidentialité
- Les fichiers partent **directement du navigateur vers Drive** (envoi par session reprenable) : pas de limite de payload Apps Script.
- Le dossier « Agora - médias » est partagé en **lecture par lien** pour que les miniatures s'affichent : toute personne ayant le lien exact d'un fichier peut l'ouvrir. Les liens ne sont jamais montrés aux utilisateurs qui n'ont pas accès à la proposition (mode aveugle respecté).
- Si ton organisation Google Workspace interdit le partage « tout le monde », les miniatures ne s'afficheront pas : demande à l'admin d'autoriser le partage par lien externe, ou utilise un Drive personnel.
- Un fichier supprimé d'une proposition (ou la proposition) est mis à la corbeille Drive.

## Limites
- Le code personnel fait office de mot de passe ; l'API est publique : usage interne léger.
- Ne partage pas le Sheet ni le dossier Drive.
