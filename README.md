# Agora — Déploiement Google Sheets + Google Apps Script + Frontend HTML

## Contenu du dossier
- `Code.gs` : Backend Google Apps Script connecté à votre Google Sheet (création automatique des onglets `Utilisateurs`, `Sessions`, `Propositions`, `Commentaires`, `Votes`, gestion des codes multi-appareil `AG-XXX-XXX`, droits du maître de session, votes et commentaires).
- `index.html` : Interface web prête à être hébergée (avec vue standard, vue simplifiée pleine largeur + revue une par une + révélation des actions au clic, onglet « Mes contributions », et mode démo local si `API_URL` est vide).

## Étape 1 : Créer le Google Sheet et lier `Code.gs`
1. Ouvrez [Google Sheets](https://sheets.google.com) et créez une nouvelle feuille de calcul (ex. `Agora - Propositions`).
2. Dans le menu supérieur, cliquez sur **Extensions** → **Apps Script**.
3. Supprimez le contenu par défaut de `Code.gs`, collez le contenu du fichier `Code.gs` fourni, puis enregistrez (`Ctrl+S` / `Cmd+S`).

## Étape 2 : Déployer le script en Web App
1. Dans l'éditeur Apps Script, cliquez en haut à droite sur **Déployer** → **Nouveau déploiement**.
2. Cliquez sur l'icône d'engrenage à côté de *Sélectionner le type* et choisissez **Application Web**.
3. Configurez :
   - **Exécuter en tant que** : *Moi* (le propriétaire de la feuille de calcul).
   - **Qui a accès** : *Tout le monde* (ou *Tout le monde disposant du lien* / votre organisation selon vos besoins d'accès).
4. Cliquez sur **Déployer**, puis autorisez l'accès à votre compte Google si demandé.
5. Copiez l'**URL de l'application Web** (se terminant par `/exec`).

## Étape 3 : Connecter `index.html` à votre déploiement
1. Ouvrez `index.html` dans un éditeur de texte.
2. Repérez la ligne :
   ```js
   const API_URL = "";
   ```
3. Collez votre URL `/exec` entre les guillemets :
   ```js
   const API_URL = "https://script.google.com/macros/s/VOTRE_ID_DEPLOIEMENT/exec";
   ```
4. Enregistrez `index.html`.

## Étape 4 : Héberger `index.html`
Vous pouvez publier `index.html` très simplement :
- **GitHub Pages** ou **Netlify Drop** : glissez-déposez le dossier contenant `index.html` pour obtenir un lien HTTPS partageable.
- **Local / Réseau** : ouvrez `index.html` via un petit serveur HTTP local (par exemple `python3 -m http.server 8080` dans le dossier).

## Étape 5 : Vérifier le fonctionnement de bout en bout
1. Ouvrez l'URL de `index.html` : au premier chargement, le script crée automatiquement les onglets dans votre Google Sheet.
2. Créez un profil (prénom + nom) : un code du type `AG-XXX-XXX` s'affiche et s'enregistre dans `Utilisateurs`.
3. Créez une nouvelle session : vous en devenez le **maître de session** et pouvez modifier ses paramètres (`Ouverte`, `Lecture seule`, `Clôturée`, `Mode aveugle`, `Anonymiser les auteurs`).
4. Ajoutez des propositions, testez la **Vue simplifiée** (navigation une par une, texte pleine largeur, clic sur la carte pour afficher les actions), votez, commentez et vérifiez l'onglet **Mes contributions**.
