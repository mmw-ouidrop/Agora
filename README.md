# Agora — installation (front GitHub Pages + backend Apps Script)

## 1. Backend (Google Apps Script)
1. Crée un Google Sheets vide → **Extensions › Apps Script**.
2. Colle `Code.gs` dans le projet (aucun fichier HTML n'est nécessaire).
3. Lance une fois la fonction `setup` (autorise les accès) : les onglets de données sont créés.
4. **Déployer › Nouveau déploiement › Application Web** :
   - Exécuter en tant que : **Moi**
   - Qui a accès : **Tout le monde** (obligatoire pour que GitHub Pages puisse appeler l'API)
5. Copie l'URL du déploiement (se termine par `/exec`).
6. Après chaque modification de `Code.gs` : Déployer › Gérer les déploiements › Modifier › **Nouvelle version**.

## 2. Front (GitHub Pages)
1. Dans `index.html`, remplace la constante `API_URL` (en haut du script) par l'URL `/exec`.
2. Mets `index.html` à la racine d'un dépôt GitHub, puis **Settings › Pages › Deploy from a branch** (`main`, `/root`).
3. L'URL `https://<utilisateur>.github.io/<depot>/` est le lien à partager. Un lien de session : `...?s=ID` (bouton « Copier le lien »).

## Fonctionnement
- Première venue : prénom + nom → popup avec le code personnel `AGO-XXXX-XXXX` (rappel : cliquer sur son prénom en haut à droite).
- Créer un sujet = devenir **maître de session** : accès (ouvert / sur code), mode aveugle (+ révélation), anonymat, édition/suppression des propositions, statuts, fermeture.
- Aveugle et anonymat sont appliqués côté serveur.
- « Mes contributions » : propositions, commentaires, votes. Vue revue : une idée plein écran, clic = actions.

## Limites
- Le code personnel fait office de mot de passe ; l'API est publique : à réserver à un usage interne léger. Ne pas partager le Sheet.
- Prévu pour quelques dizaines de participants.
