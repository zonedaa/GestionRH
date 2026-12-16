# Installation

## 1. Apps Script (le serveur)
1. Ouvrez script.google.com, créez un projet et collez `Code.gs`.
2. Choisissez la fonction `installer`, cliquez sur Exécuter et autorisez. Votre compte RH est créé, le mot de passe arrive par e-mail.
3. Dans `creerDirection`, mettez l'e-mail de la direction, enregistrez et exécutez.
4. Déployer > Nouveau déploiement > Application Web. Exécuter en tant que : Moi. Accès : Tout le monde.
5. Copiez l'URL qui finit par `/exec`.

## 2. GitHub (l'application)
1. Collez l'URL dans `config.js`.
2. Créez un dépôt et déposez à sa racine : index.html, config.js, manifest.json, sw.js, icon-192.png, icon-512.png.
3. Settings > Pages > Deploy from a branch > main / root.
4. Ouvrez l'adresse fournie, puis « Installer l'application » ou « Ajouter à l'écran d'accueil ».

## Cachet et signature (facultatif)
Déposez l'image dans Drive (privée). Paramètres du projet > Propriétés du script : `CACHET_ID` = identifiant du fichier.

## Mise à jour du serveur
Déployer > Gérer les déploiements > Modifier > Nouvelle version (l'URL reste la même).

## Attention
Ne mettez jamais de données du personnel dans GitHub. Ne partagez pas la feuille « RH - Base de données ».
