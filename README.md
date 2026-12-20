# Ma tension

Carnet personnel de tension artérielle, utilisable sur iPhone comme une application.

- Trois écrans : **Saisie**, **Mesures** (toutes les mesures, par mois) et **Graphique**
  (30 jours, 6 mois, 1 an ou toutes les mesures).
- La date et l'heure sont prises automatiquement à l'enregistrement.
- Les mesures sont enregistrées **uniquement sur le téléphone** (rien n'est envoyé sur GitHub ni ailleurs).
- Export Excel (.xlsx), sauvegarde et restauration.
- Import de mesures déjà notées dans un fichier Excel (.xlsx) ou CSV,
  avec un aperçu avant l'ajout (les doublons sont ignorés).
  Colonnes reconnues : Date, Heure, Systolique, Diastolique, Pouls (ou Pulse/min, Tension), Commentaires.
  Si le classeur a plusieurs onglets, celui nommé « données » est lu en priorité.
- Fonctionne sans connexion une fois ouverte une première fois.

## Mettre en ligne avec GitHub Pages

1. Créez un dépôt **public** sur GitHub (par exemple `ma-tension`).
2. Déposez-y tous les fichiers de ce dossier : *Add file → Upload files*, puis *Commit changes*.
3. Allez dans *Settings → Pages*. Sous *Build and deployment*, choisissez *Deploy from a branch*, la branche `main` et le dossier `/ (root)`, puis *Save*.
4. Après une ou deux minutes, l'adresse s'affiche en haut de la page *Pages* :
   `https://VOTRE-NOM.github.io/ma-tension/`

## Installer sur l'iPhone

1. Ouvrez l'adresse dans **Safari**.
2. Touchez **Partager**, puis **Sur l'écran d'accueil**, puis **Ajouter**.
3. Ouvrez toujours l'application **depuis cette icône** : c'est là que vos mesures sont conservées.

## Important

- Supprimer l'icône peut effacer les mesures : utilisez régulièrement **Sauvegarder mes données**
  et enregistrez le fichier dans *Fichiers → iCloud Drive*.
- Après une modification des fichiers, augmentez le numéro de `ma-tension-v5` dans `sw.js` (v3, v4…)
  pour que le téléphone récupère la nouvelle version.

## Fichiers

| Fichier | Rôle |
|---|---|
| `index.html` | L'application |
| `xlsx.js` | Création du fichier Excel |
| `sw.js` | Fonctionnement sans connexion |
| `manifest.webmanifest` | Nom et icône de l'application |
| `apple-touch-icon.png`, `icon-192.png`, `icon-512.png` | Icônes |
