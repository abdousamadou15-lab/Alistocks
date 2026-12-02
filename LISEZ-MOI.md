# ALI-STOCKS – Application Android d'impression des documents de stock

L'application imprime les 5 documents du classeur **Stock_Projet_NE92B_2026.xlsm**
avec **la même mise en page qu'Excel** : mêmes largeurs de colonnes, hauteurs de lignes, cellules fusionnées,
bordures, couleurs, polices (Calibri/Arial/Times, intégrées), logo et pied de page.

| Document | Onglet Excel | Sélection |
|---|---|---|
| Bon d'entrée en stock | Reception | N° RI des mouvements « Entrée » |
| Bon de sortie de stock | Sortie | N° RI des mouvements « Sortie » |
| Liste de colisage | Colisage | N° Waybill |
| Fiche de stock | Fiche Stock | Article |
| Fiche d'inventaire | Inventaire | – (comptage saisi directement sur la fiche) |

Les calculs reprennent les formules du classeur : stock actuel, solde après chaque mouvement (fiche de stock),
CMUP, écarts d'inventaire, référence article = « Désignation-Code bailleur ».

## Fonctions
- **Imprimer** : aperçu fidèle, puis impression Android (imprimante Wi-Fi, Bluetooth, ou *Enregistrer au format PDF*).
- **Saisie** : entrée, sortie, correction +/– ; les lignes d'un même N° RI forment un bon, imprimable tout de suite.
- **Articles** : création/modification (N° de fiche proposé automatiquement), stock en rouge sous le mini.
- **Données** : import direct du fichier `.xlsm` (articles, mouvements, listes), sauvegarde/restauration JSON,
  export CSV des mouvements (séparateur « ; », s'ouvre dans Excel), paramètres Mission/Projet/Année.
- Fonctionne **hors connexion** ; les données restent sur le téléphone.

## Obtenir l'APK
**Option A – GitHub (sans rien installer)**
1. Créez un dépôt GitHub et envoyez-y le contenu du dossier `AliStocks/`.
2. L'action *Construire l'APK ALI-STOCKS* se lance seule (onglet **Actions**).
3. Téléchargez l'artefact **ALI-STOCKS-apk**, copiez l'APK sur le téléphone et installez-le
   (autoriser « Sources inconnues »).

**Option B – Android Studio**
Ouvrez le dossier `AliStocks/`, attendez la synchronisation Gradle, puis *Build ▸ Build APK(s)*.

**Option C – sans APK (application web installable)**
Hébergez le dossier `pwa/` sur n'importe quel serveur HTTPS (GitHub Pages, intranet…), ouvrez-le dans Chrome
sur Android puis menu ⋮ ▸ *Ajouter à l'écran d'accueil*. Le fichier `pwa/index.html` s'ouvre aussi seul dans Chrome.

## Mettre à jour les modèles si le classeur change
Le dossier `generateur/` contient les scripts qui ont extrait la mise en page :
```
python3 convert.py  Stock.xlsm templates.json   # mise en page des 5 feuilles
python3 export_data.py Stock.xlsm data.json      # données de départ
python3 assemble.py ../AliStocks/app/src/main/assets/index.html
```
(nécessite Python 3 + openpyxl + fonttools pour les polices déjà fournies dans `generateur/fonts`).

Configuration requise : Android 7.0 ou plus, Android System WebView à jour (Chrome 103+) pour l'import Excel.
