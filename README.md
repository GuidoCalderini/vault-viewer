# vault-viewer

Petit chargeur (PWA) pour ouvrir mon Vault Viewer sur le téléphone. Il se connecte à mon OneDrive avec mon compte Microsoft et lit les notes là-bas.

**Ce dépôt ne contient que du code, jamais de notes ni de données.** L'identifiant client dans `config.js` n'est pas un secret.

État : étape 3 + hors ligne (2026-11-07). Le chargeur ouvre la vraie page du vault et peut écrire partout dans le vault, sauf la page elle-même, `.obsidian/` et `Calibre Library/`.

- **Connexion par défaut** ; si elle est impossible (pas de réseau, connexion expirée, trop lent), l'écran propose « Travailler hors ligne » (`?horsligne=1`) : la page s'ouvre avec la version gardée dans le téléphone, et les changements attendent la prochaine connexion.
- **Démarrage** (chargeur 13, 2026-12-23) : la version gardée dans l'appareil s'ouvre tout de suite, même sans réseau ; connexion et synchro ensuite. Une nouvelle version de la page se télécharge en arrière-plan (`preparerPage`) et s'ouvre au lancement suivant, ou tout de suite avec « ⟳ Page ». La page n'est jamais effacée par la règle des 3 derniers gros fichiers. `sw.js` sert la copie gardée d'abord : **à chaque changement du chargeur, monter `vv-chargeur-N`**.
- **Lecture sur deux appareils** (chargeur 14, 2026-12-30) : surlignages, positions et minutes des deux appareils sont réunis (`lectFusion` dans `graphfs.js`), au lieu de laisser l'ordinateur gagner.
- **Gardé dans le téléphone** : l'inventaire, toutes les notes texte (gardées d'avance après chaque synchro) et les 3 derniers gros fichiers ouverts (livres).
- **Livres gardés** (chargeur 7, 2026-11-14) : les livres `BookStatus: Reading`, ceux épinglés sur la fiche (📌, épingles gardées dans l'appareil) et les dictionnaires de la liseuse sont téléchargés en arrière-plan et jamais effacés par la règle des 3 derniers (plafond 1 Go, 400 Mo par livre). Le chemin de ces fichiers (même dans `Calibre Library/`) est gardé dans l'inventaire, pour les ouvrir hors ligne. pdf.js (jsDelivr) est gardé dans le cache `vv-cdn`.
- **Page « Cet appareil »** (chargeur 8, dans ⚙ Réglages de la page du vault) : liste de tout ce qui est gardé, suppression (de l'appareil seulement), option « télécharger seulement en Wi-Fi » (défaut : non).
- **Conflits** : si seul le téléphone a changé un fichier depuis la dernière synchro, sa version est gardée. Si les deux ont changé : fusion ligne par ligne ; là où les deux ont touché les mêmes lignes, l'ordinateur gagne si les deux changements ont moins de 5 jours d'écart (`ecartJours`), sinon le plus récent gagne. La version perdante est gardée dans `Conflits (téléphone)/` à la racine du vault.

Principe : `index.html` connecte à Microsoft, `graphfs.js` imite sur OneDrive la petite partie de l'API
File System Access dont la page se sert (inventaire par `/delta`, cache IndexedDB par eTag, écriture
avec `If-Match`, sauf les chemins interdits), puis `Vault Viewer.html` est lu dans OneDrive et ouvert dans un cadre.
La page du vault n'est pas modifiée : elle utilise sa porte `window.__testRootPromise`.

- `index.html`, `loader.js` : le chargeur
- `graphfs.js` : OneDrive vu comme un dossier
- `essai.html`, `essai.js` : page d'essai de connexion (diagnostic)
- `config.js` : réglages (identifiant client de l'application Microsoft)
- `lib/msal-browser.min.js` : MSAL.js 4.30.0 (Microsoft, licence MIT), copie fixe
- `sw.js`, `manifest.webmanifest`, `icons/` : installation sur l'écran d'accueil
