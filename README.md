# BAM Compétition

Application de notation des compétitions du trampoline park BAM : juges, inscriptions, speaker et résultats en direct.

## Comment ça marche

- L'app tourne dans **Google Apps Script**, sur le compte Google de BAM.
- Les données (épreuves, athlètes, notes) sont dans le **Google Sheets** du compte BAM.
- Ce dépôt GitHub sert à **garder le code** et ses versions. Ce n'est pas lui qui fait tourner l'app.

## Les fichiers

| Fichier | Où le coller dans Apps Script |
|---|---|
| `Code.gs` | fichier **Code.gs** |
| `Index.html` | fichier HTML nommé **Index** (sans .html) |

## Mettre l'app à jour

1. Sur GitHub, ouvre le fichier, puis clique sur l'icône **Copy raw file** (deux carrés, en haut à droite du code).
2. Dans Apps Script, clique sur le fichier, fais Ctrl+A, puis Ctrl+V. Fais pareil pour l'autre fichier, puis enregistre.
3. Si on te le demande, lance la fonction **installer** une fois.
4. Clique sur **Déployer**, puis **Gérer les déploiements**. Clique sur le crayon, choisis **Nouvelle version**, puis **Déployer**.

Le lien de l'app ne change pas.

## Les liens

- App (juges, inscriptions, speaker) : l'URL de l'application Web donnée par Apps Script.
- Résultats publics (pour le site) : la même URL suivie de `?page=resultats`.

## Les réglages

Tout se règle dans l'onglet **Paramètres** du Google Sheets :
- les critères ;
- la note maximum ;
- les figures proposées ;
- les catégories par âge ;
- les codes d'accès (juges, inscriptions, speaker).
