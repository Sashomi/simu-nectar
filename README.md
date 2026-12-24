# Simulateur de vol pour NECTAR-MC

Émet la télémesure d'une fusée ou d'un bi-étage avec CanSat à partir d'un StabTraj, reçoit les télécommandes, simule les pannes et rejoue des scénarios.

Le moteur est en Python et tourne dans le navigateur grâce à Pyodide : rien n'est envoyé ailleurs, les fichiers StabTraj restent sur l'ordinateur.

## En ligne ou installé

| | En ligne | `simu_nectar_v4.py` |
|---|---|---|
| Préparation, vol, pannes, scénario, bilan | oui | oui |
| Port COM vers NECTAR | Chrome ou Edge, sur ordinateur | oui |
| WebSocket vers NECTAR | non | oui |
| Sans connexion | non | oui, sans le fond de carte |

La version à installer est un seul fichier, pour Python 3.9 ou plus, sans rien d'autre : `python simu_nectar_v4.py`.

## Publier

Réglages du dépôt, Pages, « Deploy from a branch », branche `main`, dossier `/ (root)`.

## Essayer sur son ordinateur

`python -m http.server` dans ce dossier, puis http://localhost:8000. Ouvrir `index.html` d'un double-clic ne marche pas : le navigateur refuse alors de charger le moteur.

Fonds de carte : IGN, OpenStreetMap, Mapterhorn. Bibliothèques : voir `LICENCES.txt`.
