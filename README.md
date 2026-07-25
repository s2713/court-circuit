# Court-Circuit — application (src/)

Application web d'un **groupement d'achat** en circuit court (commandes par
producteur, seuils minimaux, tournées = circuits routiers optimisés, rôles).
Spécifications : [`../docs/commandes.md`](../docs/commandes.md). Étude d'outils
ayant conduit au sur-mesure : [`../docs/etude-outils.md`](../docs/etude-outils.md).

## Pile technique et pourquoi

Priorité de la spec : **FOSS et le plus simple possible à installer/maintenir.**

| Brique | Choix | Raison |
|---|---|---|
| Langage / web | **Python + Flask** | Micro-framework minimal, déjà l'écosystème du projet (générateur de carte, openpyxl). Un seul service. |
| Base de données | **SQLite** | **Un seul fichier** → sauvegarde/restauration triviales (cf. spec de backup). Suffisant pour ~10 utilisateurs. Portable vers PostgreSQL plus tard (SQL standard). |
| Gabarits UI | **Jinja** (fourni avec Flask) | Rendu serveur simple, pas de build front. |
| Cartographie | **réutilisation du moteur existant** (Leaflet + tuiles IGN, géocodage BAN, itinéraire IGN, logique circuits/TSP) | Fonction distinctive du projet ; aucun outil FOSS ne l'offre. |
| Import/export tableur | **openpyxl** | Lecture/écriture .xlsx (import producteurs, export commandes). |
| Mots de passe | **argon2-cffi** | Hachage robuste, recommandé par la spec. |
| Emails | **SMTP** (à mettre en place) | Tout le flux (liens mot de passe, notifications) en dépend. Paramètres dans la table `reglages`. |
| Déploiement | derrière le **nginx + Let's Encrypt** déjà en place | `scourtcircuit.poppitech.fr` ; app servie par un serveur WSGI (gunicorn) en reverse-proxy. |

## Principe central : une seule source de données

- La **base SQLite est la source de vérité** des producteurs (et des commandes,
  tournées, etc.).
- **Un seul mécanisme d'import** (`importer.py`, xlsx → base) alimente la table
  `producteur`. La **carte est servie par l'application** en lisant la base : plus
  d'import propre à la carte, plus de duplication de données.
- La **catégorisation des produits** (icônes/filtres) a une **source unique**
  (`categorize.py`), également émise vers le JavaScript de la carte — carte et
  back-end classent à l'identique.

## Format du fichier `producteurs.xlsx`

Fichier d'échange lu par `importer.py` (première feuille, **1re ligne = en-têtes**).
La détection des colonnes est **tolérante** (casse, accents et espaces ignorés ;
plusieurs libellés acceptés). Une ligne sans « Nom du producteur » est ignorée.

| Colonne (en-tête) | Obligatoire | Contenu attendu |
|---|---|---|
| **Nom du producteur** | oui | Nom affiché. Alias acceptés : « Nom », « Producteur ». |
| **Bio ?** | non | `oui` / `non` / `En partie` (vide = inconnu). |
| **Ville** | non | Commune. |
| **Département** | non | Nom du département (ex. « Orne »). |
| **Liste sommaire des produits** | non | Texte libre ; sert à **déduire les catégories/icônes** si la colonne « Catégories » est absente. Alias : « Produits ». |
| **Adresse complète** | non | Adresse postale (utilisée pour le géocodage si Lat/Lng absents). Alias : « Adresse ». |
| **Site web** | non | URL. |
| **Courriel de contact** | non | Email. Alias : « Courriel », « Email ». |
| **Téléphone de contact** | non | Téléphone. Alias : « Téléphone ». |
| **Catégories** | non (optionnel) | Catégories explicites séparées par « ; » (ex. `Légumes; Fruits`). **Priment** sur la déduction automatique. Libellés = ceux de `categorize.py`. |
| **Lat** | non (optionnel) | Latitude décimale (point ou virgule). Si `Lat` et `Lng` sont fournis, ils sont utilisés tels quels (corrige les points approximatifs) ; sinon géocodage ultérieur via l'adresse. |
| **Lng** | non (optionnel) | Longitude décimale. Alias : « Lon », « Longitude ». |

Notes :
- Les montants (seuil de commande, franco, port) et le **catalogue de produits avec
  prix** ne sont **pas** dans ce fichier : ce sont des données propres au système de
  commande (saisies/gérées en base, import dédié à venir).
- Le fichier canonique du projet (`../producteurs.xlsx`) est déjà à ce format, avec
  `Lat`/`Lng`/`Catégories` renseignés ; l'export de la carte produit le même format.

## Arborescence

```
src/
├── app.py                  Point d'entrée Flask + CLI (init-db, import-producteurs)
├── config.py               Configuration (chemins, secret, TTL des liens) via env
├── db.py                   Connexion SQLite + init depuis le schéma
├── importer.py             Import xlsx → base (mécanisme d'import unique)
├── categorize.py           Règles de catégorisation produits (source unique)
├── courtcircuit.db.schema  Schéma SQL de la base (à maintenir ici)
├── requirements.txt        Dépendances Python
├── carto/
│   └── build_map.py        Générateur de la carte (à refactorer pour lire la base)
├── templates/              Gabarits Jinja (à venir)
└── static/                 JS/CSS/assets de la carte (à venir)
```

## Démarrage (développement)

```bash
cd src
pip install -r requirements.txt

python app.py init-db                 # crée courtcircuit.db à partir du schéma
python app.py import-producteurs      # importe ../producteurs.xlsx dans la base

python -m flask --app app run         # lance le serveur de dev
# sonde : http://127.0.0.1:5000/sante
```

Variables d'environnement utiles : `COURTCIRCUIT_DB` (chemin base),
`COURTCIRCUIT_PRODUCTEURS_XLSX` (xlsx canonique), `COURTCIRCUIT_SECRET`
(clé secrète — **à définir en production**).

## Conventions

- **Montants en centimes d'euro** (entiers) en base, pour éviter les flottants.
- Dates/heures en **TEXT ISO-8601**.
- Code **commenté** (modules et fonctions documentés) pour la maintenabilité.
- Front carto en français ; même code couleur tournée ↔ circuit.

## État d'avancement

- [x] Schéma de base (`courtcircuit.db.schema`), validé.
- [x] Socle modules : `db`, `categorize`, `importer`, squelette `app`.
- [x] Import unique des producteurs (xlsx → base).
- [ ] Étape 1 : premier lancement (superviseur), page de réglages.
- [ ] Auth (liens mot de passe par email, sessions).
- [ ] Producteurs/produits, rôles/gestionnaires.
- [ ] Paniers (+ import/export xlsx).
- [ ] Tournées + intégration carto (lecture base), clôture avec préavis prix.
- [ ] Agrégats, backup/restore, envois groupés.
