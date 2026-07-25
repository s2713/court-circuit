# -*- coding: utf-8 -*-
"""
Configuration de l'application.

Valeurs surchargées par variables d'environnement (pratique pour l'installation
serveur sans toucher au code). En production, définir au minimum COURTCIRCUIT_SECRET.
"""

import os

# Racine du dépôt = parent de src/.
BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

# Fichier base SQLite (source unique). Par défaut à la racine du projet.
DB_PATH = os.environ.get('COURTCIRCUIT_DB', os.path.join(BASE_DIR, 'courtcircuit.db'))

# Fichier xlsx canonique des producteurs (import unique carto + commandes).
PRODUCTEURS_XLSX = os.environ.get(
    'COURTCIRCUIT_PRODUCTEURS_XLSX', os.path.join(BASE_DIR, 'producteurs.xlsx'))

# Clé secrète des sessions / signatures de liens (À DÉFINIR en prod).
SECRET_KEY = os.environ.get('COURTCIRCUIT_SECRET', 'dev-a-changer-en-prod')

# Durée de validité des liens de création/réinitialisation de mot de passe (heures).
# (Le délai de préavis avant clôture, lui, est stocké en base — table reglages.)
PASSWORD_LINK_TTL_HOURS = int(os.environ.get('COURTCIRCUIT_PWD_TTL_H', '24'))
