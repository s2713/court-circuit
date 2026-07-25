# -*- coding: utf-8 -*-
"""
Accès à la base SQLite (source unique des données producteurs, commandes, etc.).

Choix : SQLite = un seul fichier, sauvegarde/restauration triviales (cf. spec de
backup). Le schéma vit dans `courtcircuit.db.schema` (SQL), chargé tel quel par
`init_db`. On active toujours les clés étrangères (désactivées par défaut dans
SQLite).
"""

import os
import sqlite3

# Schéma SQL, à côté de ce module (src/courtcircuit.db.schema).
SCHEMA_PATH = os.path.join(os.path.dirname(__file__), 'courtcircuit.db.schema')


def connect(db_path):
    """Ouvre une connexion configurée (lignes accessibles par nom, FK activées)."""
    con = sqlite3.connect(db_path)
    con.row_factory = sqlite3.Row            # accès colonnes par nom : row['nom']
    con.execute('PRAGMA foreign_keys = ON')  # SQLite ne les active pas par défaut
    return con


def init_db(db_path, schema_path=SCHEMA_PATH):
    """Crée les tables si besoin en exécutant le schéma SQL.

    `executescript` est idempotent tant que le schéma utilise CREATE TABLE ...
    (v0 : pas de IF NOT EXISTS — à n'appeler que sur une base vide/neuve, ou à
    faire évoluer avec un vrai système de migrations plus tard)."""
    con = connect(db_path)
    with open(schema_path, encoding='utf-8') as f:
        con.executescript(f.read())
    ensure_settings(con)
    con.commit()
    return con


def ensure_settings(con):
    """Garantit l'existence de l'unique ligne de réglages (id=1), valeurs par défaut."""
    con.execute('INSERT OR IGNORE INTO reglages (id) VALUES (1)')
    con.commit()


def has_superviseur(con):
    """Vrai si un compte superviseur existe déjà (sert au premier lancement)."""
    return con.execute('SELECT 1 FROM utilisateur WHERE is_superviseur = 1 LIMIT 1').fetchone() is not None


def table_count(con, table):
    """Petit utilitaire de contrôle (nb de lignes d'une table)."""
    return con.execute(f'SELECT COUNT(*) FROM {table}').fetchone()[0]
