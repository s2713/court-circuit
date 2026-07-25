# -*- coding: utf-8 -*-
"""
Import des producteurs depuis un fichier .xlsx vers la base (table `producteur`).

MÉCANISME D'IMPORT UNIQUE, partagé par la carto et le système de commande :
le xlsx est la source d'échange ; la base est la source de vérité. La carte,
servie par l'application, lira les producteurs depuis la base (et non plus via
un import navigateur).

Détection tolérante des colonnes (casse/accents ignorés). Colonnes lues :
Nom du producteur, Bio ?, Ville, Département, Liste sommaire des produits,
Adresse complète, Site web, Courriel de contact, Téléphone de contact.
Optionnelles : Catégories (séparées par « ; » — priment sur la déduction auto),
Lat, Lng (coordonnées ; sinon laissées vides, à géocoder ultérieurement).

NB v0 : le seuil de commande, le franco et les frais de port ne sont pas dans ce
xlsx (valeurs par défaut) ; le catalogue de produits (avec prix) est une donnée
propre au système de commande, importée séparément plus tard.
"""

import re
import unicodedata

from categorize import categorize, emojis_from_categories  # noqa: F401 (emojis réservé à la carto)

# Alias de colonnes : champ interne -> en-têtes acceptés (déjà normalisés).
COLUMN_ALIASES = {
    'nom':   ['nom du producteur', 'nom', 'producteur'],
    'bio':   ['bio ?', 'bio'],
    'ville': ['ville'],
    'dept':  ['departement', 'dept'],
    'prod':  ['liste sommaire des produits', 'produits', 'produit'],
    'adr':   ['adresse complete', 'adresse'],
    'site':  ['site web', 'site'],
    'mail':  ['courriel de contact', 'courriel', 'email', 'mail', 'e-mail'],
    'tel':   ['telephone de contact', 'telephone', 'tel'],
    'cats':  ['categories', 'categorie'],
    'lat':   ['lat', 'latitude'],
    'lng':   ['lng', 'lon', 'long', 'longitude'],
}


def _norm(s):
    """Minuscule, sans accents, sans espaces superflus — pour comparer les en-têtes."""
    s = '' if s is None else str(s)
    s = unicodedata.normalize('NFD', s)
    s = ''.join(c for c in s if unicodedata.category(c) != 'Mn')  # retire les diacritiques
    return s.lower().strip()


def _resolve_columns(headers):
    """En-têtes du fichier -> index de colonne pour chaque champ interne connu."""
    normed = [_norm(h) for h in headers]
    mapping = {}
    for field, aliases in COLUMN_ALIASES.items():
        for i, h in enumerate(normed):
            if h in aliases:
                mapping[field] = i
                break
    return mapping


def _norm_bio(v):
    """Ramène la valeur bio à l'une des formes attendues : oui / non / En partie / ''."""
    n = _norm(v)
    if n.startswith('oui'):
        return 'oui'
    if n.startswith('non'):
        return 'non'
    if 'partie' in n:
        return 'En partie'
    return ''


def _to_float(v):
    """Parse un nombre éventuellement à virgule ; None si non numérique."""
    if v is None or v == '':
        return None
    try:
        return float(str(v).replace(',', '.'))
    except ValueError:
        return None


def import_producteurs(con, xlsx_path, replace=True):
    """Importe les producteurs du .xlsx dans la table `producteur`.

    replace=True : remplace tout le contenu de `producteur` (v0 — simple et
    prévisible ; un upsert par nom/identifiant viendra quand l'édition en base
    sera en place). Retourne le nombre de producteurs importés.
    """
    import openpyxl  # dépendance lourde : import local

    wb = openpyxl.load_workbook(xlsx_path, data_only=True, read_only=True)
    ws = wb.active
    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        return 0

    idx = _resolve_columns(rows[0])
    if 'nom' not in idx:
        raise ValueError("Colonne « Nom du producteur » introuvable dans le fichier.")

    def cell(row, field):
        i = idx.get(field)
        return row[i] if (i is not None and i < len(row)) else None

    if replace:
        con.execute('DELETE FROM producteur')

    count = 0
    for row in rows[1:]:
        nom = (str(cell(row, 'nom') or '')).strip()
        if not nom:
            continue  # ligne vide

        produits = (str(cell(row, 'prod') or '')).strip()

        # Catégories : override explicite (colonne) sinon déduction automatique.
        override = (str(cell(row, 'cats') or '')).strip()
        if override:
            categories = [c.strip() for c in re.split(r'[;,]', override) if c.strip()]
        else:
            _emojis, categories = categorize(nom, produits)

        lat = _to_float(cell(row, 'lat'))
        lng = _to_float(cell(row, 'lng'))

        con.execute(
            """INSERT INTO producteur
               (nom, ville, departement, adresse, lat, lng, bio,
                site_web, courriel, telephone, categories, produits_desc)
               VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)""",
            (
                nom,
                (str(cell(row, 'ville') or '')).strip() or None,
                (str(cell(row, 'dept') or '')).strip() or None,
                (str(cell(row, 'adr') or '')).strip() or None,
                lat, lng,
                _norm_bio(cell(row, 'bio')),
                (str(cell(row, 'site') or '')).strip() or None,
                (str(cell(row, 'mail') or '')).strip() or None,
                (str(cell(row, 'tel') or '')).strip() or None,
                '; '.join(categories),
                produits or None,
            ),
        )
        count += 1

    con.commit()
    return count
