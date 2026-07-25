# -*- coding: utf-8 -*-
"""
Catégorisation des produits d'un producteur → icônes (emoji) + libellés de catégorie.

SOURCE UNIQUE de vérité pour la catégorisation :
- utilisée côté serveur lors de l'import (importer.py) et par l'API ;
- les MÊMES règles sont émises telles quelles dans le JavaScript de la carte
  (voir carto/build_map.py, variable `RULES`), pour que carte et back-end
  classent les produits de façon identique.

Principe : on cherche des mots-clés dans le texte « nom + produits » (minuscule,
sans distinction d'accent pour les clés fournies en clair). L'ordre des règles
fixe l'ordre d'affichage des icônes. Les œufs sont traités par une regex dédiée
pour éviter le faux positif « bœuf » (qui contient « œuf »).
"""

import re

# (mots_clés, emoji, libellé de catégorie).
# NB : la règle « œufs » utilise une regex (voir EGG_RE) ; ses mots-clés ici
# ne servent pas au filtrage (placeholder).
RULES = [
    (['magasin', 'point de vente', 'intermédiaire'], '🛒', 'Magasin / point de vente'),
    (['légume', 'maraîch', 'maraich'], '🥕', 'Légumes'),
    (['fruit', 'pomme à', 'pommes à', 'petits fruits'], '🍎', 'Fruits'),
    (['fromage', 'laitier', 'laitage', 'yaourt', 'crème', 'camembert', 'tomme',
      'faisselle', 'lait cru', 'riz au lait', 'beurre'], '🧀', 'Produits laitiers'),
    (['viande', 'bœuf', 'boeuf', 'veau', 'porc', 'agneau', 'cerf', 'boucherie',
      'charcuterie', 'daguet', 'mouton'], '🥩', 'Viande / charcuterie'),
    (['volaille', 'poulet', 'canard', 'pintade', 'dinde', 'oie'], '🍗', 'Volaille'),
    (['ŒUF'], '🥚', 'Œufs'),  # détecté via EGG_RE (voir plus bas)
    (['pain', 'boulang', 'galette', 'crêpe', 'crepe', 'brioche', 'cookies'], '🥖', 'Pain / boulangerie'),
    (['pâtes', 'tagliatelle', 'frisotis'], '🍝', 'Pâtes'),
    (['bière', 'biere'], '🍺', 'Bière'),
    (['cidre', 'poiré', 'pétillant', 'petillant', 'boisson', 'apéritif', 'aperitif',
      'calvados', 'vinaigre', 'jus'], '🍏', 'Cidre / jus / boissons'),
    (['miel', 'pain d', 'épice'], '🍯', 'Miel'),
    (['tisane', 'plantes', 'aromat', 'herbor', 'sirop', 'baume', 'alcoolature'], '🌿', 'Tisanes / plantes'),
    (['huile'], '🫒', 'Huile'),
    (['farine', 'céréale', 'cereale', 'blé', 'froment'], '🌾', 'Farine / céréales'),
    (['confiture', 'gelée', 'gelees', 'caramel'], '🍓', 'Confitures'),
    (['chips', 'pomme de terre'], '🥔', 'Chips / pommes de terre'),
    (['conserve', 'pesto', 'caviar', 'soupe', 'sauce', 'plats cuisinés', 'plat cuisiné'], '🥫', 'Conserves / plats'),
    (['champignon'], '🍄', 'Champignons'),
    (['légumineuse', 'lentille', 'pois chiche'], '🫘', 'Légumineuses'),
    (['fleur'], '🌸', 'Fleurs comestibles'),
    (['épicerie', 'epicerie'], '🛒', 'Magasin / point de vente'),
]

# « œufs » sans capturer « bœuf »/« boeuf » : pas de lettre juste avant.
EGG_RE = re.compile(r'(?<![a-zà-ÿ])(œufs?|oeufs?|pondeuse)')

# Table libellé -> emoji (pour reconstruire les icônes depuis une liste de
# catégories fournie explicitement, ex. colonne « Catégories » du xlsx).
LABEL_TO_EMOJI = {}
for _kws, _emoji, _label in RULES:
    LABEL_TO_EMOJI.setdefault(_label, _emoji)


def categorize(nom, produits):
    """Retourne (emojis, categories) déduits du texte « nom + produits ».

    - emojis : liste d'emoji (max 4, pour l'affichage sur la carte) ;
    - categories : liste complète des libellés de catégorie (pour le filtrage).
    Si rien ne correspond : (['📍'], ['Autre']).
    """
    text = (str(nom or '') + ' ' + str(produits or '')).lower()
    matches = []
    seen = set()
    for kws, emoji, label in RULES:
        if label in seen:
            continue
        matched = EGG_RE.search(text) if emoji == '🥚' else any(k in text for k in kws)
        if matched:
            matches.append((emoji, label))
            seen.add(label)
    if not matches:
        matches = [('📍', 'Autre')]
    emojis = [e for e, _ in matches][:4]
    categories = [l for _, l in matches]
    return emojis, categories


def emojis_from_categories(categories):
    """Reconstruit la liste d'emoji à partir de libellés de catégorie explicites
    (dédupliqués, max 4). Libellé inconnu -> 📍."""
    out = []
    for lab in categories:
        e = LABEL_TO_EMOJI.get(lab, '📍')
        if e not in out:
            out.append(e)
    return out[:4] or ['📍']


def bio_color(bio):
    """Couleur de bordure du repère selon le statut bio (identique côté carte)."""
    return {'oui': '#2e7d32', 'non': '#c62828', 'En partie': '#f57f17'}.get(bio or '', '#9e9e9e')
