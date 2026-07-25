# -*- coding: utf-8 -*-
"""
Page de réglages généraux (table `reglages`, ligne unique id=1).

Accessible aux admins et au superviseur. Regroupe la configuration dont dépendent
plusieurs fonctions : délai de préavis avant clôture (changement de prix), purge
automatique des agrégats, paramètres SMTP, répartition du port, branding.
"""

from flask import Blueprint, flash, redirect, render_template, request, url_for

from auth import admin_required, get_db

bp = Blueprint('reglages', __name__)

# Champs entiers / texte modifiables via le formulaire (nom_colonne -> type).
INT_FIELDS = ['delai_preavis_h', 'purge_anciennete_jours', 'smtp_port']
TEXT_FIELDS = ['repartition_port', 'smtp_hote', 'smtp_user', 'smtp_motdepasse',
               'smtp_from', 'branding_nom', 'contact_email', 'mentions_legales']


def _to_int_or_none(v):
    v = (v or '').strip()
    if v == '':
        return None
    try:
        return int(v)
    except ValueError:
        return None


@bp.route('/reglages', methods=['GET', 'POST'])
@admin_required
def reglages():
    con = get_db()

    if request.method == 'POST':
        values = {}
        # Entiers
        for f in INT_FIELDS:
            values[f] = _to_int_or_none(request.form.get(f))
        # delai_preavis_h ne doit pas être vide (NOT NULL) : défaut 24 si absent
        if values.get('delai_preavis_h') is None:
            values['delai_preavis_h'] = 24
        # Texte
        for f in TEXT_FIELDS:
            values[f] = (request.form.get(f) or '').strip() or None
        # repartition_port : valeur contrôlée, défaut 'prorata'
        if values.get('repartition_port') not in ('prorata', 'egal', 'aucun'):
            values['repartition_port'] = 'prorata'
        # Case à cocher
        values['purge_auto_active'] = 1 if request.form.get('purge_auto_active') else 0

        cols = ', '.join(f'{k} = ?' for k in values)
        con.execute(f'UPDATE reglages SET {cols} WHERE id = 1', list(values.values()))
        con.commit()
        flash('Réglages enregistrés.', 'success')
        return redirect(url_for('reglages.reglages'))

    r = con.execute('SELECT * FROM reglages WHERE id = 1').fetchone()
    return render_template('reglages.html', r=r)
