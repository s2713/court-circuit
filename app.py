# -*- coding: utf-8 -*-
"""
Point d'entrée de l'application Flask.

Étape 1 : socle web —
- fabrique d'application `create_app()` avec enregistrement des blueprints ;
- **premier lancement** : tant qu'aucun superviseur n'existe, tout est redirigé
  vers `/setup` (création du compte superviseur) ;
- page de **réglages généraux** (blueprint `reglages`) ;
- accueil authentifié, connexion/déconnexion (blueprint `auth`).

CLI (préparation base) :
    python app.py init-db
    python app.py import-producteurs [chemin.xlsx]

Lancement dev :   python -m flask --app app run
Prod (WSGI) :     gunicorn app:app
"""

import sys

from flask import Flask, jsonify, redirect, render_template, request, url_for

import config
import db
import auth
import reglages
from importer import import_producteurs


def create_app():
    """Fabrique l'application (config, sécurité des cookies, blueprints, garde-fous)."""
    app = Flask(__name__)
    app.config.update(
        SECRET_KEY=config.SECRET_KEY,
        DB_PATH=config.DB_PATH,
        # Cookies de session : non lisibles en JS, envoyés en same-site.
        SESSION_COOKIE_HTTPONLY=True,
        SESSION_COOKIE_SAMESITE='Lax',
        # En prod (HTTPS), passer COURTCIRCUIT_SECURE_COOKIE=1.
        SESSION_COOKIE_SECURE=bool(int(__import__('os').environ.get('COURTCIRCUIT_SECURE_COOKIE', '0'))),
    )

    # Fermeture de la connexion base en fin de requête.
    app.teardown_appcontext(auth.close_db)

    # Blueprints.
    app.register_blueprint(auth.bp)
    app.register_blueprint(reglages.bp)
    # TODO étapes suivantes : producteurs, paniers, tournees, carto, admin utilisateurs…

    @app.before_request
    def exiger_setup():
        """Premier lancement : forcer la création du superviseur avant toute autre page."""
        # Laisser passer les fichiers statiques et la page de setup elle-même.
        if request.endpoint in ('auth.setup', 'static'):
            return None
        con = auth.get_db()
        if not db.has_superviseur(con):
            return redirect(url_for('auth.setup'))
        return None

    @app.route('/')
    @auth.login_required
    def home():
        u = auth.current_user()
        n = db.table_count(auth.get_db(), 'producteur')
        return render_template('home.html', user=u, nb_producteurs=n)

    @app.route('/sante')
    def sante():
        """Sonde technique : accès base + nb de producteurs."""
        con = auth.get_db()
        return jsonify(statut='ok', producteurs=db.table_count(con, 'producteur'))

    # Rendre l'utilisateur courant disponible dans tous les gabarits.
    @app.context_processor
    def injecter_user():
        return {'current_user': auth.current_user()}

    return app


# ─── Interface en ligne de commande (préparation base) ────────────────────────
def _cli(argv):
    if not argv:
        print(__doc__)
        return 1
    cmd = argv[0]
    if cmd == 'init-db':
        db.init_db(config.DB_PATH)
        print(f'Base initialisée : {config.DB_PATH}')
        return 0
    if cmd == 'import-producteurs':
        xlsx = argv[1] if len(argv) > 1 else config.PRODUCTEURS_XLSX
        con = db.connect(config.DB_PATH)
        try:
            n = import_producteurs(con, xlsx)
        finally:
            con.close()
        print(f'{n} producteur(s) importé(s) depuis {xlsx}')
        return 0
    print(f'Commande inconnue : {cmd}')
    print(__doc__)
    return 1


# Objet application pour `flask --app app run` / gunicorn app:app.
app = create_app()

if __name__ == '__main__':
    sys.exit(_cli(sys.argv[1:]))
