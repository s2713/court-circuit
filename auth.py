# -*- coding: utf-8 -*-
"""
Authentification, sessions et premier lancement (création du superviseur).

- Mots de passe hachés avec **argon2** (jamais stockés en clair).
- Session par cookie signé Flask (httpOnly + SameSite=Lax ; Secure en prod).
- Décorateurs `login_required` / `admin_required` pour protéger les vues.
- Vue `/setup` : au tout premier lancement (aucun superviseur), création
  obligatoire du compte superviseur (email principal + email de secours), avec
  mot de passe défini directement (bootstrap, avant que le SMTP soit configuré).

La création des comptes utilisateurs ordinaires et le flux « lien mot de passe
par email » viendront à l'étape « auth complète » (nécessite le SMTP).
"""

import functools

from flask import (Blueprint, current_app, flash, g, redirect,
                   render_template, request, session, url_for)
from argon2 import PasswordHasher
from argon2.exceptions import VerifyMismatchError, VerificationError, InvalidHashError

import db

ph = PasswordHasher()
bp = Blueprint('auth', __name__)


# ─── Connexion base par requête ───────────────────────────────────────────────
def get_db():
    """Connexion SQLite attachée à la requête courante (fermée en fin de requête)."""
    if 'db' not in g:
        g.db = db.connect(current_app.config['DB_PATH'])
    return g.db


def close_db(exc=None):
    con = g.pop('db', None)
    if con is not None:
        con.close()


# ─── Mots de passe ────────────────────────────────────────────────────────────
def hash_password(pw):
    return ph.hash(pw)


def verify_password(stored_hash, pw):
    """Vérifie un mot de passe ; False si pas de hash ou non concordant."""
    if not stored_hash:
        return False
    try:
        return ph.verify(stored_hash, pw)
    except (VerifyMismatchError, VerificationError, InvalidHashError):
        return False


# ─── Utilisateur courant & garde-fous ─────────────────────────────────────────
def current_user():
    """Renvoie la ligne utilisateur connectée (ou None)."""
    uid = session.get('uid')
    if not uid:
        return None
    return get_db().execute(
        'SELECT * FROM utilisateur WHERE id = ? AND desactive = 0', (uid,)
    ).fetchone()


def login_required(view):
    @functools.wraps(view)
    def wrapped(*a, **k):
        if current_user() is None:
            return redirect(url_for('auth.login', next=request.path))
        return view(*a, **k)
    return wrapped


def admin_required(view):
    """Réservé aux admins et au superviseur."""
    @functools.wraps(view)
    def wrapped(*a, **k):
        u = current_user()
        if u is None:
            return redirect(url_for('auth.login', next=request.path))
        if not (u['is_admin'] or u['is_superviseur']):
            flash("Accès réservé aux administrateurs.", 'error')
            return redirect(url_for('home'))
        return view(*a, **k)
    return wrapped


# ─── Vues ─────────────────────────────────────────────────────────────────────
@bp.route('/setup', methods=['GET', 'POST'])
def setup():
    """Premier lancement : création du compte superviseur (une seule fois)."""
    con = get_db()
    if db.has_superviseur(con):
        return redirect(url_for('home'))  # déjà configuré

    if request.method == 'POST':
        email = (request.form.get('email') or '').strip()
        email_secours = (request.form.get('email_secours') or '').strip()
        pw = request.form.get('mot_de_passe') or ''
        pw2 = request.form.get('mot_de_passe2') or ''
        errors = []
        if '@' not in email:
            errors.append("Email principal invalide.")
        if '@' not in email_secours:
            errors.append("Email de secours obligatoire pour le superviseur.")
        if len(pw) < 10:
            errors.append("Mot de passe : 10 caractères minimum.")
        if pw != pw2:
            errors.append("Les deux mots de passe ne correspondent pas.")
        if errors:
            for e in errors:
                flash(e, 'error')
        else:
            con.execute(
                """INSERT INTO utilisateur
                   (email, email_secours, mot_de_passe, is_superviseur, is_admin, peut_commander)
                   VALUES (?, ?, ?, 1, 0, 0)""",   # superviseur : ne peut pas commander
                (email, email_secours, hash_password(pw)),
            )
            con.commit()
            uid = con.execute('SELECT id FROM utilisateur WHERE email = ?', (email,)).fetchone()['id']
            session.clear()
            session['uid'] = uid
            flash("Compte superviseur créé. Pensez à créer sans tarder un compte "
                  "administrateur (second accès privilégié) et à configurer le SMTP.", 'success')
            return redirect(url_for('reglages.reglages'))

    return render_template('setup.html')


@bp.route('/login', methods=['GET', 'POST'])
def login():
    con = get_db()
    if not db.has_superviseur(con):
        return redirect(url_for('auth.setup'))  # rien à connecter tant que non configuré

    if request.method == 'POST':
        email = (request.form.get('email') or '').strip()
        pw = request.form.get('mot_de_passe') or ''
        u = con.execute('SELECT * FROM utilisateur WHERE email = ? AND desactive = 0', (email,)).fetchone()
        if u and verify_password(u['mot_de_passe'], pw):
            session.clear()
            session['uid'] = u['id']
            nxt = request.args.get('next') or url_for('home')
            return redirect(nxt)
        # Message neutre (ne pas révéler si l'email existe)
        flash("Identifiants incorrects, ou mot de passe non encore défini.", 'error')

    return render_template('login.html')


@bp.route('/logout')
def logout():
    session.clear()
    return redirect(url_for('auth.login'))
