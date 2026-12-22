"""Local user accounts and authorization for the beta."""
from collections import deque
from hashlib import sha256
from hmac import compare_digest
import os
import re
import secrets
from sqlite3 import Row
from threading import Lock
from time import time

from flask import Blueprint, abort, flash, g, redirect, render_template, request, session, url_for
from werkzeug.exceptions import Forbidden
from werkzeug.security import check_password_hash, generate_password_hash


PERMISSIONS = {
    'read': 'Consultar encargos',
    'edit': 'Preparar encargos y gestionar el seguimiento',
    'download': 'Descargar documentos e informes',
    'send': 'Enviar y sincronizar Outlook manualmente',
}
DOWNLOADS = {
    'plantilla_encargos', 'terceros', 'consolidado', 'base', 'carta', 'lote', 'firmada',
    'informe', 'evidence_file', 'surveys.template', 'surveys.report', 'static',
}
EDITS = {
    'encargo', 'importar_encargos', 'importar', 'firma', 'editar', 'eliminar', 'masivos',
    'respuesta', 'correct_recipient', 'surveys.revalidate', 'surveys.upload',
    'surveys.manual', 'surveys.edit', 'surveys.cancel', 'surveys.response',
}
SENDS = {'borrador', 'enviar', 'sincronizar', 'surveys.send'}
READS = {'home', 'seguimiento', 'surveys.page'}
ROUTE_PERMISSIONS = {
    **dict.fromkeys(READS, 'read'),
    **dict.fromkeys(EDITS, 'edit'),
    **dict.fromkeys(DOWNLOADS, 'download'),
    **dict.fromkeys(SENDS, 'send'),
}
PUBLIC = {'access.login', 'access.setup'}
PUBLIC_ASSETS = {'v81.css', 'crowe.webp', 'crowe_transparente.png'}
SESSION_FIELD = 'beta_access_session'
SESSION_SECONDS = 8 * 60 * 60
SETUP_FILE = 'primer-administrador.txt'
PASSWORD_METHOD = 'scrypt:131072:8:1'
PASSWORD_MIN_LENGTH = 8
PASSWORD_MAX_LENGTH = 128
DUMMY_HASH = generate_password_hash(secrets.token_urlsafe(32), method=PASSWORD_METHOD)


def ensure_access(connection):
    connection.execute("""CREATE TABLE IF NOT EXISTS app_users (
        username TEXT PRIMARY KEY, password_hash TEXT NOT NULL, administrator INTEGER NOT NULL,
        enabled INTEGER NOT NULL, permissions TEXT NOT NULL, change_required INTEGER NOT NULL
    )""")
    connection.execute("""CREATE TABLE IF NOT EXISTS app_sessions (
        token_hash TEXT PRIMARY KEY, username TEXT NOT NULL, expires INTEGER NOT NULL
    )""")
    connection.execute("CREATE INDEX IF NOT EXISTS app_sessions_user ON app_sessions (username)")


def token_hash(token):
    return sha256(token.encode('ascii')).hexdigest()


def password_hash(password):
    if not PASSWORD_MIN_LENGTH <= len(password) <= PASSWORD_MAX_LENGTH:
        raise ValueError(f'Usa entre {PASSWORD_MIN_LENGTH} y {PASSWORD_MAX_LENGTH} caracteres para la contraseña.')
    return generate_password_hash(password, method=PASSWORD_METHOD)


def normalize_username(value):
    username = value.strip().lower()
    if not re.fullmatch(r'[a-z0-9][a-z0-9._-]{2,39}', username):
        raise ValueError('Usa entre 3 y 40 letras sin tilde, números, puntos, guiones o guiones bajos.')
    return username


def username_field():
    return normalize_username(request.form.get('username', ''))


def has_local_users(connection):
    return connection.execute('SELECT 1 FROM app_users LIMIT 1').fetchone() is not None


def create_first_administrator(connection, username, password, repeated):
    username = normalize_username(username)
    if password != repeated:
        raise ValueError('Las contraseñas deben coincidir.')
    digest = password_hash(password)
    return bool(connection.execute(
        """INSERT INTO app_users (username,password_hash,administrator,enabled,permissions,change_required)
           SELECT ?,?,1,1,'',0 WHERE NOT EXISTS (SELECT 1 FROM app_users)""",
        (username, digest),
    ).rowcount)


def permission_fields():
    selected = set(request.form.getlist('permissions'))
    if not selected <= PERMISSIONS.keys():
        raise ValueError('Selecciona permisos válidos.')
    if selected:
        selected.add('read')
    return ','.join(sorted(selected))


def allowed(permission):
    user = g.get('access_user')
    return bool(user and (user['administrator'] or permission in user['permissions'].split(',')))


def install_access(app, database, data_directory):
    bp = Blueprint('access', __name__)
    attempts = deque()
    login_lock = Lock()
    app.config['SESSION_REFRESH_EACH_REQUEST'] = False
    app.jinja_env.globals['can_access'] = allowed
    app.jinja_env.globals.update(password_min_length=PASSWORD_MIN_LENGTH,
                                 password_max_length=PASSWORD_MAX_LENGTH)

    def public_asset():
        return request.endpoint == 'static' and request.view_args['filename'] in PUBLIC_ASSETS

    @app.before_request
    def verify_access():
        endpoint = request.endpoint
        if endpoint in PUBLIC or endpoint is None or public_asset():
            return
        token = session.get(SESSION_FIELD)
        if token:
            with database() as connection:
                connection.row_factory = Row
                ensure_access(connection)
                g.access_user = connection.execute("""SELECT u.* FROM app_sessions s JOIN app_users u
                    ON u.username=s.username WHERE s.token_hash=? AND s.expires>? AND u.enabled=1""",
                    (token_hash(token), int(time()))).fetchone()
        if not g.get('access_user'):
            if token:
                session.clear()
            return redirect(url_for('access.login'))
        if endpoint in {'access.password', 'access.logout'}:
            return
        if g.access_user['change_required']:
            return redirect(url_for('access.password'))
        if endpoint == 'landing':
            if 'cliente' in request.args and not allowed('read'):
                abort(403)
            return
        if endpoint in {'access.users', 'access.update_user'}:
            if not g.access_user['administrator']:
                abort(403)
            return
        required = ROUTE_PERMISSIONS.get(endpoint)
        if required is None or not allowed('read') or not allowed(required):
            abort(403)

    @app.after_request
    def protect_private_responses(response):
        if not public_asset():
            response.cache_control.no_store = True
            response.headers['X-Frame-Options'] = 'DENY'
        return response

    @app.errorhandler(403)
    def forbidden(error):
        return render_template('access_form.html', title='Acceso restringido',
                               message=error.description if error.description != Forbidden.description
                               else 'Tu cuenta no tiene permiso para esta acción.'), 403

    @bp.route('/acceso', methods=['GET', 'POST'])
    def login():
        with database() as connection:
            ensure_access(connection)
            if not has_local_users(connection):
                if app.config.get('DESKTOP_SETUP'):
                    return render_template('access_form.html', title='Configuración pendiente',
                                           message='Cierra y vuelve a abrir CroweAuditoria.exe para crear tu cuenta.'), 503
                return redirect(url_for('access.setup'))
        if request.method == 'POST':
            with login_lock:
                now = int(time())
                while attempts and attempts[0] <= now - 60:
                    attempts.popleft()
                if len(attempts) >= 10:
                    return render_template('access_form.html', title='Iniciar sesión', form='login',
                                           message='Espera un minuto antes de volver a intentar.'), 429
                username = request.form.get('username', '').strip().lower()
                if len(username) > 40:
                    username = ''
                password = request.form.get('password', '')
                with database() as connection:
                    user = connection.execute("""SELECT password_hash,change_required FROM app_users
                                                  WHERE username=? AND enabled=1""", (username,)).fetchone()
                proof = user[0] if user else DUMMY_HASH
                verified = len(password) <= PASSWORD_MAX_LENGTH and check_password_hash(proof, password)
                if user and verified:
                    token = secrets.token_urlsafe(32)
                    with database() as connection:
                        connection.execute("DELETE FROM app_sessions WHERE expires<=?", (now,))
                        created = connection.execute("""INSERT INTO app_sessions
                            SELECT ?,username,? FROM app_users WHERE username=? AND enabled=1 AND password_hash=?
                                                   """, (token_hash(token), now + SESSION_SECONDS, username, proof)).rowcount
                        if created and session.get(SESSION_FIELD):
                            connection.execute('DELETE FROM app_sessions WHERE token_hash=?',
                                               (token_hash(session[SESSION_FIELD]),))
                    if created:
                        session.clear()
                        session[SESSION_FIELD] = token
                        return redirect(url_for('access.password' if user[1] else 'landing'))
                attempts.append(now)
            return render_template('access_form.html', title='Iniciar sesión', form='login',
                                   message='Usuario o contraseña incorrectos.'), 401
        return render_template('access_form.html', title='Iniciar sesión', form='login')

    @bp.route('/acceso/configurar', methods=['GET', 'POST'])
    def setup():
        if app.config.get('DESKTOP_SETUP'):
            return redirect(url_for('access.login'))
        path = data_directory() / SETUP_FILE
        message = ''
        with login_lock, database() as connection:
            ensure_access(connection)
            connection.execute('BEGIN IMMEDIATE')
            if has_local_users(connection):
                return redirect(url_for('access.login'))
            try:
                if not path.exists() or not path.stat().st_size:
                    descriptor = os.open(path, os.O_WRONLY | os.O_CREAT | os.O_TRUNC, 0o600)
                    with os.fdopen(descriptor, 'w', encoding='ascii') as output:
                        output.write(secrets.token_urlsafe(32) + '\n')
                if request.method == 'POST':
                    code = request.form.get('code', '').strip().encode('utf-8')
                    if not compare_digest(code, path.read_bytes().strip()):
                        raise ValueError('El código de configuración es incorrecto.')
                    create_first_administrator(connection, request.form.get('username', ''),
                                               request.form.get('password', ''), request.form.get('repeat', ''))
            except (OSError, ValueError) as exc:
                message = ('Revisa el permiso de escritura de la carpeta de datos.'
                           if isinstance(exc, OSError) else str(exc))
        if request.method == 'POST' and not message:
            try:
                path.unlink(missing_ok=True)
            except OSError:
                app.logger.warning('No se pudo retirar el código de configuración consumido.')
            flash('Administrador creado. Ya puedes iniciar sesión.')
            return redirect(url_for('access.login'))
        return render_template('access_form.html', title='Crear el primer administrador', form='setup',
                               setup_path=path, message=message), 400 if message else 200

    @bp.post('/acceso/salir')
    def logout():
        with database() as connection:
            connection.execute('DELETE FROM app_sessions WHERE token_hash=?',
                               (token_hash(session[SESSION_FIELD]),))
        session.clear()
        return redirect(url_for('access.login'))

    @bp.route('/acceso/contrasena', methods=['GET', 'POST'])
    def password():
        message = ''
        if request.method == 'POST':
            user = g.access_user
            current = request.form.get('current', '')
            new = request.form.get('password', '')
            if len(current) > PASSWORD_MAX_LENGTH or not check_password_hash(user['password_hash'], current):
                message = 'La contraseña actual es incorrecta.'
            elif new == current or new != request.form.get('repeat', ''):
                message = 'Usa una contraseña nueva y repítela para confirmarla.'
            else:
                try:
                    digest = password_hash(new)
                except ValueError as exc:
                    message = str(exc)
                else:
                    with database() as connection:
                        changed = connection.execute("""UPDATE app_users SET password_hash=?,change_required=0
                            WHERE username=? AND password_hash=? AND enabled=1""",
                            (digest, user['username'], user['password_hash'])).rowcount
                        if changed:
                            connection.execute('DELETE FROM app_sessions WHERE username=?', (user['username'],))
                    session.clear()
                    flash('Inicia sesión con tu contraseña actualizada.' if changed else
                          'Tu cuenta cambió. Vuelve a iniciar sesión.')
                    return redirect(url_for('access.login'))
        return render_template('access_form.html', title='Cambiar contraseña', form='password',
                               message=message), 400 if message else 200

    @bp.route('/usuarios', methods=['GET', 'POST'])
    def users():
        message = ''
        if request.method == 'POST':
            try:
                username = username_field()
                permissions = permission_fields()
                digest = password_hash(request.form.get('password', ''))
                with database() as connection:
                    created = connection.execute('INSERT OR IGNORE INTO app_users VALUES (?,?,?,1,?,1)',
                                                 (username, digest, int('administrator' in request.form),
                                                  permissions)).rowcount
                if not created:
                    raise ValueError('Ese nombre de usuario ya está registrado.')
                flash('Cuenta creada. El usuario debe cambiar la contraseña temporal al entrar.')
                return redirect(url_for('access.users'))
            except ValueError as exc:
                message = str(exc)
        with database() as connection:
            connection.row_factory = Row
            accounts = connection.execute("""SELECT username,administrator,enabled,permissions,change_required
                                              FROM app_users ORDER BY username""").fetchall()
        return render_template('access_users.html', accounts=accounts, permissions=PERMISSIONS,
                               message=message), 400 if message else 200

    @bp.post('/usuarios/<username>')
    def update_user(username):
        try:
            action = request.form.get('action')
            if action not in {'save', 'reset'}:
                raise ValueError('Selecciona una acción válida.')
            digest = password_hash(request.form.get('password', '')) if action == 'reset' else None
            permissions = permission_fields() if action == 'save' else None
            with database() as connection:
                connection.execute('BEGIN IMMEDIATE')
                current = connection.execute("SELECT administrator,enabled FROM app_users WHERE username=?",
                                             (username,)).fetchone()
                if not current:
                    abort(404)
                if digest:
                    if username == g.access_user['username']:
                        raise ValueError('Usa Cambiar contraseña para actualizar tu propia cuenta.')
                    connection.execute("UPDATE app_users SET password_hash=?,change_required=1 WHERE username=?",
                                       (digest, username))
                else:
                    administrator = int('administrator' in request.form)
                    enabled = int('enabled' in request.form)
                    if current == (1, 1) and not (administrator and enabled):
                        others = connection.execute("""SELECT 1 FROM app_users
                            WHERE administrator=1 AND enabled=1 AND username<>?""", (username,)).fetchone()
                        if not others:
                            raise ValueError('Debe quedar al menos un administrador activo.')
                    connection.execute("UPDATE app_users SET administrator=?,enabled=?,permissions=? WHERE username=?",
                                       (administrator, enabled, permissions, username))
                connection.execute("DELETE FROM app_sessions WHERE username=?", (username,))
        except ValueError as exc:
            flash(str(exc))
        else:
            flash('Cuenta actualizada. Las sesiones de esa cuenta se cerraron.')
        return redirect(url_for('access.users'))

    app.register_blueprint(bp)
