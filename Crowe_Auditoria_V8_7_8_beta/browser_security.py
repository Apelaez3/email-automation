import hmac
import secrets

from flask import abort, g, request, session


LOCAL_HOSTS = frozenset(('127.0.0.1', '127.0.0.1:5050', 'localhost', 'localhost:5050'))
WRITE_METHODS = frozenset(('POST', 'PUT', 'PATCH', 'DELETE'))
CSRF_FIELD = '_csrf_token'
SESSION_NONCE = '_csrf_nonce'


def install_browser_security(app):
    app.config.update(
        SECRET_KEY=secrets.token_bytes(32),
        SESSION_COOKIE_NAME='circularizaciones_session',
        SESSION_COOKIE_HTTPONLY=True,
        SESSION_COOKIE_SAMESITE='Strict',
    )

    def signed_token(nonce):
        return hmac.digest(app.secret_key, b'csrf:' + nonce.encode('ascii'), 'sha256').hex()

    @app.template_global()
    def csrf_token():
        nonce = session.get(SESSION_NONCE)
        if not nonce:
            nonce = secrets.token_hex(32)
            session[SESSION_NONCE] = nonce
        g.csrf_form_rendered = True
        return signed_token(nonce)

    def reject_form():
        abort(403, 'El formulario no es válido para esta sesión. Recargue la página e inténtelo de nuevo.')

    @app.before_request
    def validate_source():
        host = request.host.lower()
        if host not in LOCAL_HOSTS:
            abort(400, 'Abra la aplicación desde http://127.0.0.1:5050.')
        if request.method not in WRITE_METHODS:
            return

        origin = request.headers.get('Origin')
        nonce = session.get(SESSION_NONCE)
        if not nonce or (origin is not None and origin != f'{request.scheme}://{host}'):
            reject_form()

    def validate_form():
        if request.method not in WRITE_METHODS:
            return
        nonce = session[SESSION_NONCE]
        submitted = request.form.getlist(CSRF_FIELD)
        if len(submitted) != 1:
            reject_form()
        if not hmac.compare_digest(signed_token(nonce).encode('ascii'), submitted[0].encode('utf-8')):
            reject_form()

    @app.after_request
    def keep_forms_out_of_caches(response):
        if g.get('csrf_form_rendered'):
            response.cache_control.no_store = True
        return response

    return validate_form
