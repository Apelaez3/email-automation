from contextlib import ExitStack
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import Mock, patch

import app as project
from access import ROUTE_PERMISSIONS, SETUP_FILE
from browser_security import CSRF_FIELD
from test_browser_security import form_token


class AccessTests(unittest.TestCase):
    def setUp(self):
        resources = ExitStack()
        self.addCleanup(resources.close)
        self.data = Path(resources.enter_context(TemporaryDirectory()))
        resources.enter_context(patch.object(project, 'DATA', self.data))
        resources.enter_context(patch.dict(project.app.config, TESTING=True))
        self.admin = project.app.test_client()
        self.password = 'Primera frase de prueba 351'
        self.temporary = 'Frase temporal de acceso 183'
        self.new_password = 'Contraseña personal de prueba 514'

    def submit(self, client, page, target, values):
        token = form_token(client.get(page).text)
        return client.post(target, data={CSRF_FIELD: token, **values})

    def configure(self):
        self.assertEqual(self.admin.get('/acceso').location, '/acceso/configurar')
        page = self.admin.get('/acceso/configurar')
        path = self.data / SETUP_FILE
        secret = path.read_text().strip()
        self.assertNotIn(secret, page.text)
        form = {'username': 'admin', 'password': self.password, 'repeat': self.password}
        self.assertEqual(self.submit(self.admin, '/acceso/configurar', '/acceso/configurar',
                                     {**form, 'code': 'incorrecto'}).status_code, 400)
        self.assertEqual(self.submit(self.admin, '/acceso/configurar', '/acceso/configurar',
                                     {**form, 'code': secret}).status_code, 302)
        self.assertFalse(path.exists())
        self.assertEqual(self.admin.get('/acceso/configurar').location, '/acceso')
        self.assertEqual(self.login(self.admin, 'admin', self.password).location, '/')

    def login(self, client, username, password):
        return self.submit(client, '/acceso', '/acceso', {'username': username, 'password': password})

    def create_reader(self):
        response = self.submit(self.admin, '/usuarios', '/usuarios',
                               {'username': 'lector', 'permissions': 'read', 'password': self.temporary})
        self.assertEqual(response.status_code, 302)
        client = project.app.test_client()
        self.assertEqual(self.login(client, 'lector', self.temporary).location, '/acceso/contrasena')
        self.assertEqual(client.get('/confirmaciones').location, '/acceso/contrasena')
        self.assertEqual(self.submit(client, '/acceso/contrasena', '/acceso/contrasena',
                                     {'current': self.temporary, 'password': self.new_password,
                                      'repeat': self.new_password}).location, '/acceso')
        self.assertEqual(self.login(client, 'lector', self.new_password).location, '/')
        return client

    def test_bootstrap_and_protected_data_routes(self):
        paths = ('/confirmaciones', '/seguimiento', '/encuestas/', '/firmada/CASO', '/carta/CASO',
                 '/evidencia/CASO/correo.msg', '/usuarios', '/base', '/static/Capitulo_27.pdf')
        for path in paths:
            with self.subTest(path=path):
                self.assertEqual(self.admin.get(path).location, '/acceso')
        self.configure()
        self.assertEqual(self.admin.get('/confirmaciones').status_code, 200)
        with project.db() as db:
            stored = db.execute("SELECT password_hash FROM app_users WHERE username='admin'").fetchone()[0]
        self.assertTrue(stored.startswith('scrypt:'))
        self.assertNotIn(self.password, stored)
        response = self.submit(self.admin, '/usuarios', '/usuarios/admin', {'action': 'save'})
        self.assertEqual(response.location, '/usuarios')
        self.assertIn('Debe quedar al menos un administrador activo', self.admin.get('/usuarios').text)

    def test_permissions_are_enforced_and_changes_revoke_sessions(self):
        self.configure()
        reader = self.create_reader()
        self.assertEqual(reader.get('/confirmaciones').status_code, 200)
        self.assertEqual(reader.get('/encuestas/').status_code, 200)
        for path in ('/usuarios', '/base', '/firmada/ficticio', '/encuestas/plantilla'):
            self.assertEqual(reader.get(path).status_code, 403, path)
        with patch.dict(project.app.view_functions, {
            'enviar': Mock(side_effect=AssertionError('El envío debe quedar bloqueado')),
            'surveys.send': Mock(side_effect=AssertionError('El envío debe quedar bloqueado')),
            'sincronizar': Mock(side_effect=AssertionError('La sincronización puede enviar recordatorios')),
        }):
            for path in ('/encargo', '/firma/ficticio', '/sincronizar', '/enviar', '/encuestas/enviar'):
                denied = self.submit(reader, '/confirmaciones', path, {})
                self.assertEqual(denied.status_code, 403, path)
            self.submit(self.admin, '/usuarios', '/usuarios/lector',
                        {'action': 'save', 'enabled': '1', 'permissions': 'edit'})
            self.assertEqual(self.login(reader, 'lector', self.new_password).location, '/')
            self.assertEqual(self.submit(reader, '/confirmaciones', '/sincronizar', {}).status_code, 403)
        self.submit(self.admin, '/usuarios', '/usuarios/lector',
                    {'action': 'save', 'enabled': '1', 'permissions': ['download', 'send']})
        self.assertEqual(reader.get('/base').location, '/acceso')
        self.assertEqual(self.login(reader, 'lector', self.new_password).location, '/')
        for path in ('/base', '/static/Capitulo_27.pdf'):
            with reader.get(path) as download:
                self.assertEqual(download.status_code, 200)
        with patch.dict(project.app.view_functions, {'enviar': Mock(return_value='envío autorizado')}):
            self.assertEqual(self.submit(reader, '/confirmaciones', '/enviar', {}).text, 'envío autorizado')
        self.assertEqual(self.submit(reader, '/confirmaciones', '/encargo', {}).status_code, 403)
        self.submit(self.admin, '/usuarios', '/usuarios/lector', {'action': 'save'})
        self.assertEqual(reader.get('/confirmaciones').location, '/acceso')
        self.assertEqual(self.login(reader, 'lector', self.new_password).status_code, 401)

    def test_reset_and_logout_revoke_existing_sessions(self):
        self.configure()
        reader = self.create_reader()
        self.submit(self.admin, '/usuarios', '/usuarios/lector', {'action': 'reset', 'password': self.temporary})
        self.assertEqual(reader.get('/confirmaciones').location, '/acceso')
        self.assertEqual(self.login(reader, 'lector', self.new_password).status_code, 401)
        self.assertEqual(self.login(reader, 'lector', self.temporary).location, '/acceso/contrasena')
        self.assertEqual(self.submit(self.admin, '/usuarios', '/acceso/salir', {}).location, '/acceso')
        self.assertEqual(self.admin.get('/usuarios').location, '/acceso')

    def test_all_operational_endpoints_have_a_permission(self):
        endpoints = {rule.endpoint for rule in project.app.url_map.iter_rules()
                     if not rule.endpoint.startswith('access.')}
        self.assertEqual(endpoints, {'landing', *ROUTE_PERMISSIONS})
