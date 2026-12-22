import datetime
import json
import secrets
from time import time
import tempfile
import unittest
from contextlib import ExitStack
from html.parser import HTMLParser
from io import BytesIO
from pathlib import Path
from unittest.mock import Mock, patch

from werkzeug.datastructures import MultiDict

import app as project
from access import DUMMY_HASH, SESSION_FIELD, ensure_access, token_hash
from browser_security import CSRF_FIELD
from observability import LocalLogHandler


class Forms(HTMLParser):
    def __init__(self, page):
        super().__init__()
        self.forms = []
        self.current = None
        self.feed(page)

    def handle_starttag(self, tag, attrs):
        attributes = dict(attrs)
        if tag == 'form':
            self.current = (attributes.get('method', 'get'), attributes.get('action'), [])
            self.forms.append(self.current)
        elif tag == 'input' and self.current and attributes.get('name') == CSRF_FIELD:
            self.current[2].append(attributes)

    def handle_endtag(self, tag):
        if tag == 'form':
            self.current = None


def form_token(page):
    return next(field['value'] for _, _, fields in Forms(page).forms for field in fields)


def authenticated_client(client=None):
    client = client if client is not None else project.app.test_client()
    token = secrets.token_urlsafe(32)
    with project.db() as connection:
        ensure_access(connection)
        connection.execute('INSERT OR IGNORE INTO app_users VALUES (?,?,1,1,?,0)',
                           ('admin.pruebas', DUMMY_HASH, ''))
        connection.execute('INSERT INTO app_sessions VALUES (?,?,?)',
                           (token_hash(token), 'admin.pruebas', int(time()) + 3600))
    with client.session_transaction() as browser:
        browser[SESSION_FIELD] = token
    return client


class BrowserSecurityTests(unittest.TestCase):
    case = 'CIR-SEGURIDAD-PRUEBA'

    def setUp(self):
        resources = ExitStack()
        self.addCleanup(resources.close)
        self.base = Path(resources.enter_context(tempfile.TemporaryDirectory()))
        resources.enter_context(patch.object(project, 'DATA', self.base))
        resources.enter_context(patch('content_security.scan_files'))
        resources.enter_context(patch.object(project, 'OUTLOOK_AVAILABLE', True))
        resources.enter_context(patch.dict(project.app.config, TESTING=True))
        self.client = authenticated_client()

    def create_job(self, token):
        data = {field: '2025-12-31' if field.startswith('Fecha') else 'Dato de prueba' for field in project.COMMON}
        data[project.COMPANY_CODE_FIELD] = 'EMP'
        data['PeriodoAuditado'] = '2025'
        data['DestinatarioCliente'] = 'cliente@example.test'
        data['CorreoRemitente'] = 'auditoria@example.test'
        data['CorreoAsistenteAuditoria'] = 'asistente@example.test'
        data['CorreoSeniorAuditoria'] = 'senior@example.test'
        response = self.client.post('/encargo', data=dict(data, **{CSRF_FIELD: token}), headers={'Origin': 'http://localhost'})
        self.assertEqual(response.status_code, 302)
        [(job_id, job)] = project.jobs()
        return job_id, job

    def insert_case(self, job):
        record = dict(job, NombreTercero='Tercero de prueba', CorreoContacto='tercero@example.test')
        record['TIPO DE CARTA'] = 'BANCOS'
        with project.db() as db:
            db.execute('insert into registros values (?,?)', (self.case, json.dumps(record)))

    def test_token_por_sesion_y_cookie_protegida(self):
        home = self.client.get('/confirmaciones')
        token = form_token(home.get_data(as_text=True))
        self.assertRegex(token, r'^[0-9a-f]{64}$')
        self.assertEqual(token, form_token(self.client.get('/confirmaciones').get_data(as_text=True)))
        other_session = authenticated_client()
        self.assertNotEqual(token, form_token(other_session.get('/confirmaciones').get_data(as_text=True)))
        cookie = home.headers['Set-Cookie']
        self.assertIn('HttpOnly', cookie)
        self.assertIn('SameSite=Strict', cookie)
        self.assertNotIn(token, cookie)
        self.assertIn('no-store', home.headers['Cache-Control'])
        self.assertEqual(other_session.post('/encargo', data={CSRF_FIELD: token}).status_code, 403)

    def test_formulario_valido_y_carga_multipart_conservan_el_flujo(self):
        token = form_token(self.client.get('/confirmaciones').get_data(as_text=True))
        _, job = self.create_job(token)
        self.assertNotIn(CSRF_FIELD, job)
        self.insert_case(job)
        pdf = b'%PDF-1.4\nDatos ficticios\n%%EOF'
        response = self.client.post(f'/firma/{self.case}', data={CSRF_FIELD: token, 'pdf': (BytesIO(pdf), 'firmada.pdf')})
        self.assertEqual(response.status_code, 302)
        with self.client.get(f'/firmada/{self.case}') as saved:
            self.assertEqual(saved.data, pdf)

    def test_todos_los_formularios_post_visibles_llevan_token_oculto(self):
        token = form_token(self.client.get('/confirmaciones').get_data(as_text=True))
        job_id, job = self.create_job(token)
        self.insert_case(job)
        project.update(self.case, [{'fecha': datetime.datetime.now().isoformat(), 'sender': 'auditoria@example.test'}], '', '', 0)
        urls = ('/confirmaciones', f'/editar/{job_id}', '/seguimiento')
        post_actions = set()
        for url in urls:
            page = self.client.get(url).get_data(as_text=True)
            for method, action, fields in Forms(page).forms:
                if method == 'post':
                    post_actions.add(action or url)
                    self.assertEqual(fields, [{'type': 'hidden', 'name': CSRF_FIELD, 'value': token}])
                else:
                    self.assertEqual(fields, [])
        self.assertEqual(post_actions, {
            '/encargo', '/encargos/importar', '/importar', '/masivos', '/enviar', f'/firma/{self.case}', f'/editar/{job_id}',
            '/acceso/salir', '/sincronizar', f'/respuesta/{self.case}', f'/destinatario/{self.case}',
        })

    def test_todo_post_sin_token_o_con_token_invalido_se_detiene_antes_de_la_vista(self):
        self.client.get('/confirmaciones')
        endpoints = {
            '/encargo': 'encargo', '/encargos/importar': 'importar_encargos', '/importar': 'importar',
            '/masivos': 'masivos', '/enviar': 'enviar',
            '/sincronizar': 'sincronizar', '/editar/ficticio': 'editar', '/eliminar/ficticio': 'eliminar',
            '/destinatario/ficticio': 'correct_recipient', '/borrador/ficticio': 'borrador', '/firma/ficticio': 'firma', '/respuesta/ficticio': 'respuesta',
        }
        blocked_view = Mock(side_effect=AssertionError('La vista protegida no debe ejecutarse'))
        blocked_io = Mock(side_effect=AssertionError('La solicitud no debe acceder a datos locales ni a Outlook'))
        with patch.dict(project.app.view_functions, {view: blocked_view for view in endpoints.values()}), \
             patch.multiple(project, db=blocked_io, send=blocked_io, run_outlook_cycle=blocked_io, archive=blocked_io):
            for url in endpoints:
                for data in ({}, {CSRF_FIELD: 'token-inválido'}):
                    with self.subTest(url=url, data=data):
                        response = self.client.post(url, data=data)
                        self.assertEqual(response.status_code, 403)
                        self.assertIn('Recargue la página', response.get_data(as_text=True))
                        self.assertIn('X-Request-ID', response.headers)
        blocked_view.assert_not_called()
        blocked_io.assert_not_called()

    def test_token_en_url_o_duplicado_no_valida_el_formulario(self):
        token = form_token(self.client.get('/confirmaciones').get_data(as_text=True))
        query = self.client.post('/encargo', query_string={CSRF_FIELD: token})
        duplicated = self.client.post('/encargo', data=MultiDict([(CSRF_FIELD, token), (CSRF_FIELD, token)]))
        self.assertEqual(query.status_code, 403)
        self.assertEqual(duplicated.status_code, 403)

    def test_archivo_multipart_sin_token_valido_no_se_registra(self):
        self.client.get('/confirmaciones')
        blocked_io = Mock(side_effect=AssertionError('La carga rechazada no debe guardar evidencia'))
        with patch.multiple(project, db=blocked_io, archive=blocked_io):
            response = self.client.post(f'/firma/{self.case}', data={
                CSRF_FIELD: 'token-inválido',
                'pdf': (BytesIO(b'%PDF-1.4\nDatos ficticios\n%%EOF'), 'firmada.pdf'),
            })
        self.assertEqual(response.status_code, 403)
        blocked_io.assert_not_called()

    def test_hosts_locales_y_origen_de_la_solicitud(self):
        for base_url in ('http://127.0.0.1:5050', 'http://localhost:5050'):
            with self.subTest(base_url=base_url):
                addressed = project.app.test_client().get('/', base_url=base_url)
                self.assertEqual(addressed.status_code, 302)
                self.assertTrue(addressed.location.endswith('/acceso'))
        token = form_token(self.client.get('/confirmaciones').get_data(as_text=True))
        blocked_io = Mock(side_effect=AssertionError('No debe abrir la base desde un host u origen ajeno'))
        with patch.object(project, 'db', blocked_io):
            self.assertEqual(self.client.get('/', base_url='http://externo.example.test:5050').status_code, 400)
            self.assertEqual(self.client.post('/encargo', base_url='http://externo.example.test:5050', data={CSRF_FIELD: token}).status_code, 400)
            for origin in ('http://externo.example.test', 'http://localhost:5051', 'null'):
                self.assertEqual(self.client.post('/encargo', headers={'Origin': origin}, data={CSRF_FIELD: token}).status_code, 403)
        blocked_io.assert_not_called()

    def test_reinicio_obliga_a_recargar_la_pagina(self):
        token = form_token(self.client.get('/confirmaciones').get_data(as_text=True))
        with patch.dict(project.app.config, SECRET_KEY=secrets.token_bytes(32)):
            self.assertEqual(self.client.post('/encargo', data={CSRF_FIELD: token}).status_code, 403)
            authenticated_client(self.client)
            refreshed_token = form_token(self.client.get('/confirmaciones').get_data(as_text=True))
            self.assertNotEqual(token, refreshed_token)
            self.create_job(refreshed_token)

    def test_telemetria_excluye_token_formulario_y_cookie(self):
        log_path = self.base / 'registro.jsonl'
        handler = LocalLogHandler(log_path)
        self.addCleanup(handler.close)
        with patch.object(project.TELEMETRY, 'handlers', [handler]):
            response = self.client.get('/confirmaciones')
            token = form_token(response.get_data(as_text=True))
            cookie = response.headers['Set-Cookie'].split(';', 1)[0].split('=', 1)[1]
            self.create_job(token)
            self.client.post('/encargo', data={CSRF_FIELD: 'token-de-prueba-rechazado'})
        lines = log_path.read_text(encoding='utf-8')
        for private in (CSRF_FIELD, token, cookie, 'token-de-prueba-rechazado'):
            self.assertNotIn(private, lines)
        self.assertEqual([json.loads(line)['status_code'] for line in lines.splitlines()], [200, 302, 403])
