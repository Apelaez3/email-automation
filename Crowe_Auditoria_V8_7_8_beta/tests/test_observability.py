import datetime
import json
import sqlite3
import sys
import tempfile
import unittest
from contextlib import ExitStack
from pathlib import Path
from types import ModuleType, SimpleNamespace
from unittest.mock import Mock, patch

import app as project
from browser_security import CSRF_FIELD
from observability import LOG_BACKUPS, LocalLogHandler
from test_browser_security import authenticated_client, form_token


class LocalObservabilityTests(unittest.TestCase):
    secret = 'CIR-DATO-PRIVADO contacto@example.test NombrePrivado informe_secreto.msg AsuntoPrivado'
    now = datetime.datetime(2026, 12, 10, 15, tzinfo=datetime.timezone.utc)

    def setUp(self):
        resources = ExitStack()
        self.addCleanup(resources.close)
        self.directory = Path(resources.enter_context(tempfile.TemporaryDirectory()))
        self.log_path = self.directory / 'telemetria.jsonl'
        self.handler = LocalLogHandler(self.log_path)
        resources.callback(self.handler.close)
        resources.enter_context(patch.object(project.TELEMETRY, 'handlers', [self.handler]))
        resources.enter_context(patch.object(project, 'DATA', self.directory))
        resources.enter_context(patch.object(project, 'OUTLOOK_AVAILABLE', True))
        resources.enter_context(patch.object(project, 'OBSERVATION_STARTED_AT', self.now))
        resources.enter_context(patch.dict(project.app.config, TESTING=True, PROPAGATE_EXCEPTIONS=False))
        self.client = authenticated_client()

    def logs(self):
        return [json.loads(line) for line in self.log_path.read_text(encoding='utf-8').splitlines()]

    def post_sync(self):
        page = self.client.get('/confirmaciones').get_data(as_text=True)
        return self.client.post('/sincronizar', data={CSRF_FIELD: form_token(page)})

    def cycles(self):
        with project.db() as connection:
            connection.row_factory = sqlite3.Row
            rows = [dict(row) for row in connection.execute('select * from outlook_sync_cycles order by id')]
        return rows

    def assert_no_secrets(self, output):
        for secret in self.secret.split():
            self.assertNotIn(secret, output)

    def test_http_request_ids_route_templates_and_private_inputs(self):
        self.client.set_cookie('session', 'cookie-privada')
        response = self.client.get(
            '/evidencia/CIR-DATO-PRIVADO/informe_secreto.msg?correo=contacto@example.test',
            headers={'Authorization': 'Bearer token-privado', 'X-Request-ID': 'id-de-cliente'},
            data={'nombre': 'NombrePrivado', 'asunto': 'AsuntoPrivado'},
        )
        missing = self.client.get('/CIR-DATO-PRIVADO?nombre=NombrePrivado')
        static = self.client.get('/static/informe_secreto.msg')

        self.assertEqual(response.status_code, 404)
        request_id = response.headers['X-Request-ID']
        self.assertRegex(request_id, r'^[0-9a-f]{32}$')
        self.assertNotEqual(request_id, missing.headers['X-Request-ID'])
        self.assertRegex(static.headers['X-Request-ID'], r'^[0-9a-f]{32}$')
        matched, unmatched = self.logs()
        self.assertEqual((matched['event'], matched['route'], matched['method'], matched['status_code']),
                         ('http.request.completed', '/evidencia/<id>/<name>', 'GET', 404))
        self.assertEqual((matched['request_id'], matched['level'], matched['error_type']), (request_id, 'WARNING', 'client_error'))
        version = Path(project.__file__).with_name('VERSION').read_text(encoding='ascii').strip()
        self.assertEqual((matched['service'], matched['version'], matched['environment']), ('circularizaciones', version, 'local'))
        self.assertIn('Versión ' + version, self.client.get('/confirmaciones').get_data(as_text=True))
        self.assertGreaterEqual(matched['duration_ms'], 0)
        self.assertIsNotNone(datetime.datetime.fromisoformat(matched['timestamp']).tzinfo)
        self.assertEqual(unmatched['route'], '<sin_ruta>')
        content = self.log_path.read_text(encoding='utf-8')
        self.assert_no_secrets(content)
        for value in ('cookie-privada', 'token-privado', 'id-de-cliente'):
            self.assertNotIn(value, content)

    def test_http_500_registra_tipo_sin_traceback_ni_excepcion(self):
        endpoint = Mock(side_effect=OSError(self.secret))
        with patch.dict(project.app.view_functions, {'evidence_file': endpoint}):
            response = self.client.get('/evidencia/CIR-DATO-PRIVADO/informe_secreto.msg')

        self.assertEqual(response.status_code, 500)
        [record] = self.logs()
        self.assertEqual((record['status_code'], record['level'], record['error_type']), (500, 'ERROR', 'filesystem'))
        self.assertEqual(record['request_id'], response.headers['X-Request-ID'])
        self.assert_no_secrets(self.log_path.read_text(encoding='utf-8'))

    def test_rotacion_limita_archivos_y_conserva_formato_json(self):
        self.handler.maxBytes = 500
        for _ in range(LOG_BACKUPS + 5):
            self.client.get('/ruta-inexistente')

        paths = list(self.directory.glob('telemetria.jsonl*'))
        self.assertEqual(len(paths), LOG_BACKUPS + 1)
        for path in paths:
            for line in path.read_text(encoding='utf-8').splitlines():
                self.assertEqual(json.loads(line)['event'], 'http.request.completed')

    def test_ciclo_manual_exitoso_persiste_conteos_y_correlacion_http(self):
        def succeed(diagnostics, *, full_scan):
            self.assertTrue(full_scan)
            diagnostics.counts['received_scanned'] = 5
            diagnostics.counts['received_archived'] = 2

        with patch.object(project, 'sync_outlook', side_effect=succeed):
            response = self.post_sync()

        self.assertEqual(response.status_code, 200)
        self.assertIn('Éxito', response.get_data(as_text=True))
        [row] = self.cycles()
        self.assertEqual((row['outcome'], row['mode'], row['error_count']), ('success', 'manual', 0))
        self.assertEqual(json.loads(row['counts'])['received_archived'], 2)
        self.assertLessEqual(row['started_at'], row['finished_at'])
        self.assertGreaterEqual(row['duration_ms'], 0)
        form_http, started, ended, http = self.logs()
        self.assertEqual(form_http['route'], '/confirmaciones')
        self.assertEqual([record['event'] for record in (started, ended, http)],
                         ['outlook.sync.started', 'outlook.sync.completed', 'http.request.completed'])
        self.assertEqual(started['cycle_id'], row['cycle_id'])
        self.assertEqual(ended['cycle_id'], row['cycle_id'])
        self.assertEqual(ended['request_id'], response.headers['X-Request-ID'])
        self.assertEqual(started['request_id'], ended['request_id'])

    def test_ciclo_fallido_persiste_y_se_muestra_sin_perder_el_ultimo_exito(self):
        with patch.object(project, 'utc_now', return_value=self.now), patch.object(project, 'sync_outlook'):
            project.run_outlook_cycle('automatic')
        later = self.now + datetime.timedelta(minutes=3)
        with patch.object(project, 'utc_now', return_value=later), patch.object(project, 'sync_outlook', side_effect=OSError(self.secret)):
            response = self.post_sync()

        page = response.get_data(as_text=True)
        self.assertIn('Fallo', page)
        self.assertIn('acceso a archivos', page)
        self.assertIn('Último éxito hace 3 min', page)
        self.assert_no_secrets(page)
        success, failure = self.cycles()
        self.assertEqual(success['outcome'], 'success')
        self.assertEqual((failure['outcome'], failure['error_type'], failure['error_count']), ('failure', 'filesystem', 1))
        self.assertEqual(json.loads(failure['errors']), {'sync': 1})
        self.assert_no_secrets(str(failure))
        self.assert_no_secrets(self.log_path.read_text(encoding='utf-8'))

    def test_trabajador_persiste_ciclo_parcial_con_outlook_simulado(self):
        record = dict(NombreCompaniaAuditada='Empresa de prueba', NitCompaniaAuditada='0001',
                      FechaCorte='31/12/2025', CorreoRemitente='contacto@example.test')
        with project.db() as db:
            db.execute('insert into registros values (?,?)', ('CIR-PRUEBA', json.dumps(record)))
        store = SimpleNamespace(GetDefaultFolder=Mock(side_effect=OSError(self.secret)))
        account = SimpleNamespace(SmtpAddress='contacto@example.test', DeliveryStore=store)
        session = SimpleNamespace(Accounts=[account])
        pythoncom = ModuleType('pythoncom')
        pythoncom.CoInitialize = Mock()
        pythoncom.CoUninitialize = Mock()
        win32com = ModuleType('win32com')
        win32com.client = ModuleType('win32com.client')
        win32com.client.Dispatch = Mock(return_value=SimpleNamespace(Session=session))
        modules = {'pythoncom': pythoncom, 'win32com': win32com, 'win32com.client': win32com.client}
        with patch.dict(sys.modules, modules), patch.object(project.time, 'sleep', side_effect=StopIteration) as sleep:
            with self.assertRaises(StopIteration):
                project.worker()

        sleep.assert_called_once_with(project.SYNC_INTERVAL_SECONDS)
        [partial] = self.cycles()
        self.assertEqual((partial['outcome'], partial['mode'], partial['error_count']), ('partial', 'automatic', 1))
        self.assertEqual(json.loads(partial['errors']), {'sent_folder': 1})
        self.assert_no_secrets(str(partial))
        started, error, completed = self.logs()
        self.assertEqual(error['event'], 'outlook.sync.item_error')
        self.assertEqual((completed['outcome'], completed['level']), ('partial', 'WARNING'))
        self.assertNotIn('request_id', completed)
        self.assert_no_secrets(self.log_path.read_text(encoding='utf-8'))
        page = self.client.get('/seguimiento').get_data(as_text=True)
        self.assertIn('Parcial', page)
        self.assertIn('Acceso a elementos enviados (1)', page)

    def test_aviso_obsoleto_aparece_despues_de_dos_intervalos(self):
        with patch.object(project, 'utc_now', return_value=self.now), patch.object(project, 'sync_outlook'):
            project.run_outlook_cycle('automatic')
        threshold = self.now + datetime.timedelta(seconds=2 * project.SYNC_INTERVAL_SECONDS)
        with patch.object(project, 'utc_now', return_value=threshold):
            page = self.client.get('/seguimiento').get_data(as_text=True)
        self.assertNotIn('Sincronización obsoleta', page)
        with patch.object(project, 'utc_now', return_value=threshold + datetime.timedelta(seconds=1)):
            page = self.client.get('/seguimiento').get_data(as_text=True)
        self.assertIn('Sincronización obsoleta', page)
        self.assertIn('Último éxito hace 10 min 1 s', page)

    def test_aviso_obsoleto_si_nunca_hubo_exito(self):
        with patch.object(project, 'utc_now', return_value=self.now):
            page = self.client.get('/seguimiento').get_data(as_text=True)
        self.assertIn('Aún no hay sincronizaciones exitosas', page)
        self.assertNotIn('Sincronización obsoleta', page)
        with patch.object(project, 'utc_now', return_value=self.now + datetime.timedelta(minutes=11)):
            page = self.client.get('/seguimiento').get_data(as_text=True)
        self.assertIn('Sincronización obsoleta', page)

    def test_sin_outlook_no_muestra_obsolescencia_aunque_haya_un_ciclo_antiguo(self):
        with patch.object(project, 'utc_now', return_value=self.now), patch.object(project, 'sync_outlook'):
            project.run_outlook_cycle('automatic')
        with patch.object(project, 'OUTLOOK_AVAILABLE', False), patch.object(project, 'utc_now', return_value=self.now + datetime.timedelta(days=1)):
            page = self.client.get('/seguimiento').get_data(as_text=True)
        self.assertIn('La sincronización de Outlook no está disponible en esta plataforma.', page)
        self.assertNotIn('Sincronización obsoleta', page)

    def test_fallo_al_persistir_muestra_resultado_y_registra_solo_tipo_de_error(self):
        with patch.object(project, 'sync_outlook', side_effect=RuntimeError(self.secret)), \
             patch.object(project, 'save_sync_cycle', side_effect=sqlite3.OperationalError(self.secret)):
            page = self.post_sync().get_data(as_text=True)

        self.assertIn('Fallo', page)
        self.assertIn('No se pudo guardar o leer el historial', page)
        persistence = next(record for record in self.logs() if record['event'] == 'outlook.sync.persistence_failed')
        self.assertEqual(persistence['error_type'], 'sqlite')
        self.assert_no_secrets(self.log_path.read_text(encoding='utf-8'))
