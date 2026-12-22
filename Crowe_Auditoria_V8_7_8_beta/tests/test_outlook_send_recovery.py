import datetime
import hashlib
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
from test_browser_security import authenticated_client
from test_outlook_tracking import Collection
from content_security import ContentBlocked


class OutlookAttachment:
    def __init__(self, name, contents):
        self.FileName = name
        self.contents = contents

    def SaveAsFile(self, path):
        Path(path).write_bytes(self.contents)


class OutlookAttachments(Collection):
    def Add(self, path):
        source = Path(path)
        self.append(OutlookAttachment(source.name, source.read_bytes()))


class OutlookMessage:
    def __init__(self, outlook):
        self.outlook = outlook
        self.EntryID = f'outlook-{len(outlook.messages) + 1}'
        self.HTMLBody = ''
        self.Attachments = OutlookAttachments()
        self.Sent = False
        self.archive_calls = 0

    @property
    def Recipients(self):
        return [SimpleNamespace(Type=1, Address=self.To, AddressEntry=None)]

    def Display(self):
        pass

    def Send(self):
        self.outlook.send_calls += 1
        self.SentOn = datetime.datetime.now().replace(microsecond=0)
        if self.outlook.offline:
            self.outlook.outbox.append(self)
        else:
            self.Sent = True
            self.outlook.sent.append(self)

    def SaveAs(self, path, file_type):
        self.archive_calls += 1
        Path(path).write_bytes(self.Subject.encode())


class Outlook:
    def __init__(self, sender):
        self.sent = Collection()
        self.outbox = Collection()
        self.inbox = Collection()
        self.messages = []
        self.send_calls = 0
        self.offline = False
        self.unavailable_folders = set()
        self.sender = sender
        self.Session = SimpleNamespace(Accounts=[SimpleNamespace(SmtpAddress=sender, DeliveryStore=self)])

    def GetDefaultFolder(self, folder):
        if folder in self.unavailable_folders:
            raise OSError('Carpeta no disponible para la simulación')
        return SimpleNamespace(Items={4: self.outbox, 5: self.sent, 6: self.inbox}[folder], Folders=[])

    def CreateItem(self, item_type):
        message = OutlookMessage(self)
        self.messages.append(message)
        return message


class SendRecoveryTests(unittest.TestCase):
    case = 'CIR-ENVIO-PRUEBA'
    sender = 'auditoria@example.test'
    contact = 'tercero@example.test'
    pdf = b'%PDF-1.4\nTexto ficticio\n%%EOF'

    def setUp(self):
        resources = ExitStack()
        self.addCleanup(resources.close)
        self.base = Path(resources.enter_context(tempfile.TemporaryDirectory()))
        self.evidence_dir = self.base / 'evidencias' / self.case
        resources.enter_context(patch.object(project, 'DATA', self.base))
        resources.enter_context(patch('content_security.scan_files'))
        resources.enter_context(patch.object(project, 'OUTLOOK_AVAILABLE', True))
        resources.enter_context(patch.dict(project.app.config, TESTING=True))
        resources.enter_context(patch.object(project.time, 'sleep'))
        resources.enter_context(patch('email_validation.domain_issue', return_value=''))
        self.outlook = Outlook(self.sender)
        pythoncom = ModuleType('pythoncom')
        pythoncom.CoInitialize = Mock()
        pythoncom.CoUninitialize = Mock()
        win32com = ModuleType('win32com')
        win32com.client = ModuleType('win32com.client')
        win32com.client.Dispatch = Mock(return_value=self.outlook)
        modules = {'pythoncom': pythoncom, 'win32com': win32com, 'win32com.client': win32com.client}
        resources.enter_context(patch.dict(sys.modules, modules))
        self.record = {
            'NombreCompaniaAuditada': 'Empresa ficticia',
            'NitCompaniaAuditada': '0001',
            'FechaCorte': '31/12/2025',
            'TIPO DE CARTA': 'BANCOS',
            'NombreTercero': 'Tercero ficticio',
            'CorreoContacto': self.contact,
            'CorreoRemitente': self.sender,
        }
        project.signed_ids()
        with project.db() as db:
            db.execute('insert into encargos values (?,?)', ('encargo-ficticio', json.dumps(self.record)))
            db.execute('insert into registros values (?,?)', (self.case, json.dumps(self.record)))
            db.execute('insert into firmas values (?,?,?)', (self.case, self.pdf, '2025-12-31'))

    def read_attempts(self):
        with project.db() as db:
            db.row_factory = sqlite3.Row
            return [dict(row) for row in db.execute('select * from intentos_envio order by iniciado')]

    def interrupt_after_outlook_send(self, reminder=False):
        with patch.object(project, 'mark_send_submitted', side_effect=SystemExit('Cierre simulado')):
            with self.assertRaises(SystemExit):
                project.send(self.case, self.record, reminder=reminder)
        return self.outlook.messages[-1]

    def add_sent_copy(self, original, pdf=None):
        message = self.outlook.CreateItem(0)
        message.Subject = original.Subject
        message.To = original.To
        message.SentOn = original.SentOn
        message.Sent = True
        message.Attachments.append(OutlookAttachment(self.case + '.pdf', self.pdf if pdf is None else pdf))
        self.outlook.sent.append(message)
        return message

    def assert_blocked(self, note):
        [attempt] = self.read_attempts()
        self.assertNotEqual(attempt['estado'], 'conciliado')
        self.assertIsNone(attempt['evidencia'])
        _, _, current_note, blocked = project.tracking()[self.case]
        self.assertEqual(blocked, 1)
        self.assertIn(note, current_note)
        with authenticated_client().get('/seguimiento') as response:
            self.assertIn(note, response.get_data(as_text=True))
        with self.assertRaisesRegex(ValueError, 'bloqueado'):
            project.send(self.case, self.record)
        self.assertEqual(self.outlook.send_calls, 1)

    def test_corte_despues_de_send_recupera_un_solo_intento_con_evidencia(self):
        message = self.interrupt_after_outlook_send()
        [pending] = self.read_attempts()
        self.assertEqual(pending['estado'], 'pendiente')
        self.assertEqual((pending['cuenta'], pending['destinatario']), (self.sender, self.contact))
        self.assertEqual(pending['pdf_sha256'], hashlib.sha256(self.pdf).hexdigest())
        self.assertEqual(project.tracking()[self.case][0], [])
        self.assert_blocked('pendiente de conciliación')

        first_cycle = project.run_outlook_cycle('automatic')
        second_cycle = project.run_outlook_cycle('manual')
        self.assertEqual(first_cycle['counts']['sent_recovered'], 1)
        self.assertEqual(second_cycle['counts']['sent_recovered'], 0)
        [confirmed] = self.read_attempts()
        self.assertEqual(confirmed['id'], pending['id'])
        self.assertEqual((confirmed['estado'], confirmed['entrada_outlook']), ('conciliado', message.EntryID))
        sent, _, _, blocked = project.tracking()[self.case]
        self.assertEqual(blocked, 0)
        [outgoing] = sent
        self.assertEqual(outgoing['intento'], pending['id'])
        evidence = outgoing['evidencia']
        self.assertEqual(confirmed['evidencia'], evidence)
        self.assertEqual(list(self.evidence_dir.glob('*.msg')), [self.evidence_dir / evidence])
        self.assertEqual(len(list(self.evidence_dir.glob('*.pdf'))), 1)
        with authenticated_client().get(f'/evidencia/{self.case}/{evidence}') as response:
            self.assertEqual(response.status_code, 200)
            self.assertEqual(response.data, message.Subject.encode())
        self.assertEqual(self.outlook.send_calls, 1)

    def test_envio_normal_concilia_sin_agregar_un_segundo_registro(self):
        project.send(self.case, self.record)
        [submitted] = self.read_attempts()
        self.assertEqual(submitted['estado'], 'entregado_outlook')
        self.assertEqual(len(project.tracking()[self.case][0]), 1)
        self.assertEqual(project.run_outlook_cycle('manual')['counts']['sent_archived'], 1)
        [outgoing] = project.tracking()[self.case][0]
        self.assertEqual(outgoing['intento'], submitted['id'])
        self.assertEqual(self.outlook.send_calls, 1)

    def test_bandeja_de_salida_bloquea_aun_si_hay_candidato_en_enviados(self):
        self.outlook.offline = True
        queued = self.interrupt_after_outlook_send()
        self.add_sent_copy(queued)
        project.run_outlook_cycle('automatic')
        self.assert_blocked('Bandeja de salida')
        self.assertFalse(self.evidence_dir.exists())

    def test_al_salir_de_bandeja_de_salida_se_concilia_sin_enviar_de_nuevo(self):
        self.outlook.offline = True
        queued = self.interrupt_after_outlook_send()
        project.run_outlook_cycle('automatic')
        self.assert_blocked('Bandeja de salida')

        self.outlook.outbox.remove(queued)
        queued.Sent = True
        self.outlook.sent.append(queued)
        self.assertEqual(project.run_outlook_cycle('automatic')['counts']['sent_recovered'], 1)
        [confirmed] = self.read_attempts()
        self.assertEqual(confirmed['estado'], 'conciliado')
        self.assertEqual(self.outlook.send_calls, 1)

    def test_varias_coincidencias_conservan_bloqueo(self):
        sent = self.interrupt_after_outlook_send()
        self.add_sent_copy(sent)
        project.run_outlook_cycle('automatic')
        self.assert_blocked('varias coincidencias')
        self.assertFalse(self.evidence_dir.exists())

    def test_pdf_distinto_con_mismo_nombre_no_usa_la_recuperacion_anterior(self):
        sent = self.interrupt_after_outlook_send()
        sent.Attachments[0].contents = b'%PDF-1.4\nOtro archivo\n%%EOF'
        project.run_outlook_cycle('automatic')
        self.assert_blocked('sin coincidencia verificable')
        self.assertFalse(self.evidence_dir.exists())

    def test_destinatario_distinto_conserva_bloqueo(self):
        sent = self.interrupt_after_outlook_send()
        sent.To = 'distinto@example.test'
        project.run_outlook_cycle('automatic')
        self.assert_blocked('sin coincidencia verificable')

    def test_coincidencia_fuera_de_ventana_conserva_bloqueo(self):
        sent = self.interrupt_after_outlook_send()
        sent.SentOn += project.ATTEMPT_WINDOW + datetime.timedelta(seconds=1)
        project.run_outlook_cycle('automatic')
        self.assert_blocked('sin coincidencia verificable')

    def test_fallo_de_busqueda_conserva_bloqueo_aunque_haya_correo_enviado(self):
        self.interrupt_after_outlook_send()
        self.outlook.unavailable_folders.add(4)
        result = project.run_outlook_cycle('automatic')
        self.assertEqual(result['errors']['send_reconciliation'], 1)
        self.assert_blocked('no se pudo verificar Outlook')

    def test_corte_al_conciliar_un_recordatorio_preserva_el_envio_anterior(self):
        previous = {
            'fecha': (datetime.datetime.now() - datetime.timedelta(days=5)).isoformat(timespec='seconds'),
            'sender': self.sender,
            'evidencia': 'evidencia_existente.msg',
        }
        project.tracking()
        project.update(self.case, [previous], '', '', 0)
        self.interrupt_after_outlook_send(reminder=True)
        project.run_outlook_cycle('automatic')
        first, reminder = project.tracking()[self.case][0]
        self.assertEqual(first, previous)
        self.assertIn('evidencia', reminder)
        self.assertEqual(self.outlook.send_calls, 1)

    def test_error_sqlite_despues_de_archivar_permite_reusar_la_evidencia(self):
        message = self.interrupt_after_outlook_send()
        with patch.object(project, 'write_tracking', side_effect=sqlite3.OperationalError('Fallo de escritura simulado')):
            result = project.run_outlook_cycle('automatic')
        self.assertEqual(result['errors']['send_reconciliation'], 1)
        self.assert_blocked('no se pudo verificar Outlook')
        [pending] = self.read_attempts()
        self.assertEqual(pending['entrada_outlook'], message.EntryID)
        self.assertEqual(len(list(self.evidence_dir.glob('*.msg'))), 1)

        project.run_outlook_cycle('automatic')
        [confirmed] = self.read_attempts()
        self.assertEqual(confirmed['estado'], 'conciliado')
        self.assertEqual(len(list(self.evidence_dir.glob('*.msg'))), 1)
        self.assertEqual(message.archive_calls, 1)
        self.assertEqual(self.outlook.send_calls, 1)

    def test_antivirus_bloquea_pdf_antes_de_abrir_outlook(self):
        with patch('content_security.scan_files', side_effect=ContentBlocked('Archivo bloqueado')):
            with self.assertRaises(ContentBlocked):
                project.send(self.case, self.record)
        self.assertEqual(self.outlook.messages, [])
        self.assertEqual(self.outlook.send_calls, 0)

    def test_enlace_no_autorizado_en_firma_impide_enviar(self):
        def display(message):
            message.HTMLBody = '<a href="https://externo.example.test/">Destino ficticio</a>'

        with patch.object(OutlookMessage, 'Display', display), \
             patch.dict('os.environ', {'CROWE_TRUSTED_LINK_HOSTS': ''}):
            with self.assertRaises(ContentBlocked):
                project.send(self.case, self.record)
        self.assertEqual(self.outlook.send_calls, 0)
        with project.db() as db:
            project.ensure_send_attempts(db)
        self.assertEqual(self.read_attempts(), [])

    def test_fallo_al_crear_intento_impide_llamar_a_send(self):
        with patch.object(project, 'begin_send_attempt', side_effect=sqlite3.OperationalError('No se pudo guardar')):
            with self.assertRaises(sqlite3.OperationalError):
                project.send(self.case, self.record)
        self.assertEqual(self.outlook.send_calls, 0)

    def test_borrador_enviado_desde_outlook_conserva_recuperacion_anterior(self):
        project.send(self.case, self.record, draft=True)
        draft = self.outlook.messages[-1]
        draft.Send()
        self.assertEqual(project.run_outlook_cycle('automatic')['counts']['sent_recovered'], 1)
        self.assertEqual(self.read_attempts(), [])
        [outgoing] = project.tracking()[self.case][0]
        self.assertIn('evidencia', outgoing)
        self.assertEqual(self.outlook.send_calls, 1)
