import datetime
import json
import sqlite3
import sys
import tempfile
import unittest
from contextlib import ExitStack, closing
from io import BytesIO
from pathlib import Path
from types import ModuleType, SimpleNamespace
from unittest.mock import Mock, patch

from openpyxl import load_workbook

import app as project
from browser_security import CSRF_FIELD
from test_browser_security import authenticated_client, form_token


class Collection(list):
    @property
    def Count(self):
        return len(self)

    def Item(self, position):
        return self[position - 1]

    def Restrict(self, query):
        field = 'ReceivedTime' if 'datereceived' in query else 'SentOn'
        start = datetime.datetime.strptime(query.rsplit("'", 2)[1], '%Y-%m-%d %H:%M:%S')
        local_start = start.replace(tzinfo=datetime.timezone.utc).astimezone().replace(tzinfo=None)
        return Collection(item for item in self
                          if (getattr(item, field) or item.CreationTime).replace(tzinfo=None) >= local_start)

    def Sort(self, field, descending):
        self.sort(key=lambda item: getattr(item, field[1:-1]) or item.CreationTime, reverse=descending)


class Properties(dict):
    def GetProperty(self, name):
        return self[name.rsplit('/', 1)[-1]]


class Attachment:
    FileName = 'Confirmación firmada.pdf'

    def __init__(self):
        self.fail = False

    def SaveAsFile(self, path):
        if self.fail:
            raise OSError('Fallo simulado al guardar el adjunto')
        Path(path).write_bytes(b'%PDF-1.4\n%%EOF')


class Mail:
    def __init__(self, entry_id, subject, date, sender, message_class='IPM.Note'):
        self.EntryID = entry_id
        self.Subject = subject
        self.ReceivedTime = self.CreationTime = date.replace(tzinfo=datetime.timezone.utc)
        self.SenderEmailAddress = sender
        self.SenderEmailType = 'SMTP'
        self.SenderName = 'Contacto de prueba'
        self.MessageClass = message_class
        self.Attachments = Collection([Attachment()])
        self.PropertyAccessor = Properties({'0x1035001F': f'<{entry_id}@example.test>'})
        self.save_count = 0

    def SaveAs(self, path, file_type):
        self.save_count += 1
        Path(path).write_bytes(self.Subject.encode())


class OutlookTrackingTests(unittest.TestCase):
    case = 'CIR-FICTICIO'
    contact = 'contacto@example.test'
    account = 'auditoria@example.test'

    def setUp(self):
        resources = ExitStack()
        self.addCleanup(resources.close)
        self.base = Path(resources.enter_context(tempfile.TemporaryDirectory()))
        resources.enter_context(patch.object(project, 'DATA', self.base))
        resources.enter_context(patch('content_security.scan_files'))
        resources.enter_context(patch.object(project, 'OUTLOOK_AVAILABLE', True))
        resources.enter_context(patch.dict(project.app.config, TESTING=True))
        self.client = authenticated_client()
        self.send = resources.enter_context(patch.object(project, 'send'))
        self.sent_on = datetime.datetime.now().replace(microsecond=0) - datetime.timedelta(days=6)
        self.inbox = SimpleNamespace(Items=Collection(), Folders=[], StoreID='store-ficticio')
        folders = {5: SimpleNamespace(Items=Collection()), 6: self.inbox}
        account = SimpleNamespace(SmtpAddress=self.account, DeliveryStore=SimpleNamespace(GetDefaultFolder=folders.__getitem__))
        pythoncom = ModuleType('pythoncom')
        pythoncom.CoInitialize = Mock()
        pythoncom.CoUninitialize = Mock()
        win32com = ModuleType('win32com')
        win32com.client = ModuleType('win32com.client')
        win32com.client.Dispatch = Mock(return_value=SimpleNamespace(Session=SimpleNamespace(Accounts=[account])))
        resources.enter_context(patch.dict(sys.modules, {'pythoncom': pythoncom, 'win32com': win32com, 'win32com.client': win32com.client}))

        self.record = {
            'NombreCompaniaAuditada': 'Empresa de prueba',
            'NitCompaniaAuditada': '0001',
            'FechaCorte': '31/12/2025',
            'TIPO DE CARTA': 'BANCOS',
            'NombreTercero': 'Tercero de prueba',
            'CorreoContacto': ' CONTACTO@EXAMPLE.TEST ',
        }
        self.job = project.key(self.record)
        project.tracking()
        with project.db() as db:
            db.execute('insert into encargos values (?,?)', ('encargo-ficticio', json.dumps(self.record)))
            db.execute('insert into registros values (?,?)', (self.case, json.dumps(self.record)))
        self.outgoing = [{'fecha': self.sent_on.isoformat(), 'sender': self.account, 'evidencia': 'salida.msg'}]
        project.update(self.case, self.outgoing, '', 'Evidencia de envío archivada', 0)
        self.evidence_dir = self.base / 'evidencias' / self.case
        self.evidence_dir.mkdir(parents=True)
        (self.evidence_dir / 'salida.msg').write_bytes(b'correo de salida ficticio')

    def add_mail(self, entry_id, sender, days=1, subject='RE', message_class='IPM.Note'):
        message = Mail(entry_id, f'{subject}: {self.case}', self.sent_on + datetime.timedelta(days=days), sender, message_class)
        self.inbox.Items.append(message)
        return message

    def synchronize(self):
        summary = project.sync_outlook()
        self.assertTrue(summary.endswith('Errores: 0\n'), summary)

    def messages(self):
        return project.received_messages().get(self.case, [])

    def page(self):
        response = self.client.get('/seguimiento', query_string={'cliente': self.job})
        self.assertEqual(response.status_code, 200)
        return response.get_data(as_text=True)

    def assert_evidence(self, message, content):
        with self.client.get(f'/evidencia/{self.case}/{message["evidencia"]}') as response:
            self.assertEqual(response.status_code, 200)
            self.assertEqual(response.data, content)
        self.assertIn(message['evidencia'], self.page())

    def test_remitente_alterno_no_confirma_y_suspende_recordatorio(self):
        mail = self.add_mail('alterno', '  AlterNo@Example.Test  ')
        self.synchronize()

        [message] = self.messages()
        self.assertEqual((message['tipo'], message['remitente']), ('verificar', 'alterno@example.test'))
        self.assertEqual(message['fecha'], mail.ReceivedTime.replace(tzinfo=None).isoformat())
        self.assertEqual(project.tracking()[self.case][1], '')
        self.assertEqual(project.response_meta(), {})
        self.assertIn('Remitente por verificar', self.page())
        self.assertIn('Marcar respondida', self.page())
        self.assert_evidence(message, mail.Subject.encode())
        self.assertEqual(len(list(self.evidence_dir.glob('*.pdf'))), 1)
        self.send.assert_not_called()

    def test_respuesta_del_contacto_resuelve_exchange_y_conserva_ambos_correos(self):
        alternate = self.add_mail('alterno', 'alterno@example.test')
        self.synchronize()
        expected = self.add_mail('contacto', '/o=Example/ou=Exchange/cn=Recipients/cn=contacto', days=2, subject='RE asunto esperado')
        expected.SenderEmailType = 'EX'
        expected.Sender = SimpleNamespace(GetExchangeUser=lambda: SimpleNamespace(PrimarySmtpAddress=' CONTACTO@example.test '))
        self.synchronize()

        messages = self.messages()
        self.assertEqual([(m['tipo'], m['remitente']) for m in messages], [('verificar', 'alterno@example.test'), ('respuesta', self.contact)])
        self.assertEqual(project.tracking()[self.case][1], '')
        page = self.page()
        self.assertIn('Respuesta recibida, pendiente de revisión', page)
        self.assertIn('Remitente por verificar', page)
        self.assertIn(self.contact, page)
        for message, mail in zip(messages, (alternate, expected)):
            self.assert_evidence(message, mail.Subject.encode())
        self.send.assert_not_called()

    def test_exchange_sin_smtp_resuelto_queda_para_verificacion(self):
        mail = self.add_mail('sin-smtp', '/o=Example/ou=Exchange/cn=contacto')
        mail.SenderEmailType = 'EX'
        mail.SenderName = self.contact
        self.synchronize()

        [message] = self.messages()
        self.assertEqual(message['tipo'], 'verificar')
        self.assertEqual(project.tracking()[self.case][1], '')
        self.assert_evidence(message, mail.Subject.encode())
        self.send.assert_not_called()

    def test_exchange_resuelve_smtp_con_propiedad_mapi(self):
        mail = self.add_mail('mapi', '/o=Example/ou=Exchange/cn=contacto')
        mail.SenderEmailType = 'EX'
        mail.Sender = SimpleNamespace(PropertyAccessor=Properties({'0x39FE001E': self.contact}))
        self.synchronize()

        [message] = self.messages()
        self.assertEqual((message['tipo'], message['remitente']), ('respuesta', self.contact))
        self.assertEqual(project.tracking()[self.case][1], '')
        self.send.assert_not_called()

    def test_respuesta_posterior_se_archiva_sin_cambiar_fecha_confirmada(self):
        first = self.add_mail('primera', self.contact)
        self.synchronize()
        confirmed = first.ReceivedTime.date().isoformat()
        token = form_token(self.page())
        response = self.client.post(f'/respuesta/{self.case}', data={'cliente': self.job, 'fecha': confirmed, CSRF_FIELD: token})
        self.assertEqual(response.status_code, 302)
        later = self.add_mail('posterior', self.contact, days=3, subject='RE correo posterior')
        self.synchronize()

        self.assertEqual(project.tracking()[self.case][1], confirmed)
        self.assertEqual(project.response_meta()[self.case], (confirmed, 'Manual', ''))
        [original, subsequent] = self.messages()
        self.assert_evidence(original, first.Subject.encode())
        self.assert_evidence(subsequent, later.Subject.encode())
        self.assertIn('Actualizar fecha', self.page())
        self.assertIn(f'value="{confirmed}"', self.page())
        with self.client.get('/informe', query_string={'cliente': self.job}) as response:
            workbook = load_workbook(BytesIO(response.data), read_only=True)
            history = list(workbook['Historial'].values)
            workbook.close()
        self.assertEqual([row[1] for row in history[1:]].count(project.RECEIVED_LABELS['respuesta']), 2)
        self.send.assert_not_called()

    def test_mismo_mensaje_no_se_duplica_incluso_al_moverlo_de_carpeta(self):
        mail = self.add_mail('estable', self.contact)
        self.synchronize()
        self.synchronize()
        self.inbox.Items.remove(mail)
        mail.EntryID = 'otro-entry-id'
        self.inbox.Folders.append(SimpleNamespace(Items=Collection([mail]), Folders=[], StoreID=self.inbox.StoreID))
        self.synchronize()

        self.assertEqual(len(self.messages()), 1)
        self.assertEqual(mail.save_count, 1)
        self.assertEqual(len(list(self.evidence_dir.glob('*.msg'))), 2)  # Includes the outgoing evidence.
        self.assertEqual(len(list(self.evidence_dir.glob('*.pdf'))), 1)

    def test_entry_id_evita_duplicados_si_mapi_no_devuelve_message_id(self):
        mail = self.add_mail('entry-id', self.contact)
        saved_properties = mail.PropertyAccessor
        mail.PropertyAccessor = Properties()
        self.synchronize()
        mail.PropertyAccessor = saved_properties
        self.synchronize()
        mail.EntryID = 'otro-entry-id'
        self.synchronize()

        self.assertEqual(len(self.messages()), 1)
        self.assertEqual(mail.save_count, 1)

    def test_rebote_se_archiva_y_bloquea_recordatorio(self):
        mail = self.add_mail('rebote', '', subject='Undeliverable', message_class='REPORT.IPM.Note.NDR')
        mail.ReceivedTime = None
        self.synchronize()

        [message] = self.messages()
        self.assertEqual(message['tipo'], 'rebote')
        self.assertIn('Rebote: revisar destinatarios', self.page())
        self.assertEqual(project.tracking()[self.case][1::2], ('', 1))
        self.assert_evidence(message, mail.Subject.encode())
        self.send.assert_not_called()

    def test_ausencia_automatica_se_archiva_y_permite_recordatorio(self):
        mail = self.add_mail('automatico', self.contact, subject='Respuesta automática')
        self.synchronize()

        [message] = self.messages()
        self.assertEqual(message['tipo'], 'automatico')
        self.assertIn('Ausencia automática', self.page())
        self.assertEqual(project.tracking()[self.case][1::2], ('', 0))
        self.assert_evidence(message, mail.Subject.encode())
        self.send.assert_called_once_with(self.case, self.record, reminder=True)

    def test_error_de_archivo_conserva_deteccion_y_permite_reintentar(self):
        mail = self.add_mail('reintento', self.contact)
        mail.Attachments[0].fail = True
        self.assertIn('Fallo simulado al guardar el adjunto', project.sync_outlook())

        [message] = self.messages()
        self.assertEqual(message['evidencia'], '')
        self.assertIn('Evidencia pendiente de archivo', self.page())
        self.assertEqual(list(self.evidence_dir.glob('*.msg')), [self.evidence_dir / 'salida.msg'])
        self.assertEqual(project.tracking()[self.case][1::2], ('', 1))
        self.send.assert_not_called()

        mail.Attachments[0].fail = False
        self.synchronize()
        self.synchronize()
        [message] = self.messages()
        self.assert_evidence(message, mail.Subject.encode())
        self.assertEqual(len(list(self.evidence_dir.glob('*.pdf'))), 1)

    def test_migracion_conserva_estados_y_evidencia_y_elimina_promocion_automatica(self):
        legacy = self.add_mail('anterior', 'alterno@example.test')
        previous_date = legacy.ReceivedTime.replace(tzinfo=None).isoformat()
        old_note = 'Respuesta pendiente de revisión: evidencia pendiente de archivo'
        project.update(self.case, self.outgoing, '', old_note, 1)
        with closing(sqlite3.connect(self.base / 'prueba.sqlite')) as db, db:
            db.execute('create table respuesta_meta(id text primary key, fecha text, origen text, evidencia text)')
            db.execute('insert into respuesta_meta values (?,?,?,?)', (self.case, previous_date, 'Automático', 'anterior.msg'))
            db.execute('create table correos_vistos(id text primary key)')
            db.execute('insert into correos_vistos values (?)', (legacy.EntryID,))
        (self.evidence_dir / 'anterior.msg').write_bytes(b'evidencia anterior ficticia')

        self.synchronize()
        self.synchronize()
        self.assertEqual(self.messages(), [])
        self.assertEqual(project.tracking()[self.case], (self.outgoing, '', old_note, 1))
        self.assertEqual(project.response_meta()[self.case], (previous_date, 'Automático', 'anterior.msg'))
        with self.client.get(f'/evidencia/{self.case}/anterior.msg') as response:
            self.assertEqual(response.status_code, 422)
            self.assertIn('no tiene una verificación vigente', response.text)

        confirmed = previous_date[:10]
        project.update(self.case, self.outgoing, confirmed, 'Estado anterior', 1)
        self.add_mail('nueva', self.contact, days=2)
        self.synchronize()
        self.assertEqual(project.tracking()[self.case], (self.outgoing, confirmed, 'Estado anterior', 1))
        self.assertEqual(project.response_meta()[self.case], (previous_date, 'Automático', 'anterior.msg'))
        self.assertEqual(len(self.messages()), 1)
