import datetime
import json
import sys
import tempfile
import unittest
from concurrent.futures import ThreadPoolExecutor
from contextlib import ExitStack, closing
from io import BytesIO
from pathlib import Path
from threading import Barrier
from types import ModuleType
from unittest.mock import Mock, patch
from zipfile import ZipFile

from lxml import etree
from openpyxl import Workbook, load_workbook
from werkzeug.http import parse_options_header

import app as project
from browser_security import CSRF_FIELD
from test_browser_security import authenticated_client, form_token
from test_outlook_send_recovery import Outlook
from test_outlook_tracking import Mail as ReceivedMail


class CircularizationIdTests(unittest.TestCase):
    def setUp(self):
        resources = ExitStack()
        self.addCleanup(resources.close)
        self.base = Path(resources.enter_context(tempfile.TemporaryDirectory()))
        resources.enter_context(patch.object(project, 'DATA', self.base))
        resources.enter_context(patch('content_security.scan_files'))
        resources.enter_context(patch.dict(project.app.config, TESTING=True))
        resources.enter_context(patch('email_validation.domain_issue', return_value=''))
        self.client = authenticated_client()
        self.token = form_token(self.client.get('/confirmaciones').get_data(as_text=True))

    def job_fields(self, code='SMR', cutoff='2026-12-31', name='Empresa de prueba', nit='0001', emission=None):
        data = {field: cutoff if field.startswith('Fecha') else 'Dato de prueba' for field in project.COMMON}
        data.update(SiglaCompaniaAuditada=code, NombreCompaniaAuditada=name, NitCompaniaAuditada=nit,
                    PeriodoAuditado='2025', DestinatarioCliente='firma@example.test', CorreoRemitente='auditoria@example.test',
                    CorreoAsistenteAuditoria='asistente@example.test', CorreoSeniorAuditoria='senior@example.test',
                    FechaEmision=emission or cutoff)
        return data

    def create_job(self, **fields):
        data = self.job_fields(**fields)
        response = self.client.post('/encargo', data=dict(data, **{CSRF_FIELD: self.token}))
        self.assertEqual(response.status_code, 302)
        return next((job_id, job) for job_id, job in project.jobs()
                    if job['NitCompaniaAuditada'] == data['NitCompaniaAuditada']
                    and job['FechaCorte'] == '/'.join(reversed(data['FechaCorte'].split('-'))))

    def workbook(self, rows, include_id=True):
        book = Workbook()
        sheet = book.active
        sheet.title = 'Terceros'
        headers = project.THIRD if include_id else project.THIRD[1:]
        sheet.append(headers)
        for kind, name, identifier in rows:
            data = {'TIPO DE CARTA': kind, 'NombreTercero': name, 'CorreoContacto': 'tercero@example.test',
                    'NombreContacto': 'Persona ficticia', 'CargoContacto': 'Administración', 'DireccionTercero': 'Dirección de prueba',
                    'CiudadTercero': 'Medellín', 'TelefonoTercero': '0000000', '_IdCircularizacion': identifier}
            sheet.append([data[field] for field in headers])
        result = BytesIO()
        book.save(result)
        book.close()
        result.seek(0)
        return result

    def import_rows(self, job_id, rows, include_id=True, client=None, token=None):
        return (client or self.client).post('/importar', data={
            'encargo': job_id, CSRF_FIELD: token or self.token,
            'excel': (self.workbook(rows, include_id), 'Terceros.xlsx'),
        })

    def ids(self):
        return {identifier for identifier, _ in project.records()}

    def test_sigla_y_mes_de_corte_generan_distintas_series_por_tipo(self):
        job_id, job = self.create_job(code=' smr ')
        self.assertEqual(job['SiglaCompaniaAuditada'], 'SMR')
        types = {'PROVEEDORES': 'CXP', 'CLIENTES': 'CXC', 'BANCOS': 'BAN', 'ABOGADOS': 'ABO',
                 'INVERSIONES': 'INV', 'SEGUROS': 'SEG', 'VINCULADOS': 'VIN'}
        response = self.import_rows(job_id, [(kind, f'Tercero {kind}', '') for kind in types], include_id=False)
        self.assertEqual(response.status_code, 302)
        self.assertEqual(self.ids(), {f'{code}-SMR-202612-001' for code in types.values()})
        response = self.import_rows(job_id, [('PROVEEDORES', 'Proveedor siguiente', '')])
        self.assertEqual(response.status_code, 302)
        self.assertIn('CXP-SMR-202612-002', self.ids())

    def test_encargos_con_misma_sigla_y_mes_comparten_serie(self):
        first, _ = self.create_job()
        second, _ = self.create_job(cutoff='2026-12-15', name='Otra empresa', nit='0002')
        other_month, _ = self.create_job(cutoff='2026-11-30')
        other_code, _ = self.create_job(code='CON', name='Empresa distinta', nit='0003')
        for job_id in (first, second, other_month, other_code):
            self.assertEqual(self.import_rows(job_id, [('BANCOS', 'Banco ficticio', '')]).status_code, 302)
        self.assertEqual(self.ids(), {'BAN-SMR-202612-001', 'BAN-SMR-202612-002', 'BAN-SMR-202611-001', 'BAN-CON-202612-001'})

    def test_ids_explicitos_se_reservan_antes_de_asignar_automaticos(self):
        job_id, _ = self.create_job()
        response = self.import_rows(job_id, [('PROVEEDORES', 'Proveedor automático', ''),
                                            ('PROVEEDORES', 'Proveedor manual', 'cxp-smr-202612-005')])
        self.assertEqual(response.status_code, 302)
        self.assertEqual(self.ids(), {'CXP-SMR-202612-005', 'CXP-SMR-202612-006'})

    def test_duplicado_entre_encargos_rechaza_el_lote_y_no_reserva_ids(self):
        first, _ = self.create_job()
        second, _ = self.create_job(code='CON', name='Otra empresa', nit='0002')
        self.assertEqual(self.import_rows(first, [('BANCOS', 'Banco legado', 'CIR-ANTERIOR')]).status_code, 302)
        response = self.import_rows(second, [('BANCOS', 'Banco nuevo', 'BAN-CON-202612-009'),
                                            ('BANCOS', 'Banco duplicado', 'cir-anterior')])
        self.assertIn('ID duplicado o reservado', response.get_data(as_text=True))
        self.assertEqual(self.ids(), {'CIR-ANTERIOR'})
        self.assertEqual(self.import_rows(second, [('BANCOS', 'Banco válido', '')]).status_code, 302)
        self.assertIn('BAN-CON-202612-001', self.ids())

    def test_al_borrar_un_registro_su_id_no_se_reutiliza(self):
        job_id, _ = self.create_job()
        self.assertEqual(self.import_rows(job_id, [('BANCOS', 'Banco retirado', '')]).status_code, 302)
        with project.db() as connection:
            connection.execute('delete from registros where id=?', ('BAN-SMR-202612-001',))
        response = self.import_rows(job_id, [('BANCOS', 'Banco con ID anterior', 'BAN-SMR-202612-001')])
        self.assertIn('ID duplicado o reservado', response.get_data(as_text=True))
        self.assertEqual(self.import_rows(job_id, [('BANCOS', 'Banco siguiente', '')]).status_code, 302)
        self.assertEqual(self.ids(), {'BAN-SMR-202612-002'})

    def test_migracion_reserva_ids_anteriores_que_solo_figuran_en_seguimiento(self):
        job_id, _ = self.create_job()
        project.tracking()
        project.update('BAN-SMR-202612-017', [], '', 'Dato de prueba anterior', 0)
        self.assertEqual(self.import_rows(job_id, [('BANCOS', 'Banco nuevo', '')]).status_code, 302)
        self.assertEqual(self.ids(), {'BAN-SMR-202612-018'})

    def test_encargo_legado_admite_agregar_sigla_sin_cambiar_id_o_pdf(self):
        job_id, job = self.create_job()
        fields = self.job_fields()
        with project.db() as connection:
            del job['SiglaCompaniaAuditada']
            connection.execute('update encargos set datos=? where id=?', (json.dumps(job), job_id))
        response = self.import_rows(job_id, [('PROVEEDORES', 'Proveedor automático', '')])
        self.assertIn('Complete la sigla en Editar encargo', response.get_data(as_text=True))
        self.assertEqual(self.import_rows(job_id, [('PROVEEDORES', 'Proveedor legado', 'CIR-LEGADO')]).status_code, 302)
        pdf = b'%PDF-1.4\nPDF legado ficticio\n%%EOF'
        upload = self.client.post('/firma/CIR-LEGADO', data={CSRF_FIELD: self.token, 'pdf': (BytesIO(pdf), 'CIR-LEGADO.pdf')})
        self.assertEqual(upload.status_code, 302)
        edited = self.client.post(f'/editar/{job_id}', data=dict(fields, **{CSRF_FIELD: self.token}))
        self.assertEqual(edited.status_code, 302)
        self.assertEqual(self.import_rows(job_id, [('PROVEEDORES', 'Proveedor automático', '')]).status_code, 302)
        self.assertEqual(self.ids(), {'CIR-LEGADO', 'CXP-SMR-202612-001'})
        with self.client.get('/firmada/CIR-LEGADO') as saved:
            self.assertEqual(saved.data, pdf)

    def test_importaciones_concurrentes_asignan_consecutivos_distintos(self):
        job_id, _ = self.create_job()
        barrier = Barrier(2, timeout=8)

        def upload(name):
            client = authenticated_client()
            token = form_token(client.get('/confirmaciones').get_data(as_text=True))
            barrier.wait()
            return self.import_rows(job_id, [('BANCOS', name, '')], client=client, token=token).status_code

        with ThreadPoolExecutor(max_workers=2) as executor:
            self.assertEqual(list(executor.map(upload, ['Banco 1', 'Banco 2'])), [302, 302])
        self.assertEqual(self.ids(), {'BAN-SMR-202612-001', 'BAN-SMR-202612-002'})

    def test_id_se_usa_en_nombre_word_pdf_asunto_e_informes(self):
        job_id, job = self.create_job(cutoff='2026-11-30', emission='2026-12-11')
        self.assertEqual(self.import_rows(job_id, [('ABOGADOS', 'Pérez & Asociados', '')]).status_code, 302)
        case_id = 'ABO-SMR-202611-001'
        filename = f'Pérez_Asociados_{case_id}.docx'
        with self.client.get(f'/carta/{case_id}') as letter:
            self.assertEqual(letter.status_code, 200)
            _, disposition = parse_options_header(letter.headers['Content-Disposition'])
            self.assertEqual(disposition['filename'], filename)
            individual = letter.data
            with ZipFile(BytesIO(letter.data)) as docx:
                for name in docx.namelist():
                    if name.startswith(('word/document.xml', 'word/header', 'word/footer')) and name.endswith('.xml'):
                        document = etree.fromstring(docx.read(name))
                        content = ''.join(document.xpath('//w:t/text()', namespaces=project.NS))
                        self.assertNotIn(case_id, content)
                        self.assertNotIn('ID de circularización', content)
                        if name == 'word/document.xml':
                            self.assertIn('11 de diciembre de 2026', content)
        with self.client.get('/lote', query_string={'cliente': project.key(job)}) as lote:
            self.assertEqual(lote.status_code, 200)
            with ZipFile(BytesIO(lote.data)) as archive:
                self.assertEqual(archive.namelist(), [f'ABOGADOS_{filename}'])
                self.assertEqual(archive.read(f'ABOGADOS_{filename}'), individual)

        pdf = b'%PDF-1.4\nPDF ficticio\n%%EOF'
        response = self.client.post('/masivos', data={CSRF_FIELD: self.token, 'cliente': project.key(job),
                                                       'pdfs': (BytesIO(pdf), Path(filename).with_suffix('.pdf').name)})
        self.assertIn('PDF cargados correctamente: 1', response.get_data(as_text=True))
        with self.client.get(f'/firmada/{case_id}') as saved:
            self.assertEqual(saved.data, pdf)

        outlook = Outlook(job['CorreoRemitente'])
        pythoncom = ModuleType('pythoncom')
        pythoncom.CoInitialize = Mock()
        pythoncom.CoUninitialize = Mock()
        win32com = ModuleType('win32com')
        win32com.client = ModuleType('win32com.client')
        win32com.client.Dispatch = Mock(return_value=outlook)
        modules = {'pythoncom': pythoncom, 'win32com': win32com, 'win32com.client': win32com.client}
        with patch.dict(sys.modules, modules), patch.object(project, 'OUTLOOK_AVAILABLE', True), patch.object(project.time, 'sleep'):
            sent = self.client.post('/enviar', data={CSRF_FIELD: self.token, 'cliente': project.key(job), 'ids': case_id})
            now = datetime.datetime.now().replace(microsecond=0)
            outlook.inbox.append(ReceivedMail('id-distinto', f'RE: {case_id}1', now, 'tercero@example.test'))
            outlook.inbox.append(ReceivedMail('id-correcto', f'RE: {case_id}', now, 'tercero@example.test'))
            cycle = project.run_outlook_cycle('manual')
        self.assertIn('entregado a Outlook', sent.get_data(as_text=True))
        [message] = outlook.sent
        self.assertEqual(message.Subject.split(' | ')[0], case_id)
        self.assertEqual(message.Attachments[0].FileName, case_id + '.pdf')
        self.assertEqual(cycle['counts']['received_archived'], 1)
        self.assertEqual(project.received_messages()[case_id][0]['tipo'], 'respuesta')

        for url, sheet_name, column in (('/informe', 'Seguimiento', 1), ('/consolidado', 'BD', project.HEAD.index('_IdCircularizacion'))):
            with self.client.get(url, query_string={'cliente': project.key(job)}) as report:
                with closing(load_workbook(BytesIO(report.data))) as workbook:
                    self.assertEqual(workbook[sheet_name].cell(2, column + 1).value, case_id)
