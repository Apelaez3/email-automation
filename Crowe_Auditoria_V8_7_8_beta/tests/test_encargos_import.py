import datetime
import tempfile
import unittest
from contextlib import ExitStack, closing
from io import BytesIO
from pathlib import Path
from unittest.mock import patch

from openpyxl import load_workbook

import app as project
from browser_security import CSRF_FIELD
from test_browser_security import authenticated_client, form_token


class EncargosImportTests(unittest.TestCase):
    def setUp(self):
        resources = ExitStack()
        self.addCleanup(resources.close)
        base = Path(resources.enter_context(tempfile.TemporaryDirectory()))
        resources.enter_context(patch.object(project, 'DATA', base))
        resources.enter_context(patch('content_security.scan_files'))
        resources.enter_context(patch.dict(project.app.config, TESTING=True))
        self.client = authenticated_client()
        self.token = form_token(self.client.get('/confirmaciones').get_data(as_text=True))

    def job(self, name='Empresa de prueba', nit='000123', cutoff='2026-11-30'):
        values = {field: 'Dato de prueba' for field in project.COMMON}
        values.update(NombreCompaniaAuditada=name, NitCompaniaAuditada=nit, SiglaCompaniaAuditada=' ela ',
                      DestinatarioCliente='firma@example.test', CorreoAsistenteAuditoria='asistente@example.test',
                      CorreoSeniorAuditoria='senior@example.test', CorreoRemitente='auditoria@example.test',
                      FechaCorte=cutoff, FechaIniciodeCorte='01/01/2026', FechaFinaldecorte='30/11/2026',
                      PeriodoAuditado=2026, FechaEmision='11/12/2026', FechaLimiteRespuesta='31/12/2026')
        return values

    def excel(self, *jobs, change_sheet=None):
        with self.client.get('/encargos/plantilla') as response:
            self.assertEqual(response.status_code, 200)
            self.assertIn('Encargos.xlsx', response.headers['Content-Disposition'])
            template = response.data
        with closing(load_workbook(BytesIO(template))) as workbook:
            sheet = workbook['Encargos']
            for row_number, job in enumerate(jobs, 2):
                for column, field in enumerate(project.COMMON, 1):
                    sheet.cell(row_number, column).value = job.get(field)
            if change_sheet:
                change_sheet(sheet)
            result = BytesIO()
            workbook.save(result)
        result.seek(0)
        return result

    def upload(self, excel, follow_redirects=False):
        return self.client.post('/encargos/importar', data={
            CSRF_FIELD: self.token, 'excel': (excel, 'Encargos.xlsx'),
        }, follow_redirects=follow_redirects)

    def test_descarga_y_crea_dos_encargos_a_partir_de_la_plantilla(self):
        def check_template(sheet):
            self.assertEqual([cell.value for cell in sheet[1]], project.JOB_HEADERS)
            self.assertEqual(sheet['C2'].number_format, '@')
            self.assertEqual(sheet['K2'].number_format, 'dd/mm/yyyy')
            self.assertEqual(sheet.freeze_panes, 'B2')

        first = self.job(cutoff=datetime.date(2026, 11, 30))
        second = self.job(cutoff='31/12/2026')
        result = self.upload(self.excel(first, {}, second, change_sheet=check_template), follow_redirects=True)
        self.assertEqual(result.status_code, 200)
        self.assertIn('Se crearon 2 encargos.', result.get_data(as_text=True))
        jobs = {job['FechaCorte']: job for _, job in project.jobs()}
        self.assertEqual(set(jobs), {'30/11/2026', '31/12/2026'})
        self.assertEqual(jobs['30/11/2026']['NitCompaniaAuditada'], '000123')
        self.assertEqual(jobs['31/12/2026']['SiglaCompaniaAuditada'], 'ELA')
        self.assertIn('Empresa de prueba | 31/12/2026', result.get_data(as_text=True))
        self.assertEqual(project.records(), [])

    def test_indica_filas_invalidas_y_rechaza_el_lote_completo(self):
        invalid_date = self.job(name='Fecha incorrecta', cutoff='31/11/2026')
        missing_nit = dict(self.job(name='Dato incompleto'), NitCompaniaAuditada='')
        invalid_email = dict(self.job(name='Correo incorrecto'), CorreoRemitente='sin-arroba')
        result = self.upload(self.excel(self.job(), invalid_date, missing_nit, invalid_email))
        self.assertEqual(result.status_code, 400)
        page = result.get_data(as_text=True)
        self.assertIn('Fila 3. La fecha en «Fecha de corte» es inválida.', page)
        self.assertIn('Fila 4. Complete los campos NIT.', page)
        self.assertIn('Fila 5. El correo en «Cuenta Outlook remitente» es inválido.', page)
        self.assertEqual(project.jobs(), [])

    def test_rechaza_duplicados_con_el_formulario_y_dentro_del_archivo(self):
        existing = self.job()
        manual = self.client.post('/encargo', data=dict(existing, **{CSRF_FIELD: self.token}))
        self.assertEqual(manual.status_code, 302)
        initial_jobs = project.jobs()
        another = self.job(name='Otra empresa', nit='000456')
        result = self.upload(self.excel(another, another, dict(existing, CiudadCompania='Ciudad diferente')))
        self.assertEqual(result.status_code, 400)
        for row in (3, 4):
            self.assertIn(f'Fila {row}. Encargo duplicado.', result.get_data(as_text=True))
        self.assertEqual(project.jobs(), initial_jobs)

    def test_rechaza_archivos_vacios_ilegibles_y_con_encabezados_distintos(self):
        def change_header(sheet):
            sheet['A1'] = 'Encabezado distinto'

        cases = (
            (self.excel(), 'El archivo no contiene encargos'),
            (self.excel(self.job(), change_sheet=change_header), 'Los encabezados no coinciden'),
            (BytesIO(b'Archivo de prueba que no es Excel'), 'No se pudo leer el Excel'),
        )
        for file, message in cases:
            with self.subTest(message=message):
                result = self.upload(file)
                self.assertEqual(result.status_code, 400)
                self.assertIn(message, result.get_data(as_text=True))
        self.assertEqual(project.jobs(), [])
