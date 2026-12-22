import datetime
from pathlib import Path
import subprocess
import sys
from tempfile import TemporaryDirectory
from types import SimpleNamespace
import unittest
from unittest.mock import patch

import app as project
from content_security import ContentBlocked, check_mail_links, scan_files, valid_forms_url
from test_outlook_tracking import Mail


class ContentSecurityTests(unittest.TestCase):
    def test_only_an_explicit_clean_verdict_allows_a_file(self):
        with TemporaryDirectory() as temporary:
            path = Path(temporary) / 'documento-ficticio.pdf'
            path.write_bytes(b'%PDF-fixture')
            with (
                patch.dict('os.environ', {'CROWE_CLAMSCAN': sys.executable}),
                patch('content_security.subprocess.run') as scanner,
            ):
                scanner.return_value.returncode = 0
                scan_files([path])
                self.assertIn(str(path.resolve()), scanner.call_args.args[0])
                self.assertIn('--alert-encrypted=yes', scanner.call_args.args[0])
                for code in (1, 2):
                    scanner.return_value.returncode = code
                    with self.assertRaises(ContentBlocked):
                        scan_files([path])
                scanner.side_effect = subprocess.TimeoutExpired('clamscan', 120)
                with self.assertRaises(ContentBlocked):
                    scan_files([path])
            with patch.dict('os.environ', {'CROWE_CLAMSCAN': 'clamscan-no-instalado'}):
                with self.assertRaisesRegex(ContentBlocked, 'Antivirus no disponible'):
                    scan_files([path])

    def test_only_authorized_https_and_valid_forms_links_pass(self):
        forms = 'https://forms.office.com/r/PruebaFicticia'
        self.assertTrue(valid_forms_url(forms))
        self.assertFalse(valid_forms_url('https://forms.office.com/Pages/DesignPage.aspx'))
        self.assertFalse(valid_forms_url('http://forms.office.com/r/PruebaFicticia'))
        with patch.dict('os.environ', {'CROWE_TRUSTED_LINK_HOSTS': 'firma.example.test'}):
            body = f'<a href="{forms}">Encuesta</a><a href="https://firma.example.test/">Firma</a>'
            check_mail_links(body)
            with self.assertRaises(ContentBlocked):
                check_mail_links('<a href="https://externo.example.test/">Enlace de prueba</a>')
            with self.assertRaises(ContentBlocked):
                check_mail_links('', 'https://externo.example.test/')

    def test_archive_publishes_only_after_scanning_the_message_and_attachments(self):
        mail = Mail('prueba-archivo', 'Correo ficticio', datetime.datetime.now(), 'auditor@example.test')
        mail.HTMLBody = '<p>Respuesta de prueba</p>'
        mail.Body = ''
        with TemporaryDirectory() as temporary, patch.object(project, 'DATA', Path(temporary)):
            folder = Path(temporary) / 'evidencias' / 'CIR-PRUEBA'
            with patch('content_security.scan_files', side_effect=ContentBlocked('Archivo bloqueado')):
                with self.assertRaises(ContentBlocked):
                    project.archive(mail, 'CIR-PRUEBA', 'respuesta', 'prueba')
            self.assertEqual(list(folder.iterdir()), [])
            with patch('content_security.scan_files', return_value=None) as scanner:
                name = project.archive(mail, 'CIR-PRUEBA', 'respuesta', 'prueba')
                paths = scanner.call_args.args[0]
                self.assertEqual([path.suffix for path in paths], ['.msg', '.pdf'])
            self.assertTrue((folder / name).is_file())
            self.assertIsNotNone(project.verified_evidence('CIR-PRUEBA', name))

    def test_received_message_with_external_link_is_not_archived(self):
        mail = SimpleNamespace(HTMLBody='<a href="https://externo.example.test/">Ver</a>', Body='')
        with (
            TemporaryDirectory() as temporary,
            patch.object(project, 'DATA', Path(temporary)),
            patch.dict('os.environ', {'CROWE_TRUSTED_LINK_HOSTS': ''}),
        ):
            with self.assertRaises(ContentBlocked):
                project.archive(mail, 'CIR-PRUEBA', 'respuesta', 'prueba')
            self.assertEqual(list(Path(temporary).rglob('*.msg')), [])
