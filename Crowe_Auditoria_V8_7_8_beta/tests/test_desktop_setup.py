from pathlib import Path
from tempfile import TemporaryDirectory
from types import SimpleNamespace
import unittest
from unittest.mock import Mock, patch

from werkzeug.security import check_password_hash

import app as project
from access import SETUP_FILE, create_first_administrator
from desktop_setup import complete_first_launch
from launcher_exe import start_desktop


class DesktopSetupTests(unittest.TestCase):
    def setUp(self):
        directory = TemporaryDirectory()
        self.addCleanup(directory.cleanup)
        self.data = Path(directory.name)
        data_patch = patch.object(project, 'DATA', self.data)
        data_patch.start()
        self.addCleanup(data_patch.stop)
        self.password = 'Prueba08'

    def test_native_wizard_creates_one_administrator_and_reuses_it(self):
        code = self.data / SETUP_FILE
        code.write_text('código antiguo ficticio', encoding='utf-8')

        def fill_in_wizard(save):
            with self.assertRaisesRegex(ValueError, '8 y 128'):
                save('auditor', 'Prueba7', 'Prueba7')
            with self.assertRaisesRegex(ValueError, 'coincidir'):
                save('auditor', self.password, 'contraseña diferente')
            save('auditor', self.password, self.password)
            return True

        with patch('desktop_setup.show_wizard', side_effect=fill_in_wizard) as wizard:
            self.assertTrue(complete_first_launch(project.db, self.data))
            self.assertTrue(complete_first_launch(project.db, self.data))
            wizard.assert_called_once()

        self.assertFalse(code.exists())
        with project.db() as db:
            self.assertFalse(create_first_administrator(db, 'otro', self.password, self.password))
            [(username, digest, role)] = db.execute(
                'SELECT username,password_hash,administrator FROM app_users'
            ).fetchall()
        self.assertEqual((username, role), ('auditor', 1))
        self.assertTrue(check_password_hash(digest, self.password))

    def test_cancelling_setup_leaves_no_user_or_code(self):
        with patch('desktop_setup.show_wizard', return_value=False):
            self.assertFalse(complete_first_launch(project.db, self.data))
        with project.db() as db:
            self.assertEqual(db.execute('SELECT COUNT(*) FROM app_users').fetchone()[0], 0)
        self.assertFalse((self.data / SETUP_FILE).exists())

    def test_executable_never_starts_server_or_background_tasks_after_cancel(self):
        local_app = SimpleNamespace(app=Mock(config={}), db=Mock(), worker=Mock())
        with (
            patch('desktop_setup.complete_first_launch', return_value=False),
            patch('launcher_exe.Thread') as thread,
        ):
            start_desktop(local_app, self.data)
        self.assertTrue(local_app.app.config['DESKTOP_SETUP'])
        local_app.app.run.assert_not_called()
        thread.assert_not_called()

    def test_executable_does_not_provision_the_first_user_through_browser(self):
        with patch.dict(project.app.config, DESKTOP_SETUP=True, TESTING=True):
            client = project.app.test_client()
            setup = client.get('/acceso/configurar')
            self.assertTrue(setup.location.endswith('/acceso'))
            self.assertEqual(client.get('/acceso').status_code, 503)
        self.assertFalse((self.data / SETUP_FILE).exists())
