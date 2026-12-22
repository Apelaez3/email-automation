import os
import subprocess
import sys
import tempfile
import unittest
from contextlib import ExitStack, redirect_stderr, redirect_stdout
from io import StringIO
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import Mock, patch

import iniciar_windows as launcher


class WindowsLauncherTests(unittest.TestCase):
    def setUp(self):
        resources = ExitStack()
        self.addCleanup(resources.close)
        folder = resources.enter_context(tempfile.TemporaryDirectory(prefix='Circularizaciones prueba '))
        self.project = Path(folder).resolve()
        self.requirements = self.project / 'requirements.txt'
        self.requirements.write_text('Flask>=3\n', encoding='ascii')
        self.environment = self.project / '.venv'
        self.python = self.environment / 'Scripts' / 'python.exe'
        self.pip = self.python.with_name('pip.exe')
        self.marker = self.environment / '.requirements-sha256'
        self.commands = []
        self.python_broken = False
        self.pip_failure = False
        resources.enter_context(redirect_stdout(StringIO()))
        resources.enter_context(patch.object(launcher.subprocess, 'run', side_effect=self.run_command))

    def run_command(self, arguments, **kwargs):
        stage = arguments[2] if arguments[1] == '-m' else arguments[1]
        self.commands.append(stage)
        if stage == '-c' and self.python_broken:
            raise OSError('Python del entorno no ejecutable')
        if stage == 'venv':
            self.python.parent.mkdir(parents=True, exist_ok=True)
            self.python.touch()
            self.pip.touch()
            self.python_broken = False
        if stage == 'ensurepip':
            self.pip.touch()
        if stage == 'pip':
            self.assertEqual(arguments[0], self.python)
            self.assertEqual(arguments[-1], self.requirements)
            self.assertEqual(kwargs['cwd'], self.project)
            if self.pip_failure:
                raise subprocess.CalledProcessError(1, arguments)
        return SimpleNamespace(returncode=0)

    def test_primera_instalacion_y_reapertura_sin_pip(self):
        self.assertEqual(launcher.prepare_windows_environment(self.project), self.python)
        self.assertTrue(self.marker.is_file())
        self.assertEqual(self.commands, ['venv', 'pip'])

        self.commands.clear()
        self.assertEqual(launcher.prepare_windows_environment(self.project), self.python)
        self.assertEqual(self.commands, ['-c'])

    def test_cambio_de_requisitos_se_detecta_aunque_conserve_la_fecha(self):
        launcher.prepare_windows_environment(self.project)
        dates = self.requirements.stat()
        self.requirements.write_text('Flask>=3.1\n', encoding='ascii')
        os.utime(self.requirements, ns=(dates.st_atime_ns, dates.st_mtime_ns))

        self.commands.clear()
        launcher.prepare_windows_environment(self.project)
        self.assertEqual(self.commands, ['-c', 'pip'])

    def test_copia_identica_de_requisitos_no_instala_de_nuevo(self):
        launcher.prepare_windows_environment(self.project)
        contents = self.requirements.read_bytes()
        self.requirements.write_bytes(contents)

        self.commands.clear()
        launcher.prepare_windows_environment(self.project)
        self.assertEqual(self.commands, ['-c'])

    def test_instalacion_fallida_invalida_la_marca_y_permite_reintentar(self):
        launcher.prepare_windows_environment(self.project)
        self.requirements.write_text('Flask>=3.1\n', encoding='ascii')
        self.pip_failure = True
        with self.assertRaises(subprocess.CalledProcessError):
            launcher.prepare_windows_environment(self.project)
        self.assertFalse(self.marker.exists())

        self.pip_failure = False
        self.commands.clear()
        launcher.prepare_windows_environment(self.project)
        self.assertEqual(self.commands, ['-c', 'pip'])
        self.assertTrue(self.marker.is_file())

    def test_entorno_roto_no_reutiliza_la_marca_anterior(self):
        launcher.prepare_windows_environment(self.project)
        self.python_broken = True
        self.commands.clear()

        launcher.prepare_windows_environment(self.project)

        self.assertEqual(self.commands, ['-c', 'venv', 'pip'])

    def test_repara_pip_ausente_en_entorno_existente(self):
        launcher.prepare_windows_environment(self.project)
        self.pip.unlink()
        self.commands.clear()

        launcher.prepare_windows_environment(self.project)

        self.assertEqual(self.commands, ['-c', 'ensurepip', 'pip'])

    def test_no_arranca_la_aplicacion_si_falla_la_preparacion(self):
        self.pip_failure = True
        msvcrt = SimpleNamespace(locking=Mock(), LK_NBLCK=1)
        with patch.dict(sys.modules, {'msvcrt': msvcrt}), \
             patch.object(launcher, '__file__', str(self.project / 'iniciar_windows.py')), \
             redirect_stderr(StringIO()) as stderr:
            status = launcher.main()

        self.assertEqual(status, 1)
        self.assertEqual(self.commands, ['venv', 'pip'])
        self.assertIn('No se pudo preparar la aplicación', stderr.getvalue())

    def test_arranca_la_aplicacion_con_el_entorno_preparado(self):
        msvcrt = SimpleNamespace(locking=Mock(), LK_NBLCK=1)
        with patch.dict(sys.modules, {'msvcrt': msvcrt}), \
             patch.object(launcher, '__file__', str(self.project / 'iniciar_windows.py')):
            status = launcher.main()

        self.assertEqual(status, 0)
        self.assertEqual(self.commands, ['venv', 'pip', str(self.project / 'iniciar_windows.py')])
