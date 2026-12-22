import hashlib
import os
import subprocess
import sys
from pathlib import Path


def prepare_windows_environment(project):
    requirements = project / 'requirements.txt'
    fingerprint = hashlib.sha256(requirements.read_bytes()).hexdigest()
    environment = project / '.venv'
    python = environment / 'Scripts' / 'python.exe'
    marker = environment / '.requirements-sha256'

    usable = False
    if python.is_file():
        try:
            usable = subprocess.run(
                [python, '-c', 'import sys; sys.exit(sys.prefix == sys.base_prefix or sys.version_info < (3, 9))'],
                stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
            ).returncode == 0
        except OSError:
            pass
    if not usable:
        marker.unlink(missing_ok=True)
        print('Preparando el entorno de Python...', flush=True)
        subprocess.run([sys.executable, '-m', 'venv', environment], check=True)

    pip = environment / 'Scripts' / 'pip.exe'
    if pip.is_file() and marker.is_file() and marker.read_bytes().strip() == fingerprint.encode('ascii'):
        return python

    marker.unlink(missing_ok=True)
    print('Instalando o actualizando las dependencias...', flush=True)
    if not pip.is_file():
        subprocess.run([python, '-m', 'ensurepip', '--upgrade', '--default-pip'], check=True)
    subprocess.run([python, '-m', 'pip', 'install', '--disable-pip-version-check', '-r', requirements], cwd=project, check=True)
    if hashlib.sha256(requirements.read_bytes()).hexdigest() != fingerprint:
        raise RuntimeError('requirements.txt cambió durante la instalación. Vuelva a abrir INICIAR.bat.')
    marker.write_text(fingerprint + '\n', encoding='ascii')
    return python


def configure_start(project):
    import win32com.client
    shell = win32com.client.Dispatch('WScript.Shell')
    wscript = Path(os.environ['SystemRoot']) / 'System32' / 'wscript.exe'
    script = project / 'INICIAR_SILENCIOSO.vbs'
    desktop = Path(shell.SpecialFolders('Desktop'))
    shortcut = shell.CreateShortcut(str(desktop / 'Circularizaciones Crowe.lnk'))
    shortcut.TargetPath = str(wscript)
    shortcut.Arguments = f'"{script}" abrir'
    shortcut.WorkingDirectory = str(project)
    shortcut.Save()
    print('Acceso directo creado.', flush=True)
    subprocess.Popen([str(wscript), str(script), 'abrir'], cwd=project)


def main():
    import msvcrt

    project = Path(__file__).resolve().parent
    try:
        with (project / '.inicio-windows.lock').open('a+b') as lock:
            lock.seek(0)
            try:
                msvcrt.locking(lock.fileno(), msvcrt.LK_NBLCK, 1)
            except OSError as error:
                raise RuntimeError('No se pudo reservar el entorno. Cierre otros iniciadores y vuelva a abrir INICIAR.bat.') from error
            python = prepare_windows_environment(project)
    except (OSError, RuntimeError, subprocess.CalledProcessError) as error:
        print(f'No se pudo preparar la aplicación. {error}', file=sys.stderr)
        return 1

    try:
        if Path(sys.executable).resolve() != python.resolve():
            return subprocess.run([str(python), __file__], cwd=project).returncode
        configure_start(project)
        return 0
    except Exception as error:
        print(f'Error configurando inicio: {error}', file=sys.stderr)
        return 1


if __name__ == '__main__':
    sys.exit(main())
