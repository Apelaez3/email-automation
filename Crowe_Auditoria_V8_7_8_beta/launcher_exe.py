import logging
import os
import socket
import sys
from pathlib import Path
from threading import Thread
from time import sleep
import webbrowser


def open_browser():
    for _ in range(50):
        try:
            with socket.create_connection(('127.0.0.1', 5050), timeout=.2):
                pass
        except OSError:
            sleep(.2)
        else:
            webbrowser.open('http://127.0.0.1:5050')
            return


def start_desktop(project, data_directory):
    from desktop_setup import complete_first_launch

    project.app.config['DESKTOP_SETUP'] = True
    if not complete_first_launch(project.db, data_directory):
        return
    Thread(target=open_browser, daemon=True).start()
    Thread(target=project.worker, daemon=True).start()
    project.app.run(host='127.0.0.1', port=5050, debug=False, use_reloader=False)


def main():
    if sys.platform != 'win32':
        raise RuntimeError('Requiere Windows')

    import ctypes
    from ctypes import wintypes

    def message(text):
        ctypes.windll.user32.MessageBoxW(None, text, 'Circularizaciones Crowe', 0x30)

    kernel = ctypes.WinDLL('kernel32', use_last_error=True)
    kernel.CreateMutexW.argtypes = (ctypes.c_void_p, wintypes.BOOL, wintypes.LPCWSTR)
    kernel.CreateMutexW.restype = wintypes.HANDLE
    kernel.CloseHandle.argtypes = (wintypes.HANDLE,)
    kernel.CloseHandle.restype = wintypes.BOOL
    mutex = kernel.CreateMutexW(None, False, r'Local\CroweCircularizacionesPuerto5050')
    error = ctypes.get_last_error()
    if not mutex:
        message('Windows no pudo iniciar la aplicación. Vuelve a abrir el ejecutable.')
        return
    try:
        if error == 183:
            message('Crowe ya está abierto. Usa la ventana existente.')
            return
        with socket.socket() as listener:
            try:
                listener.bind(('127.0.0.1', 5050))
            except OSError:
                message('El puerto 5050 está ocupado. Cierra la aplicación anterior y vuelve a abrir Crowe.')
                return

        data = Path(os.environ['LOCALAPPDATA']) / 'Crowe' / 'Auditoria'
        data.mkdir(parents=True, exist_ok=True)
        os.environ['CROWE_DATA_DIR'] = str(data)
        if sys.stdout is None or sys.stderr is None:
            log = (data / 'registro_aplicativo.log').open('a', encoding='utf-8', buffering=1)
            sys.stdout = sys.stderr = log

        import app

        start_desktop(app, data)
    except Exception:
        logging.exception('No se pudo iniciar CroweAuditoria.')
        message('No se pudo iniciar Crowe. Si el problema continúa, consulta a TI.')
    finally:
        kernel.CloseHandle(mutex)


if __name__ == '__main__':
    main()
