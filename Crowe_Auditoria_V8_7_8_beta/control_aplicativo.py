"""Control de inicio silencioso para Windows. No modifica app.py."""
import ctypes
from ctypes import wintypes
import hashlib
import os
from pathlib import Path
import runpy
import socket
import sys
import threading
import traceback
from datetime import datetime

BASE = Path(__file__).resolve().parent
LOG = BASE / 'registro_aplicativo.log'
KEY = hashlib.sha256(str(BASE).casefold().encode()).hexdigest()[:24]
MUTEX = r'Local\CroweCircularizacionesPuerto5050'
EVENT = r'Local\CroweCircularizacionesStop_' + KEY


def main():
    if sys.platform != 'win32':
        raise RuntimeError('Este controlador requiere Windows')
    k = ctypes.WinDLL('kernel32', use_last_error=True)
    u = ctypes.WinDLL('user32', use_last_error=True)
    for name, args, result in [
        ('CreateMutexW', [ctypes.c_void_p, wintypes.BOOL, wintypes.LPCWSTR], wintypes.HANDLE),
        ('CreateEventW', [ctypes.c_void_p, wintypes.BOOL, wintypes.BOOL, wintypes.LPCWSTR], wintypes.HANDLE),
        ('OpenEventW', [wintypes.DWORD, wintypes.BOOL, wintypes.LPCWSTR], wintypes.HANDLE),
        ('SetEvent', [wintypes.HANDLE], wintypes.BOOL),
        ('WaitForSingleObject', [wintypes.HANDLE, wintypes.DWORD], wintypes.DWORD),
        ('CloseHandle', [wintypes.HANDLE], wintypes.BOOL),
    ]:
        fn = getattr(k, name); fn.argtypes = args; fn.restype = result
    u.MessageBoxW.argtypes = [wintypes.HWND, wintypes.LPCWSTR, wintypes.LPCWSTR, wintypes.UINT]
    u.MessageBoxW.restype = ctypes.c_int
    def msg(s): u.MessageBoxW(None, s, 'Circularizaciones Crowe', 0x40)
    if sys.argv[1:] == ['detener']:
        event = k.OpenEventW(2, False, EVENT)
        if not event:
            msg('No se encontro una instancia iniciada por este controlador en esta carpeta. Si uso INICIAR.bat, cierre su ventana manualmente.')
            return
        try:
            if not k.SetEvent(event): raise ctypes.WinError(ctypes.get_last_error())
            msg('Solicitud de cierre enviada. Espere unos segundos antes de actualizar.')
        finally: k.CloseHandle(event)
        return
    mutex = k.CreateMutexW(None, False, MUTEX)
    err = ctypes.get_last_error()
    if not mutex: raise ctypes.WinError(err)
    if err == 183:
        k.CloseHandle(mutex); return
    event = None
    try:
        with socket.socket() as sock:
            try: sock.bind(('127.0.0.1', 5050))
            except OSError:
                msg('El puerto 5050 ya esta ocupado. No se iniciara otra instancia.'); return
        event = k.CreateEventW(None, True, False, EVENT)
        if not event: raise ctypes.WinError(ctypes.get_last_error())
        if LOG.exists() and LOG.stat().st_size > 2_000_000:
            LOG.replace(BASE / 'registro_aplicativo.anterior.log')
        with LOG.open('a', encoding='utf-8', buffering=1) as stream:
            sys.stdout = sys.stderr = stream
            print(datetime.now().isoformat(), 'Inicio silencioso')
            def watch():
                if k.WaitForSingleObject(event, 0xffffffff) == 0:
                    print(datetime.now().isoformat(), 'Cierre solicitado por usuario', flush=True)
                    os._exit(0)
            threading.Thread(target=watch, daemon=True).start()
            os.chdir(BASE)
            sys.path.insert(0, str(BASE))
            try: runpy.run_path(str(BASE / 'app.py'), run_name='__main__')
            except BaseException:
                traceback.print_exc(); raise
            finally: sys.stdout = sys.stderr = None
    finally:
        if event: k.CloseHandle(event)
        k.CloseHandle(mutex)

if __name__ == '__main__':
    try: main()
    except BaseException:
        with LOG.open('a', encoding='utf-8') as f:
            f.write('\n' + datetime.now().isoformat() + '\n'); traceback.print_exc(file=f)
        if sys.platform == 'win32':
            ctypes.windll.user32.MessageBoxW(None, 'No se pudo ejecutar el controlador. Consulte registro_aplicativo.log.', 'Circularizaciones Crowe', 0x10)
