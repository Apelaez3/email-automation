import os,sys,threading,webbrowser,socket,time
from pathlib import Path

def main():
    if sys.platform!='win32': raise RuntimeError('Requiere Windows')
    data=Path(os.environ['LOCALAPPDATA'])/'Crowe'/'Auditoria';data.mkdir(parents=True,exist_ok=True)
    os.environ['CROWE_DATA_DIR']=str(data)
    if sys.stdout is None or sys.stderr is None:
        log=open(data/'registro_aplicativo.log','a',encoding='utf-8',buffering=1)
        sys.stdout=sys.stderr=log
    import ctypes
    mutex=ctypes.windll.kernel32.CreateMutexW(None,False,'Local\\CroweCircularizacionesPuerto5050')
    if ctypes.windll.kernel32.GetLastError()==183:
        ctypes.windll.user32.MessageBoxW(None,'Ya hay un aplicativo Crowe abierto. Cierre todos los procesos CroweAuditoria.exe antes de iniciar esta versión.','Crowe',0x30);return
    with socket.socket() as s:
        try:s.bind(('127.0.0.1',5050))
        except OSError:
            ctypes.windll.user32.MessageBoxW(None,'Puerto 5050 ocupado. Cierre la versión anterior.','Crowe',0x10);return
    import app
    def open_browser():
        for _ in range(50):
            try:
                with socket.create_connection(('127.0.0.1',5050),timeout=.2):pass
                webbrowser.open('http://127.0.0.1:5050');return
            except OSError:time.sleep(.2)
    threading.Thread(target=open_browser,daemon=True).start()
    threading.Thread(target=app.worker,daemon=True).start()
    app.app.run(host='127.0.0.1',port=5050,debug=False,use_reloader=False)
if __name__=='__main__':main()
