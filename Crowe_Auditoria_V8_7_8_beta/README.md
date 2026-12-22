# Circularizaciones Crowe

Aplicación local para gestionar confirmaciones externas de auditoría. Reúne en un mismo encargo la lista de terceros, las cartas, los PDF firmados, el historial de correos y los informes de seguimiento. La versión se indica en [`VERSION`](VERSION).

## Qué problemas resuelve

| Problema | Cómo lo resuelve la aplicación |
| --- | --- |
| Preparar cartas una por una | Importa terceros desde Excel, valida las filas y genera cartas Word con la plantilla correspondiente. Las cartas se pueden descargar individualmente o en un ZIP. |
| Asociar un PDF firmado al tercero equivocado | Usa un ID para cada circularización. Permite cargar el PDF desde su fila o asociarlo por nombre en una carga masiva. Conserva el PDF ya registrado. |
| Perder el rastro de un correo o reenviar tras un fallo | Guarda el intento antes de entregarlo a Outlook y busca una coincidencia en **Elementos enviados**. Si hay dudas, deja el intento bloqueado para revisión. |
| Confundir una respuesta con un rebote o un mensaje de otro remitente | Archiva los correos y sus adjuntos, coteja el ID y el remitente SMTP, y distingue las respuestas, los remitentes por verificar, los rebotes y las ausencias automáticas. El auditor decide cuándo marcar el caso como respondido. |
| Consolidar el avance en hojas separadas | Muestra los estados por encargo y exporta a Excel el resumen, el seguimiento y el historial. |

## Instalación y arranque

1. Descarga o clona el repositorio completo en una carpeta privada. Instala Python **3.9 o posterior**.
2. En **Windows**, abre [`INICIAR.bat`](INICIAR.bat). En **macOS**, abre [`INICIAR.command`](INICIAR.command). La primera apertura prepara el entorno e instala las dependencias.
3. Abre [http://127.0.0.1:5050](http://127.0.0.1:5050) en tu navegador y deja abierta la consola mientras trabajas.

| Función | Windows | macOS |
| --- | --- | --- |
| Crear encargos, importar terceros, generar cartas, cargar PDF y exportar informes | Disponible | Disponible |
| Enviar, sincronizar respuestas y generar recordatorios | Outlook clásico con una sola cuenta que coincida con el remitente del encargo | Integración de correo no disponible |

### Primer acceso y cuentas

Con **`CroweAuditoria.exe`**, haz doble clic y, si es la primera apertura de ese perfil de Windows, sigue la ventana **Crea tu cuenta de administrador**. Elige un usuario, escribe una contraseña de 15 a 128 caracteres y repítela. Al pulsar **Crear cuenta y abrir**, se abre el navegador para iniciar sesión. Los datos quedan en `%LOCALAPPDATA%\Crowe\Auditoria`. Si el perfil ya tiene usuarios de la beta, se abre directamente el inicio de sesión con las cuentas existentes.

Con los iniciadores **por script**, el primer inicio sigue mostrando **Crear el primer administrador** en el navegador. Abre el archivo `primer-administrador.txt` en la ruta que indica la pantalla y pega su código de un solo uso. Con estos iniciadores se utiliza la carpeta de la beta o la ruta configurada en `CROWE_DATA_DIR`.

En **Usuarios**, crea las cuentas con contraseña temporal y asigna los permisos necesarios. Cada persona debe cambiar su contraseña temporal al entrar. Los administradores pueden restablecer contraseñas, reactivar cuentas y revisar los permisos asignados.

Los permisos de consulta, preparación, descarga y envío manual se aplican por cuenta en toda la base de esa instalación. La sincronización manual necesita permiso de envío porque también puede disparar recordatorios. Los administradores tienen todos los permisos, incluida la administración de usuarios. Cambiar permisos, desactivar una cuenta o restablecer su contraseña cierra las sesiones de esa cuenta. Las sesiones vencen a las ocho horas. Los recordatorios automáticos siguen sujetos a la configuración de la beta y a la cuenta de Outlook del encargo.

Si ya tienes una instalación, abre la versión actualizada con la misma carpeta de datos. Las cuentas se guardan junto con los encargos en `prueba.sqlite` y entran en el mismo respaldo. Para distribuir el asistente, recompila `dist\CroweAuditoria.exe` en Windows con `COMPILAR_WINDOWS.bat` y una instalación de Python con Tcl/Tk. [Verificación de Tkinter en Python](https://docs.python.org/3/library/tkinter.html)

## Guía de uso

1. **Crea y selecciona el encargo.** Completa el formulario o usa **Crear encargos desde Excel** para crear varios. Descarga la plantilla, llena una fila por encargo en la hoja `Encargos` y carga el `.xlsx` con **Validar y crear encargos**. Conserva los encabezados e indica las fechas en formato `DD/MM/AAAA`. Si alguna fila tiene errores o repite la razón social, el NIT y el corte de otro encargo, corrige las filas indicadas y vuelve a cargar el archivo completo. Luego selecciona el encargo que vas a usar. Para enviar desde Windows, indica la cuenta de Outlook como remitente. Para completar la sigla de un encargo existente, usa **Editar encargo**.
2. **Importa los terceros.** En **Importar terceros**, descarga el **Excel simplificado**, completa la hoja `Terceros` y cárgala con **Validar e importar**. Conserva el nombre de la hoja y los encabezados. Deja vacío el ID para que se genere como `CXP-SMR-202612-001`, con el tipo de carta, la sigla, el año y mes de corte, y un consecutivo. Las siguientes importaciones continúan la serie y los IDs existentes se conservan. Si aparecen errores por fila, corrígelos en Excel y vuelve a cargar el archivo.
3. **Genera y firma las cartas.** Descarga el Word de cada fila o usa **Descargar cartas Word en ZIP**. El nombre del archivo incluye el tercero y termina en el ID de circularización. Conserva ese nombre al guardar el PDF firmado.
4. **Carga los PDF firmados.** Usa **Cargar PDF** en la fila correspondiente o **Carga masiva PDF firmados**. En carga masiva, el archivo debe llamarse `<ID>.pdf` o terminar en `_<ID>.pdf`. Por ejemplo, para el ID ficticio `CIR-EJEMPLO`, puedes usar `CIR-EJEMPLO.pdf`.
5. **Envía las cartas en Windows.** Revisa los destinatarios, selecciona las circularizaciones disponibles y pulsa **Enviar seleccionadas directamente**. Si el intento queda pendiente o incierto, consulta **Seguimiento** y revisa Outlook antes de reenviar.
6. **Revisa las respuestas y exporta.** Pulsa **Abrir tablero e informes**. En Windows puedes pulsar **Sincronizar Outlook ahora**. Revisa el correo archivado, indica la fecha y pulsa **Marcar respondida** cuando corresponda. Usa **Exportar Excel** para descargar las hojas **Resumen**, **Seguimiento** e **Historial**.

### Seguimiento y recordatorios

- En Windows, la sincronización automática se ejecuta aproximadamente cada cinco minutos mientras el programa está abierto. El tablero muestra el resultado del último ciclo, la edad del último éxito y los errores agrupados.
- Los estados **Respuesta recibida, pendiente de revisión** y **Remitente por verificar** suspenden los recordatorios del caso. Los correos que llegan después de la confirmación se archivan y se conserva la fecha que eligió el auditor.
- Los recordatorios se pueden enviar a partir de cuatro días desde el último envío, hasta un máximo de tres envíos en total, si se archivó la evidencia de los envíos previos y el caso sigue pendiente y habilitado.
- Una copia en **Elementos enviados** sirve como evidencia del envío desde Outlook. La confirmación del tercero se revisa por separado en el tablero.

## Arquitectura

```mermaid
flowchart TB
    subgraph local["Equipo del auditor"]
        browser["Navegador"]
        subgraph process["Proceso Python"]
            app["Flask: interfaz, importación y exportación"]
            sync["Envío y sincronización de Outlook · Windows"]
        end
        templates["Plantillas Word y base Excel"]
        db[("SQLite · prueba.sqlite")]
        files["Evidencias · correos .msg y adjuntos"]
        logs["Diagnóstico · telemetria.jsonl"]
        outlook["Outlook clásico"]

        browser <-->|"HTTP local · 127.0.0.1:5050"| app
        templates -->|"Generación de cartas"| app
        app <--> db
        app -->|"Descarga de evidencias"| files
        app -->|"Envío o sincronización manual"| sync
        sync <-->|"COM mediante pywin32"| outlook
        sync -->|"Estados, intentos y ciclos"| db
        sync -->|"Archivo de correos"| files
        app -->|"Solicitudes HTTP"| logs
        sync -->|"Resultados de sincronización"| logs
    end
```

[`app.py`](app.py) contiene la interfaz Flask, la lógica de circularizaciones y el hilo de sincronización, que se inicia en Windows. [`browser_security.py`](browser_security.py) valida el host local y los formularios con un token CSRF por sesión. [`observability.py`](observability.py) registra solicitudes y ciclos con categorías de error, sin incluir contenido de mensajes ni datos de terceros.

## Datos, respaldo y diagnóstico

### Verificación de archivos y enlaces

La beta analiza los Excel que se cargan, los PDF firmados y los adjuntos antes de incorporarlos o enviarlos. Antes de archivar un correo de Outlook, analiza su `.msg`, los adjuntos extraídos y los enlaces del cuerpo. Si hay una detección, un archivo cifrado que el motor señala o un fallo de análisis, la operación se bloquea y el original recibido permanece en Outlook. El tablero registra los bloqueos de sincronización. Un `.msg` archivado antes de este control se conserva en disco y requiere revisión desde el buzón corporativo para consultarlo.

Instala **ClamAV** con una base de firmas actualizada en el equipo donde corre la beta. El proceso busca `clamscan` en `PATH` o utiliza una ruta absoluta configurada en `CROWE_CLAMSCAN`. Cuando el motor está ausente o falla, las cargas, los envíos con adjuntos y las descargas de evidencia que requieren análisis se bloquean. El límite es de 100 MiB por archivo. [Documentación de ClamAV](https://docs.clamav.net/manual/Usage/Scanning.html)

Los enlaces web del correo requieren HTTPS y un dominio exacto permitido. Microsoft Forms está incluido y las encuestas además validan el formato del enlace de respuesta. TI puede agregar dominios exactos de la firma en `CROWE_TRUSTED_LINK_HOSTS`, separados por comas y sin comodines, protocolos ni puertos. Esto también aplica a las firmas de Outlook. Si Microsoft 365 reescribe enlaces o añade recursos en la firma, verifica el flujo real con TI. La aplicación comprueba el destino sin visitar los enlaces.

La lista de dominios filtra destinos y la reputación en tiempo de clic se controla en el buzón. En Microsoft 365, TI puede revisar las políticas **Safe Links** y **Safe Attachments** para cubrir los mensajes antes de que el aplicativo los lea. [Safe Links](https://learn.microsoft.com/en-us/defender-office-365/safe-links-about) · [Safe Attachments](https://learn.microsoft.com/en-us/defender-office-365/safe-attachments-about)

| Archivo o carpeta | Contenido |
| --- | --- |
| `prueba.sqlite` | Encargos, terceros, PDF firmados, estados, intentos de envío e historial de sincronización. |
| `evidencias/` | Correos y adjuntos archivados, organizados por ID de circularización. |
| `telemetria.jsonl` | Diagnóstico local con rotación. El tablero de **Seguimiento** muestra el resumen operativo. |

Para respaldar o actualizar, cierra el programa y guarda juntos `prueba.sqlite` y `evidencias/` si existe. Para actualizar, copia ambos al directorio de la nueva versión antes de iniciarla. Conserva el respaldo original y verifica que puedas abrir una evidencia desde **Seguimiento** después del cambio.

## Pruebas y validación

Con el entorno virtual del proyecto activo, ejecuta:

```bash
python -m unittest discover -s tests -v
```

Las pruebas usan datos ficticios, bases temporales y un Outlook simulado. La validación con un buzón de prueba en Outlook clásico para Windows sigue pendiente.
