# Guía técnica de Circularizaciones Crowe

**Edición local 8.7.8-beta y piloto web**  
Para TI, mantenimiento y responsables de auditoría.

## Aplicaciones del repositorio

| Modo | Qué cubre | Cómo se inicia |
| --- | --- | --- |
| **Beta local** | Confirmaciones externas y encuestas, cuentas locales, controles de archivos y enlaces, firmas, Outlook clásico y evidencias. | `CroweAuditoria.exe` o `INICIAR.bat` en Windows. `INICIAR.command` en macOS para trabajar sin envío por Outlook. Servicio local en `127.0.0.1:5050`. |
| **Web, demostración** | Auditorías, cartas, autorizaciones, bandeja simulada, evaluación y seguimiento con datos ficticios. | `CIRC_MODE=demo .venv/bin/python -m circular`. Puerto local predeterminado 8080. |
| **Web, piloto Graph** | Acceso por Microsoft Entra ID, usuarios asignados por auditoría y envío y recepción mediante Exchange Online. | `CIRC_MODE=graph`, con configuración de TI, HTTPS y buzones aprobados. El envío del piloto exige una lista explícita de destinatarios internos. |

El ejecutable utiliza una base por perfil de Windows. La misma cuenta de correo configurada en dos equipos puede dar lugar a envíos duplicados si cada equipo gestiona la misma circularización. El piloto web tiene su propia base y su propio modelo de permisos. Las encuestas, las cuentas locales y el control de contenido de la beta pertenecen al flujo de Outlook clásico. [Configuración del piloto](../README.md#piloto-de-outlook-para-ti) · [Guía operativa de la beta](../Crowe_Auditoria_V8_7_8_beta/README.md)

## Estructura y responsabilidades

| Carpeta o archivo | Responsabilidad |
| --- | --- |
| `Crowe_Auditoria_V8_7_8_beta/app.py` | Encargos, importación Excel, generación Word, PDF firmados, envíos, conciliación de intentos, sincronización Outlook y exportaciones. |
| `surveys.py` y `survey_templates.json`, dentro de la beta | Encuestas de Fraude, SAGRILAFT, PTEE y Tecnología. Gestionan destinatarios, vínculos de Microsoft Forms, correo, historial y confirmación de respuestas. |
| `access.py`, `browser_security.py` y `desktop_setup.py`, dentro de la beta | Cuentas y sesiones locales, permisos por ruta, protección de formularios y asistente nativo para el primer administrador. |
| `content_security.py`, `email_validation.py` y `observability.py`, dentro de la beta | Análisis local con ClamAV, política de enlaces, validación de dominios de correo y diagnóstico de solicitudes y sincronización. |
| `circularization_ids.py`, dentro de la beta | Identificadores por tipo, sigla, mes de corte y consecutivo. Conserva las reservas de ID. |
| `launcher_exe.py`, `COMPILAR_WINDOWS.bat`, iniciadores por script, `iniciar_windows.py` y `control_aplicativo.py` | Inicio del EXE, compilación, creación del entorno, acceso directo y control del proceso en Windows. |
| `Crowe_Auditoria_V8_7_8_beta/templates/`, `static/` y `plantillas/` | Pantallas y recursos de la beta. Ambas aplicaciones usan la misma copia de las siete plantillas Word. El Excel base de la beta se conserva en su carpeta. |
| `circular/web.py`, `workflow.py`, `office.py` y `mail.py` | Interfaz web, reglas de casos y autorizaciones, tratamiento de Excel y Word, bandeja de demostración y transporte Graph. |
| `circular/store.py`, `schema.sql`, `paths.py` y `recursos/` | SQLite de la web, esquema, rutas de recursos compartidos y muestra ficticia. |
| `tests/` y `Crowe_Auditoria_V8_7_8_beta/tests/` | Pruebas independientes de la web y la beta. |
| `data/` y `docs/historico/` | Datos locales ignorados por Git y material de versiones anteriores, respectivamente. |

Los requisitos raíz incluyen los de la beta y añaden las dependencias del servidor web y Graph. El historial de Git registra la incorporación de la beta, el acceso por cuentas, la reorganización de archivos y la verificación de contenido. El asistente de primer inicio está en el código actual y se incorpora al recompilar el EXE.

## Acceso y distribución del EXE

- **Dónde se instala.** TI compila `dist\CroweAuditoria.exe` con `COMPILAR_WINDOWS.bat`, usando Python con Tcl/Tk en Windows. Puede entregar el EXE y asignar una carpeta fija, como `C:\Crowe\Auditoria\` o `D:\Crowe\Auditoria\`, según las políticas del equipo.
- **Primer inicio.** La versión recompilada abre una ventana nativa si el perfil de Windows aún carece de cuentas. La persona elige usuario y contraseña de 15 a 128 caracteres. El servidor arranca después de crear la cuenta. El navegador abre el inicio de sesión. Los perfiles con cuentas existentes saltan el asistente.
- **Inicio por script.** En una instalación nueva, la pantalla web indica dónde abrir `primer-administrador.txt`. El código se usa una vez. El asistente nativo pertenece al EXE recompilado.
- **Roles de la beta.** El administrador gestiona cuentas y permisos. Los usuarios reciben permisos de consulta, preparación, descarga y envío manual para la base local. La sincronización manual requiere envío porque puede emitir recordatorios. Las contraseñas temporales exigen cambio al ingresar. Cambiar permisos, desactivar o restablecer una cuenta cierra sus sesiones. El almacén usa contraseñas derivadas con scrypt y sesiones con vencimiento.
- **Correo y análisis.** Confirma Outlook clásico con la cuenta de salida prevista y ClamAV con firmas actualizadas. El EXE contiene el asistente de acceso. Outlook y el motor antivirus se habilitan en el equipo según la configuración de TI.

## Recorrido de la información

| Dato | Destino |
| --- | --- |
| Datos extraídos de Excel, cuentas, encargo, terceros, encuestas, intentos y PDF firmado | `prueba.sqlite`. El PDF firmado se conserva como bytes. El Excel de entrada permanece en la carpeta que eligió el usuario. |
| Correos y adjuntos verificados | `evidencias/<ID>/`. SQLite indexa la evidencia y conserva el historial. Los bloqueos dejan el correo en Outlook para revisión. |
| Carta Word, ZIP e informes Excel | Se generan al solicitar la descarga y el navegador determina dónde guardar la copia. Conserva el documento emitido en el expediente del encargo si necesitas recuperarlo tal como salió. |
| Datos temporales y diagnóstico | Las cargas, el envío del PDF y el análisis usan temporales. La beta registra diagnósticos en `telemetria.jsonl` y, según el iniciador, `registro_aplicativo.log`. |
| Respuestas a encuestas | El destinatario las diligencia en Microsoft Forms. Cuando Outlook recibe una notificación, la beta puede archivar el aviso y el auditor confirma el resultado. |
| Web de demostración o Graph | `demo.sqlite3` o `graph.sqlite3` dentro de `CIRC_DATA_DIR` o de `data/` por defecto. Conserva casos, archivos e historial del modo correspondiente. |

**Ruta de la beta.** El EXE usa `%LOCALAPPDATA%\Crowe\Auditoria` del perfil de Windows. Mover el ejecutable entre C: y D: cambia la ubicación del programa. Con los scripts, la ruta por defecto es la carpeta de la beta. `python -m circular beta` usa `data/beta/` por defecto. Los iniciadores por script admiten `CROWE_DATA_DIR`. [Mapa de datos y verificación de almacenamiento](mapa-datos-beta-8.7.8.md)

**Respaldo y recuperación.** Espera a que terminen los envíos y cierra la beta. Copia juntos `prueba.sqlite` y `evidencias/` a una ubicación corporativa autorizada. Conserva por separado los Word, ZIP e informes que ya forman parte del expediente. Para verificar la restauración, abre una copia en un entorno de prueba y comprueba que puedes consultar un encargo, descargar su PDF firmado y abrir una evidencia verificada. El ejecutable se puede recompilar o redistribuir usando la misma versión. Si se restaura la base en otro equipo, también se restauran sus cuentas locales.

## Controles de correo y archivos

- **Confirmaciones.** La beta prepara la carta desde un encargo, asocia el PDF al ID y registra el intento antes de entregar el mensaje a Outlook. Busca una coincidencia en **Elementos enviados** para conciliar la evidencia. Un estado incierto conserva el bloqueo. El auditor verifica los mensajes y decide cuándo marcar una respuesta.
- **Encuestas.** Se envían enlaces individuales de Forms. Tecnología requiere dos enlaces. Los destinatarios y las copias se validan antes del envío. Un aviso de Forms queda pendiente de comprobación por el auditor.
- **Archivos.** La beta usa `clamscan` de `PATH` o una ruta absoluta en `CROWE_CLAMSCAN`. Revisa las cargas de Excel, los PDF firmados y los correos y adjuntos que se van a archivar. El límite de análisis de la aplicación es 100 MiB por archivo. Un fallo de verificación o una detección impide completar la operación. Un `.msg` anterior al control se conserva en disco, con descarga bloqueada hasta su revisión por el canal corporativo.
- **Enlaces.** Microsoft Forms tiene formatos de respuesta admitidos. Para el cuerpo del correo la beta comprueba HTTPS y los dominios exactos permitidos. TI puede configurar `CROWE_TRUSTED_LINK_HOSTS` para destinos aprobados de la firma. La política del buzón cubre el filtrado antes de la entrega y la reputación en tiempo de clic. [Configuración de análisis y enlaces](../Crowe_Auditoria_V8_7_8_beta/README.md#verificación-de-archivos-y-enlaces)

## Validación y pendientes antes de distribuir

- Las 85 pruebas automatizadas del estado documentado pasaron localmente. Se usaron bases temporales, datos ficticios y dobles de Outlook y del antivirus. Las suites se ejecutan desde la raíz del repositorio.

  ```sh
  .venv/bin/python -m unittest discover -s tests -v
  PYTHONPATH=Crowe_Auditoria_V8_7_8_beta CROWE_DATA_DIR="$(mktemp -d)" \
    .venv/bin/python -m unittest discover -s Crowe_Auditoria_V8_7_8_beta/tests -v
  ```

- **Distribución Windows.** Falta compilar y probar el nuevo EXE en un perfil limpio y realizar una prueba con Outlook clásico, ClamAV y un buzón aprobado. Comprobar primer inicio, actualización con usuarios existentes, importación, envío, conciliación, respuesta y recuperación.
- **Aviso de tratamiento de datos.** Queda pendiente incorporar el texto y el enlace que apruebe la firma y verificarlos en una circularización, un recordatorio y una encuesta.
- **Envío masivo.** Queda pendiente confirmar con Camilo Suárez y TI el volumen operativo, el tamaño de lote y el procedimiento de recuperación ante un fallo.
- **Trabajo compartido y nuevo Outlook.** El piloto Graph requiere validación en el entorno de la firma. Quedan por trasladar las encuestas y los controles de contenido de la beta para cubrir el flujo completo mediante Graph.
