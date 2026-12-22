# Circularizaciones | Auditoría — Crowe
**Versión 7.3 · Guía de instalación y operación · Uso interno autorizado**

## 1. ¿Para qué sirve?
Gestiona confirmaciones externas por encargo: importa terceros, genera cartas Word, recibe PDF firmados, envía correos individuales en lote mediante Outlook clásico y registra respuestas y seguimiento. Incluye el capítulo metodológico de confirmaciones externas para consulta. La recepción de un correo no equivale a validar su contenido como evidencia de auditoría.

## 2. Antes de instalar
- Computador Windows, con permisos de instalación autorizados por TI.
- Python 3 (la prueba original utilizó 3.13). Si no está instalado, descargar desde https://www.python.org/downloads/windows/ y marcar **Add Python to PATH** al instalar.
- Outlook **clásico** de escritorio, abierto y configurado con una única cuenta corporativa, que debe coincidir con el remitente del encargo. Configurar la firma predeterminada para mensajes nuevos.
- Conexión a internet para instalar dependencias y enviar/recibir correo; navegador Edge o Chrome. Word y Excel para revisar los documentos descargados.
- No requiere Power Automate, Graph ni un servidor externo. Las licencias corporativas de Office siguen siendo necesarias según corresponda.

## 3. Primera instalación (sin conocimientos técnicos)
1. Recibir el archivo `Circularizaciones_Crowe_V7_3.zip` de una fuente interna autorizada.
2. Clic derecho sobre el ZIP → **Extraer todo**. Elegir una carpeta privada del equipo. No ejecutar desde dentro del ZIP.
3. Abrir la carpeta extraída y hacer doble clic en `INICIAR.bat` (puede aparecer como INICIAR si Windows oculta extensiones).
4. Se abrirá una ventana negra. El instalador crea un entorno Python privado e instala las dependencias. Esperar hasta que aparezca la dirección web y el servidor esté iniciado. Si TI bloquea la instalación, solicitar asistencia; no desactivar controles de seguridad.
5. Abrir el navegador y escribir **http://127.0.0.1:5050/**. No es una página pública: funciona en el propio computador.
6. Mantener abierta la ventana negra y Outlook mientras se trabaja. No es necesario instalar nuevamente Python cada día.

Para volver a entrar, ejecutar INICIAR.bat y abrir la misma dirección. El instalador comprueba las dependencias en cada inicio. Para cerrar, esperar que terminen los envíos y la sincronización, y cerrar la ventana del servidor (Ctrl+C). Cerrar solo el navegador no detiene el servidor.

## 4. Primer encargo y operación diaria
1. **Crear nuevo encargo:** diligenciar empresa auditada, NIT, ciudad, representante, cargo, correo del cliente para firma, correos de asistente y senior, cuenta Outlook remitente y fechas del período. Guardar.
2. **Encargos existentes:** elegir el cliente y corte correctos en el desplegable. Usar Editar encargo para corregir datos. No mezclar cartas de clientes distintos.
3. **Importar terceros:** descargar Excel simplificado, diligenciar las nueve columnas y cargarlo con Validar e importar. Mantener encabezados y tipos de carta. El ID puede quedar vacío para que el programa lo genere. Revisar los resultados de importación.
4. **Gestión de cartas:** descargar Word individual o ZIP de cartas. Remitir al cliente auditado para que incorpore membrete y firma. Revisar documentos antes de enviarlos a terceros.
5. **Carga masiva PDF firmados:** seleccionar los PDF correspondientes al encargo. Conservar el ID en cada nombre (ejemplo: `AUDM-001.pdf` o `CLIENTES_EMPRESA_AUDM-001.pdf`). Verificar que cada fila muestre PDF cargado. El programa no sobrescribe PDF ya asociados.
6. **Envío:** seleccionar las cartas disponibles y pulsar Enviar seleccionadas directamente. Cada tercero recibe su carta, con asunto que incluye ID, empresa y corte. Se utiliza la firma de Outlook y se copia al equipo auditor excluyendo remitente y destinatario duplicado. Outlook puede mostrar brevemente ventanas de mensajes; no hace falta pulsar Enviar en cada una. Revisar resultados antes de repetir cualquier envío.
7. **Seguimiento e informes:** abrir el tablero debajo de las cartas. Consultar fechas de los tres envíos, fecha de respuesta, estado, origen y observaciones. Usar Sincronizar Outlook ahora si se requiere actualización inmediata. Si una respuesta no conserva el ID, revisar el correo y registrar su fecha manualmente en la fila, con Marcar respondida. Conservar la evidencia manual en el expediente de auditoría.
8. **Exportar Excel:** descarga Seguimiento.xlsx con tres hojas: Resumen, Seguimiento e Historial. La tasa de respuesta corresponde a respondidas / enviadas. Revisar conciliación y archivar el informe en el expediente.

Tipos disponibles: ABOGADOS, BANCOS, CLIENTES, INVERSIONES, PROVEEDORES, SEGUROS y VINCULADOS.

## 5. Automatización y controles
- El proceso de fondo sincroniza Outlook al iniciar y aproximadamente cada cinco minutos después de terminar cada ciclo. No funciona si el servidor está cerrado o el equipo suspendido.
- Busca envíos en Elementos enviados (hasta 90 días), cotejando asunto, destinatario y PDF. Intenta recuperar evidencia de envío. Busca respuestas por ID en la bandeja de entrada y sus subcarpetas, desde el primer envío.
- Las respuestas identificadas y archivadas se marcan Respondida automáticamente. El código actual identifica respuestas por asunto/ID y fecha; no verifica por sí solo la identidad del remitente ni la validez del contenido. El auditor debe revisar el correo y sus anexos. Los rebotes bloquean recordatorios; las respuestas automáticas reconocidas no cuentan como confirmaciones.
- Recordatorios: cuatro días después del último envío, máximo tres envíos en total (inicial y dos recordatorios). Solo se ejecutan si hay evidencia de los envíos previos, no existe respuesta ni bloqueo y la sincronización no presenta errores. No son una garantía de entrega ni de ejecución en una hora exacta.
- Si aparece envío incierto o Revisar, comprobar Outlook (Enviados, Bandeja de salida y rebotes) antes de reintentar. No borrar registros para desbloquearlos sin revisar con soporte.

## 6. Arquitectura del aplicativo
![Arquitectura local](Arquitectura_V7_3.png)

El navegador presenta formularios HTML generados por Flask. Python valida datos, genera documentos con las plantillas Word y procesa Excel mediante openpyxl; lxml permite reemplazar campos en los documentos. SQLite guarda los encargos, terceros, PDF firmados y estados. pywin32 conecta Python con Outlook clásico mediante COM; Outlook usa la cuenta corporativa para enviar y recibir mensajes. El proceso de fondo consulta Outlook, archiva evidencias y actualiza SQLite. El navegador consulta los resultados y descarga informes.

## 7. Archivos y copias de seguridad
| Archivo o carpeta | Función |
|---|---|
| INICIAR.bat | Arranque e instalación de dependencias |
| app.py | Código fuente del aplicativo |
| requirements.txt | Dependencias Python |
| plantillas/ | Siete modelos Word |
| static/ | Logo y capítulo metodológico PDF |
| Base de datos confirmaciones.xlsx | Base original de referencia |
| prueba.sqlite | Encargos, terceros, PDF firmados, envíos y respuestas; se crea al usar el aplicativo |
| evidencias/ | Correos MSG y anexos archivados por ID; se crea al archivar |
| ultima_sincronizacion.txt | Diagnóstico del último ciclo |
| seguimiento.log | Errores del proceso de fondo, si ocurren |
| .venv/ | Entorno Python local, regenerable |

Cerrar el aplicativo antes de respaldar. Copiar la carpeta completa a una ubicación corporativa autorizada; como mínimo conservar prueba.sqlite y evidencias/ juntas. Los archivos Word descargados y evidencias manuales deben conservarse también en el expediente. No compartir bases de datos de clientes por canales no autorizados.

## 8. Actualizar o compartir
Para actualizar: cerrar la versión anterior, respaldarla, extraer la nueva versión en otra carpeta, copiar prueba.sqlite y evidencias/ de la anterior y ejecutar el nuevo INICIAR.bat. No reemplazar el app.py nuevo con el antiguo. Verificar encargos, PDF y seguimiento antes de enviar.

Para distribuir a otro auditor: entregar el ZIP limpio y este README, sin prueba.sqlite ni evidencias de clientes. Cada instalación tiene sus propios encargos. La versión 7.3 no tiene servidor central, usuarios autenticados, permisos por encargo ni sincronización entre computadores. No usar una misma base SQLite compartida en red como solución multiusuario. Una futura arquitectura centralizada requeriría aprobación de TI y desarrollo adicional.

## 9. Si algo no funciona
| Situación | Qué hacer |
|---|---|
| Python no se reconoce | Instalar Python con Add Python to PATH; cerrar y abrir nuevamente el instalador. |
| La página no abre | Confirmar que INICIAR.bat sigue activo y que la dirección es http://127.0.0.1:5050/. |
| Error al instalar dependencias | Revisar conexión y solicitar a TI permisos o acceso al repositorio de paquetes. |
| No permite enviar | Confirmar Outlook clásico, única cuenta y coincidencia con el remitente del encargo. |
| PDF rechazado | Revisar ID, encargo seleccionado, archivo PDF válido y si ya estaba cargado. |
| No detecta respuesta | Revisar asunto con ID, cuenta original, fecha, bandeja y diagnóstico; registrar manualmente si procede. |
| Envío incierto | Revisar Outlook antes de reintentar para evitar duplicados. |
| No aparece evidencia | Verificar que se copió evidencias/ y consultar el diagnóstico de sincronización. |

## 10. Alcance de validación
Documento elaborado a partir de app.py, INICIAR.bat, requirements.txt y contenido del ZIP V7.3. El usuario confirmó el funcionamiento de esta versión en su equipo. Antes de desplegar a otros auditores, realizar una prueba controlada con datos ficticios, comprobar firma, destinatarios, respuestas, exportación y ciclo de recordatorios. La ejecución en otros perfiles Windows/Outlook y el ciclo completo de recordatorios no han sido verificados independientemente. El aplicativo es una herramienta de apoyo, no sustituye el juicio profesional ni los procedimientos de auditoría.
