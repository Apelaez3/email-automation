# Circularización de auditoría

Aplicación web en español para preparar, enviar y seguir confirmaciones de **Clientes, Proveedores, Abogados, Bancos, Inversiones, Seguros y Vinculados**. Usa una muestra de Excel y las plantillas Word de la firma. En cada caso queda registrada la carta autorizada, el correo enviado, las respuestas recibidas y la conclusión del auditor.

[Guía técnica del aplicativo](docs/guia-tecnica-circularizaciones.md) · [Manual rápido para auditores (PDF)](output/pdf/manual-rapido-circularizaciones-crowe.pdf)

| Si quieres… | Usa… |
| --- | --- |
| Practicar en tu equipo | La [instalación local](#instalación-local-por-auditor). Cada equipo tiene sus propios casos y una bandeja de prueba. |
| Trabajar en las mismas auditorías con el equipo | El enlace HTTPS de una instancia compartida que configure TI. Los auditores entran desde el navegador y trabajan con una misma base de datos. |
| Probar Outlook con un buzón interno | La [configuración del piloto para TI](#piloto-de-outlook-para-ti). |
| Preparar encuestas o usar Outlook clásico en Windows | La [edición local 8.7.8 beta](#edición-local-878-beta). |

## Instalación local por auditor

Cada auditor necesita una copia completa del repositorio, un navegador y **Python 3.11 o posterior**. El entorno de Python se crea en cada equipo.

### macOS y Linux

Abre Terminal en la carpeta que contiene este README. Si usas otra ubicación, cambia primero a esa carpeta con `cd`. Comprueba la versión de Python antes de continuar. Si hace falta instalarlo, usa el instalador oficial en macOS o el gestor de paquetes de tu distribución en Linux. [Descargas oficiales de Python para macOS](https://www.python.org/downloads/macos/)

```sh
python3 --version
python3 -m venv .venv
.venv/bin/python -m pip install -r requirements.txt
CIRC_MODE=demo .venv/bin/python -m circular
```

Abre <http://127.0.0.1:8080/> y verifica que la página diga **Modo demostración**.

### Windows con WSL 2

En Windows, ejecuta el servidor dentro de Ubuntu en WSL 2. Si WSL aún no está instalado, abre PowerShell como administrador, ejecuta el siguiente comando y reinicia cuando Windows lo solicite. En un equipo administrado, TI puede habilitar WSL. [Guía oficial de instalación de WSL](https://learn.microsoft.com/es-es/windows/wsl/install)

```powershell
wsl --install -d Ubuntu
```

Abre **Ubuntu** desde el menú Inicio. Guarda la copia del proyecto en tu carpeta personal de Ubuntu, por ejemplo `~/circularizacion`, y ejecuta estos comandos desde allí.

```sh
sudo apt update
sudo apt install python3 python3-venv
cd ~/circularizacion
python3 --version
python3 -m venv .venv
.venv/bin/python -m pip install -r requirements.txt
CIRC_MODE=demo .venv/bin/python -m circular
```

Abre <http://127.0.0.1:8080/> desde el navegador de Windows. [Acceso a aplicaciones de WSL desde Windows](https://learn.microsoft.com/es-es/windows/wsl/networking)

### Volver a abrir y conservar los casos

- **Arrancar otro día.** Desde la misma carpeta, ejecuta `CIRC_MODE=demo .venv/bin/python -m circular` y abre <http://127.0.0.1:8080/>.
- **Detener.** Pulsa `Ctrl+C` en la terminal donde corre el servidor. Los casos, adjuntos y el historial se guardan en `data/demo.sqlite3`. Usa la misma carpeta de datos para retomarlos.
- **Si el puerto está ocupado.** Ejecuta `CIRC_MODE=demo CIRC_PORT=8081 .venv/bin/python -m circular` y abre <http://127.0.0.1:8081/>.
- **Vista previa en el navegador.** Si LibreOffice está instalado en el equipo que ejecuta la app y `soffice` está disponible en la terminal, aparece **Abrir vista previa**. Si el ejecutable está en otra ubicación, pasa su ruta con `CIRC_SOFFICE="/ruta/a/soffice" CIRC_MODE=demo .venv/bin/python -m circular`. Siempre puedes descargar la carta Word y revisarla allí.
- **Práctica independiente.** Para iniciar una sesión de prueba con datos nuevos, usa `CIRC_MODE=demo CIRC_DATA_DIR="$PWD/data/practica" .venv/bin/python -m circular`. La demostración usa buzones ficticios y guarda el correo en la bandeja local.

## Cómo funciona la aplicación

| Vista | Qué harás |
| --- | --- |
| **Mis auditorías** | Crea o selecciona una auditoría por compañía y fecha de corte. Consulta qué cartas están listas, qué casos requieren seguimiento y qué respuestas debes revisar. |
| **Preparar envío** | Carga el Excel o registra un tercero manualmente. Revisa la validación por fila y aplica las filas válidas. Descarga las cartas en ZIP e incorpora los PDF firmados por lote. Abre cada caso para revisar la carta. Una nueva carga de la misma muestra conserva el caso y su historial. |
| **Detalle del caso** | Comprueba carta, destinatario y buzón. Si se exige firma, carga la versión firmada en PDF o DOCX. Autoriza el archivo final y envía el correo individual. Consulta el original, los anexos y la línea de tiempo. Aquí registras saldos, moneda, diferencia y conclusión, y cierras el caso cuando la evidencia sea suficiente. |
| **Seguimiento** | Revisa los vencimientos y exporta el seguimiento a Excel. Sincroniza la bandeja y vincula los mensajes que requieren revisión manual. Configura el plazo inicial y el intervalo de recordatorios si administras la auditoría. |

Una respuesta sustantiva suspende el recordatorio general. Una respuesta parcial permite solicitar la información faltante desde el caso. Una ausencia automática deja pendiente la confirmación y un rebote lleva a revisar el correo del tercero. La recepción de un correo deja la decisión de cierre en manos del auditor.

El acceso a una auditoría y el permiso de envío desde un buzón se asignan por separado. En la demostración, **Laura Méndez** administra la auditoría, **Mateo Ruiz** revisa y puede enviar desde el buzón ficticio, e **Inés Torres** prepara los casos.

En **Preparar envío**, quien administra la auditoría puede completar los **Datos comunes para las cartas** antes de usar la plantilla simplificada o el formulario manual. Si se configura una sigla, los terceros nuevos sin ID reciben un identificador como `CXP-HZN-202512-001`. Usa el nombre del Word del ZIP al guardar el PDF y abre **Cargar PDF firmados en lote** para asociarlo a su caso. La carga conserva las firmas que ya se registraron. Revisa y autoriza cada nueva versión desde el caso.

### Recorrido de prueba

1. En **Mis auditorías**, abre **Distribuidora Horizonte S.A.S.**, al **31/12/2025**. En **Preparar envío**, descarga y vuelve a cargar **Muestra ficticia.xlsx**. Revisa las cuatro filas válidas y el error de correo en la fila 6. Aplica las filas válidas. Repite la carga para comprobar que aparecen como conservadas.
2. Abre **Almacenes Aurora** o **Suministros Boreal**. Descarga la carta o usa la vista previa. Revisa compañía, corte, buzón, destinatario y archivo. Si el encargo exige firma, incorpora la copia firmada en PDF o DOCX, vuelve a revisarla y autoriza esa versión. Pulsa **Enviar a bandeja local** y consulta el correo original en el caso.
3. En **Simular una respuesta**, elige **Ausencia automática** y observa que el caso continúa pendiente. Simula **Respuesta parcial** y envía una **solicitud de faltantes**, por ejemplo «Detalle de anticipos». Usa otro caso para probar **Rebote**, corregir el correo y autorizar una nueva carta. La opción **Respuesta de otro remitente** lleva el correo a **Mensajes para vincular** en Seguimiento.
4. Cambia a **Mateo Ruiz** para retomar un caso. Revisa los correos y anexos, registra los saldos y la conclusión, confirma la suficiencia de la evidencia y cierra el caso. **Inés Torres** tiene acceso de preparación. Desde **Seguimiento**, exporta a Excel y verifica el responsable, el estado, la última gestión, la próxima acción y la referencia a la evidencia.

## Arquitectura

| Carpeta | Contenido |
| --- | --- |
| `circular/` | Aplicación web para demostración y Graph, con sus pantallas, flujo y Excel ficticio en `recursos/`. |
| `Crowe_Auditoria_V8_7_8_beta/` | Edición local para Outlook clásico y encuestas, con sus iniciadores, plantillas HTML, Excel base y las siete plantillas Word que usan ambas aplicaciones. Esta carpeta se puede distribuir completa para abrir la beta por separado. |
| `data/` | Bases SQLite locales, evidencias y otros datos de ejecución. Git ignora esta carpeta. |
| `docs/historico/` | Código de referencia de la V7.3 y notas de distribución anteriores. |

![Diagrama de arquitectura de Circularización. El navegador usa Flask y Waitress. El flujo procesa Excel y Word y guarda casos y evidencias en SQLite. El correo funciona con bandejas locales en demostración o con Microsoft Graph y Exchange Online en el piloto.](docs/arquitectura.png)

El navegador se comunica con el servidor web. En ese servidor se valida la muestra, se rellenan los controles de Word y se ejecuta el proceso periódico que sincroniza la bandeja y revisa los vencimientos. SQLite conserva los casos, las cartas, los adjuntos y los eventos. La demostración usa `demo.sqlite3` y el piloto usa `graph.sqlite3`. En el piloto, Microsoft Entra autentica al usuario y Microsoft Graph comunica el servicio con Exchange Online.

<details>
<summary>Ver el código Mermaid del diagrama</summary>

```mermaid
flowchart TD
    U["Navegador del auditor"] <-->|HTTP local o HTTPS de la firma| W["Aplicación web · Flask + Waitress<br/>Auditorías, cartas y autorizaciones"]
    W --> O["Excel y Word<br/>Importar, generar y exportar"]
    W <-->|Casos y evidencias| S[("SQLite<br/>Una base por modo")]
    W --> C["Servicio de correo<br/>Envío, sincronización y recordatorios"]
    W -.->|Inicio de sesión corporativo| E["Microsoft Entra ID"]
    C <-->|Demostración| D["Bandejas locales<br/>Envíos y respuestas simuladas"]
    C <-->|Piloto Outlook| G["Microsoft Graph"]
    G <-->|Envíos y respuestas| X["Exchange Online<br/>Buzón personal o compartido"]
    classDef web fill:#17394e,stroke:#17394e,color:#fff
    classDef local fill:#e8f3f5,stroke:#3b7d8c,color:#142d3b
    classDef cloud fill:#eeedf7,stroke:#76639c,color:#29213e
    class W,C web
    class O,S,D local
    class E,G,X cloud
```

</details>

## Relación con los archivos originales

| Origen | Uso |
| --- | --- |
| `BD!tblConfirmaciones` y `Terceros` | Se admiten ambas fuentes de importación. Amplía `tblConfirmaciones` hasta la última fila cuando uses el Excel original. Para la carga simplificada, descarga la plantilla desde **Preparar envío**. |
| `_IdCircularizacion` | Identificador estable dentro de la auditoría. Si falta, la aplicación reconoce el caso por tipo y nombre normalizado del tercero y asigna un consecutivo a los casos nuevos cuando hay una sigla configurada. Para dos casos del mismo tipo y tercero, asigna un ID distinto a cada uno. |
| `TIPO DE CARTA`, `CorreoContacto` | Seleccionan la plantilla y el destinatario externo. Los datos del tercero se validan antes de generar el Word. |
| `DestinatarioCliente` | Contacto interno de la compañía auditada para gestionar la firma. Se muestra en el caso y se exporta. La incorporación de la copia firmada se realiza desde el caso. |
| Compañía, fechas y correos de auditoría | La compañía y el corte se toman de la auditoría. Si el Excel los informa, deben coincidir. Los dos controles de correo de auditoría en Word y el `Reply-To` usan el buzón de respuesta supervisado. El plazo inicial y el intervalo se configuran en Seguimiento. Si `FechaLimiteRespuesta` se completa, fija el vencimiento de ese caso. |
| `_EstadoProceso`, `_DestinatarioEfectivo`, `_FechaHoraEnvio`, `_MessageId`, `_FechaHoraRespuesta` y rutas | Los valores heredados importados quedan como referencia de origen. El estado, el destinatario efectivo, las fechas, las referencias de correo y los archivos del flujo nuevo se registran con sus propios eventos y se exportan desde la aplicación. |

El generador usa las etiquetas de los controles de contenido de Word, incluidas sus apariciones repetidas. Los originales se mantienen intactos. La plantilla de Clientes contiene el texto «PAPEL MEMBRETE DE LA COMPAÑÍA». Si el encargo requiere el membrete definitivo, incorpora la versión lista para emitir antes de autorizarla. El valor autorizado queda vinculado al archivo, su huella SHA256, el destinatario, el usuario y la fecha.

## Piloto de Outlook para TI

### Preparación del entorno

- Ejecutar la aplicación en un servidor Linux o macOS de la firma, con un proxy inverso HTTPS y un directorio local persistente de acceso restringido. Hacer copias de seguridad de SQLite con su API de respaldo o con el servicio detenido. Ejecutar una instancia para el piloto. Los recordatorios se procesan mientras el servicio está activo.
- Registrar dos aplicaciones de un solo tenant en Microsoft Entra ID. La aplicación web usa OpenID Connect con flujo de código y PKCE. Registrar la URL exacta `https://<servidor>/acceso/callback`, exigir asignación a usuarios autorizados en la aplicación empresarial y aplicar las políticas corporativas de acceso. La aplicación web autentica al integrante por su ID de objeto. Sus permisos de auditoría se asignan en **Acceso del equipo**. [OpenID Connect en Microsoft Entra](https://learn.microsoft.com/en-us/entra/identity-platform/v2-protocols-oidc)
- La segunda aplicación es la identidad de servicio de Exchange Online. Configurar un principal de servicio en Exchange y usar RBAC para asignarle `Application Mail.ReadWrite` y `Application Mail.Send` únicamente en el buzón de salida. Cuando el buzón de respuesta sea otro, `Application Mail.Read` basta para ese buzón. Comprobar las asignaciones con `Test-ServicePrincipalAuthorization`. Revisar los permisos equivalentes concedidos directamente en Entra porque se suman al alcance de Exchange. [RBAC para aplicaciones en Exchange Online](https://learn.microsoft.com/en-us/exchange/permissions-exo/application-rbac)
- Para un **buzón personal**, elegir un buzón Exchange Online interno de prueba y asignar su permiso de envío en la app solo a la persona titular y a las excepciones que apruebe TI. Para un **buzón compartido**, limitar el servicio al buzón compartido y asignar en la app los ID de objeto de los integrantes habilitados. El servicio usa `/users/{buzón}` con permisos de aplicación en ambos casos. La pertenencia a una auditoría se comprueba por separado. En el piloto la dirección SMTP principal debe identificar el buzón en Graph, y conviene usar una bandeja de respuesta dedicada al proceso.

### Variables del servidor

| Variable | Valor |
| --- | --- |
| `CIRC_MODE` | `graph` para Outlook. Por defecto, `demo`. |
| `CIRC_SECRET` | Clave de sesión aleatoria, al menos 32 caracteres. |
| `CIRC_PUBLIC_URL` | URL HTTPS de la aplicación, por ejemplo `https://circular.interno.example`. |
| `CIRC_TENANT` | ID del tenant de Entra. |
| `CIRC_WEB_CLIENT`, `CIRC_WEB_SECRET` | ID y credencial de la aplicación web. |
| `CIRC_MAIL_CLIENT`, `CIRC_MAIL_SECRET` | ID y credencial de la aplicación de servicio de Exchange. |
| `CIRC_SENDERS`, `CIRC_REPLIES` | Direcciones SMTP de salida y de respuesta aprobadas por TI, separadas por comas. El administrador elige los buzones al crear la auditoría. |
| `CIRC_MAIL_GRANTS` | JSON de buzón a lista de ID de objeto autorizados. Ejemplo de estructura `{"auditoria@firma.example":["00000000-0000-0000-0000-000000000001"]}`. |
| `CIRC_ENABLE_GRAPH_SEND`, `CIRC_PILOT_TO` | El envío se habilita con `1` cuando TI lo autorice. Requiere una lista de direcciones internas exactas y separadas por comas que recibirán los mensajes de prueba. |
| `CIRC_INBOX_FOLDER`, `CIRC_POLL_SECONDS` | Carpeta supervisada de Graph (`inbox` por defecto o ID de carpeta) y frecuencia de consulta (60 segundos por defecto). Si el buzón de salida es distinto, se vigila también su Inbox para detectar rebotes. Si comparten buzón y configuras una carpeta específica, enruta los rebotes hacia esa carpeta. Un ID de carpeta solo corresponde al buzón que la contiene. |
| `CIRC_DATA_DIR`, `CIRC_HOST`, `CIRC_PORT`, `CIRC_SOFFICE` | Directorio de datos, host de escucha (127.0.0.1), puerto (8080) y ruta opcional de LibreOffice para la vista previa de cartas generadas. |

Inyectar las credenciales mediante el gestor de secretos o servicio de ejecución de la firma. Mantener el tráfico de respuesta en la carpeta supervisada hasta que se archive. Si varias auditorías usan esa bandeja, para vincular un mensaje ambiguo se requiere acceso de revisión a todas ellas. La bandeja conserva el MIME de respuestas detectadas por referencia, remitente conocido o asunto de confirmación y sus anexos. Los mensajes sin ninguna señal de circularización se omiten.

### Qué validar en el tenant

1. Probar el inicio de sesión corporativo, la pertenencia a la auditoría y el permiso independiente para enviar desde el buzón elegido.
2. Autorizar una carta dirigida al destinatario interno permitido. Verificar en **Enviados** que Graph conservó el remitente, el destinatario, el `Reply-To` y los bytes del adjunto. El servicio conserva el ID inmutable del borrador y compara la copia de Enviados. Si la solicitud de envío queda incierta, consulta el buzón y deja el intento pendiente hasta confirmar el resultado. TI debe comprobar Enviados, Borradores y la traza de Exchange ante una discrepancia persistente. [Envío de un borrador](https://learn.microsoft.com/en-us/graph/api/message-send) · [ID inmutables](https://learn.microsoft.com/en-us/graph/outlook-immutable-id)
3. Responder desde el buzón interno y verificar la sincronización incremental, el original .eml, los anexos, los cambios de remitente, un rebote y una ausencia automática. Las respuestas ordinarias quedan para revisión del auditor, quien identifica faltantes y decide el cierre. [Consulta incremental de mensajes](https://learn.microsoft.com/en-us/graph/api/message-delta) · [Obtención del MIME](https://learn.microsoft.com/en-us/graph/outlook-get-mime-message)

El piloto está preparado para Exchange Online. La validación con credenciales y buzones corporativos queda pendiente.

## Edición local 8.7.8 beta

La beta incluye encuestas de Fraude, SAGRILAFT, PTEE y Tecnología, creación de encargos desde Excel, envíos seleccionados y seguimiento con Outlook clásico. En macOS puedes preparar cartas y encuestas. El correo de la beta requiere Outlook clásico en Windows. Consulta los detalles de operación y respaldo en el [README de la beta](Crowe_Auditoria_V8_7_8_beta/README.md).

Desde la raíz del proyecto, instala las dependencias de `requirements.txt` en el entorno y ejecuta:

```sh
.venv/bin/python -m circular beta
```

Abre [Circularizaciones Crowe](http://127.0.0.1:5050). Este comando guarda la base y las evidencias de la beta en `data/beta/`. Para abrir datos de otra instalación, configura `CROWE_DATA_DIR` con la ruta que contiene su `prueba.sqlite` y el directorio de evidencias. La primera pantalla indica cómo crear la cuenta de administrador. [Primer acceso y cuentas](Crowe_Auditoria_V8_7_8_beta/README.md#primer-acceso-y-cuentas)

## Pruebas locales

```sh
.venv/bin/python -m unittest discover -s tests -v
```

La suite cubre reimportación y doble envío concurrente, adjunto exacto, controles repetidos y estructura de Word, permisos, firma, conciliación con un Graph simulado, respuestas, recordatorios, cierre, exportación y persistencia. Las pruebas usan una base temporal y correos de demostración.

Para ejecutar la suite de la beta con una carpeta temporal para su arranque:

```sh
PYTHONPATH=Crowe_Auditoria_V8_7_8_beta CROWE_DATA_DIR="$(mktemp -d)" \
  .venv/bin/python -m unittest discover -s Crowe_Auditoria_V8_7_8_beta/tests -v
```
