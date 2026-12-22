from flask import Flask, request, render_template_string, send_file, redirect, url_for, flash
from openpyxl import load_workbook, Workbook
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.worksheet.datavalidation import DataValidation
from lxml import etree as E
from contextlib import closing, contextmanager
from pathlib import Path
from io import BytesIO
import zipfile,re,uuid,datetime,sqlite3,json,sys
import hashlib
# Explicit import for frozen pywin32 datetime conversion.
import datetime
if sys.platform == "win32":
 import win32timezone
import logging
from access import install_access
from browser_security import install_browser_security
from circularization_ids import (
 COMPANY_CODE_FIELD, ID_PATTERN, initialize_reservations,
 next_circularization_id, normalize_company_code, reserve_id,
)
from observability import (
 ERROR_LABELS, SYNC_COUNTS, SYNC_ERRORS, VERSION, SyncDiagnostics,
 duration_ms, error_type, install_http_logging, log_event, utc_now,
)
BASE=Path(__file__).resolve().parent
import os
from email_validation import issue as email_issue, require as require_email, retry_dns, require_team
DATA=Path(os.environ.get("CROWE_DATA_DIR",str(BASE)))
DATA.mkdir(parents=True,exist_ok=True)
app=Flask(__name__); app.config['MAX_CONTENT_LENGTH']=512*1024*1024
TELEMETRY = install_http_logging(app, DATA/'telemetria.jsonl')
validate_form = install_browser_security(app)
OUTLOOK_AVAILABLE = sys.platform == 'win32'
OUTLOOK_REQUIRED = 'El envío, la sincronización de respuestas y los recordatorios requieren Outlook clásico en Windows.'
SYNC_INTERVAL_SECONDS = 300
OBSERVATION_STARTED_AT = utc_now()

@app.context_processor
def template_context():
 return dict(outlook_available=OUTLOOK_AVAILABLE,outlook_required=OUTLOOK_REQUIRED,app_version=VERSION,company_code_field=COMPANY_CODE_FIELD)

NS={'w':'http://schemas.openxmlformats.org/wordprocessingml/2006/main'}
TYPES={p.stem:p for p in (BASE/'plantillas').glob('*.docx')}
with (BASE/'Base de datos confirmaciones.xlsx').open('rb') as source, closing(load_workbook(source,read_only=True)) as workbook:
 with closing(workbook['BD'].values) as values:HEAD=list(next(values))
THIRD_LEGACY=["_IdCircularizacion","TIPO DE CARTA","NombreTercero","CorreoContacto","NombreContacto","CargoContacto","DireccionTercero","TelefonoTercero","CiudadTercero"]
THIRD_FIELDS=[('TIPO DE CARTA','Tipo de carta'),('NombreTercero','Nombre o razón social del tercero'),('NombreContacto','Nombre del funcionario destinatario'),('CargoContacto','Cargo del funcionario'),('CorreoContacto','Correo electrónico del destinatario'),('DireccionTercero','Dirección del tercero'),('TelefonoTercero','Teléfono del tercero'),('CiudadTercero','Ciudad del tercero')]
THIRD=[h for h,l in THIRD_FIELDS]
THIRD_DISPLAY=['ID de circularización']+[l for h,l in THIRD_FIELDS]
GROUPS=[("Cliente de revisoría fiscal",["NombreCompaniaAuditada",COMPANY_CODE_FIELD,"NitCompaniaAuditada","CiudadCompania","NombreRepresentanteLegal","CargoFirmante","DestinatarioCliente"]),("Equipo auditor",["CorreoAsistenteAuditoria","CorreoSeniorAuditoria","CorreoRemitente"]),("Periodo",["FechaCorte","FechaIniciodeCorte","FechaFinaldecorte","PeriodoAuditado","FechaEmision","FechaLimiteRespuesta"])]
COMMON=[h for _,hs in GROUPS for h in hs]
LABELS=dict(zip(COMMON,['Razón social','Sigla de la compañía auditada','NIT','Ciudad','Representante legal','Cargo del firmante','Correo del cliente para firma','Correo del asistente','Correo del senior','Cuenta Outlook remitente','Fecha de corte','Inicio del período','Fin del período','Año auditado','Fecha de emisión','Fecha límite de respuesta']))
JOB_HEADERS=[LABELS[h] for h in COMMON]
OPTIONAL=set(THIRD_LEGACY[4:])
THIRD=["_IdCircularizacion"]+THIRD
@contextmanager
def db():
 with closing(sqlite3.connect(DATA/'prueba.sqlite')) as c, c:
  c.execute('create table if not exists registros(id text primary key, datos text)')
  c.execute('create table if not exists encargos(id text primary key, datos text)')
  yield c

install_access(app, db, lambda: DATA)
app.before_request(validate_form)

def fields(xml):
 return [(p,p.xpath('.//w:t',namespaces=NS)) for p in xml.xpath('//w:p',namespaces=NS)]
def required(path):
 with zipfile.ZipFile(path) as z:
  return {m for n in z.namelist() if re.match(r'word/(document|header\d+|footer\d+)\.xml$',n) for p,ts in fields(E.fromstring(z.read(n))) for m in re.findall(r'\[([^\]]+)\]',''.join(t.text or '' for t in ts)) if m!='s'}

def generate(d):
 d=dict(d); d['NombreTercero']=d['NombreTercero'].upper(); d['NombreContacto']=d.get('NombreContacto','').upper(); path=TYPES[d['TIPO DE CARTA']]; out=BytesIO()
 d['_IdCircularizacion']=''
 for h in COMMON:
  if h.startswith('Fecha') and d.get(h):d[h]=longdate(d[h])
 with zipfile.ZipFile(path) as src,zipfile.ZipFile(out,'w') as dst:
  for item in src.infolist():
   data=src.read(item.filename)
   if re.match(r'word/(document|header\d+|footer\d+)\.xml$',item.filename):
    xml=E.fromstring(data)
    for p,ts in fields(xml):
     original=''.join(t.text or '' for t in ts)
     pos=0; spans=[]
     for t in ts:
      v=t.text or ''; spans.append((t,pos,pos+len(v))); pos+=len(v)
     for m in reversed(list(re.finditer(r'\[([^\]]+)\]',original))):
      if m[1] not in d: continue
      start,end=m.span()
      # process backwards so positions before replacement remain unchanged
      for t,a,b in spans:
       if a<end and b>start:
        v=t.text or ''; lo=max(0,start-a); hi=min(b-a,end-a)
        t.text=v[:lo]+(str(d[m[1]]) if a<=start<b else '')+v[hi:]
        t.set('{http://www.w3.org/XML/1998/namespace}space','preserve')
     # Remove orphan labels only in optional contact paragraphs.
     if not d.get('NombreContacto') and re.fullmatch(r'\s*Atn\.?\s*\[NombreContacto\]\s*',original,re.I) or not d.get('TelefonoTercero') and re.fullmatch(r'\s*Tel\.?\s*\[TelefonoTercero\]\s*',original,re.I):
      for t in ts:t.text=''
     # no changes to layout or styles
    data=E.tostring(xml,encoding='UTF-8',xml_declaration=True,standalone=True)
   dst.writestr(item,data)
 out.seek(0);return out

def val(v):
 return v.strftime('%d/%m/%Y') if isinstance(v,(datetime.date,datetime.datetime)) else str(v).strip() if v is not None else ''
PAGE='''<!doctype html><html lang="es"><meta charset="utf-8"><title>Circularizaciones</title><style>body{font:15px system-ui;background:#eef2f7;color:#18304c;margin:0}header{background:#18304c;color:white;padding:24px 5%}main{max-width:1100px;margin:auto;padding:25px}section{background:white;padding:22px;border-radius:12px;margin-bottom:18px}button,a.btn{background:#205b94;color:white;padding:10px 16px;border:0;border-radius:6px;text-decoration:none;cursor:pointer}table{width:100%;border-collapse:collapse}td,th{text-align:left;padding:12px;border-bottom:1px solid #ddd}small{color:#52677c}input,select{padding:9px;max-width:100%}.error{color:#a12626;white-space:pre-wrap}</style><link rel="stylesheet" href="/static/v81.css"><header><img src="/static/crowe_transparente.png" style="float:left;width:180px;margin:12px 24px 0 0;border-radius:4px"><h1>Circularizaciones | Auditoría</h1>Versión {{ app_version }} · Flujo unificado · Gestión de confirmaciones externas{% include 'access_bar.html' %}</header><main><nav><a href="/">Inicio</a></nav><section><h1 style="font-size:30px;margin-top:0">CONFIRMACIONES</h1>{% if not outlook_available %}<p>{{outlook_required}}</p>{% endif %}<div style="width:56px;height:3px;background:#f0b323"></div><p>La norma de auditoría pertinente es la NIA 505, Confirmaciones externas. La norma especifica que el objetivo del auditor, al utilizar procedimientos de confirmación externa, es diseñar y aplicar dichos procedimientos para obtener pruebas de auditoría pertinentes y fiables, aunque las normas internacionales de auditoría no exigen expresamente la utilización de confirmaciones externas.</p><p><strong>Manual de Auditoría Global de Crowe · Capítulo 27</strong></p>{% if can_access('download') %}<a class="btn" href="/static/Capitulo_27.pdf" target="_blank" rel="noopener">Consultar metodología de auditoría (PDF)</a>{% endif %}</section><details {% if not jobs %}open{% endif %}><summary style="font-size:22px;font-weight:700;cursor:pointer;padding:18px 22px;background:white;border-radius:12px;margin-bottom:18px">Crear nuevo encargo</summary>{% if can_access('edit') %}<section><h2>Crear encargo</h2><form method="post" action="/encargo"><input type="hidden" name="_csrf_token" value="{{ csrf_token() }}">{% for title,hs in groups %}<h3>{{title}}</h3><div style="display:grid;grid-template-columns:repeat(2,1fr);gap:12px">{% for h in hs %}<label>{{labels.get(h,h)}}<br><input name="{{h}}" required {% if h == company_code_field %}maxlength="20" pattern="[A-Za-z0-9]+" autocapitalize="characters"{% endif %} {% if h.startswith('Fecha') %}type="date"{% elif 'Correo' in h or h=='DestinatarioCliente' %}type="email"{% endif %} value="{{defaults.get(h,'')}}"></label>{% endfor %}</div>{% endfor %}<p><button>Guardar encargo</button></p></form></section></details>
<section aria-labelledby="importar-encargos">
 <h2 id="importar-encargos">Crear encargos desde Excel</h2>
 <p>Complete una fila por encargo en la hoja <strong>Encargos</strong>. Conserve los encabezados y use fechas en formato DD/MM/AAAA.</p>
 {% if can_access('download') %}<p><a href="{{ url_for('plantilla_encargos') }}">Descargar plantilla de encargos (.xlsx)</a></p>{% endif %}
 {% for message in get_flashed_messages(category_filter=['job_import']) %}<p role="status">{{ message }}</p>{% endfor %}
 {% if job_import_error %}<p class="error" role="alert">{{ job_import_error }}</p>{% endif %}
 <form method="post" action="{{ url_for('importar_encargos') }}" enctype="multipart/form-data">
  <input type="hidden" name="_csrf_token" value="{{ csrf_token() }}">
  <label>Archivo de encargos <input type="file" name="excel" accept=".xlsx" required></label>
  <button>Validar y crear encargos</button>
 </form>
</section>{% endif %}
<section><h2>Encargos existentes</h2><p class="error">{{error}}</p><form method="get" action="/confirmaciones"><select name="cliente" onchange="this.form.submit()"><option value="">Seleccione encargo</option>{% for i,d in jobs %}<option value="{{key(d)}}" {% if key(d)==cliente %}selected{% endif %}>{{d.NombreCompaniaAuditada}} | {{d.FechaCorte}}</option>{% endfor %}</select><noscript><button>Consultar</button></noscript></form>{% if selected_id %}<p><a class="btn" href="/editar/{{selected_id}}">Editar encargo</a></p><p>{{selected.NombreCompaniaAuditada}} | NIT {{selected.NitCompaniaAuditada}} | {{selected.CiudadCompania}} | {{selected.FechaCorte}}</p>{% endif %}</section>{% if can_access('edit') or can_access('download') %}<section><h2>Importar terceros</h2>{% if can_access('edit') %}<p>Seleccione el encargo y cargue el Excel. Deje el ID vacío para generarlo a partir del tipo de carta, la sigla y la fecha de corte. </p><form method="post" action="/importar" enctype="multipart/form-data"><input type="hidden" name="_csrf_token" value="{{ csrf_token() }}"><input type="hidden" name="encargo" value="{{selected_id or ''}}"><input type="hidden" name="cliente" value="{{cliente}}"><input type="file" name="excel" accept=".xlsx" required><button {% if not selected_id %}disabled{% endif %}>Validar e importar</button></form>{% if selected_id %}<details><summary>Registrar tercero manualmente</summary><form method="post" action="/importar"><input type="hidden" name="_csrf_token" value="{{csrf_token()}}"><input type="hidden" name="encargo" value="{{selected_id}}"><input type="hidden" name="manual" value="1"><div class="fields"><label>Tipo de carta<select name="TIPO DE CARTA">{% for t in ['VINCULADOS','ABOGADOS','SEGUROS','BANCOS','INVERSIONES','PROVEEDORES','CLIENTES'] %}<option>{{t}}</option>{% endfor %}</select></label>{% for h,l in third_fields[1:] %}<label>{{l}}<input name="{{h}}"></label>{% endfor %}</div><button>Guardar tercero</button></form></details>{% endif %}{% endif %}{% if can_access('download') %}<a href="/terceros">Descargar Excel simplificado</a> · <a href="/consolidado?cliente={{cliente|urlencode}}">Exportar consolidado</a> · <a href="/base">Base original (referencia)</a>{% endif %}</section>{% endif %}<section><h2>Gestión de cartas y envío ({{rows|length}})</h2>{% if cliente %}{% if can_access('download') %}<p><a class="btn" href="/lote?cliente={{cliente|urlencode}}">Descargar cartas Word en ZIP</a></p>{% endif %}{% if can_access('edit') %}<h3>Carga masiva PDF firmados</h3><form method="post" action="/masivos" enctype="multipart/form-data"><input type="hidden" name="_csrf_token" value="{{ csrf_token() }}"><input type="hidden" name="cliente" value="{{cliente}}"><input type="file" name="pdfs" multiple accept=".pdf" required><button>Cargar PDF masivamente</button></form>{% endif %}{% if outlook_available and can_access('send') %}<form id="batchsend" method="post" action="/enviar" onsubmit="return confirm('¿Autoriza el envío de las cartas seleccionadas?')"><input type="hidden" name="_csrf_token" value="{{ csrf_token() }}"><input type="hidden" name="cliente" value="{{cliente}}"><p>Remitente: {{selected.CorreoRemitente or 'Sin configurar: edite el encargo'}}</p><button type="button" onclick="document.querySelectorAll('input[name=ids]:not(:disabled)').forEach(x=>x.checked=true)">Seleccionar todas disponibles</button> <button {% if not selected.CorreoRemitente %}disabled{% endif %}>Enviar seleccionadas directamente</button></form>{% endif %}<table><tr>{% if outlook_available and can_access('send') %}<th></th>{% endif %}<th>ID</th><th>Tercero</th><th>Tipo</th><th>Correo electrónico del destinatario</th><th>Documento</th><th>Firma</th><th>Estado</th></tr>{% for id,d in rows %}{% set e,r,n,b=tr.get(id,([], '', '',0)) %}<tr>{% if outlook_available and can_access('send') %}<td><input form="batchsend" type="checkbox" name="ids" value="{{id}}" {% if id not in signed or e or r or b or email_issue(d.CorreoContacto,approved=d.get('_correo_autorizado')==d.CorreoContacto) %}disabled{% endif %}></td>{% endif %}<td>{{id}}</td><td>{{d.NombreTercero}}</td><td>{{d['TIPO DE CARTA']}}</td><td>{{d.CorreoContacto}}{% set problem=email_issue(d.CorreoContacto,approved=d.get('_correo_autorizado')==d.CorreoContacto) %}{% if problem %}<p class="error">{{problem}}</p>{% if can_access('edit') and not e and not r and n!='Anulada' %}<form method="post" action="{{url_for('correct_recipient',id=id)}}"><input type="hidden" name="_csrf_token" value="{{csrf_token()}}"><input type="hidden" name="cliente" value="{{cliente}}"><input type="hidden" name="email" value="{{d.CorreoContacto}}"><button name="action" value="revalidate">Volver a validar</button><label><input type="checkbox" name="approve_email" value="1">Autorizo correo sospechoso o DNS no verificable</label><button name="action" value="edit">Autorizar</button></form>{% endif %}{% endif %}</td><td>{% if can_access('download') %}<a href="/carta/{{id}}">Word</a>{% else %}—{% endif %}</td><td>{% if id in signed %}{% if can_access('download') %}<a href="/firmada/{{id}}">PDF cargado</a>{% else %}PDF cargado{% endif %}{% elif can_access('edit') %}<form method="post" action="/firma/{{id}}" enctype="multipart/form-data"><input type="hidden" name="_csrf_token" value="{{ csrf_token() }}"><input type="file" name="pdf" accept=".pdf" required><button>Cargar PDF</button></form>{% endif %}</td><td>{{'Respondida' if r else 'Enviada' if e else 'Revisar' if b else 'Pendiente'}}<br><small>{{n}}</small></td></tr>{% endfor %}</table>{% else %}<p>Seleccione un encargo para gestionar sus cartas.</p>{% endif %}</section><section><h2>Seguimiento e informes</h2>{% if cliente %}<a class="btn" href="/seguimiento?cliente={{cliente|urlencode}}">Abrir tablero e informes</a>{% endif %}</section>{% if outlook_available and can_access('send') %}<section><h2>Integración Microsoft 365</h2><p>Outlook clásico: envíos y seguimiento local. </p></section>{% endif %}</main></html>'''
def read_records(c):
 return [(i,json.loads(d)) for i,d in c.execute('select id,datos from registros')]

def records():
 with db() as c:return read_records(c)
def key(d):return d['NombreCompaniaAuditada']+' | '+d['NitCompaniaAuditada']+' | '+d['FechaCorte']

def read_jobs(c):
 return [(i,json.loads(d)) for i,d in c.execute('select id,datos from encargos')]

def jobs():
 with db() as c:return read_jobs(c)

class ImportValidationError(ValueError):
 pass

def validate_new_job(values):
 job = {field: val(values.get(field)) for field in COMMON}
 missing = [LABELS[field] for field in COMMON if not job[field]]
 if missing:
  raise ImportValidationError('Complete los campos '+', '.join(missing)+'.')
 job[COMPANY_CODE_FIELD] = normalize_company_code(job[COMPANY_CODE_FIELD])
 for field in COMMON:
  value = job[field]
  if field.startswith('Fecha'):
   try:
    if '/' in value:
     date = datetime.datetime.strptime(value, '%d/%m/%Y').date()
    else:
     date = datetime.date.fromisoformat(value)
   except ValueError:
    raise ImportValidationError(f'La fecha en «{LABELS[field]}» es inválida. Use DD/MM/AAAA.') from None
   job[field] = val(date)
  if (field.startswith('Correo') or field == 'DestinatarioCliente') and not re.fullmatch(r'[^\s<>@]+@[^\s<>@]+', value):
   raise ImportValidationError(f'El correo en «{LABELS[field]}» es inválido.')
 return job

def create_jobs(rows):
 if not rows:
  raise ImportValidationError('El archivo no contiene encargos. Complete una fila por cada encargo.')
 pending = []
 errors = []
 with db() as c:
  c.execute('begin immediate')
  existing = {key(job) for _, job in read_jobs(c)}
  for row_number, values in rows:
   try:
    job = validate_new_job(values)
    job_key = key(job)
    if job_key in existing:
     raise ImportValidationError('Encargo duplicado. Revise la razón social, el NIT y la fecha de corte.')
   except ValueError as ex:
    errors.append(f'Fila {row_number}. {ex}' if row_number is not None else str(ex))
    continue
   existing.add(job_key)
   pending.append(job)
  if errors:
   raise ImportValidationError('\n'.join(errors))
  c.executemany('insert into encargos values (?,?)',
                ((uuid.uuid4().hex, json.dumps(job, ensure_ascii=False)) for job in pending))
 return pending

@app.post('/encargo')
def encargo():
 try:
  [job] = create_jobs([(None, request.form)])
 except ImportValidationError as ex:
  return home(str(ex))
 return redirect(url_for('home', cliente=key(job)))

@app.get('/encargos/plantilla')
def plantilla_encargos():
 with closing(Workbook()) as workbook:
  sheet = workbook.active
  sheet.title = 'Encargos'
  sheet.append(JOB_HEADERS)
  sheet.freeze_panes = 'B2'
  for column, field in enumerate(COMMON, 1):
   header = sheet.cell(1, column)
   dimension = sheet.column_dimensions[header.column_letter]
   dimension.width = max(19, len(header.value)+5)
   if field.startswith('Fecha'):
    dimension.number_format = 'dd/mm/yyyy'
   elif field in ('NitCompaniaAuditada', COMPANY_CODE_FIELD):
    dimension.number_format = '@'
   sheet.cell(2, column).number_format = dimension.number_format
  table = Table(displayName='TablaEncargos', ref=f'A1:{sheet.cell(1, len(COMMON)).column_letter}2')
  table.tableStyleInfo = TableStyleInfo(name='TableStyleMedium2', showRowStripes=True)
  sheet.add_table(table)
  out = BytesIO()
  workbook.save(out)
 out.seek(0)
 return send_file(out, download_name='Encargos.xlsx', as_attachment=True)

def read_job_workbook(source):
 with closing(load_workbook(source, read_only=True, data_only=True, keep_links=False)) as workbook:
  if 'Encargos' not in workbook:
   raise ImportValidationError('El archivo debe contener la hoja «Encargos» de la plantilla.')
  with closing(workbook['Encargos'].values) as values:
   headers = next(values, ())
   columns = len(COMMON)
   if list(headers[:columns]) != JOB_HEADERS or any(val(value) for value in headers[columns:]):
    raise ImportValidationError('Los encabezados no coinciden con la plantilla de encargos.')
   return [(number, dict(zip(COMMON, row))) for number, row in enumerate(values, 2)
           if any(val(value) for value in row[:columns])]

@app.post('/encargos/importar')
def importar_encargos():
 source = request.files.get('excel')
 if not source or not source.filename.lower().endswith('.xlsx'):
  return home(job_import_error='Seleccione un archivo .xlsx de encargos.'), 400
 try:
  rows = read_job_workbook(source.stream)
 except ImportValidationError as ex:
  return home(job_import_error=str(ex)), 400
 except Exception:
  return home(job_import_error='No se pudo leer el Excel. Descargue la plantilla y guarde el archivo en formato .xlsx.'), 400
 try:
  created = create_jobs(rows)
 except ImportValidationError as ex:
  return home(job_import_error=str(ex)), 400
 if len(created) == 1:
  flash('Se creó 1 encargo.', 'job_import')
  return redirect(url_for('home', cliente=key(created[0])))
 flash(f'Se crearon {len(created)} encargos.', 'job_import')
 return redirect(url_for('home'))

@app.get('/terceros')
def terceros():
 w=Workbook(); sh=w.active;sh.title='Terceros';sh.append(THIRD_DISPLAY)
 for col in sh.columns:sh.column_dimensions[col[0].column_letter].width=max(25,len(str(col[0].value))+4)
 sh.freeze_panes='A2'
 tab=Table(displayName='TablaTerceros',ref='A1:I2');tab.tableStyleInfo=TableStyleInfo(name='TableStyleMedium2',showRowStripes=True);sh.add_table(tab)
 dv=DataValidation(type='list',formula1='"VINCULADOS,ABOGADOS,SEGUROS,BANCOS,INVERSIONES,PROVEEDORES,CLIENTES"',allow_blank=False,showErrorMessage=True,errorStyle='stop');dv.error='Seleccione un tipo de carta de la lista.';sh.add_data_validation(dv);dv.add('B2:B10001')
 out=BytesIO();w.save(out);out.seek(0);return send_file(out,download_name='Terceros.xlsx',as_attachment=True)
def home(error='',job_import_error=''):
 allrows=records(); clients=sorted({key(d) for _,d in jobs()}); cliente=request.values.get('cliente',''); cliente=cliente if cliente in clients else (clients[0] if len(clients)==1 else '');selected_id,selected=next(((i,d) for i,d in jobs() if key(d)==cliente),(None,{}));return render_template_string(PAGE,third_fields=THIRD_FIELDS,tr=tracking(),email_issue=email_issue,key=key,selected_id=selected_id,selected=selected,error=error,job_import_error=job_import_error,groups=GROUPS,labels=LABELS,jobs=jobs(),signed=signed_ids(),defaults={'FechaEmision':datetime.date.today().isoformat(),'PeriodoAuditado':str(datetime.date.today().year)},rows=[(i,d) for i,d in allrows if cliente and key(d)==cliente],clients=clients,cliente=cliente)
app.add_url_rule('/confirmaciones','home',home)
@app.get('/')
def landing():
 if request.args.get('cliente'):return home()
 return render_template_string('''<!doctype html><meta charset="utf-8"><link rel="stylesheet" href="/static/v81.css"><header><img src="/static/crowe_transparente.png" width="180"><h1>Automatización de Auditoría</h1><p>Gestión de procedimientos de auditoría · {{app_version}}</p>{% include 'access_bar.html' %}</header><main><h2>Seleccione un módulo</h2>{% if can_access('read') %}<div class="modules"><section><h2>Confirmaciones externas</h2><p>NIA 505 · Cartas, envíos, seguimiento e informes.</p><a class="btn" href="/confirmaciones">Ingresar a confirmaciones</a></section><section><h2>Encuestas de auditoría</h2><p>Fraude, SAGRILAFT, PTEE y tecnología.</p><a class="btn" href="/encuestas/">Ingresar a encuestas</a></section></div>{% else %}<p>Tu cuenta requiere permiso de consulta para abrir un módulo.</p>{% endif %}</main>''')

def normalize_third_headers(headers):
 aliases=dict(zip(THIRD_DISPLAY,THIRD))
 normalized=[aliases.get(h,h) for h in headers]
 if len(normalized)!=len(set(normalized)) or set(normalized) not in (set(THIRD),set(THIRD[1:])):
  raise ImportValidationError('Los encabezados no coinciden con la plantilla de terceros.')
 return normalized

@app.post('/importar')
def importar():
 try:
  if request.form.get('manual')=='1':
   w=Workbook();sh=w.active;sh.title='Terceros';sh.append(THIRD);sh.append([request.form.get(h,'') for h in THIRD]);excel=BytesIO();w.save(excel);excel.seek(0)
  else:excel=BytesIO(request.files['excel'].read())
  with closing(load_workbook(excel,read_only=True,data_only=True)) as workbook, db() as c:
   sheet_rows=iter(workbook['Terceros'].values)
   headers=list(next(sheet_rows,()))
   headers=normalize_third_headers(headers)

   c.execute('begin immediate')
   job=c.execute('select datos from encargos where id=?',(request.form.get('encargo'),)).fetchone()
   if not job:raise ImportValidationError('Seleccione un encargo válido.')
   common=json.loads(job[0]); job_key=key(common)
   initialize_reservations(c)
   existing=[d for _,d in read_records(c) if key(d)==job_key]
   signatures={(d['TIPO DE CARTA'],d['NombreTercero'],d['CorreoContacto'].lower()) for d in existing}
   recipient=existing[-1]['DestinatarioCliente'].lower() if existing else None
   errors=[]; pending=[]; template_fields={}
   for n,row in enumerate(sheet_rows,2):
    if not any(v is not None and v!='' for v in row[:23]):continue
    d={h:'' for h in HEAD};d.update(common);d.update({h:val(v) for h,v in zip(headers,row)})
    letter_type=d['TIPO DE CARTA'].upper();d['TIPO DE CARTA']=letter_type
    if letter_type not in TYPES:errors.append(f'Fila {n}: tipo inválido');continue
    if letter_type not in template_fields:
     template_fields[letter_type]=(required(TYPES[letter_type])-OPTIONAL-{'_IdCircularizacion'})|{'DestinatarioCliente','NitCompaniaAuditada','CorreoContacto','NombreTercero'}
    missing=[h for h in template_fields[letter_type] if not d.get(h)]
    if missing:errors.append(f'Fila {n}: faltan '+', '.join(sorted(missing)));continue
    if any(email_issue(d[h],network=False,approved=True) for h in ['DestinatarioCliente','CorreoContacto']):errors.append(f'Fila {n}: '+ '; '.join(d[h]+': '+email_issue(d[h],network=False) for h in ['DestinatarioCliente','CorreoContacto'] if email_issue(d[h],network=False,approved=True)));continue
    signature=(letter_type,d['NombreTercero'],d['CorreoContacto'].lower())
    if signature in signatures:errors.append(f'Fila {n}: posible duplicado');continue
    if recipient is not None and recipient!=d['DestinatarioCliente'].lower():errors.append(f'Fila {n}: destinatario para firma inconsistente');continue
    recipient=d['DestinatarioCliente'].lower();signatures.add(signature)

    identifier=d.get('_IdCircularizacion','').upper()
    if identifier and not re.fullmatch(ID_PATTERN,identifier):
     errors.append(f'Fila {n}: ID inválido (letras, números, guion o guion bajo)');continue
    # Reserve explicit IDs first so automatic IDs also skip those in this batch.
    if identifier and not reserve_id(c,identifier):
     errors.append(f'Fila {n}: ID duplicado o reservado');continue
    d['_IdCircularizacion']=identifier;pending.append(d)

   if errors:raise ImportValidationError('\n'.join(errors))
   if not pending:raise ImportValidationError('No hay registros para importar.')
   if any(not d['_IdCircularizacion'] for d in pending):
    try:company_code=normalize_company_code(common.get(COMPANY_CODE_FIELD,''))
    except ValueError:raise ImportValidationError('Complete la sigla en Editar encargo para generar los ID automáticamente.') from None
    counters={}
    for d in pending:
     if not d['_IdCircularizacion']:
      d['_IdCircularizacion']=next_circularization_id(c,d['TIPO DE CARTA'],company_code,common['FechaCorte'],counters)
   c.executemany('insert into registros values (?,?)',((d['_IdCircularizacion'],json.dumps(d,ensure_ascii=False)) for d in pending))
  return redirect(url_for('home',cliente=job_key))
 except ImportValidationError as ex:return home(str(ex))
 except Exception as e:return home('No se pudo importar: '+str(e))
@app.get('/consolidado')
def consolidado():
 w=Workbook();sh=w.active;sh.title='BD';sh.append(HEAD);c=request.args.get('cliente','')
 for _,d in records():
  if c and key(d)==c:
   sh.append([d.get(h,'') for h in HEAD])
   for cell in sh[sh.max_row]:
    if cell.data_type=='f':cell.data_type='s'
 sh.freeze_panes='A2';sh.auto_filter.ref=sh.dimensions;out=BytesIO();w.save(out);out.seek(0);return send_file(out,download_name='Consolidado.xlsx',as_attachment=True)
@app.get('/base')
def base():return send_file(BASE/'Base de datos confirmaciones.xlsx',as_attachment=True)
def letter_filename(identifier, third_party):
 name=re.sub(r'[^\w-]+','_',third_party)[:70].strip('_-') or 'Tercero'
 return f'{name}_{identifier}.docx'

@app.get('/carta/<id>')
def carta(id):
 d=dict(records()).get(id)
 if not d:return 'No encontrado',404
 return send_file(generate(d),download_name=letter_filename(id,d['NombreTercero']),as_attachment=True)
@app.get('/lote')
def lote():
 c=request.args.get('cliente',''); out=BytesIO()
 with zipfile.ZipFile(out,'w') as z:
  for i,d in records():
   if c and key(d)==c:z.writestr(d['TIPO DE CARTA']+'_'+letter_filename(i,d['NombreTercero']),generate(d).read())
 out.seek(0);return send_file(out,download_name='Cartas.zip',as_attachment=True)
def signed_ids():
 with db() as c:
  c.execute('create table if not exists firmas(id text primary key, pdf blob, fecha text)')
  return {i for i, in c.execute('select id from firmas')}
@app.post('/firma/<id>')
def firma(id):
 if id not in dict(records()):return 'No encontrado',404
 f=request.files.get('pdf'); data=f.read() if f else b''
 if not data.startswith(b'%PDF-') or b'%%EOF' not in data[-2048:]:return home('Archivo PDF inválido.')
 if id in signed_ids():return home('Ya existe un PDF para este ID. No se sobrescribe evidencia.')
 with db() as c:c.execute('insert into firmas values (?,?,?)',(id,data,datetime.datetime.now().isoformat()))
 return redirect(url_for('home',cliente=key(dict(records())[id])))
@app.get('/firmada/<id>')
def firmada(id):
 signed_ids()
 with db() as c:r=c.execute('select pdf from firmas where id=?',(id,)).fetchone()
 return send_file(BytesIO(r[0]),download_name=id+'.pdf',as_attachment=True) if r else ('No encontrado',404)
@app.route('/editar/<id>',methods=['GET','POST'])
def editar(id):
 old=dict(jobs()).get(id)
 if not old:return 'No encontrado',404
 related=[(i,d) for i,d in records() if key(d)==key(old)]
 
 if request.method=='POST':
  new={h:request.form.get(h,'').strip() for h in COMMON}
  if not all(new[h] for h in COMMON if h!=COMPANY_CODE_FIELD):return 'Complete los campos. Regrese al formulario de edición.',400
  new[COMPANY_CODE_FIELD]=request.form.get(COMPANY_CODE_FIELD,old.get(COMPANY_CODE_FIELD,'')).strip()
  if new[COMPANY_CODE_FIELD] or old.get(COMPANY_CODE_FIELD):
   try:new[COMPANY_CODE_FIELD]=normalize_company_code(new[COMPANY_CODE_FIELD])
   except ValueError as ex:return str(ex),400
  try:
   for h in COMMON:
    if h.startswith('Fecha'):new[h]=datetime.date.fromisoformat(new[h]).strftime('%d/%m/%Y')
  except ValueError:return 'Fecha inválida. Regrese al formulario de edición.',400
  if any(i!=id and key(d)==key(new) for i,d in jobs()):return 'Encargo duplicado.',400
  changed={h for h in COMMON if new[h]!=old.get(h)}
  if changed-{'CorreoAsistenteAuditoria','CorreoSeniorAuditoria','DestinatarioCliente','CorreoRemitente',COMPANY_CODE_FIELD} and any(i in signed_ids() for i,d in related):return home('Para cambiar datos impresos en cartas firmadas, cree un nuevo encargo. Puede editar los correos del equipo y del cliente sin perder los PDF.')
  with db() as c:
   c.execute('update encargos set datos=? where id=?',(json.dumps(new,ensure_ascii=False),id))
   for i,d in related:
    d.update(new);c.execute('update registros set datos=? where id=?',(json.dumps(d,ensure_ascii=False),i))
  return redirect(url_for('home',cliente=key(new)))
 vals={h:datetime.datetime.strptime(old[h],'%d/%m/%Y').date().isoformat() if h.startswith('Fecha') and old.get(h) else old.get(h,'') for h in COMMON}
 return render_template_string('''<meta charset="utf-8"><style>body{font:15px system-ui;background:#eef2f7;color:#18304c;margin:0}header{background:#18304c;color:white;padding:24px 5%}main{padding:25px}</style><link rel="stylesheet" href="/static/v81.css"><header><img src="/static/crowe_transparente.png" style="float:left;width:180px;margin:12px 24px 0 0;border-radius:4px"><h1>Circularizaciones | Auditoría</h1>Versión {{ app_version }} · Flujo unificado · Gestión de confirmaciones externas{% include 'access_bar.html' %}</header><main><h1>Editar encargo</h1><form method="post"><input type="hidden" name="_csrf_token" value="{{ csrf_token() }}">{% for h,v in vals.items() %}<p><label>{{labels.get(h,h)}} <input name="{{h}}" value="{{v}}" {% if h == company_code_field %}maxlength="20" pattern="[A-Za-z0-9]+" autocapitalize="characters"{% endif %} {% if h.startswith('Fecha') %}type="date"{% endif %} {% if h != company_code_field or v %}required{% endif %}></label></p>{% endfor %}<button>Guardar cambios</button></form><a href="/">Cancelar</a></main>''',vals=vals,labels=LABELS)
@app.post('/eliminar/<id>')
def eliminar(id):
 old=dict(jobs()).get(id)
 if not old:return 'No encontrado',404
 if any(key(d)==key(old) for _,d in records()):return home('Solo se eliminan encargos sin circularizaciones.')
 with db() as c:
  if c.execute("select 1 from sqlite_master where type='table' and name='surveys'").fetchone() and c.execute('select 1 from surveys where job=?',(id,)).fetchone():return home('No se elimina un encargo con encuestas registradas.')
  c.execute('delete from encargos where id=?',(id,))
 return redirect('/')

import html, tempfile, threading, time
MONTHS='enero febrero marzo abril mayo junio julio agosto septiembre octubre noviembre diciembre'.split()
def longdate(v):
 x=datetime.datetime.strptime(v,'%d/%m/%Y');return f'{x.day} de {MONTHS[x.month-1]} de {x.year}'
def body(d):
 n=d['NombreCompaniaAuditada']; nit=d['NitCompaniaAuditada']; f=longdate(d['FechaCorte']); t=d['TIPO DE CARTA']; intro=f'Como parte de nuestra revisión de los estados financieros de {n}, identificada con NIT {nit}, solicitamos '; end='Agradecemos su colaboración remitiendo la respuesta directamente a los correos del equipo de auditoría indicados en la carta adjunta.'
 institutional={'CLIENTES': 'Cordial saludo,\n\nCon el propósito de obtener una confirmación independiente de las transacciones efectuadas por parte de {company} con NIT {nit}, con ustedes, solicitamos por favor nos confirmen el saldo de sus cuentas por cobrar y/o por pagar con corte al {cutoff}.\nEs muy importante para nuestra revisión contar con su respuesta. (en el formato adjunto encontrará más información sobre la confirmación).\n\nAgradecemos la atención prestada y quedamos atentos a su confirmación.\n\nCordialmente,', 'PROVEEDORES': 'Cordial saludo,\n\nCon el propósito de obtener una confirmación independiente de las transacciones efectuadas por parte de {company} con NIT {nit}, con ustedes, solicitamos por favor nos confirmen el saldo de sus cuentas por cobrar y/o por pagar con corte al {cutoff}.\nEs muy importante para nuestra revisión contar con su respuesta. (en el formato adjunto encontrará más información sobre la confirmación).\n\nAgradecemos la atención prestada y quedamos atentos a su confirmación.\n\nCordialmente,', 'ABOGADOS': 'Cordial saludo,\n\nCon el propósito de obtener una confirmación independiente sobre los procesos, litigios y demás que posea {company} con NIT {nit}, en los cuales ustedes los representen, solicitamos por favor nos confirmen esta información con corte al {cutoff}.\nEs muy importante para nuestra revisión contar con su respuesta. (en el formato adjunto encontrará más información sobre la confirmación).\n\nAgradecemos la atención prestada y quedamos atentos a su confirmación.\n\nCordialmente,', 'SEGUROS': 'Cordial saludo,\n\nCon el propósito de obtener una confirmación independiente del detalle de las pólizas y seguros de {company} con NIT {nit}; con ustedes, solicitamos nos sea confirmado el saldo de sus cuentas o de las operaciones efectuadas con corte al {cutoff}.\nEs muy importante para nuestra revisión contar con su respuesta. (en el formato adjunto encontrará más información sobre la confirmación).\n\nAgradecemos la atención prestada y quedamos atentos a su confirmación.\n\nCordialmente,'}
 if t in institutional:return institutional[t].format(company=n,nit=nit,cutoff=f)
 texts={'BANCOS':intro+f'confirmar los productos bancarios y las obligaciones financieras que la compañía mantenía con su entidad al {f}.','INVERSIONES':intro+f'confirmar el detalle de las inversiones a nombre de la compañía al {f}.','SEGUROS':intro+f'su colaboración para confirmar el detalle de las pólizas contratadas con ustedes que se encontraban vigentes al {f}.\n\nAgradecemos indicar el número y tipo de póliza, su vigencia y el valor asegurado.'}
 if t in texts:return 'Cordial saludo,\n\n'+texts[t]+'\n\n'+end+'\n\nCordialmente,'
 if t=='ABOGADOS':return f'Estimados señores:\n\nCon el propósito de obtener una confirmación independiente sobre los procesos, litigios y demás asuntos de {n}, identificada con NIT {nit}, en los cuales ustedes la representen, solicitamos amablemente confirmar esta información con corte al {f}.\n\nEs muy importante para nuestra revisión contar con su respuesta. En el formato adjunto encontrará más información sobre la confirmación solicitada.\n\nCordialmente,'
 if t=='VINCULADOS':return f'Estimados señores:\n\nCon el propósito de obtener una confirmación independiente de los saldos y las transacciones realizadas entre {n}, identificada con NIT {nit}, y ustedes, en calidad de partes vinculadas, solicitamos su colaboración confirmando la información correspondiente al ejercicio terminado el {f}.\n\nPara nuestra labor de auditoría es muy importante contar con su respuesta. En el formato adjunto encontrarán el detalle de la información solicitada y las instrucciones para su confirmación.\n\nAgradecemos de antemano su colaboración y oportuna respuesta.\n\nCordialmente,'
 return f'Estimados señores:\n\nAdjuntamos solicitud de confirmación de {n} con corte al {f}. Agradecemos remitir su respuesta directamente al equipo auditor indicado en la carta.\n\nCordialmente,'
def ensure_tracking(c):
 c.execute('create table if not exists seguimiento(id text primary key, envios text default "[]", respuesta text default "", nota text default "", bloqueado integer default 0)')

def tracking():
 with db() as c:
  ensure_tracking(c)
  return {i:(json.loads(e),r,n,b) for i,e,r,n,b in c.execute('select * from seguimiento')}
LOCK=threading.RLock()
SYNC_GATE=threading.Lock()

def write_tracking(c,case_id,sent,response,note,blocked):
 c.execute('insert or replace into seguimiento values(?,?,?,?,?)',(case_id,json.dumps(sent),response,note,blocked))

def update(i,e,r,n,b):
 with db() as c:write_tracking(c,i,e,r,n,b)

def read_case_tracking(c,case_id):
 row=c.execute('select envios,respuesta,nota,bloqueado from seguimiento where id=?',(case_id,)).fetchone()
 return (json.loads(row[0]),*row[1:]) if row else ([], '', '', 0)

def ensure_send_attempts(c):
 c.execute('''create table if not exists intentos_envio (
  id text primary key, caso text not null, cuenta text not null, destinatario text not null,
  asunto text not null, iniciado text not null, pdf_sha256 text not null,
  estado text not null check(estado in ('pendiente','entregado_outlook','conciliado')),
  entrada_outlook text unique, evidencia text, fecha_envio text
 )''')
 c.execute("create unique index if not exists intento_activo on intentos_envio(caso) where estado<>'conciliado'")
 c.execute('create table if not exists enviados_archivados (id text primary key)')

ATTEMPT_PENDING = 'Envío pendiente de conciliación con Outlook. Revise antes de reenviar.'
ATTEMPT_UNVERIFIED = 'Envío incierto: no se pudo verificar Outlook. Revise antes de reenviar.'
ATTEMPT_WINDOW = datetime.timedelta(minutes=10)

def pending_send_attempts():
 with db() as c:
  ensure_send_attempts(c)
  c.row_factory=sqlite3.Row
  return {row['caso']:row for row in c.execute("select * from intentos_envio where estado<>'conciliado'")}

def begin_send_attempt(case_id,sender,recipient,subject,pdf,reminder):
 if not recipient:raise ValueError('El correo del destinatario no tiene una dirección SMTP válida.')
 attempt_id=uuid.uuid4().hex
 pdf_digest=hashlib.sha256(pdf).hexdigest()
 with db() as c:
  ensure_tracking(c)
  ensure_send_attempts(c)
  c.execute('begin immediate')
  sent,response,_,blocked=read_case_tracking(c,case_id)
  if response or blocked or (sent and not reminder) or len(sent)>=3:
   raise ValueError('Envío bloqueado o duplicado')
  if reminder and not due(sent,datetime.datetime.now()):
   raise ValueError('Recordatorio aún no corresponde')
  c.execute('''insert into intentos_envio (id,caso,cuenta,destinatario,asunto,iniciado,pdf_sha256,estado)
   values (?,?,?,?,?,?,?,'pendiente')''',(
    attempt_id,case_id,sender,recipient,subject,datetime.datetime.now().isoformat(),pdf_digest,
  ))
  write_tracking(c,case_id,sent,response,ATTEMPT_PENDING,1)
 return attempt_id

def mark_send_submitted(attempt_id,case_id,sender):
 with db() as c:
  if not c.execute("update intentos_envio set estado='entregado_outlook' where id=? and estado='pendiente'",(attempt_id,)).rowcount:
   return
  sent,response,_,_=read_case_tracking(c,case_id)
  sent.append({'fecha':datetime.datetime.now().isoformat(timespec='seconds'),'sender':sender,'intento':attempt_id})
  write_tracking(c,case_id,sent,response,'Entregado a Outlook. Pendiente de conciliar la evidencia del envío.',1)

def select_sender_account(session,chosen):
 chosen=normalize_smtp(chosen)
 matches=[a for a in session.Accounts if a is not None and normalize_smtp(a.SmtpAddress)==chosen]
 if not chosen or len(matches)!=1:
  raise ValueError('No existe una cuenta Outlook única que coincida con el remitente del encargo. No se envió.')
 return matches[0]

def default_sender_matches(session,sender):
 # CreateItem uses the profile default; require both first account and default store to agree.
 try:
  first=session.Accounts.Item(1)
  return (normalize_smtp(first.SmtpAddress)==sender and
          str(first.DeliveryStore.StoreID)==str(session.DefaultStore.StoreID))
 except Exception:
  return False

def verify_sender_account(mail,sender,session,allow_default=False,stage=''):
 account=mail.SendUsingAccount
 if account is not None and normalize_smtp(account.SmtpAddress)==sender:
  return
 if account is None and allow_default and default_sender_matches(session,sender):
  return
 raise ValueError('Outlook no confirmó la cuenta remitente ('+stage+'). No se envió.')

def send(i,d,draft=False,reminder=False):
 if not OUTLOOK_AVAILABLE:
  raise ValueError(OUTLOOK_REQUIRED)
 for h in ('CorreoContacto','CorreoRemitente','CorreoAsistenteAuditoria','CorreoSeniorAuditoria'):
  if h=='CorreoContacto':require_email(d.get(h,''),approved=d.get('_correo_autorizado')==d.get(h))
  elif d.get(h):require_team(d[h])
 import pythoncom,win32com.client
 with LOCK:
  e,r,n,b=tracking().get(i,([], '', '',0))
  if n=='Anulada':raise ValueError('Registro anulado')
  if not draft and (r or b or (e and not reminder) or len(e)>=3):raise ValueError('Envío bloqueado o duplicado')
  if draft and b and i in pending_send_attempts():raise ValueError('El intento de envío sigue pendiente de conciliación.')
  signed_ids()
  with db() as c:pdf=c.execute('select pdf from firmas where id=?',(i,)).fetchone()
  if not pdf:raise ValueError('Falta PDF')
  pythoncom.CoInitialize()
  try:
   outlook=win32com.client.Dispatch('Outlook.Application'); session=outlook.Session
   chosen=(e[-1]['sender'] if reminder else d.get('CorreoRemitente','')).strip().lower()
   if not chosen:raise ValueError('Configure la cuenta remitente en Editar encargo.')
   account=select_sender_account(session,chosen)
   sender=normalize_smtp(account.SmtpAddress)
   if reminder and not due(e,datetime.datetime.now()):raise ValueError('Recordatorio aún no corresponde')
   mail=outlook.CreateItem(0)
   # Select the account before displaying the message so Outlook can load its signature.
   use_default=default_sender_matches(session,sender)
   if not use_default:mail.SendUsingAccount=account
   verify_sender_account(mail,sender,session,use_default,"antes de abrir")
   mail.Display();time.sleep(2)
   verify_sender_account(mail,sender,session,use_default,"después de abrir")
   mail.To=d['CorreoContacto'];mail.CC='; '.join(sorted({d[h].strip().lower() for h in ('CorreoAsistenteAuditoria','CorreoSeniorAuditoria') if d.get(h) and d[h].strip().lower() not in (sender,d['CorreoContacto'].strip().lower())}))
   mail.Subject=f"{i} | Confirmación | {d['NombreCompaniaAuditada']} | {d['FechaCorte']}"
   sig=mail.HTMLBody or ''
   content='<div>'+html.escape(body(d)).replace('\n','<br>')+'</div><br>'
   mail.HTMLBody=content+sig
   with tempfile.TemporaryDirectory() as tmp:
    p=Path(tmp)/(i+'.pdf');p.write_bytes(pdf[0]);mail.Attachments.Add(str(p))
    verify_sender_account(mail,sender,session,use_default,"antes de enviar")
    if draft:return
    attempt_id=begin_send_attempt(i,sender,normalize_smtp(d['CorreoContacto']),mail.Subject,pdf[0],reminder)
    try:mail.Send()
    except Exception as ex:
     raise ValueError('Outlook Send (cuenta seleccionada): '+str(ex)) from ex
    mark_send_submitted(attempt_id,i,sender)
  finally:pythoncom.CoUninitialize()
@app.post('/borrador/<id>')
def borrador(id):
 try:send(id,dict(records())[id],draft=True);return home('Borrador creado; no enviado.')
 except Exception as ex:return home(str(ex))
def match_pdf_id(filename, ids):
 stem=Path(filename).stem.upper()
 exact=[i for i in ids if i.upper()==stem]
 if exact:return exact[0]
 matches=[i for i in ids if stem.endswith('_'+i.upper())]
 return matches[0] if len(matches)==1 else None
@app.post('/masivos')
def masivos():
 selected=request.form.get('cliente');
 if selected not in {key(d) for _,d in jobs()}:return home('Seleccione un encargo válido.')
 rows=dict(records()); signed=signed_ids(); errors=[]; batch=[];seen=set()
 for f in request.files.getlist('pdfs'):
  i=match_pdf_id(f.filename, [x for x,d in rows.items() if key(d)==selected]);data=f.read()
  if i not in rows or key(rows[i])!=selected:errors.append(f.filename+': ID ajeno al encargo o no encontrado');continue
  if i in signed:errors.append(f.filename+': ya cargado (conservado)');continue
  if i in seen:errors.append(f.filename+': duplicado en lote');continue
  if not data.startswith(b'%PDF-') or b'%%EOF' not in data[-2048:]:errors.append(f.filename+': PDF inválido');continue
  seen.add(i);batch.append((i,data,datetime.datetime.now().isoformat()))
 with db() as c:c.executemany('insert into firmas values(?,?,?)',batch)
 return home(f'PDF cargados correctamente: {len(batch)}. PDF rechazados: {len(errors)}.'+('\n'+'\n'.join(errors) if errors else ''))
@app.post('/enviar')
def enviar():
 rows=dict(records()); messages=[]
 if not request.form.getlist('ids'):return home('Seleccione al menos una circularización habilitada.')
 for i in dict.fromkeys(request.form.getlist('ids')):
  try:
   if i not in rows or key(rows[i])!=request.form.get('cliente'):raise ValueError('ID fuera del encargo')
   send(i,rows[i]);messages.append(i+': entregado a Outlook')
  except Exception as ex:messages.append(i+': '+str(ex))
 return home('\n'.join(messages))
RECEIVED_LABELS = {
 'respuesta': 'Respuesta recibida, pendiente de revisión',
 'verificar': 'Remitente por verificar',
 'rebote': 'Rebote: revisar destinatarios',
 'automatico': 'Ausencia automática',
}

def ensure_response_tables(c):
 c.execute('create table if not exists respuesta_meta(id text primary key, fecha text, origen text, evidencia text)')
 c.execute('''create table if not exists correos_recibidos (
  caso text not null, clave text not null, entrada text, internet text,
  fecha text not null, remitente text not null, tipo text not null, evidencia text not null default '',
  primary key (caso, clave), unique (caso, entrada), unique (caso, internet)
 )''')

def response_meta():
 with db() as c:
  ensure_response_tables(c)
  return {i:(f,o,v) for i,f,o,v in c.execute('select * from respuesta_meta')}

def received_messages():
 with db() as c:
  ensure_response_tables(c)
  messages={}
  for i,date,sender,kind,evidence in c.execute('''
    select caso,fecha,remitente,tipo,evidencia from correos_recibidos order by fecha,clave
  '''):
   messages.setdefault(i,[]).append(dict(fecha=date,remitente=sender,tipo=kind,evidencia=evidence))
  return messages

@app.post('/respuesta/<id>')
def respuesta(id):
 d=dict(records()).get(id)
 if not d or key(d)!=request.form.get('cliente'):return 'Encargo incorrecto',400
 with LOCK:
  e,_,note,_=tracking().get(id,([], '', '',0))
  if note=='Anulada':return 'Registro anulado',409
  if not e:return 'Primero debe existir un envío',400
  try:f=datetime.date.fromisoformat(request.form.get('fecha',''))
  except ValueError:return 'Indique una fecha válida',400
  if f>datetime.date.today() or f<datetime.datetime.fromisoformat(e[0]['fecha']).date():return 'Fecha fuera del intervalo válido',400
  with db() as c:
   ensure_response_tables(c)
   c.execute('''insert into respuesta_meta (id,fecha,origen,evidencia) values (?,?,'Manual','')
    on conflict(id) do update set fecha=excluded.fecha, origen=excluded.origen''',(id,f.isoformat()))
   c.execute('update seguimiento set respuesta=? where id=?',(f.isoformat(),id))
 return redirect(url_for('seguimiento',cliente=key(d)))

def status(e,r,n,b,messages):
 if n=='Anulada':return 'Anulada'
 if r:return 'Respondida'
 kinds={message['tipo'] for message in messages}
 if b and 'rebote' in kinds:return 'Correo rechazado: revisar destinatario'
 if 'respuesta' in kinds:return RECEIVED_LABELS['respuesta']
 if 'verificar' in kinds:return RECEIVED_LABELS['verificar']
 if 'Respuesta pendiente' in n:return 'Recibida, por revisar'
 if b:return 'Revisar'
 return 'Sin respuesta' if e else 'Sin enviar'
@app.post('/destinatario/<id>')
def correct_recipient(id):
 k=request.form.get('cliente',''); action=request.form.get('action',''); email=request.form.get('email','').strip().lower()
 with LOCK,db() as c:
  d=dict(read_records(c)).get(id)
  if not d or key(d)!=k:return 'Registro fuera del encargo',400
  ensure_tracking(c);ensure_send_attempts(c)
  e,r,n,b=read_case_tracking(c,id)
  if r or n=='Anulada' or c.execute("select 1 from intentos_envio where caso=? and estado<>'conciliado'",(id,)).fetchone():return 'Registro cerrado o intento pendiente',409
  c.execute('create table if not exists recipient_history(id text,at text,event text,detail text)')
  if action=='revalidate':
   retry_dns();return redirect('/confirmaciones?'+__import__('urllib.parse',fromlist=['urlencode']).urlencode({'cliente':k}))
  if action=='cancel':
   if e or c.execute('select 1 from recipient_history where id=?',(id,)).fetchone():write_tracking(c,id,e,r,'Anulada',1)
   else:
    c.execute('delete from registros where id=?',(id,));c.execute('delete from seguimiento where id=?',(id,));c.execute('create table if not exists firmas(id text primary key,pdf blob,fecha text)');c.execute('delete from firmas where id=?',(id,))
   c.execute('insert into recipient_history values(?,?,?,?)',(id,datetime.datetime.now().isoformat(),'Anulación',d['CorreoContacto']))
  elif action=='edit':
   approved=bool(request.form.get('approve_email')) and not email_issue(email,network=False,approved=True)
   if email==d['CorreoContacto'].lower() and not approved:return 'Cambie el correo para habilitar reenvío',400
   problem=email_issue(email,approved=approved)
   if problem:return problem,400
   c.execute('insert into recipient_history values(?,?,?,?)',(id,datetime.datetime.now().isoformat(),'Corrección',json.dumps({'correo_anterior':d['CorreoContacto'],'correo_nuevo':email,'envios':e,'nota':n})))
   if approved:d['_correo_autorizado']=email
   else:d.pop('_correo_autorizado',None)
   if email==d['CorreoContacto'].lower():
    c.execute('update registros set datos=? where id=?',(json.dumps(d,ensure_ascii=False),id));return redirect(url_for('seguimiento',cliente=k))
   d['CorreoContacto']=email;c.execute('update registros set datos=? where id=?',(json.dumps(d,ensure_ascii=False),id));write_tracking(c,id,[], '', '',0)
  else:return 'Acción inválida',400
 return redirect(url_for('seguimiento',cliente=k))

@app.get('/informe')
def informe():
 from openpyxl.styles import Font, PatternFill, Alignment
 from openpyxl.utils import get_column_letter
 w=Workbook();summary=w.active;summary.title='Resumen';s=w.create_sheet('Seguimiento');hist=w.create_sheet('Historial')
 summary.append(['Tipo','Total','Enviadas','Respondidas','Sin respuesta','Sin enviar','Tasa respuesta'])
 s.append(['Encargo','ID','Tipo','Tercero','Correo','Envío 1','Envío 2','Envío 3','Número de envíos','Fecha respuesta','Estado','Origen','Evidencia','Observación']);hist.append(['ID','Evento','Fecha','Origen','Evidencia'])
 tr=tracking();meta=response_meta();messages=received_messages();rows=[(i,d) for i,d in records() if key(d)==request.args.get('cliente')]
 for i,d in rows:
  e,r,n,b=tr.get(i,([], '', '',0));_,o,v=meta.get(i,(r,'Anterior' if r else '', ''));dates=[datetime.datetime.fromisoformat(x['fecha']) for x in e[:3]]+[None]*max(0,3-len(e));s.append([key(d),i,d['TIPO DE CARTA'],d['NombreTercero'],d['CorreoContacto'],*dates,len(e),datetime.date.fromisoformat(r[:10]) if r else None,status(e,r,n,b,messages.get(i,())),o,v,n])
  for j,x in enumerate(e):hist.append([i,'Envío '+str(j+1),datetime.datetime.fromisoformat(x['fecha']),x.get('sender',''),x.get('evidencia','')])
  if r:hist.append([i,'Respuesta',datetime.date.fromisoformat(r[:10]),o,v])
  for message in messages.get(i,()):
   hist.append([i,RECEIVED_LABELS[message['tipo']],datetime.datetime.fromisoformat(message['fecha']),message['remitente'],message['evidencia']])
 with db() as c:
  c.execute('create table if not exists recipient_history(id text,at text,event text,detail text)')
  for i,d in rows:
   for at,event,detail in c.execute('select at,event,detail from recipient_history where id=? order by at',(i,)):hist.append([i,event,at,detail,''])
 for t in sorted(TYPES)+['TOTAL']:
  rr=[tr.get(i,([], '', '',0)) for i,d in rows if t=='TOTAL' or d['TIPO DE CARTA']==t];a=len(rr);b=sum(bool(x[0]) for x in rr);c=sum(bool(x[1]) for x in rr);summary.append([t,a,b,c,b-c,a-b,c/b if b else 0]);summary.cell(summary.max_row,7).number_format='0.0%'
 summary_alignment=Alignment(horizontal='right')
 for row in summary.iter_rows(min_col=2):
  for cell in row:cell.alignment=summary_alignment
 for sh in w:
  sh.freeze_panes='A2';sh.auto_filter.ref=sh.dimensions
  for cell in sh[1]:cell.font=Font(bold=True,color='FFFFFF');cell.fill=PatternFill('solid',fgColor='18304C')
  for col in sh.columns:
   sh.column_dimensions[get_column_letter(col[0].column)].width=min(65,max(15,max(len(str(c.value or '')) for c in col)+2))
   for c in col:
    if c.data_type=='f':c.data_type='s'
    if isinstance(c.value,datetime.datetime):c.number_format='dd/mm/yyyy hh:mm'
    elif isinstance(c.value,datetime.date):c.number_format='dd/mm/yyyy'
 o=BytesIO();w.save(o);o.seek(0);return send_file(o,download_name='Seguimiento.xlsx',as_attachment=True)
def ensure_sync_history(c):
 c.execute('''create table if not exists outlook_sync_cycles (
  id integer primary key, cycle_id text not null unique, mode text not null,
  started_at text not null, finished_at text not null, duration_ms real not null,
  outcome text not null, counts text not null, error_count integer not null, errors text not null,
  error_type text
 )''')
 c.execute('''create index if not exists outlook_sync_success
  on outlook_sync_cycles (finished_at desc,id desc) where outcome='success' ''')
 c.execute('create index if not exists outlook_sync_latest on outlook_sync_cycles (finished_at desc,id desc)')

def save_sync_cycle(cycle):
 with db() as c:
  ensure_sync_history(c)
  c.execute('''insert into outlook_sync_cycles
   (cycle_id,mode,started_at,finished_at,duration_ms,outcome,counts,error_count,errors,error_type)
   values (:cycle_id,:mode,:started_at,:finished_at,:duration_ms,:outcome,:counts,:error_count,:errors,:error_type)
  ''',dict(cycle,counts=json.dumps(cycle['counts']),errors=json.dumps(cycle['errors'])))

def sync_status(fallback):
 if not OUTLOOK_AVAILABLE:return dict(available=False)

 latest=None; last_success=None; first_attempt=None; history_unavailable=False
 try:
  with db() as c:
   ensure_sync_history(c)
   c.row_factory=sqlite3.Row
   row=c.execute('''select finished_at,mode,outcome,counts,error_count,errors,error_type,
    (select finished_at from outlook_sync_cycles where outcome='success' order by finished_at desc,id desc limit 1) as last_success
    from outlook_sync_cycles order by finished_at desc,id desc limit 1''').fetchone()
   if row:
    latest=dict(row,counts=json.loads(row['counts']),errors=json.loads(row['errors']))
    last_success=row['last_success']
    if not last_success:first_attempt=c.execute('select min(started_at) from outlook_sync_cycles').fetchone()[0]
 except sqlite3.Error as ex:
  history_unavailable=True
  log_event(TELEMETRY,'outlook.sync.history_unavailable',logging.ERROR,error_type=error_type(ex))

 if fallback:
  if not latest or fallback['finished_at']>=latest['finished_at']:latest=fallback
  if fallback['outcome']=='success':last_success=max(last_success or '',fallback['finished_at'])
  history_unavailable=True
 now=utc_now()
 if last_success:
  reference=datetime.datetime.fromisoformat(last_success)
  age_seconds=max(0,int((now-reference).total_seconds()))
  age=f'{age_seconds//60} min {age_seconds%60} s'
 else:
  reference=min(OBSERVATION_STARTED_AT,datetime.datetime.fromisoformat(first_attempt)) if first_attempt else OBSERVATION_STARTED_AT
  age=None
 stale=(now-reference).total_seconds()>2*SYNC_INTERVAL_SECONDS if last_success or not history_unavailable else False
 if latest:
  latest=dict(latest,local_time=datetime.datetime.fromisoformat(latest['finished_at']).astimezone().strftime('%d/%m/%Y %H:%M:%S'))
 return dict(available=True,latest=latest,age=age,stale=stale,history_unavailable=history_unavailable)

@app.get('/seguimiento')
def seguimiento(sync_fallback=None):
 tr=tracking();allrows=records(); job_ids={key(d):i for i,d in jobs()}; clients=sorted(job_ids);k=request.values.get('cliente') or (clients[0] if len(clients)==1 else ''); rows=[(i,d,tr.get(i,([], '', '',0))) for i,d in allrows if key(d)==k]; signed=signed_ids(); stats=[len(rows),sum(bool(x[2][0]) for x in rows),sum(bool(x[2][1]) for x in rows),sum(bool(x[2][0]) and not x[2][1] for x in rows),sum(not x[2][0] for x in rows)]; by=[(t,*[sum(1 for i,d,(e,r,n,b) in rows if d['TIPO DE CARTA']==t and cond(e,r)) for cond in (lambda e,r:True,lambda e,r:bool(e),lambda e,r:bool(r),lambda e,r:bool(e) and not r,lambda e,r:not e)]) for t in sorted(TYPES)]
 by.append(('TOTAL',*stats))
 return render_template_string('''<meta charset="utf-8"><style>body{font:15px system-ui;background:#eef2f7;color:#18304c;margin:0}header{background:#18304c;color:white;padding:24px 5%}main{padding:25px}table{background:white;border-collapse:collapse;width:100%}td,th{padding:9px;border-bottom:1px solid #ddd}button{padding:9px}section{background:white;padding:20px;margin:15px 0}pre{white-space:pre-wrap}.resumen-conteos tr > :not(:first-child){text-align:right}</style><link rel="stylesheet" href="/static/v81.css"><header><img src="/static/crowe_transparente.png" style="float:left;width:180px;margin:12px 24px 0 0;border-radius:4px"><h1>Circularizaciones | Auditoría</h1>Versión {{ app_version }} · Flujo unificado · Gestión de confirmaciones externas{% include 'access_bar.html' %}</header><main><a href="/confirmaciones?cliente={{k|urlencode}}">Volver a cartas del encargo</a><h2>Seguimiento por encargo</h2><p>{% if edit_id and can_access('edit') %}<a href="{{url_for('editar',id=edit_id)}}">Editar encargo</a> · {% endif %} <a href="/seguimiento?cliente={{k|urlencode}}">Actualizar tablero</a></p><form><select name="cliente"><option value="">Seleccione encargo</option>{% for c in clients %}<option {% if c==k %}selected{% endif %}>{{c}}</option>{% endfor %}</select><button>Consultar</button></form>
<section aria-label="Estado de sincronización">
  <h2>Sincronización de Outlook</h2>
  {% if sync.available %}
    {% if k and can_access('send') %}<form method="post" action="/sincronizar"><input type="hidden" name="_csrf_token" value="{{ csrf_token() }}"><input type="hidden" name="cliente" value="{{k}}"><button>Sincronizar Outlook ahora</button></form>{% endif %}
    <p>Sincronización automática cada cinco minutos mientras el aplicativo esté abierto. Las respuestas posibles suspenden recordatorios hasta revisión.</p>
    {% if sync.history_unavailable %}<p role="status">No se pudo guardar o leer el historial de sincronización en SQLite.</p>{% endif %}
    {% if sync.latest %}
      <p>Último ciclo {{'manual' if sync.latest.mode=='manual' else 'automático'}} <strong>{{sync_outcomes[sync.latest.outcome]}}</strong> · {{sync.latest.local_time}}</p>
      <p>Errores del último ciclo <strong>{{sync.latest.error_count}}</strong>{% if sync.latest.error_type %} · {{error_labels[sync.latest.error_type]}}{% endif %}</p>
      {% if sync.latest.errors %}
        <ul>{% for kind,count in sync.latest.errors.items() %}<li>{{sync_errors[kind]}} ({{count}})</li>{% endfor %}</ul>
      {% endif %}
      <details><summary>Conteos del último ciclo</summary><ul>
        {% for kind,count in sync.latest.counts.items() %}<li>{{sync_counts[kind]}} ({{count}})</li>{% endfor %}
      </ul></details>
    {% else %}
      <p>Aún no hay ciclos de sincronización registrados.</p>
    {% endif %}
    <p>{% if sync.age %}Último éxito hace {{sync.age}}.{% else %}Aún no hay sincronizaciones exitosas registradas.{% endif %}</p>
    {% if sync.stale %}<p role="alert" style="background:#fff0cc;color:#6d4000;padding:10px"><strong>Sincronización obsoleta.</strong> Han pasado más de dos intervalos sin un ciclo exitoso.</p>{% endif %}
  {% else %}
    <p>La sincronización de Outlook no está disponible en esta plataforma.</p>
  {% endif %}
</section>
<section><div class="metrics">{% for label,v in ziplabels %}<div><small>{{label}}</small><strong>{{v}}</strong></div>{% endfor %}<div><small>Tasa de respuesta</small><strong>{{rate}}%</strong></div></div><table class="resumen-conteos"><tr><th>Tipo</th><th>Total</th><th>Enviadas</th><th>Respondidas</th><th>Sin respuesta</th><th>Sin enviar</th></tr>{% for row in by %}<tr>{% for v in row %}<td>{{v}}</td>{% endfor %}</tr>{% endfor %}</table>{% if can_access('download') %}<a href="/informe?cliente={{k|urlencode}}">Exportar Excel</a>{% endif %}</section>{% if k %}<div style="overflow-x:auto"><table><tr><th>ID</th><th>Tipo</th><th>Tercero</th><th>Envío 1</th><th>Envío 2</th><th>Envío 3</th><th>Envíos</th><th>Fecha respuesta</th><th>Estado / acción</th><th>Observación</th></tr>{% for i,d,(e,r,n,b) in rows %}{% set f,o,v=meta.get(i,(r,'','')) %}
    {% set messages=received.get(i,()) %}
    {% set suggested=messages|selectattr('tipo','equalto','respuesta')|selectattr('evidencia')|first|default(none) %}
    <tr><td>{{i}}</td><td>{{d['TIPO DE CARTA']}}</td><td>{{d.NombreTercero}}</td>{% for j in range(3) %}<td>{{e[j].fecha|replace('T',' ') if e|length>j else '—'}}</td>{% endfor %}<td>{{e|length}}</td><td>{% if e and can_access('edit') %}<input form="r{{loop.index}}" type="date" name="fecha" value="{{r or (suggested.fecha[:10] if suggested else '')}}" required>{% else %}—{% endif %}</td><td>{{status(e,r,n,b,messages)}}{% if e and n!='Anulada' %}<form id="r{{loop.index}}" method="post" action="{{url_for('respuesta',id=i)}}"><input type="hidden" name="_csrf_token" value="{{ csrf_token() }}"><input type="hidden" name="cliente" value="{{k}}"><button>{{'Actualizar fecha' if r else 'Marcar respondida'}}</button></form>{% endif %}<small>{{o}}</small>{% if not r and n!='Anulada' %}<details><summary>Corregir o anular</summary><form method="post" action="{{url_for('correct_recipient',id=i)}}"><input type="hidden" name="_csrf_token" value="{{csrf_token()}}"><input type="hidden" name="cliente" value="{{k}}"><input name="email" value="{{d.CorreoContacto}}"><label><input type="checkbox" name="approve_email" value="1">Autorizo correo sospechoso o DNS no verificable</label><button name="action" value="edit">Corregir correo</button><button name="action" value="cancel" onclick="return confirm('¿Eliminar o anular registro?')">{{'Anular' if e else 'Eliminar'}}</button></form></details>{% endif %}</td>
    <td>{{n|replace(v,'') if v else n}}<br>{{d.CorreoContacto}}<p class="error">{{email_issue(d.CorreoContacto,approved=d.get('_correo_autorizado')==d.CorreoContacto)}}</p>
    {% if v and can_access('download') %}<br>{{f|replace('T',' ')}} · Remitente sin registrar · <a href="{{url_for('evidence_file',id=i,name=v)}}">Consultar respuesta anterior (.msg)</a>{% endif %}
    {% if messages %}
    <ul>
      {% for message in messages %}
      <li>{{received_labels[message.tipo]}} · {{message.fecha|replace('T',' ')}} · {{message.remitente}}
        {% if message.evidencia and can_access('download') %}
        · <a href="{{url_for('evidence_file',id=i,name=message.evidencia)}}">Consultar correo (.msg)</a>
        {% elif not message.evidencia %}
        · Evidencia pendiente de archivo
        {% endif %}
      </li>
      {% endfor %}
    </ul>
    {% endif %}
    {% for x in e %}{% if x.evidencia and can_access('download') %}<br><a href="{{url_for('evidence_file',id=i,name=x.evidencia)}}">Evidencia envío {{loop.index}}</a>{% endif %}{% endfor %}</td></tr>{% endfor %}</table></div>{% endif %}</main>''',rows=rows,meta=response_meta(),received=received_messages(),received_labels=RECEIVED_LABELS,status=status,email_issue=email_issue,clients=clients,k=k,edit_id=job_ids.get(k),sync=sync_status(sync_fallback),sync_outcomes={'success':'Éxito','partial':'Parcial','failure':'Fallo'},sync_counts=SYNC_COUNTS,sync_errors=SYNC_ERRORS,error_labels=ERROR_LABELS,signed=signed,by=by,ziplabels=list(zip(['Total','Enviadas','Respondidas','Sin respuesta','Sin enviar'],stats)),rate=round(100*stats[2]/stats[1],1) if stats[1] else 0)
@app.get('/evidencia/<id>/<name>')
def evidence_file(id,name):
 if id not in dict(records()) or Path(name).name!=name:return 'No encontrado',404
 e,r,n,b=tracking().get(id,([], '', '',0))
 if name not in ({x.get('evidencia') for x in e}|{response_meta().get(id,('','',''))[2]}):
  with db() as c:
   if not c.execute('select 1 from correos_recibidos where caso=? and evidencia=?',(id,name)).fetchone():
    return 'No encontrado',404
 f=DATA/'evidencias'/id/name
 if not f.is_file():return 'Evidencia no disponible. Copie la carpeta evidencias anterior.',404
 return send_file(f,as_attachment=True,download_name=name)

def archive(mail,i,kind,token=None):
 folder=DATA/'evidencias'/i
 folder.mkdir(parents=True,exist_ok=True)
 token=token or uuid.uuid4().hex
 target=folder/f'{kind}_{token}.msg'
 if target.is_file():return target.name
 with tempfile.TemporaryDirectory(dir=folder) as staging:
  staged_message=Path(staging)/target.name
  mail.SaveAs(str(staged_message),3)
  attachments=[]
  for j in range(1,mail.Attachments.Count+1) if kind!='salida' else ():
   attachment=mail.Attachments.Item(j)
   name=re.sub(r'[^\w. -]','_',str(attachment.FileName)).rstrip(' .') or 'adjunto'
   staged_attachment=Path(staging)/f'{token}_{j}_{name}'
   attachment.SaveAsFile(str(staged_attachment))
   attachments.append(staged_attachment)
  for attachment in attachments:
   attachment.replace(folder/attachment.name)
  # The .msg is only published after all of its attachments are in place.
  staged_message.replace(target)
 return target.name

def due(e,now):
 return bool(e) and len(e)<3 and now-datetime.datetime.fromisoformat(e[-1]['fecha'])>=datetime.timedelta(days=4)

def local_datetime(value):
 # Outlook COM in the validated Windows profile returns local wall time tagged UTC.
 # Preserve wall time, matching PowerShell and the local SQLite timestamps.
 return value.replace(tzinfo=None)

def restrict_since(items, field, since):
 # DASL compares UTC; SQLite stores local wall time. Round down to a minute
 # to avoid excluding messages at the boundary; exact case dates are checked below.
 utc=since.replace(second=0,microsecond=0).astimezone(datetime.timezone.utc)
 prop={'ReceivedTime':'urn:schemas:httpmail:datereceived','SentOn':'urn:schemas:httpmail:date_sent'}[field]
 return items.Restrict(f"@SQL=\"{prop}\" >= '{utc:%Y-%m-%d %H:%M:%S}'")

def ensure_scan_watermarks(c):
 c.execute('create table if not exists outlook_scan_watermarks (sender text, case_id text, first_sent text, scanned_until text, primary key(sender,case_id))')

def scan_lower_bound(first_sent, previous, full=False):
 if full or not previous:return first_sent
 return max(first_sent,previous-datetime.timedelta(minutes=10))

def outlook_optional(read):
 # Some item types, stores, and address entries do not expose these COM properties.
 try:return read()
 except Exception:return None

def mapi_text(item,tag):
 for text_type in ('001F','001E'):
  value=outlook_optional(lambda: item.PropertyAccessor.GetProperty(f'http://schemas.microsoft.com/mapi/proptag/{tag}{text_type}'))
  if value and str(value).strip():return str(value).strip()
 return ''

def normalize_smtp(address):
 address=str(address or '').strip().casefold().removeprefix('smtp:').strip()
 return address if re.fullmatch(r'[^\s<>@]+@[^\s<>@]+\.[^\s<>@]+',address) else ''

def sender_smtp(mail,raw_address):
 address_type=str(outlook_optional(lambda: mail.SenderEmailType) or '').upper()
 if address_type=='EX':
  entry=outlook_optional(lambda: mail.Sender)
  address=normalize_smtp(outlook_optional(lambda: entry.GetExchangeUser().PrimarySmtpAddress))
  address=address or normalize_smtp(outlook_optional(lambda: entry.GetExchangeDistributionList().PrimarySmtpAddress))
  address=address or normalize_smtp(mapi_text(entry,'0x39FE'))
 else:
  address=normalize_smtp(raw_address)
 return address or normalize_smtp(mapi_text(mail,'0x5D01'))

def recipient_smtp(recipient):
 entry=recipient.AddressEntry
 if entry is not None and str(entry.Type).upper()=='EX':
  smtp=normalize_smtp(outlook_optional(lambda: entry.GetExchangeUser().PrimarySmtpAddress))
  smtp=smtp or normalize_smtp(mapi_text(entry,'0x39FE'))
  if smtp:return smtp
 return normalize_smtp(recipient.Address)

def matches_attempt(mail,attempt):
 recipients=[recipient_smtp(recipient) for recipient in mail.Recipients if recipient.Type==1]
 if '' in recipients:raise ValueError('Outlook no proporcionó el SMTP del destinatario.')
 if recipients!=[attempt['destinatario']]:return False
 with tempfile.TemporaryDirectory() as staging:
  for index,attachment in enumerate(mail.Attachments):
   if not str(attachment.FileName).lower().endswith('.pdf'):continue
   path=Path(staging)/f'{index}.pdf'
   attachment.SaveAsFile(str(path))
   digest=hashlib.sha256()
   with path.open('rb') as pdf:
    for chunk in iter(lambda: pdf.read(1024*1024),b''):digest.update(chunk)
   if digest.hexdigest()==attempt['pdf_sha256']:return True
 return False

def note_send_attempt(attempt,note):
 with db() as c:
  ensure_response_tables(c)
  sent,response,previous,blocked=read_case_tracking(c,attempt['caso'])
  if response or c.execute("select 1 from correos_recibidos where caso=? and tipo='respuesta'",(attempt['caso'],)).fetchone():
   note='Respuesta recibida; evidencia de envío pendiente de conciliación.' if not response else 'Respuesta validada; evidencia de envío pendiente de conciliación.'
  elif any(e.get('intento')==attempt['id'] for e in sent) and note.startswith('Envío incierto'):
   note='Entregado a Outlook; evidencia de envío pendiente de conciliación.'
  c.execute('''update seguimiento set nota=?, bloqueado=1 where id=? and exists (
   select 1 from intentos_envio where id=? and estado<>'conciliado'
  )''',(note,attempt['caso'],attempt['id']))

def confirm_send_attempt(attempt,mail,sent_on,entry_id):
 attempt_id=attempt['id']
 case_id=attempt['caso']
 with db() as c:
  c.execute('begin immediate')
  current=c.execute('select estado,entrada_outlook from intentos_envio where id=?',(attempt_id,)).fetchone()
  if current[0]=='conciliado':return None
  if current[1] not in (None,entry_id) or c.execute('select 1 from enviados_archivados where id=?',(entry_id,)).fetchone():
   raise ValueError('La evidencia encontrada no coincide con la asociación del intento.')
  c.execute('update intentos_envio set entrada_outlook=? where id=?',(entry_id,attempt_id))

 # Save under the attempt ID so a retry after an SQLite error reuses the same files.
 evidence=archive(mail,case_id,'enviado_recuperado',attempt_id)
 sent_at=sent_on.isoformat(timespec='seconds')
 with db() as c:
  ensure_response_tables(c)
  if not c.execute('''update intentos_envio set estado='conciliado',evidencia=?,fecha_envio=?
   where id=? and estado<>'conciliado' ''',(evidence,sent_at,attempt_id)).rowcount:return None
  sent,response,_,_=read_case_tracking(c,case_id)
  outgoing=next((entry for entry in sent if entry.get('intento')==attempt_id),None)
  if outgoing is None:
   outgoing={'intento':attempt_id,'sender':attempt['cuenta']}
   sent.append(outgoing)
   counter='sent_recovered'
  else:
   counter='sent_archived'
  outgoing.update(fecha=sent_at,evidencia=evidence)
  pending_reply=c.execute("select 1 from correos_recibidos where caso=? and tipo<>'automatico'",(case_id,)).fetchone()
  write_tracking(c,case_id,sent,response,'Envío conciliado con Elementos enviados de Outlook.',int(bool(pending_reply)))
  c.execute('insert into enviados_archivados values(?)',(entry_id,))
 return counter

def reconcile_send_attempts(account,attempts,counts,record_error):
 by_subject={attempt['asunto']:attempt for attempt in attempts}
 lower_bounds={attempt['id']:datetime.datetime.fromisoformat(attempt['iniciado']).replace(microsecond=0) for attempt in attempts}
 earliest=min(lower_bounds.values())
 queued=set()
 candidates={}
 try:
  store=account.DeliveryStore
  for mail in store.GetDefaultFolder(4).Items:
   attempt=by_subject.get(str(mail.Subject or ''))
   if attempt and matches_attempt(mail,attempt):queued.add(attempt['id'])
  items=restrict_since(store.GetDefaultFolder(5).Items,'SentOn',earliest)
  items.Sort('[SentOn]',True)
  for mail in items:
   attempt=by_subject.get(str(mail.Subject or ''))
   sent_value=outlook_optional(lambda:mail.SentOn)
   if sent_value is not None and local_datetime(sent_value)<earliest:break
   if not attempt:continue
   sent_on=local_datetime(mail.SentOn)
   if not attempt or attempt['id'] in queued or not mail.Sent:continue
   lower=lower_bounds[attempt['id']]
   if not lower<=sent_on<=lower+ATTEMPT_WINDOW:continue
   entry_id=str(mail.EntryID or '').strip()
   if not entry_id:raise ValueError('Outlook no proporcionó un identificador de envío.')
   with db() as c:
    if c.execute('select 1 from enviados_archivados where id=?',(entry_id,)).fetchone():continue
   if not matches_attempt(mail,attempt):continue
   matches=candidates.setdefault(attempt['id'],{})
   if len(matches)<2:matches[entry_id]=(mail,sent_on)
 except Exception as ex:
  record_error('send_reconciliation','No se pudieron verificar los intentos de envío en Outlook',ex)
  for attempt in attempts:note_send_attempt(attempt,ATTEMPT_UNVERIFIED)
  return

 for attempt in attempts:
  matches=candidates.get(attempt['id'],{})
  if attempt['id'] in queued:
   note_send_attempt(attempt,'Envío pendiente en Bandeja de salida de Outlook. Revise antes de reenviar.')
  elif len(matches)>1:
   note_send_attempt(attempt,'Envío incierto: varias coincidencias en Elementos enviados. Revise antes de reenviar.')
  elif not matches:
   note_send_attempt(attempt,'Envío incierto: sin coincidencia verificable en Elementos enviados. Revise antes de reenviar.')
  else:
   entry_id,(mail,sent_on)=next(iter(matches.items()))
   try:
    counter=confirm_send_attempt(attempt,mail,sent_on,entry_id)
    if counter:counts[counter]+=1
   except Exception as ex:
    record_error('send_reconciliation','No se pudo asociar la evidencia del intento',ex)
    note_send_attempt(attempt,ATTEMPT_UNVERIFIED)

def archive_received(mail,case_id,received,expected,bounce,automatic,store_id):
 entry_id=str(outlook_optional(lambda: mail.EntryID) or '').strip()
 entry_key=f'{store_id}:{entry_id}' if entry_id else None
 internet_id=mapi_text(mail,'0x1035')
 raw_sender=str(outlook_optional(lambda: mail.SenderEmailAddress) or '').strip()
 smtp=sender_smtp(mail,raw_sender)
 sender=smtp or raw_sender or str(outlook_optional(lambda: mail.SenderName) or '').strip() or 'Remitente sin registrar'
 # The Internet ID survives folder moves. Include the sender so matching IDs from different senders are distinct.
 internet_key=json.dumps((internet_id,raw_sender.casefold() or smtp)) if internet_id else None
 if not internet_key and not entry_key:
  raise ValueError('Outlook no proporcionó un identificador para el mensaje.')

 if bounce:kind='rebote'
 elif automatic:kind='automatico'
 elif smtp and smtp==normalize_smtp(expected):kind='respuesta'
 else:kind='verificar'

 with db() as c:
  if entry_id and c.execute('select 1 from correos_vistos where id=?',(entry_id,)).fetchone():return False
  c.execute('''insert or ignore into correos_recibidos (caso,clave,entrada,internet,fecha,remitente,tipo)
   values (?,?,?,?,?,?,?)''',(case_id,uuid.uuid4().hex,entry_key,internet_key,received.isoformat(timespec='seconds'),sender,kind))
  token,kind,evidence,saved_entry,saved_internet=c.execute('''
   select clave,tipo,evidencia,entrada,internet from correos_recibidos
   where caso=? and (entrada=? or internet=?) order by entrada=? desc limit 1
  ''',(case_id,entry_key,internet_key,entry_key)).fetchone()
  if (entry_key and not saved_entry) or (internet_key and not saved_internet):
   c.execute('''update or ignore correos_recibidos set entrada=coalesce(entrada,?), internet=coalesce(internet,?)
    where caso=? and clave=?''',(entry_key,internet_key,case_id,token))
  if kind!='automatico':
   c.execute("update seguimiento set bloqueado=1 where id=? and respuesta='' and bloqueado=0",(case_id,))
 if evidence:return False

 # Keep the detection and reminder hold even if a file needs to be retried.
 evidence=archive(mail,case_id,kind,token)
 with db() as c:
  c.execute('update correos_recibidos set evidencia=? where caso=? and clave=?',(evidence,case_id,token))
 return True

def sync_outlook(diagnostics=None, full_scan=False):
 if not OUTLOOK_AVAILABLE:
  raise ValueError(OUTLOOK_REQUIRED)
 show_details=diagnostics is None
 diagnostics=diagnostics or SyncDiagnostics()
 counts=diagnostics.counts
 details=[]

 def record_error(category,description,error=None):
  diagnostics.errors[category]+=1
  if diagnostics.errors[category]<=3:
   log_event(TELEMETRY,"outlook.sync.item_error",logging.WARNING,error_type=error_type(error) if error else "invalid_data",errors={category:1},com_code=getattr(error,"hresult",None),exception_class=type(error).__name__ if error else None,missing_module=getattr(error,"name",None) if isinstance(error,ModuleNotFoundError) else None)
  if show_details:
   details.append(description+': '+str(error) if error is not None else description)

 import pythoncom,win32com.client
 pythoncom.CoInitialize()
 try:
  with LOCK:
   scan_started=datetime.datetime.now()
   tr=tracking(); rows=dict(records())
   attempts=pending_send_attempts()
   session=win32com.client.Dispatch('Outlook.Application').Session
   # Scan inbox of the actual sending account, including subfolders.
   accounts={str(a.SmtpAddress).strip().lower():a for a in session.Accounts if a is not None and a.SmtpAddress}
   attempts_by_sender={}
   for attempt in attempts.values():
    attempts_by_sender.setdefault(attempt['cuenta'],[]).append(attempt)
   for sender,sender_attempts in attempts_by_sender.items():
    if sender in accounts:
     reconcile_send_attempts(accounts[sender],sender_attempts,counts,record_error)
    else:
     record_error('send_reconciliation','Cuenta original del intento no disponible')
     for attempt in sender_attempts:note_send_attempt(attempt,ATTEMPT_UNVERIFIED)
   # Recover manually sent drafts using exact subject and recipient from Sent Items.
   for sender,account in accounts.items():
    if not any(normalize_smtp(d.get("CorreoRemitente",""))==sender for d in rows.values()):continue
    recovery_rows=[i for i,d in rows.items() if normalize_smtp(d.get('CorreoRemitente',''))==sender and tr.get(i,([], '', '',0))[2]!='Anulada' and i not in attempts and (not tr.get(i,([], '', '',0))[0] or any(not x.get('evidencia') for x in tr[i][0]))]
    if not recovery_rows:continue
    # Untracked manually sent drafts have no known sent date; retain the existing 90-day recovery window.
    try:items=restrict_since(account.DeliveryStore.GetDefaultFolder(5).Items,'SentOn',scan_started-datetime.timedelta(days=90));items.Sort('[SentOn]',True)
    except Exception as ex:record_error('sent_folder',sender,ex);continue
    for m in items:
     try:
      subject=str(m.Subject or '');counts['sent_scanned']+=1
      sent_value=outlook_optional(lambda:m.SentOn)
      if sent_value is not None and local_datetime(sent_value)<datetime.datetime.now()-datetime.timedelta(days=90):break
      i=subject.split(' | ')[0];d=rows.get(i)
      if i not in recovery_rows:continue
      if not d or sender!=normalize_smtp(d.get('CorreoRemitente','')) or subject!=f"{i} | Confirmación | {d['NombreCompaniaAuditada']} | {d['FechaCorte']}":continue
      sent=local_datetime(m.SentOn)
      with db() as c:
       if c.execute('select 1 from enviados_archivados where id=?',(str(m.EntryID),)).fetchone() and all(x.get('evidencia') for x in tr.get(i,([], '', '',0))[0]):continue
      recipients=[]
      for recipient in m.Recipients:
       if recipient.Type!=1:continue
       ae=recipient.AddressEntry
       address=str(recipient.Address)
       if ae and ae.Type=='EX':
        user=ae.GetExchangeUser();address=str(user.PrimarySmtpAddress) if user else address
       recipients.append(address.strip().lower())
      if d['CorreoContacto'].strip().lower() not in recipients:continue
      if not any(str(a.FileName).lower()==(i+'.pdf').lower() or str(a.FileName).lower().endswith('_'+i.lower()+'.pdf') for a in m.Attachments):continue
      e,r,n,b=tracking().get(i,([], '', '',0))
      candidates=[x for x in e if not x.get('intento') and not x.get('evidencia') and abs((datetime.datetime.fromisoformat(x['fecha'])-sent).total_seconds())<600]
      if e and not candidates:continue
      evidence=archive(m,i,'enviado_recuperado')
      if not e:
       update(i,[{'fecha':sent.isoformat(timespec='seconds'),'sender':sender,'evidencia':evidence}],r,'Envío recuperado: '+evidence,0);counts['sent_recovered']+=1
      else:
       x=min(candidates,key=lambda x:abs((datetime.datetime.fromisoformat(x['fecha'])-sent).total_seconds()));x['evidencia']=evidence;x['fecha']=sent.isoformat(timespec='seconds');counts['sent_archived']+=1;update(i,e,r,n if b or r else 'Evidencia de envío archivada',b)
      with db() as c:c.execute('insert or ignore into enviados_archivados values(?)',(str(m.EntryID),))
     except Exception as ex:record_error('sent_item','Elementos enviados',ex);continue
   by_sender={}
   for i,(e,r,n,b) in tracking().items():
    if not e or i not in rows or n=='Anulada':continue
    first_sent=datetime.datetime.fromisoformat(e[0]['fecha'])
    for sender in {str(sent['sender']).strip().lower() for sent in e}:
     by_sender.setdefault(sender,{})[i]=first_sent
   survey_targets={}
   with db() as c:
    surveys.ensure_tracking(c)
    job_map=dict(read_jobs(c))
    for sid,job_id,email,sent in c.execute("select id,job,email,sent from surveys where sent<>'' and note<>'Anulada'"):
     job_data=job_map.get(job_id,{})
     sender=normalize_smtp(job_data.get('CorreoRemitente'))
     if sender and sid not in rows:
      survey_targets[sid]=email
      by_sender.setdefault(sender,{})[sid]=datetime.datetime.fromisoformat(sent)
    ensure_response_tables(c)
    c.execute('create table if not exists correos_vistos (id text primary key)')
    ensure_scan_watermarks(c)
    watermarks={(a,i,f):datetime.datetime.fromisoformat(t) for a,i,f,t in c.execute('select sender,case_id,first_sent,scanned_until from outlook_scan_watermarks')}

   def scan(folder,first_sent,patterns,bounds):
    earliest=min(bounds.values())
    items=restrict_since(folder.Items,'ReceivedTime',earliest);items.Sort('[ReceivedTime]',True)
    store_id=str(outlook_optional(lambda: folder.StoreID) or '')
    for pos in range(1,items.Count+1):
     try:
      m=items.Item(pos);counts['received_scanned']+=1;subject=str(m.Subject or '')
      if re.match(r'^(Nueva respuesta para|New response for)\s+',subject,re.I):
       sender_forms=sender_smtp(m,outlook_optional(lambda:m.SenderEmailAddress))
       if sender_forms.casefold()=='no-reply@forms.mail.microsoft':
        received=local_datetime(m.ReceivedTime)
        with db() as c:
         matches_forms=surveys.forms_match(c,subject,sender_forms,{i for i in bounds if i in survey_targets and received>=bounds[i]},received)
        for i,part in matches_forms:
         internet=mapi_text(m,'0x1035');entry=str(m.EntryID or '')
         if surveys.archive_forms(db,archive,m,i,part,received,'internet:'+internet if internet else 'entry:'+store_id+':'+entry):counts['received_archived']+=1
        continue
      matches=[i for i,pattern in patterns.items() if pattern.search(subject)]
      if not matches:
       try:
        if local_datetime(m.ReceivedTime)<earliest:break
       except Exception:pass
       continue
      if len(matches)!=1:continue
      counts['subject_matched']+=1
      i=matches[0];cls=str(m.MessageClass or '')
      bounce=cls.upper().endswith('.NDR') or bool(re.search(r'undeliverable|no se (?:pudo|puede) entregar|delivery failure',subject,re.I))
      auto=bool(re.search(r'out of office|automatic reply|respuesta autom[aá]tica|fuera de oficina',subject,re.I)) or 'OOF' in cls.upper()
      try:received=local_datetime(m.ReceivedTime)
      except Exception:
       if not bounce:raise
       received=local_datetime(m.CreationTime)
      if received<bounds[i]:
       counts['discarded_by_date']+=1;continue
      try:
       if i in survey_targets:
        if surveys.archive_reply(db,archive,m,i,received,sender_smtp(m,outlook_optional(lambda:m.SenderEmailAddress)),survey_targets[i],bounce,auto,store_id,mapi_text(m,'0x1035')):counts['received_archived']+=1
       elif archive_received(m,i,received,rows[i].get('CorreoContacto'),bounce,auto,store_id):counts['received_archived']+=1
      except Exception as ex:
       record_error('incoming_evidence',i+' archivo',ex);continue
     except Exception as ex:record_error('inbox_item','Bandeja elemento '+str(pos),ex);continue
    for sub in folder.Folders:
     try:scan(sub,first_sent,patterns,bounds)
     except Exception as ex:record_error('inbox_subfolder','Subcarpeta',ex)
   for sender,first_sent in by_sender.items():
    if sender not in accounts:record_error('account_unavailable','Cuenta original no disponible: '+sender);continue
    patterns={i:re.compile(r'(?<![\w-])'+re.escape(i)+r'(?![\w-])',re.I) for i in first_sent}
    bounds={i:scan_lower_bound(f,watermarks.get((sender,i,f.isoformat())),full_scan or show_details) for i,f in first_sent.items()}
    before=sum(diagnostics.errors.values())
    try:scan(accounts[sender].DeliveryStore.GetDefaultFolder(6),first_sent,patterns,bounds)
    except Exception as ex:record_error('inbox','Bandeja '+sender,ex)
    if sum(diagnostics.errors.values())==before:
     with db() as c:
      c.executemany('insert or replace into outlook_scan_watermarks values(?,?,?,?)',[(sender,i,f.isoformat(),scan_started.isoformat()) for i,f in first_sent.items()])
   for i,(e,r,n,b) in tracking().items():
    if not diagnostics.errors and n!='Anulada' and i in rows and not r and not b and all(x.get('evidencia') for x in e) and due(e,datetime.datetime.now()):
     try:send(i,rows[i],reminder=True)
     except Exception as ex:record_error('reminder',i,ex)
   summary=[f'Sincronización: {datetime.datetime.now():%d/%m/%Y %H:%M:%S}']
   summary.extend(f'{label}: {counts[name]}' for name,label in SYNC_COUNTS.items())
   summary.append(f'Errores: {sum(diagnostics.errors.values())}')
   return ' | '.join(summary)+'\n'+'\n'.join(details[:20])
 finally:pythoncom.CoUninitialize()

def run_outlook_cycle(mode):
 if not SYNC_GATE.acquire(blocking=False):
  return {"persisted":True,"busy":True}
 try:return _run_outlook_cycle(mode)
 finally:SYNC_GATE.release()

def _run_outlook_cycle(mode):
 diagnostics=SyncDiagnostics()
 start=time.perf_counter()
 cycle=dict(cycle_id=uuid.uuid4().hex, mode=mode, started_at=utc_now().isoformat(timespec='milliseconds'))
 log_event(TELEMETRY,'outlook.sync.started',**cycle)
 failure_type=None
 try:
  sync_outlook(diagnostics, full_scan=(mode=='manual'))
  if not diagnostics.errors and OUTLOOK_AVAILABLE and os.environ.get('CROWE_SURVEY_REMINDERS','1')=='1':
   survey_reminders()
  outcome='partial' if diagnostics.errors else 'success'
 except Exception as ex:
  outcome='failure'
  failure_type=error_type(ex)
  diagnostics.errors['sync' if OUTLOOK_AVAILABLE else 'outlook_unavailable']+=1
 cycle.update(
  finished_at=utc_now().isoformat(timespec='milliseconds'),duration_ms=duration_ms(start),outcome=outcome,
  counts={name:diagnostics.counts[name] for name in SYNC_COUNTS},
  error_count=sum(diagnostics.errors.values()),errors={name:diagnostics.errors[name] for name in SYNC_ERRORS if diagnostics.errors[name]},
  error_type=failure_type,
 )
 level={'success':logging.INFO,'partial':logging.WARNING,'failure':logging.ERROR}[outcome]
 log_event(TELEMETRY,'outlook.sync.completed',level,**cycle)
 try:
  save_sync_cycle(cycle)
  cycle['persisted']=True
 except sqlite3.Error as ex:
  cycle['persisted']=False
  log_event(TELEMETRY,'outlook.sync.persistence_failed',logging.ERROR,cycle_id=cycle['cycle_id'],mode=mode,error_type=error_type(ex))
 return cycle

@app.post('/sincronizar')
def sincronizar():
 cycle=run_outlook_cycle('manual')
 if cycle.get("busy"):return "Ya hay una sincronización en curso. Regrese al tablero y espere a que finalice.",409
 return seguimiento(None if cycle['persisted'] else cycle)

def worker():
 while True:
  run_outlook_cycle('automatic')
  time.sleep(SYNC_INTERVAL_SECONDS)

import surveys
survey_reminders=surveys.register(app, __import__("types").SimpleNamespace(**{k:globals()[k] for k in ("jobs","db","val","longdate","OUTLOOK_AVAILABLE","OUTLOOK_REQUIRED","LOCK","select_sender_account","default_sender_matches","verify_sender_account","logging")}))

if __name__=='__main__':
 if OUTLOOK_AVAILABLE:threading.Thread(target=worker,daemon=True).start()
 app.run(host='127.0.0.1',port=5050,debug=False)
