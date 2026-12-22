from flask import Flask, request, render_template_string, send_file, redirect, url_for
from openpyxl import load_workbook, Workbook
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.worksheet.datavalidation import DataValidation
from lxml import etree as E
from pathlib import Path
from io import BytesIO
import zipfile,re,uuid,datetime,sqlite3,json
BASE=Path(__file__).resolve().parent
app=Flask(__name__); app.config['MAX_CONTENT_LENGTH']=512*1024*1024
NS={'w':'http://schemas.openxmlformats.org/wordprocessingml/2006/main'}
TYPES={p.stem:p for p in (BASE/'plantillas').glob('*.docx')}
HEAD=list(next(load_workbook(BASE/'Base de datos confirmaciones.xlsx',read_only=True)['BD'].values))
THIRD=["TIPO DE CARTA","NombreTercero","CorreoContacto","NombreContacto","CargoContacto","DireccionTercero","TelefonoTercero","CiudadTercero"]
GROUPS=[("Cliente de revisoría fiscal",["NombreCompaniaAuditada","NitCompaniaAuditada","CiudadCompania","NombreRepresentanteLegal","CargoFirmante","DestinatarioCliente"]),("Equipo auditor",["CorreoAsistenteAuditoria","CorreoSeniorAuditoria","CorreoRemitente"]),("Periodo",["FechaCorte","FechaIniciodeCorte","FechaFinaldecorte","PeriodoAuditado","FechaEmision","FechaLimiteRespuesta"])]
COMMON=[h for _,hs in GROUPS for h in hs]
OPTIONAL=set(THIRD[3:])
THIRD=["_IdCircularizacion"]+THIRD
def db():
 c=sqlite3.connect(BASE/'prueba.sqlite'); c.execute('create table if not exists registros(id text primary key, datos text)'); c.execute('create table if not exists encargos(id text primary key, datos text)'); return c

def fields(xml):
 return [(p,p.xpath('.//w:t',namespaces=NS)) for p in xml.xpath('//w:p',namespaces=NS)]
def required(path):
 with zipfile.ZipFile(path) as z:
  return {m for n in z.namelist() if re.match(r'word/(document|header\d+|footer\d+)\.xml$',n) for p,ts in fields(E.fromstring(z.read(n))) for m in re.findall(r'\[([^\]]+)\]',''.join(t.text or '' for t in ts)) if m!='s'}
def generate(d):
 d=dict(d); d['NombreTercero']=d['NombreTercero'].upper(); d['NombreContacto']=d.get('NombreContacto','').upper(); path=TYPES[d['TIPO DE CARTA']]; out=BytesIO()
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
PAGE='''<!doctype html><html lang="es"><meta charset="utf-8"><title>Circularizaciones</title><style>body{font:15px system-ui;background:#eef2f7;color:#18304c;margin:0}header{background:#18304c;color:white;padding:24px 5%}main{max-width:1100px;margin:auto;padding:25px}section{background:white;padding:22px;border-radius:12px;margin-bottom:18px}button,a.btn{background:#205b94;color:white;padding:10px 16px;border:0;border-radius:6px;text-decoration:none;cursor:pointer}table{width:100%;border-collapse:collapse}td,th{text-align:left;padding:12px;border-bottom:1px solid #ddd}small{color:#52677c}input,select{padding:9px;max-width:100%}.error{color:#a12626;white-space:pre-wrap}</style><header><img src="/static/crowe_transparente.png" style="float:left;width:180px;margin:12px 24px 0 0;border-radius:4px"><h1>Circularizaciones | Auditoría</h1>Versión 7.3 · Flujo unificado · Gestión de confirmaciones externas</header><main><section><h1 style="font-size:30px;margin-top:0">CONFIRMACIONES</h1><div style="width:56px;height:3px;background:#f0b323"></div><p>La norma de auditoría pertinente es la NIA 505, Confirmaciones externas. La norma especifica que el objetivo del auditor, al utilizar procedimientos de confirmación externa, es diseñar y aplicar dichos procedimientos para obtener pruebas de auditoría pertinentes y fiables, aunque las normas internacionales de auditoría no exigen expresamente la utilización de confirmaciones externas.</p><p><strong>Manual de Auditoría Global de Crowe · Capítulo 27</strong></p><a class="btn" href="/static/Capitulo_27.pdf" target="_blank" rel="noopener">Consultar metodología de auditoría (PDF)</a></section><details {% if not jobs %}open{% endif %}><summary style="font-size:22px;font-weight:700;cursor:pointer;padding:18px 22px;background:white;border-radius:12px;margin-bottom:18px">Crear nuevo encargo</summary><section><h2>Crear encargo</h2><form method="post" action="/encargo">{% for title,hs in groups %}<h3>{{title}}</h3><div style="display:grid;grid-template-columns:repeat(2,1fr);gap:12px">{% for h in hs %}<label>{{labels.get(h,h)}}<br><input name="{{h}}" required {% if h.startswith('Fecha') %}type="date"{% elif 'Correo' in h or h=='DestinatarioCliente' %}type="email"{% endif %} value="{{defaults.get(h,'')}}"></label>{% endfor %}</div>{% endfor %}<p><button>Guardar encargo</button></p></form></section></details><section><h2>Encargos existentes</h2><p class="error">{{error}}</p><form method="get" action="/"><select name="cliente" onchange="this.form.submit()"><option value="">Seleccione encargo</option>{% for i,d in jobs %}<option value="{{key(d)}}" {% if key(d)==cliente %}selected{% endif %}>{{d.NombreCompaniaAuditada}} | {{d.FechaCorte}}</option>{% endfor %}</select><noscript><button>Consultar</button></noscript></form>{% if selected_id %}<p><a class="btn" href="/editar/{{selected_id}}">Editar encargo</a></p><p>{{selected.NombreCompaniaAuditada}} | NIT {{selected.NitCompaniaAuditada}} | {{selected.FechaCorte}}</p>{% endif %}</section><section><h2>Importar terceros</h2><p>Seleccione el encargo y cargue el Excel de nueve columnas (ID opcional; se genera si queda vacío). </p><form method="post" action="/importar" enctype="multipart/form-data"><input type="hidden" name="encargo" value="{{selected_id or ''}}"><input type="hidden" name="cliente" value="{{cliente}}"><input type="file" name="excel" accept=".xlsx" required><button {% if not selected_id %}disabled{% endif %}>Validar e importar</button></form><a href="/terceros">Descargar Excel simplificado</a> · <a href="/consolidado?cliente={{cliente|urlencode}}">Exportar consolidado</a> · <a href="/base">Base original (referencia)</a></section><section><h2>Gestión de cartas y envío ({{rows|length}})</h2>{% if cliente %}<p><a class="btn" href="/lote?cliente={{cliente|urlencode}}">Descargar cartas Word en ZIP</a></p><h3>Carga masiva PDF firmados</h3><form method="post" action="/masivos" enctype="multipart/form-data"><input type="hidden" name="cliente" value="{{cliente}}"><input type="file" name="pdfs" multiple accept=".pdf" required><button>Cargar PDF masivamente</button></form><form id="batchsend" method="post" action="/enviar" onsubmit="return confirm('¿Autoriza el envío de las cartas seleccionadas?')"><input type="hidden" name="cliente" value="{{cliente}}"><p>Remitente: {{selected.CorreoRemitente or 'Sin configurar: edite el encargo'}}</p><button type="button" onclick="document.querySelectorAll('input[name=ids]:not(:disabled)').forEach(x=>x.checked=true)">Seleccionar todas disponibles</button> <button {% if not selected.CorreoRemitente %}disabled{% endif %}>Enviar seleccionadas directamente</button></form><table><tr><th></th><th>ID</th><th>Tercero</th><th>Tipo</th><th>Correo tercero</th><th>Documento</th><th>Firma</th><th>Estado</th></tr>{% for id,d in rows %}{% set e,r,n,b=tr.get(id,([], '', '',0)) %}<tr><td><input form="batchsend" type="checkbox" name="ids" value="{{id}}" {% if id not in signed or e or r or b %}disabled{% endif %}></td><td>{{id}}</td><td>{{d.NombreTercero}}</td><td>{{d['TIPO DE CARTA']}}</td><td>{{d.CorreoContacto}}</td><td><a href="/carta/{{id}}">Word</a></td><td>{% if id in signed %}<a href="/firmada/{{id}}">PDF cargado</a>{% else %}<form method="post" action="/firma/{{id}}" enctype="multipart/form-data"><input type="file" name="pdf" accept=".pdf" required><button>Cargar PDF</button></form>{% endif %}</td><td>{{'Respondida' if r else 'Enviada' if e else 'Revisar' if b else 'Pendiente'}}<br><small>{{n}}</small></td></tr>{% endfor %}</table>{% else %}<p>Seleccione un encargo para gestionar sus cartas.</p>{% endif %}</section><section><h2>Seguimiento e informes</h2>{% if cliente %}<a class="btn" href="/seguimiento?cliente={{cliente|urlencode}}">Abrir tablero e informes</a>{% endif %}</section><section><h2>Integración Microsoft 365</h2><p>Outlook clásico: envíos y seguimiento local. </p></section></main></html>'''
def records():
 with db() as c:return [(i,json.loads(d)) for i,d in c.execute('select id,datos from registros')]
def key(d):return d['NombreCompaniaAuditada']+' | '+d['NitCompaniaAuditada']+' | '+d['FechaCorte']
def jobs():
 with db() as c:return [(i,json.loads(d)) for i,d in c.execute('select id,datos from encargos')]
@app.post('/encargo')
def encargo():
 d={h:request.form.get(h,'').strip() for h in COMMON}
 if not all(d.values()):return home('Complete los datos del encargo.')
 try:
  for h in COMMON:
   if h.startswith('Fecha'):d[h]=datetime.date.fromisoformat(d[h]).strftime('%d/%m/%Y')
 except ValueError:return home('Fecha inválida.')
 if any(key(x)==key(d) for _,x in jobs()):return home('Ya existe este encargo.')
 with db() as c:c.execute('insert into encargos values (?,?)',(uuid.uuid4().hex,json.dumps(d,ensure_ascii=False)))
 return redirect(url_for('home',cliente=key(d)))
@app.get('/terceros')
def terceros():
 w=Workbook(); sh=w.active;sh.title='Terceros';sh.append(THIRD)
 for col in sh.columns:sh.column_dimensions[col[0].column_letter].width=25
 sh.freeze_panes='A2'
 tab=Table(displayName='TablaTerceros',ref='A1:I2');tab.tableStyleInfo=TableStyleInfo(name='TableStyleMedium2',showRowStripes=True);sh.add_table(tab)
 dv=DataValidation(type='list',formula1='"VINCULADOS,ABOGADOS,SEGUROS,BANCOS,INVERSIONES,PROVEEDORES,CLIENTES"',allow_blank=False,showErrorMessage=True,errorStyle='stop');dv.error='Seleccione un tipo de carta de la lista.';sh.add_data_validation(dv);dv.add('B2:B10001')
 out=BytesIO();w.save(out);out.seek(0);return send_file(out,download_name='Terceros.xlsx',as_attachment=True)
def home(error=''):
 allrows=records(); clients=sorted({key(d) for _,d in jobs()}); cliente=request.values.get('cliente',''); cliente=cliente if cliente in clients else (clients[0] if len(clients)==1 else '');selected_id,selected=next(((i,d) for i,d in jobs() if key(d)==cliente),(None,{}));return render_template_string(PAGE,tr=tracking(),key=key,selected_id=selected_id,selected=selected,error=error,groups=GROUPS,labels=LABELS,jobs=jobs(),signed=signed_ids(),defaults={'FechaEmision':datetime.date.today().isoformat(),'PeriodoAuditado':str(datetime.date.today().year)},rows=[(i,d) for i,d in allrows if cliente and key(d)==cliente],clients=clients,cliente=cliente)
app.add_url_rule('/','home',home)
@app.post('/importar')
def importar():
 try:
  w=load_workbook(request.files['excel'].stream,read_only=True,data_only=True); it=iter(w['Terceros'].values); headers=list(next(it)); common=dict(jobs()).get(request.form.get('encargo'));
  if not common:raise ValueError('Seleccione un encargo válido.')
  if headers not in (THIRD,THIRD[1:]):raise ValueError('Los encabezados no coinciden con la base original.')
  errors=[]; batch=[]; seen=set(); existing=records(); signatures={(key(d),d['TIPO DE CARTA'],d['NombreTercero'],d['CorreoContacto'].lower()) for _,d in existing}; recipients={key(d):d['DestinatarioCliente'].lower() for _,d in existing}
  for n,row in enumerate(it,2):
   if not any(v is not None and v!='' for v in row[:23]):continue
   d={h:'' for h in HEAD};d.update(common);d.update({h:val(v) for h,v in zip(headers,row)});d['TIPO DE CARTA']=d['TIPO DE CARTA'].upper(); t=d['TIPO DE CARTA'];
   if t not in TYPES:errors.append(f'Fila {n}: tipo inválido');continue
   missing=[h for h in (required(TYPES[t])-OPTIONAL)|{'DestinatarioCliente','NitCompaniaAuditada','CorreoContacto','NombreTercero'} if not d.get(h)]
   if missing:errors.append(f'Fila {n}: faltan '+', '.join(sorted(missing)));continue
   if any(not re.fullmatch(r'[^\s@]+@[^\s@]+\.[^\s@]+',d[h]) for h in ['DestinatarioCliente','CorreoContacto']):errors.append(f'Fila {n}: correo inválido');continue
   k=key(d); sig=(k,t,d['NombreTercero'],d['CorreoContacto'].lower())
   if sig in signatures:errors.append(f'Fila {n}: posible duplicado');continue
   if k in recipients and recipients[k]!=d['DestinatarioCliente'].lower():errors.append(f'Fila {n}: destinatario para firma inconsistente');continue
   recipients[k]=d['DestinatarioCliente'].lower();signatures.add(sig);i=d.get('_IdCircularizacion') or ('CIR-'+uuid.uuid4().hex[:16].upper());i=i.upper()
   if not re.fullmatch(r'[A-Z0-9][A-Z0-9_-]{0,79}',i):errors.append(f'Fila {n}: ID inválido (letras, números, guion o guion bajo)');continue
   if i.casefold() in seen or any(x.casefold()==i.casefold() for x,_ in existing):errors.append(f'Fila {n}: ID duplicado');continue
   seen.add(i.casefold());d['_IdCircularizacion']=i;batch.append((i,json.dumps(d,ensure_ascii=False)))
  if errors:return home('\n'.join(errors))
  if not batch:return home('No hay registros para importar.')
  with db() as c:c.executemany('insert into registros values (?,?)',batch)
  return redirect(url_for('home',cliente=key(common)))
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
@app.get('/carta/<id>')
def carta(id):
 d=dict(records()).get(id)
 if not d:return 'No encontrado',404
 return send_file(generate(d),download_name=id+'.docx',as_attachment=True)
@app.get('/lote')
def lote():
 c=request.args.get('cliente',''); out=BytesIO()
 with zipfile.ZipFile(out,'w') as z:
  for i,d in records():
   if c and key(d)==c:z.writestr(d['TIPO DE CARTA']+'_'+re.sub(r'[^\w.-]','_',d['NombreTercero'])[:70]+'_'+i+'.docx',generate(d).read())
 out.seek(0);return send_file(out,download_name='Cartas.zip',as_attachment=True)
LABELS=dict(zip(COMMON,['Razón social','NIT','Ciudad','Representante legal','Cargo del firmante','Correo del cliente para firma','Correo del asistente','Correo del senior','Cuenta Outlook remitente','Fecha de corte','Inicio del período','Fin del período','Año auditado','Fecha de emisión','Fecha límite de respuesta']))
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
  if not all(new.values()):return 'Complete los campos. Regrese al formulario de edición.',400
  try:
   for h in COMMON:
    if h.startswith('Fecha'):new[h]=datetime.date.fromisoformat(new[h]).strftime('%d/%m/%Y')
  except ValueError:return 'Fecha inválida. Regrese al formulario de edición.',400
  if any(i!=id and key(d)==key(new) for i,d in jobs()):return 'Encargo duplicado.',400
  changed={h for h in COMMON if new[h]!=old.get(h)}
  if changed-{'CorreoAsistenteAuditoria','CorreoSeniorAuditoria','DestinatarioCliente','CorreoRemitente'} and any(i in signed_ids() for i,d in related):return home('Para cambiar datos impresos en cartas firmadas, cree un nuevo encargo. Puede editar los correos del equipo y del cliente sin perder los PDF.')
  with db() as c:
   c.execute('update encargos set datos=? where id=?',(json.dumps(new,ensure_ascii=False),id))
   for i,d in related:
    d.update(new);c.execute('update registros set datos=? where id=?',(json.dumps(d,ensure_ascii=False),i))
  return redirect(url_for('home',cliente=key(new)))
 vals={h:datetime.datetime.strptime(old[h],'%d/%m/%Y').date().isoformat() if h.startswith('Fecha') and old.get(h) else old.get(h,'') for h in COMMON}
 return render_template_string('''<meta charset="utf-8"><style>body{font:15px system-ui;background:#eef2f7;color:#18304c;margin:0}header{background:#18304c;color:white;padding:24px 5%}main{padding:25px}</style><header><img src="/static/crowe_transparente.png" style="float:left;width:180px;margin:12px 24px 0 0;border-radius:4px"><h1>Circularizaciones | Auditoría</h1>Versión 7.3 · Flujo unificado · Gestión de confirmaciones externas</header><main><h1>Editar encargo</h1><form method="post">{% for h,v in vals.items() %}<p><label>{{labels.get(h,h)}} <input name="{{h}}" value="{{v}}" {% if h.startswith('Fecha') %}type="date"{% endif %} required></label></p>{% endfor %}<button>Guardar cambios</button></form><a href="/">Cancelar</a></main>''',vals=vals,labels=LABELS)
@app.post('/eliminar/<id>')
def eliminar(id):
 old=dict(jobs()).get(id)
 if not old:return 'No encontrado',404
 if any(key(d)==key(old) for _,d in records()):return home('Solo se eliminan encargos sin circularizaciones.')
 with db() as c:c.execute('delete from encargos where id=?',(id,))
 return redirect('/')

import html, tempfile, threading, time
MONTHS='enero febrero marzo abril mayo junio julio agosto septiembre octubre noviembre diciembre'.split()
def longdate(v):
 x=datetime.datetime.strptime(v,'%d/%m/%Y');return f'{x.day} de {MONTHS[x.month-1]} de {x.year}'
def body(d):
 n=d['NombreCompaniaAuditada']; nit=d['NitCompaniaAuditada']; f=longdate(d['FechaCorte']); t=d['TIPO DE CARTA']; intro=f'Como parte de nuestra revisión de los estados financieros de {n}, identificada con NIT {nit}, solicitamos '; end='Agradecemos su colaboración remitiendo la respuesta directamente a los correos del equipo de auditoría indicados en la carta adjunta.'
 texts={'BANCOS':intro+f'confirmar los productos bancarios y las obligaciones financieras que la compañía mantenía con su entidad al {f}.','INVERSIONES':intro+f'confirmar el detalle de las inversiones a nombre de la compañía al {f}.','SEGUROS':intro+f'su colaboración para confirmar el detalle de las pólizas contratadas con ustedes que se encontraban vigentes al {f}.\n\nAgradecemos indicar el número y tipo de póliza, su vigencia y el valor asegurado.'}
 if t in texts:return 'Cordial saludo,\n\n'+texts[t]+'\n\n'+end+'\n\nCordialmente,'
 if t=='ABOGADOS':return f'Estimados señores:\n\nCon el propósito de obtener una confirmación independiente sobre los procesos, litigios y demás asuntos de {n}, identificada con NIT {nit}, en los cuales ustedes la representen, solicitamos amablemente confirmar esta información con corte al {f}.\n\nEs muy importante para nuestra revisión contar con su respuesta. En el formato adjunto encontrará más información sobre la confirmación solicitada.\n\nCordialmente,'
 if t=='VINCULADOS':return f'Estimados señores:\n\nCon el propósito de obtener una confirmación independiente de los saldos y las transacciones realizadas entre {n}, identificada con NIT {nit}, y ustedes, en calidad de partes vinculadas, solicitamos su colaboración confirmando la información correspondiente al ejercicio terminado el {f}.\n\nPara nuestra labor de auditoría es muy importante contar con su respuesta. En el formato adjunto encontrarán el detalle de la información solicitada y las instrucciones para su confirmación.\n\nAgradecemos de antemano su colaboración y oportuna respuesta.\n\nCordialmente,'
 return f'Estimados señores:\n\nAdjuntamos solicitud de confirmación de {n} con corte al {f}. Agradecemos remitir su respuesta directamente al equipo auditor indicado en la carta.\n\nCordialmente,'
def promote_received(c):
 c.execute('create table if not exists respuesta_meta(id text primary key, fecha text, origen text, evidencia text)')
 c.execute("""update seguimiento set respuesta=(select substr(fecha,1,10) from respuesta_meta where respuesta_meta.id=seguimiento.id), nota='Respuesta recibida; contenido pendiente de revisión' where respuesta='' and envios!='[]' and nota like 'Respuesta pendiente de revisión:%' and exists(select 1 from respuesta_meta where respuesta_meta.id=seguimiento.id and origen='Automático' and fecha!='' and evidencia!='')""")

def tracking():
 with db() as c:
  c.execute('create table if not exists seguimiento(id text primary key, envios text default "[]", respuesta text default "", nota text default "", bloqueado integer default 0)')
  promote_received(c)
  return {i:(json.loads(e),r,n,b) for i,e,r,n,b in c.execute('select * from seguimiento')}
LOCK=threading.RLock()
def update(i,e,r,n,b):
 with db() as c:c.execute('insert or replace into seguimiento values(?,?,?,?,?)',(i,json.dumps(e),r,n,b))
def default_sender(session,chosen):
 accounts=[str(a.SmtpAddress or '').strip().lower() for a in session.Accounts if a is not None]
 # Only the single-account configuration was validated on the user's Outlook.
 if len(accounts)!=1 or accounts[0]!=chosen:
  raise ValueError('El perfil Outlook debe tener una única cuenta, coincidente con el remitente del encargo. No se envió.')
 return accounts[0]

def send(i,d,draft=False,reminder=False):
 import pythoncom,win32com.client
 with LOCK:
  e,r,n,b=tracking().get(i,([], '', '',0))
  if not draft and (r or b or (e and not reminder) or len(e)>=3):raise ValueError('Envío bloqueado o duplicado')
  signed_ids()
  with db() as c:pdf=c.execute('select pdf from firmas where id=?',(i,)).fetchone()
  if not pdf:raise ValueError('Falta PDF')
  pythoncom.CoInitialize()
  try:
   outlook=win32com.client.Dispatch('Outlook.Application'); session=outlook.Session
   chosen=(e[-1]['sender'] if reminder else d.get('CorreoRemitente','')).strip().lower()
   if not chosen:raise ValueError('Configure la cuenta remitente en Editar encargo.')
   sender=default_sender(session,chosen)
   if reminder and not due(e,datetime.datetime.now()):raise ValueError('Recordatorio aún no corresponde')
   mail=outlook.CreateItem(0)
   # Reproduce the successful PowerShell sequence, without SendUsingAccount,
   # Save, SaveAs or reopening the message before Send.
   mail.Display();time.sleep(2)
   mail.To=d['CorreoContacto'];mail.CC='; '.join(sorted({d[h].strip().lower() for h in ('CorreoAsistenteAuditoria','CorreoSeniorAuditoria') if d.get(h) and d[h].strip().lower() not in (sender,d['CorreoContacto'].strip().lower())}))
   mail.Subject=f"{i} | Confirmación | {d['NombreCompaniaAuditada']} | {d['FechaCorte']}"
   sig=mail.HTMLBody or ''
   content='<div>'+html.escape(body(d)).replace('\n','<br>')+'</div><br>'
   mail.HTMLBody=content+sig
   with tempfile.TemporaryDirectory() as tmp:
    p=Path(tmp)/(i+'.pdf');p.write_bytes(pdf[0]);mail.Attachments.Add(str(p))
    if draft:return
    update(i,e,r,'Envío en curso; verificar Outlook si se interrumpe',1)
    try:mail.Send()
    except Exception as ex:
     update(i,e,r,'Envío incierto: '+str(ex)+'; verificar Outlook antes de reintentar',1)
     raise ValueError('Outlook Send (cuenta predeterminada): '+str(ex)) from ex
    e.append({'fecha':datetime.datetime.now().isoformat(timespec='seconds'),'sender':sender});update(i,e,r,'Entregado a Outlook para envío; evidencia pendiente de sincronización',0)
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
def response_meta():
 with db() as c:
  c.execute('create table if not exists respuesta_meta(id text primary key, fecha text, origen text, evidencia text)')
  return {i:(f,o,v) for i,f,o,v in c.execute('select * from respuesta_meta')}
def set_meta(i,f,o,v):
 response_meta()
 with db() as c:c.execute('insert or replace into respuesta_meta values(?,?,?,?)',(i,f,o,v))
@app.post('/respuesta/<id>')
def respuesta(id):
 d=dict(records()).get(id)
 if not d or key(d)!=request.form.get('cliente'):return 'Encargo incorrecto',400
 with LOCK:
  e,r,n,b=tracking().get(id,([], '', '',0))
  if not e:return 'Primero debe existir un envío',400
  try:f=datetime.date.fromisoformat(request.form.get('fecha',''))
  except ValueError:return 'Indique una fecha válida',400
  if f>datetime.date.today() or f<datetime.datetime.fromisoformat(e[0]['fecha']).date():return 'Fecha fuera del intervalo válido',400
  old=response_meta().get(id,('','',''))
  set_meta(id,f.isoformat(),'Manual' if not old[0] or old[0][:10]!=f.isoformat() else old[1],old[2])
  update(id,e,f.isoformat(),n,b)
 return redirect(url_for('seguimiento',cliente=key(d)))
def status(e,r,n,b):
 return 'Respondida' if r else 'Recibida, por revisar' if 'Respuesta pendiente' in n else 'Revisar' if b else 'Sin respuesta' if e else 'Sin enviar'
@app.get('/informe')
def informe():
 from openpyxl.styles import Font, PatternFill, Alignment
 from openpyxl.utils import get_column_letter
 w=Workbook();summary=w.active;summary.title='Resumen';s=w.create_sheet('Seguimiento');hist=w.create_sheet('Historial')
 summary.append(['Tipo','Total','Enviadas','Respondidas','Sin respuesta','Sin enviar','Tasa respuesta'])
 s.append(['Encargo','ID','Tipo','Tercero','Correo','Envío 1','Envío 2','Envío 3','Número de envíos','Fecha respuesta','Estado','Origen','Evidencia','Observación']);hist.append(['ID','Evento','Fecha','Origen','Evidencia'])
 tr=tracking();meta=response_meta();rows=[(i,d) for i,d in records() if key(d)==request.args.get('cliente')]
 for i,d in rows:
  e,r,n,b=tr.get(i,([], '', '',0));f,o,v=meta.get(i,(r,'Anterior' if r else '', ''));dates=[datetime.datetime.fromisoformat(x['fecha']) for x in e[:3]]+[None]*max(0,3-len(e));s.append([key(d),i,d['TIPO DE CARTA'],d['NombreTercero'],d['CorreoContacto'],*dates,len(e),datetime.date.fromisoformat(f[:10]) if f else None,status(e,r,n,b),o,v,n])
  for j,x in enumerate(e):hist.append([i,'Envío '+str(j+1),datetime.datetime.fromisoformat(x['fecha']),x.get('sender',''),x.get('evidencia','')])
  if f:hist.append([i,'Respuesta',datetime.date.fromisoformat(f[:10]),o,v])
 for t in sorted(TYPES)+['TOTAL']:
  rr=[tr.get(i,([], '', '',0)) for i,d in rows if t=='TOTAL' or d['TIPO DE CARTA']==t];a=len(rr);b=sum(bool(x[0]) for x in rr);c=sum(bool(x[1]) for x in rr);summary.append([t,a,b,c,b-c,a-b,c/b if b else 0]);summary.cell(summary.max_row,7).number_format='0.0%'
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
@app.get('/seguimiento')
def seguimiento(msg=''):
 if not msg and (BASE/'ultima_sincronizacion.txt').exists():msg=(BASE/'ultima_sincronizacion.txt').read_text(encoding='utf8')
 tr=tracking();allrows=records(); job_ids={key(d):i for i,d in jobs()}; clients=sorted(job_ids);k=request.values.get('cliente') or (clients[0] if len(clients)==1 else ''); rows=[(i,d,tr.get(i,([], '', '',0))) for i,d in allrows if key(d)==k]; signed=signed_ids(); stats=[len(rows),sum(bool(x[2][0]) for x in rows),sum(bool(x[2][1]) for x in rows),sum(bool(x[2][0]) and not x[2][1] for x in rows),sum(not x[2][0] for x in rows)]; by=[(t,*[sum(1 for i,d,(e,r,n,b) in rows if d['TIPO DE CARTA']==t and cond(e,r)) for cond in (lambda e,r:True,lambda e,r:bool(e),lambda e,r:bool(r),lambda e,r:bool(e) and not r,lambda e,r:not e)]) for t in sorted(TYPES)]
 by.append(('TOTAL',*stats))
 return render_template_string('''<meta charset="utf-8"><style>body{font:15px system-ui;background:#eef2f7;color:#18304c;margin:0}header{background:#18304c;color:white;padding:24px 5%}main{padding:25px}table{background:white;border-collapse:collapse;width:100%}td,th{padding:9px;border-bottom:1px solid #ddd}button{padding:9px}section{background:white;padding:20px;margin:15px 0}pre{white-space:pre-wrap}</style><header><img src="/static/crowe_transparente.png" style="float:left;width:180px;margin:12px 24px 0 0;border-radius:4px"><h1>Circularizaciones | Auditoría</h1>Versión 7.3 · Flujo unificado · Gestión de confirmaciones externas</header><main><a href="/?cliente={{k|urlencode}}">Volver a cartas del encargo</a><h2>Seguimiento por encargo</h2><p>{% if edit_id %}<a href="{{url_for('editar',id=edit_id)}}">Editar encargo</a> · {% endif %} <a href="/seguimiento?cliente={{k|urlencode}}">Actualizar tablero</a></p><form><select name="cliente"><option value="">Seleccione encargo</option>{% for c in clients %}<option {% if c==k %}selected{% endif %}>{{c}}</option>{% endfor %}</select><button>Consultar</button></form><pre>{{msg}}</pre><section>{% for label,v in ziplabels %}<strong style="display:inline-block;margin:12px">{{label}}: {{v}}</strong>{% endfor %}<p>Tasa de respuesta: {{rate}}%</p><table><tr><th>Tipo</th><th>Total</th><th>Enviadas</th><th>Respondidas</th><th>Sin respuesta</th><th>Sin enviar</th></tr>{% for row in by %}<tr>{% for v in row %}<td>{{v}}</td>{% endfor %}</tr>{% endfor %}</table><a href="/informe?cliente={{k|urlencode}}">Exportar Excel</a></section>{% if k %}<section><form method="post" action="/sincronizar"><input type="hidden" name="cliente" value="{{k}}"><button>Sincronizar Outlook ahora</button></form><p>Sincronización automática cada cinco minutos mientras el aplicativo esté abierto. Las respuestas posibles suspenden recordatorios hasta revisión.</p></section><div style="overflow-x:auto"><table><tr><th>ID</th><th>Tipo</th><th>Tercero</th><th>Envío 1</th><th>Envío 2</th><th>Envío 3</th><th>Envíos</th><th>Fecha respuesta</th><th>Estado / acción</th><th>Observación</th></tr>{% for i,d,(e,r,n,b) in rows %}{% set f,o,v=meta.get(i,(r,'','')) %}<tr><td>{{i}}</td><td>{{d['TIPO DE CARTA']}}</td><td>{{d.NombreTercero}}</td>{% for j in range(3) %}<td>{{e[j].fecha|replace('T',' ') if e|length>j else '—'}}</td>{% endfor %}<td>{{e|length}}</td><td>{% if e %}<input form="r{{loop.index}}" type="date" name="fecha" value="{{f[:10]}}" required>{% else %}—{% endif %}</td><td>{{status(e,r,n,b)}}{% if e %}<form id="r{{loop.index}}" method="post" action="{{url_for('respuesta',id=i)}}"><input type="hidden" name="cliente" value="{{k}}"><button>{{'Actualizar fecha' if r else 'Marcar respondida'}}</button></form>{% endif %}<small>{{o}}</small></td><td>{{n|replace(v,'') if v else n}}{% if v %}<br><a href="{{url_for('evidence_file',id=i,name=v)}}">Consultar respuesta (.msg)</a>{% endif %}{% for x in e %}{% if x.evidencia %}<br><a href="{{url_for('evidence_file',id=i,name=x.evidencia)}}">Evidencia envío {{loop.index}}</a>{% endif %}{% endfor %}</td></tr>{% endfor %}</table></div>{% endif %}</main>''',rows=rows,meta=response_meta(),status=status,clients=clients,k=k,edit_id=job_ids.get(k),msg=msg,signed=signed,by=by,ziplabels=list(zip(['Total','Enviadas','Respondidas','Sin respuesta','Sin enviar'],stats)),rate=round(100*stats[2]/stats[1],1) if stats[1] else 0)
@app.get('/evidencia/<id>/<name>')
def evidence_file(id,name):
 if id not in dict(records()) or Path(name).name!=name:return 'No encontrado',404
 e,r,n,b=tracking().get(id,([], '', '',0))
 if name not in ({x.get('evidencia') for x in e}|{response_meta().get(id,('','',''))[2]}):return 'No encontrado',404
 f=BASE/'evidencias'/id/name
 if not f.is_file():return 'Evidencia no disponible. Copie la carpeta evidencias anterior.',404
 return send_file(f,as_attachment=True,download_name=name)

def archive(mail,i,kind):
 folder=BASE/'evidencias'/i;folder.mkdir(parents=True,exist_ok=True)
 token=uuid.uuid4().hex; target=folder/(kind+'_'+token+'.msg');mail.SaveAs(str(target),3)
 for j in range(1,mail.Attachments.Count+1) if kind!='salida' else ():
  a=mail.Attachments.Item(j);name=re.sub(r'[^\w. -]','_',str(a.FileName));a.SaveAsFile(str(folder/(token+'_'+str(j)+'_'+name)))
 return target.name

def due(e,now):
 return bool(e) and len(e)<3 and now-datetime.datetime.fromisoformat(e[-1]['fecha'])>=datetime.timedelta(days=4)

def local_datetime(value):
 # Outlook COM in the validated Windows profile returns local wall time tagged UTC.
 # Preserve wall time, matching PowerShell and the local SQLite timestamps.
 return value.replace(tzinfo=None)

def sync_outlook():
 import pythoncom,win32com.client
 pythoncom.CoInitialize()
 try:
  with LOCK:
   errors=[]; recovered=0; responses=0; scanned=0; received_scanned=0; matched=0; discarded_dates=0; archived_sent=0; tr=tracking(); rows=dict(records()); pending={i:(e,r,n,b) for i,(e,r,n,b) in tr.items() if e and not r and i in rows}
   session=win32com.client.Dispatch('Outlook.Application').Session
   # Scan inbox of the actual sending account, including subfolders.
   accounts={str(a.SmtpAddress).strip().lower():a for a in session.Accounts if a is not None and a.SmtpAddress}
   # Recover manually sent drafts using exact subject and recipient from Sent Items.
   for sender,account in accounts.items():
    try:items=account.DeliveryStore.GetDefaultFolder(5).Items;items.Sort('[SentOn]',True)
    except Exception as ex:errors.append(sender+': '+str(ex));continue
    for m in items:
     try:
      sent=local_datetime(m.SentOn);scanned+=1
      if sent<datetime.datetime.now()-datetime.timedelta(days=90):break
      subject=str(m.Subject or '')
      i=subject.split(' | ')[0];d=rows.get(i)
      if not d or subject!=f"{i} | Confirmación | {d['NombreCompaniaAuditada']} | {d['FechaCorte']}":continue
      with db() as c:
       c.execute('create table if not exists enviados_archivados (id text primary key)')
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
      evidence=archive(m,i,'enviado_recuperado')
      e,r,n,b=tracking().get(i,([], '', '',0))
      if not e:
       update(i,[{'fecha':sent.isoformat(timespec='seconds'),'sender':sender,'evidencia':evidence}],r,'Envío recuperado: '+evidence,0);recovered+=1
      else:
       candidates=[x for x in e if not x.get('evidencia') and abs((datetime.datetime.fromisoformat(x['fecha'])-sent).total_seconds())<600]
       if candidates:
        x=min(candidates,key=lambda x:abs((datetime.datetime.fromisoformat(x['fecha'])-sent).total_seconds()));x['evidencia']=evidence;x['fecha']=sent.isoformat(timespec='seconds');archived_sent+=1;update(i,e,r,n if b or r else 'Evidencia de envío archivada',b)
      with db() as c:c.execute('insert or ignore into enviados_archivados values(?)',(str(m.EntryID),))
     except Exception as ex:errors.append('Elementos enviados: '+str(ex));continue
   tr=tracking();pending={i:(e,r,n,b) for i,(e,r,n,b) in tr.items() if e and not r and i in rows}
   with db() as c:c.execute('create table if not exists correos_vistos (id text primary key)')
   def scan(folder,ids):
    nonlocal responses, received_scanned, matched, discarded_dates
    items=folder.Items;items.Sort('[ReceivedTime]',True)
    earliest=min(datetime.datetime.fromisoformat(pending[i][0][0]['fecha']) for i in ids)
    for pos in range(1,items.Count+1):
     try:
      m=items.Item(pos);received_scanned+=1;subject=str(m.Subject or '');cls=str(m.MessageClass or '');mid=str(m.EntryID)
      matches=[i for i in ids if re.search(r'(?<![\w-])'+re.escape(i)+r'(?![\w-])',subject,re.I)]
      if not matches:
       try:
        if local_datetime(m.ReceivedTime)<earliest:break
       except Exception:pass
       continue
      if len(matches)!=1:continue
      matched+=1
      i=matches[0];e,r,n,b=tracking()[i]
      if r:continue
      bounce=cls.upper().startswith('REPORT.') or bool(re.search(r'undeliverable|no se (?:pudo|puede) entregar|delivery failure',subject,re.I))
      auto=bool(re.search(r'out of office|automatic reply|respuesta autom[aá]tica|fuera de oficina',subject,re.I)) or 'OOF' in cls.upper()
      try:received=local_datetime(m.ReceivedTime)
      except Exception:
       if not bounce:raise
       received=local_datetime(m.CreationTime)
      if received<datetime.datetime.fromisoformat(e[0]['fecha']):
       discarded_dates+=1;continue
      with db() as c:
       if c.execute('select 1 from correos_vistos where id=?',(mid,)).fetchone():continue
      # Preserve detection even if saving the MSG or an attachment fails.
      old=response_meta().get(i,('','',''))
      if not bounce and not auto:
       if not old[0] or received.isoformat()<old[0]:set_meta(i,received.isoformat(timespec='seconds'),'Automático','')
       update(i,e,r,'Respuesta pendiente de revisión: evidencia pendiente de archivo',1)
      elif bounce and not old[0]:update(i,e,r,'Rebote: revisar destinatarios',1)
      try:evidence=archive(m,i,'rebote' if bounce else 'automatico' if auto else 'respuesta_posible')
      except Exception as ex:
       errors.append(i+' archivo: '+str(ex));continue
      if not bounce and not auto:
       old=response_meta().get(i,('','',''))
       if old[0]==received.isoformat(timespec='seconds'):set_meta(i,old[0],'Automático',evidence)
       update(i,e,received.date().isoformat(),'Respuesta recibida; contenido pendiente de revisión',1);responses+=1
      elif bounce:
       if not response_meta().get(i,('','',''))[0]:update(i,e,r,'Rebote: '+evidence,1)
       responses+=1
      with db() as c:c.execute('insert or ignore into correos_vistos values(?)',(mid,))
     except Exception as ex:errors.append('Bandeja elemento '+str(pos)+': '+str(ex));continue
    for sub in folder.Folders:
     try:scan(sub,ids)
     except Exception as ex:errors.append('Subcarpeta: '+str(ex))
   for sender in {str(v[0][-1]['sender']).strip().lower() for v in pending.values()}:
    if sender not in accounts:errors.append('Cuenta original no disponible: '+sender);continue
    try:scan(accounts[sender].DeliveryStore.GetDefaultFolder(6),[i for i,v in pending.items() if str(v[0][-1]['sender']).strip().lower()==sender])
    except Exception as ex:errors.append('Bandeja '+sender+': '+str(ex))
   for i,(e,r,n,b) in tracking().items():
    if not errors and i in rows and not r and not b and all(x.get('evidencia') for x in e) and due(e,datetime.datetime.now()):
     try:send(i,rows[i],reminder=True)
     except Exception as ex:errors.append(i+': '+str(ex))
   return f'Sincronización: {datetime.datetime.now():%d/%m/%Y %H:%M:%S} | Correos enviados examinados: {scanned} | Envíos recuperados: {recovered} | Evidencias de envío asociadas: {archived_sent} | Correos recibidos examinados: {received_scanned} | Coincidencias por ID: {matched} | Descartados por fecha: {discarded_dates} | Respuestas o rebotes detectados: {responses} | Errores: {len(errors)}'+'\n'+'\n'.join(errors[:20])
 finally:pythoncom.CoUninitialize()

@app.post('/sincronizar')
def sincronizar():
 try:
  result=sync_outlook();(BASE/'ultima_sincronizacion.txt').write_text(result,encoding='utf8');return seguimiento(result)
 except Exception as ex:return seguimiento('Error de sincronización: '+str(ex))

def worker():
 while True:
  try:
   result=sync_outlook()
   (BASE/'ultima_sincronizacion.txt').write_text(result,encoding='utf8')
  except Exception as ex:
   (BASE/'ultima_sincronizacion.txt').write_text('Error de sincronización: '+str(ex),encoding='utf8')
   with (BASE/'seguimiento.log').open('a',encoding='utf8') as f:f.write(datetime.datetime.now().isoformat()+' '+str(ex)+'\n')
  time.sleep(300)

if __name__=='__main__':
 import sys
 if sys.platform=='win32':threading.Thread(target=worker,daemon=True).start()
 app.run(host='127.0.0.1',port=5050,debug=False)
