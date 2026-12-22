import json, html, re, datetime, time, uuid, unicodedata
from pathlib import Path
from io import BytesIO
from urllib.parse import urlsplit,parse_qs
from flask import Blueprint,request,render_template,redirect,url_for,send_file,flash,get_flashed_messages,abort
from openpyxl import Workbook,load_workbook
from openpyxl.worksheet.datavalidation import DataValidation
from email_validation import issue,require,retry_dns,require_team
from circularization_ids import initialize_reservations,next_circularization_id,LETTER_CODES,normalize_company_code
TYPES={'FRG':'Fraude general','FRA':'Fraude 5411','SAG':'SAGRILAFT','PTE':'PTEE','TEC':'Tecnología'}
LINKS=['FRG','FRA','SAG','PTE','501','5440']
TEMPLATES=json.loads(Path(__file__).with_name('survey_templates.json').read_text(encoding='utf-8'))

def render_survey_body(kind, cutoff, links):
 text=html.escape(TEMPLATES['bodies'][kind].format(cutoff=cutoff)).replace('\n','<br>')
 keys=['501','5440'] if kind=='TEC' else [kind]
 for k in keys:
  if not valid_link(links.get(k,'')):raise ValueError('Enlace de respuesta inválido: '+k)
  text,n=re.subn(r'\[\s*([^\]]+)\s*\]',lambda x:'<a href="'+html.escape(links[k],quote=True)+'">'+x.group(1).strip()+'</a>',text,count=1)
  if n!=1:raise ValueError('Falta marcador de enlace: '+k)
 return text

def team_cc(d, recipient, extra=""):
 excluded={recipient.strip().casefold(),d.get("CorreoRemitente", "").strip().casefold(),""}
 return "; ".join(sorted(({d.get(h, "").strip().casefold() for h in ("CorreoAsistenteAuditoria","CorreoSeniorAuditoria")} | {extra.strip().casefold()}) - excluded))

def valid_link(s):
 try:u=urlsplit(s)
 except ValueError:return False
 q={k.lower():v for k,v in parse_qs(u.query).items()}
 return u.scheme=='https' and u.netloc.lower() in ('forms.office.com','forms.microsoft.com','forms.cloud.microsoft') and (bool(re.fullmatch(r'/r/[A-Za-z0-9_-]+/?',u.path,re.I)) or (u.path.lower()=='/pages/responsepage.aspx' and bool(q.get('id')))) and not set(q).intersection({'sharetoken','token'})

def ensure_tracking(c):
 c.execute('create table if not exists surveys(id text primary key,job text,kind text,name text,role text,email text,sent text default "",response text default "",note text default "",extra_cc text not null default "")')
 if 'extra_cc' not in {r[1] for r in c.execute('pragma table_info(surveys)')}:
  c.execute("alter table surveys add column extra_cc text not null default ''")
 # Rebuild only legacy tables with the unconditional unique constraint.
 if any(x[3]=='u' and [v[2] for v in c.execute('pragma index_info('+x[1]+')')]==['job','kind','email'] for x in c.execute('pragma index_list(surveys)')):
  c.execute('savepoint survey_migration')
  try:
   c.execute('create table surveys_v875(id text primary key,job text,kind text,name text,role text,email text,sent text default "",response text default "",note text default "",extra_cc text not null default "")')
   c.execute('insert into surveys_v875 select id,job,kind,name,role,email,sent,response,note,extra_cc from surveys')
   c.execute('drop table surveys');c.execute('alter table surveys_v875 rename to surveys')
   c.execute('release survey_migration')
  except Exception:
   c.execute('rollback to survey_migration');c.execute('release survey_migration');raise
 c.execute("create unique index if not exists survey_active_unique on surveys(job,kind,email) where coalesce(note,'')<>'Anulada'")
 c.execute('create table if not exists survey_history(id text,at text,event text,detail text)')
 c.execute('create table if not exists survey_email_approval(id text primary key,email text)')
 c.execute('create table if not exists survey_cc_approval(id text primary key,email text)')
 c.execute('create table if not exists survey_titles(id text,part text,title text,primary key(id,part))')
 c.execute('create table if not exists survey_form_responses(id text,part text,received text,evidence text,primary key(id,part))')
 c.execute('create table if not exists survey_received(id text, message_key text, token text, received text, kind text, evidence text, primary key(id,message_key))')

PREFIXES={'FRG':'Encuesta Factores de Riesgo de Fraude','FRA':'Encuesta de Fraude (5411)','PTE':'PROGRAMA DE TRANSPARENCIA Y ETICA EMPRESARIAL - PTEE','SAG':'SISTEMA DE AUTOCONTROL Y GESTIÓN DEL RIESGO LA/FT/FPADM','501':'Formulario TI','5440':'5440 Auditoría de Sistemas TI - E.S'}
LEGACY={'FRG':'Encuesta de fraude','FRA':'Encuesta de fraude 5411','PTE':'PTEE','SAG':'SAGRILAFT','501':'TI 501','5440':'TI 5440'}
def title_key(s):
 s=''.join(x for x in unicodedata.normalize('NFKD',s).casefold() if not unicodedata.combining(x))
 return ' '.join(re.findall(r'[a-z0-9]+',s))
def forms_match(c,subject,sender,allowed,received):
 if sender.casefold()!='no-reply@forms.mail.microsoft':return []
 m=re.fullmatch(r'(?:Nueva respuesta para|New response for)\s+(.+)',subject.strip(),re.I)
 if not m:return []
 matches=[]
 for i,k,name,sent,note in c.execute('select id,kind,name,sent,note from surveys where note<>"Anulada"'):
  for part in (['501','5440'] if k=='TEC' else [k]):
   if title_key(m.group(1)) in {title_key(prefix+' '+name) for prefix in (PREFIXES[part],LEGACY[part])}:matches.append((i,part,sent,note))
 if len(matches)>1:
  for i,part,sent,note in matches:
   if i in allowed and sent and not note:c.execute('update surveys set note=? where id=? and response=""',('Título Forms duplicado: verificar manualmente',i))
  return []
 return [(i,part) for i,part,sent,note in matches if i in allowed and sent and received>=datetime.datetime.fromisoformat(sent) and note not in ('Anulada','Correo rechazado: revisar destinatario','Intento pendiente de verificar')]
def archive_forms(db,archive,mail,i,part,received,key):
 if not key:raise ValueError('Notificación sin identificador')
 with db() as c:
  ensure_tracking(c)
  c.execute('insert or ignore into survey_received values(?,?,?,?,?,?)',(i,key,uuid.uuid4().hex,received.isoformat(timespec='seconds'),'forms_'+part,''))
  token,kind,evidence=c.execute('select token,kind,evidence from survey_received where id=? and message_key=?',(i,key)).fetchone()
 if kind!='forms_'+part:return False
 if not evidence:evidence=archive(mail,i,kind,token)
 with db() as c:
  c.execute('update survey_received set evidence=? where id=? and message_key=?',(evidence,i,key))
  inserted=c.execute('insert or ignore into survey_form_responses values(?,?,?,?)',(i,part,received.isoformat(timespec='seconds'),evidence)).rowcount
  if inserted:c.execute('insert into survey_history values(?,?,?,?)',(i,received.isoformat(timespec='seconds'),'Respuesta Forms '+part,evidence))
  k,note=c.execute('select kind,note from surveys where id=?',(i,)).fetchone()
  parts=dict(c.execute('select part,received from survey_form_responses where id=?',(i,)))
  needed=['501','5440'] if k=='TEC' else [k]
  if note not in ('Anulada','Correo rechazado: revisar destinatario','Intento pendiente de verificar'):
   c.execute('update surveys set note=? where id=? and response=""',('Correo recibido: verificar diligenciamiento en Forms',i))
 return bool(inserted)

def archive_reply(db,archive,mail,i,received,sender,expected,bounce,auto,store_id,internet_id):
 entry=str(getattr(mail,'EntryID','') or '')
 key=('internet:'+internet_id+':'+sender) if internet_id else ('entry:'+store_id+':'+entry if entry else '')
 if not key:raise ValueError('Mensaje sin identificador')
 kind='rebote' if bounce else 'automatico' if auto else 'respuesta' if sender and sender.casefold()==expected.strip().casefold() else 'verificar'
 with db() as c:
  ensure_tracking(c)
  c.execute('insert or ignore into survey_received values(?,?,?,?,?,?)',(i,key,uuid.uuid4().hex,received.isoformat(timespec='seconds'),kind,''))
  token,kind,evidence=c.execute('select token,kind,evidence from survey_received where id=? and message_key=?',(i,key)).fetchone()
  if kind!='automatico':c.execute("update surveys set note=? where id=? and response='' and note not in ('Intento pendiente de verificar','Anulada')",('Correo recibido: verificar diligenciamiento en Forms' if kind=='respuesta' else 'Correo rechazado: revisar destinatario' if kind=='rebote' else 'Correo recibido: revisar '+kind,i))
 if evidence:return False
 evidence=archive(mail,i,'encuesta_'+kind,token)
 with db() as c:
  c.execute('update survey_received set evidence=? where id=? and message_key=?',(evidence,i,key))
  c.execute('insert into survey_history values(?,?,?,?)',(i,received.isoformat(timespec='seconds'),'Correo recibido: '+kind,evidence))
 return True

def reminder_due(sent, response, note, dates, now):
 if not sent or response or note:return False
 dates=dates or [sent]
 return len(dates)<3 and now-datetime.datetime.fromisoformat(dates[-1])>=datetime.timedelta(days=4)

def send_dates(c,r):
 dates=[x[0] for x in c.execute('select at from survey_history where id=? and event="Recordatorio" order by at',(r[0],))]
 return ([r[5]]+dates+['','',''])[:3] if r[5] else ['','','']

def display_date(value):
 return datetime.datetime.fromisoformat(value).strftime('%d/%m/%Y %H:%M') if value else '—'

def progress(rows):
 return [(label, sum(bool(r[6]) for r in rows if r[1]==k and r[5]), sum(bool(r[5]) for r in rows if r[1]==k)) for k,label in TYPES.items()]

def register(app, core):
 bp=Blueprint('surveys',__name__,url_prefix='/encuestas')
 def setup(c):
  ensure_tracking(c)
  c.execute('create table if not exists survey_links(job text,kind text,link text,primary key(job,kind))')
  c.execute('create table if not exists survey_individual(id text primary key, link1 text, link2 text)')
  c.execute('create table if not exists survey_history(id text,at text,event text,detail text)')
 def job(c,j):
  r=c.execute('select datos from encargos where id=?',(j,)).fetchone()
  if not r: raise ValueError('Seleccione un encargo válido')
  return json.loads(r[0])
 def rows(c,j):return c.execute('select id,kind,name,role,email,sent,response,note,extra_cc from surveys where job=? order by id',(j,)).fetchall()
 def links(c,j):return dict(c.execute('select kind,link from survey_links where job=?',(j,)))
 def stamp():return datetime.datetime.now().isoformat(timespec='seconds')
 def history(c,i,event,detail=''):c.execute('insert into survey_history values(?,?,?,?)',(i,stamp(),event,detail))
 def individual(c,r):
  v=c.execute("select link1,link2 from survey_individual where id=?",(r[0],)).fetchone()
  keys=['501','5440'] if r[1]=='TEC' else [r[1]]
  return dict(zip(keys,v or tuple(links(c,r_job[0]).get(k,'') for k in keys))) if (r_job:=c.execute('select job from surveys where id=?',(r[0],)).fetchone()) and r[5] else dict(zip(keys,v or ('','')))
 def problems(r,ls,c=None):
  if c is None:
   with core.db() as conn:
    setup(conn);return problems(r,ls,conn)
  approved=bool(c.execute("select 1 from survey_email_approval where id=? and email=?",(r[0],r[4])).fetchone())
  return ' | '.join(filter(None,['Funcionario obligatorio' if not r[2].strip() else '', 'Cargo obligatorio' if not r[3].strip() else '', issue(r[4],approved=approved), ("Copia adicional: "+problem if (problem:=issue(r[8],approved=bool(c.execute("select 1 from survey_cc_approval where id=? and email=?",(r[0],r[8])).fetchone()))) else "") if r[8] else "", 'Falta enlace válido de Forms' if any(not valid_link(ls.get(k,'')) for k in (['501','5440'] if r[1]=='TEC' else [r[1]])) else '']))
 @bp.get('/')
 def page():
  j=request.args.get('job',''); js=core.jobs(); rs=[]; ls={}; dates={}; titles={}; parts={}; team={}
  with core.db() as c:
   setup(c)
   if j:
    team=job(c,j);rs=rows(c,j);ls={r[0]:individual(c,r) for r in rs};dates={r[0]:send_dates(c,r) for r in rs};parts={r[0]:dict(c.execute("select part,received from survey_form_responses where id=?",(r[0],))) for r in rs}
  alerts={r[0]:problems(r,ls[r[0]]) for r in rs if not r[6] and r[7]!='Anulada'}
  return render_template('encuestas.html',j=j,jobs=js,rows=rs,ls=ls,types=TYPES,templates=TEMPLATES['links'],alerts=alerts,progress=progress([r for r in rs if r[7]!='Anulada']),dates=dates,titles=titles,parts=parts,display_date=display_date,messages=get_flashed_messages(),available=core.OUTLOOK_AVAILABLE,team=team,team_cc=team_cc)
 @bp.post('/revalidar')
 def revalidate():
  retry_dns();return redirect(url_for('surveys.page',job=request.form['job']))
 @bp.get('/plantilla')
 def template():
  w=Workbook();s=w.active;s.title='Destinatarios';s.append(['Nombre','Cargo','Correo','Tipo','Enlace respuesta','Segundo enlace TI','Correo adicional en copia']);v=DataValidation(type='list',formula1='"FRG,FRA,SAG,PTE,TEC"');v.showErrorMessage=True;s.add_data_validation(v);v.add('D2:D10000');s.freeze_panes='A2'
  for col in 'ABCD':s.column_dimensions[col].width=30
  for col in 'EFG':s.column_dimensions[col].width=75
  b=BytesIO();w.save(b);b.seek(0);return send_file(b,as_attachment=True,download_name='Plantilla_Encuestas.xlsx')
 @bp.post('/importar')
 def upload():
  j=request.form['job'];count=0;errors=[]
  try:
   w=load_workbook(request.files['excel'],read_only=True,data_only=True)
   with core.db() as c:
    c.execute('begin immediate');setup(c);d=job(c,j);initialize_reservations(c);counters={}
    for n,row in enumerate(w['Destinatarios'].iter_rows(min_row=2,values_only=True),2):
     if not any(row):continue
     name,role,email,k,l1,l2,extra=[core.val(x) for x in (list(row)+['']*7)[:7]];email=email.lower();k=k.upper()
     if not name or k not in TYPES:errors.append(f'Fila {n}: nombre o tipo inválido');continue
     if c.execute('select 1 from surveys where job=? and kind=? and email=? and note<>"Anulada"',(j,k,email)).fetchone():errors.append(f'Fila {n}: ya existe una encuesta activa de {TYPES[k]} para {email}');continue
     LETTER_CODES.update({x:x for x in TYPES});i=next_circularization_id(c,k,normalize_company_code(d['SiglaCompaniaAuditada']),d['FechaCorte'],counters)
     c.execute('insert into surveys(id,job,kind,name,role,email,extra_cc) values(?,?,?,?,?,?,?)',(i,j,k,name,role,email,extra.strip().lower()));c.execute('insert into survey_individual values(?,?,?)',(i,l1,l2));count+=1
     problem=problems((i,k,name,role,email,'','','',extra),dict(zip(['501','5440'] if k=='TEC' else [k],[l1,l2])),c)
     if problem:errors.append(f'Fila {n}: {name}: {problem}')
   w.close();flash(f'{count} registros importados. '+ ' | '.join(errors))
  except Exception as e:flash(str(e))
  return redirect(url_for('surveys.page',job=j))
 @bp.post('/manual')
 def manual():
  j=request.form['job'];k=request.form['kind'];name=request.form['name'].strip();email=request.form['email'].strip().lower()
  try:
   with core.db() as c:
    c.execute('begin immediate');setup(c);d=job(c,j);initialize_reservations(c)
    if k not in TYPES or not name or not request.form['role'].strip() or not email:raise ValueError('Tipo, funcionario, cargo y correo obligatorios')
    if not valid_link(request.form.get('link1','').strip()) or (k=='TEC' and not valid_link(request.form.get('link2','').strip())):raise ValueError('Complete los enlaces de respuesta válidos de Forms')
    if c.execute('select 1 from surveys where job=? and kind=? and email=? and note<>"Anulada"',(j,k,email)).fetchone():raise ValueError('Ya existe una encuesta activa de '+TYPES[k]+' para '+email)
    LETTER_CODES.update({x:x for x in TYPES});i=next_circularization_id(c,k,normalize_company_code(d['SiglaCompaniaAuditada']),d['FechaCorte'],{})
    c.execute('insert into surveys(id,job,kind,name,role,email,extra_cc) values(?,?,?,?,?,?,?)',(i,j,k,name,request.form['role'],email,request.form.get('extra_cc','').strip().lower()))
    c.execute('insert into survey_individual values(?,?,?)',(i,request.form['link1'].strip(),request.form.get('link2','').strip()))
   flash('Registro creado: '+i)
  except Exception as e:flash(str(e))
  return redirect(url_for('surveys.page',job=j))
 @bp.post('/editar')
 def edit():
  j=request.form['job'];i=request.form['id'];email=request.form['email'].strip().lower()
  try:
   with core.LOCK,core.db() as c:
    setup(c);r=next(x for x in rows(c,j) if x[0]==i)
    if r[6] or r[7] in ('Intento pendiente de verificar','Anulada'):raise ValueError('Registro cerrado o intento pendiente')
    if request.form.get('approve_email'):
     if issue(email) and not issue(email,approved=True):
      c.execute('insert or replace into survey_email_approval values(?,?)',(i,email));history(c,i,'Excepción correo autorizada',email)
    name=request.form.get('name',r[2]).strip();role=request.form.get('role',r[3]).strip()
    if not name or not role or not email:raise ValueError('Funcionario, cargo y correo obligatorios')
    if not valid_link(request.form.get('link1','').strip()) or (r[1]=='TEC' and not valid_link(request.form.get('link2','').strip())):raise ValueError('Complete los enlaces de respuesta válidos de Forms')
    if c.execute('select 1 from surveys where job=? and kind=? and email=? and id<>? and note<>"Anulada"',(j,r[1],email,i)).fetchone():raise ValueError('Ya existe una encuesta activa para este correo y tipo')
    c.execute('update surveys set name=?,role=? where id=?',(name,role,i))
    history(c,i,'Datos funcionario / Forms',name+' | '+role)
    extra=request.form.get('extra_cc',r[8]).strip().lower()
    if request.form.get('approve_email') and extra and issue(extra) and not issue(extra,approved=True):
     c.execute('insert or replace into survey_cc_approval values(?,?)',(i,extra));history(c,i,'Excepción copia autorizada',extra)
    if extra!=r[8]:
     c.execute('update surveys set extra_cc=? where id=?',(extra,i));history(c,i,'Cambio copia adicional',r[8]+' → '+extra)
    if r[5] and email==r[4]:
     c.execute('insert or replace into survey_individual values(?,?,?)',(i,request.form.get('link1','').strip(),request.form.get('link2','').strip()))
     flash('Datos actualizados sin reenviar');return redirect(url_for('surveys.page',job=j))
    if r[5] and email!=r[4]:
     c.execute('delete from survey_form_responses where id=?',(i,))
     history(c,i,'Envíos anteriores',json.dumps(send_dates(c,r)))
     c.execute('update surveys set sent="",note="" where id=?',(i,))
     c.execute("update survey_history set event='Recordatorio anterior' where id=? and event='Recordatorio'",(i,))
     c.execute("update survey_history set event='Enviado anterior' where id=? and event='Enviado'",(i,))
    c.execute('update surveys set email=? where job=? and id=?',(email,j,i));history(c,i,'Corrección',r[4]+' → '+email);c.execute('insert or replace into survey_individual values(?,?,?)',(i,request.form.get('link1','').strip(),request.form.get('link2','').strip()))
  except Exception as e:flash(str(e))
  return redirect(url_for('surveys.page',job=j))
 def send_one(j,i,reminder=False):
  if not core.OUTLOOK_AVAILABLE:raise ValueError(core.OUTLOOK_REQUIRED)
  import pythoncom,win32com.client
  with core.LOCK:
   with core.db() as c:
    setup(c);d=job(c,j);r=next(x for x in rows(c,j) if x[0]==i);ls=individual(c,r)
    if r[7]=='Anulada' or r[6] or (r[5] and not reminder) or r[7]=='Intento pendiente de verificar':raise ValueError('Envío bloqueado o duplicado')
    if reminder:
     dates=[x[0] for x in c.execute('select at from survey_history where id=? and event in ("Enviado","Recordatorio") order by at',(i,))]
     if not reminder_due(r[5],r[6],r[7],dates,datetime.datetime.now()):raise ValueError('Recordatorio bloqueado o aún no corresponde')
    if problems(r,ls,c):raise ValueError(problems(r,ls,c))
    for h in ('CorreoRemitente','CorreoAsistenteAuditoria','CorreoSeniorAuditoria'):require_team(d[h])
   text=render_survey_body(r[1],core.longdate(d['FechaCorte']),ls)
   keys=['501','5440'] if r[1]=='TEC' else [r[1]]
   pythoncom.CoInitialize()
   m=None; submission_started=False
   try:
    o=win32com.client.Dispatch('Outlook.Application');s=o.Session;sender=d['CorreoRemitente'].strip().lower();a=core.select_sender_account(s,sender);m=o.CreateItem(0);default=core.default_sender_matches(s,sender)
    if not default:m.SendUsingAccount=a
    core.verify_sender_account(m,sender,s,default,'antes de abrir');m.Display();time.sleep(2);core.verify_sender_account(m,sender,s,default,'después de abrir')
    m.To=r[4];m.CC=team_cc(d,r[4],r[8]);m.Subject=f'{i} | {"Recordatorio | " if reminder else ""}{TYPES[r[1]]} | {d["NombreCompaniaAuditada"]}'
    m.HTMLBody='<div>'+text+'</div><br>'+(m.HTMLBody or '');core.verify_sender_account(m,sender,s,default,'antes de enviar')
    with core.db() as c:c.execute('update surveys set note=? where id=?',('Intento pendiente de verificar',i));history(c,i,'Intento',m.Subject+' | '+r[4]+' | CC: '+m.CC+' | '+json.dumps({k:ls[k] for k in keys}))
    submission_started=True
    m.Send()
    with core.db() as c:c.execute('update surveys set sent=?,note="" where id=?',(r[5] or stamp(),i));history(c,i,'Recordatorio' if reminder else 'Enviado',r[4]+' | CC: '+team_cc(d,r[4],r[8]))
   except Exception:
    if m is not None and not submission_started:
     try:m.Close(1)  # olDiscard: never leave an incomplete message open
     except Exception:pass
    raise
   finally:pythoncom.CoUninitialize()
 @bp.post('/enviar')
 def send():
  j=request.form['job']
  ids=list(dict.fromkeys(request.form.getlist('ids')))
  if not ids:flash("Seleccione al menos una encuesta habilitada.")
  if ids and not core.LOCK.acquire(blocking=False):
   flash("Outlook está ocupado sincronizando. Espere a que termine y vuelva a enviar; no se ha enviado ninguna encuesta de esta selección.")
   return redirect(url_for("surveys.page",job=j))
  if ids:
   try:
    for i in ids:
     try:send_one(j,i);flash(i+': entregado a Outlook')
     except Exception as e:flash(i+': '+str(e))
   finally:core.LOCK.release()
  return redirect(url_for('surveys.page',job=j))
 @bp.post('/anular')
 def cancel():
  j=request.form['job'];i=request.form['id']
  with core.LOCK,core.db() as c:
   setup(c);r=next(x for x in rows(c,j) if x[0]==i)
   if r[7]=='Intento pendiente de verificar':flash('Conciliar intento antes de anular')
   elif r[5] or c.execute('select 1 from survey_history where id=? and event like \"Enviado%\"',(i,)).fetchone():
    c.execute('update surveys set note=? where id=?',('Anulada',i));history(c,i,'Anulada')
   else:
    c.execute('delete from survey_individual where id=?',(i,));c.execute('delete from surveys where id=?',(i,))
  return redirect(url_for('surveys.page',job=j))
 @bp.post('/respuesta')
 def response():
  j=request.form['job'];i=request.form['id']
  with core.db() as c:
   setup(c)
   if c.execute("update surveys set response=?,note='' where id=? and job=? and sent<>'' and response='' and note not in ('Anulada','Correo rechazado: revisar destinatario')",(stamp(),i,j)).rowcount:history(c,i,'Respuesta manual')
  return redirect(url_for('surveys.page',job=j))
 @bp.get('/informe')
 def report():
  j=request.args['job'];w=Workbook();s=w.active;s.title='Encuestas';s.append(['ID','Tipo','Nombre','Cargo','Correo','Envío 1','Envío 2','Envío 3','Fecha de respuesta','Estado','Nota','Correo adicional en copia'])
  with core.db() as c:
   setup(c);job(c,j)
   for r in rows(c,j):s.append([*r[:5],*send_dates(c,r),r[6],'Respondida' if r[6] else 'Pendiente de respuesta' if r[5] else 'Sin enviar',r[7],r[8]])
   s=w.create_sheet('Historial');s.append(['ID','Fecha','Evento','Detalle'])
   for r in c.execute('select h.* from survey_history h join surveys s on h.id=s.id where s.job=? order by at',(j,)):s.append(r)
  b=BytesIO();w.save(b);b.seek(0);return send_file(b,as_attachment=True,download_name='Informe_Encuestas.xlsx')
 app.register_blueprint(bp)
 def reminders():
  with core.db() as c:
   setup(c);pending=c.execute('select id,job from surveys where sent<>"" and response="" and note=""').fetchall(); due=[]
   for i,j in pending:
    dates=[x[0] for x in c.execute('select at from survey_history where id=? and event in ("Enviado","Recordatorio") order by at',(i,))]
    if reminder_due(dates[0] if dates else "", "", "", dates, datetime.datetime.now()):due.append((j,i))
  for j,i in due:
   try:send_one(j,i,True)
   except Exception:core.logging.exception('Recordatorio encuesta no enviado')
 return reminders
