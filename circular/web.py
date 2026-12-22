from datetime import date, datetime, timedelta
from decimal import Decimal
from functools import wraps
from hmac import compare_digest
from io import BytesIO
import json
import logging
import os
from pathlib import Path
import re
import secrets
from shutil import which
import subprocess
from tempfile import TemporaryDirectory
from threading import Thread
from time import sleep
from uuid import UUID
from zipfile import ZIP_DEFLATED, ZipFile
from zoneinfo import ZoneInfo

from authlib.integrations.base_client.errors import OAuthError
from authlib.integrations.flask_client import OAuth
from flask import (Flask, abort, flash, g, redirect, render_template, request,
                   send_file, session, url_for)
from werkzeug.exceptions import Forbidden, NotFound
from werkzeug.utils import secure_filename

from .mail import Graph, GraphError, MailService, simulate
from .office import (DATES, LETTER_DEFAULTS, THIRD_FIELDS, TYPES, Issue, address, export_rows,
                     office_zip, read_date, with_letter_defaults, worksheet_rows)
from .paths import DEMO_SAMPLE, ROOT
from .store import Store, case_row, event, now, uid
from .workflow import (ACTIONS, CATEGORIES, DOCX, OUT_KINDS, OUT_STATES, STATES, add_signed,
                       assessment, authorize, correct_contact, import_rows, letter_filename,
                       letter_reference, pending_mail, proposed_rows, queue, schedule_at,
                       status_info, update)

LOG = logging.getLogger(__name__)
LOCAL = ZoneInfo("America/Bogota")
SAMPLE = DEMO_SAMPLE
DEMO_USERS = {"laura": "Laura Méndez", "mateo": "Mateo Ruiz", "ines": "Inés Torres"}
DEMO_SENDER = "equipo-auditor@demo.invalid"
DEMO_REPLY = "confirmaciones@demo.invalid"
ROLES = {"owner": "Administración", "reviewer": "Revisión", "preparer": "Preparación"}


def uuid_string(value):
    return str(UUID(value))


def env_list(name):
    return {part.strip().lower() for part in os.getenv(name, "").split(",") if part.strip()}


def seed(store):
    with store.tx(write=True) as db:
        if db.execute("SELECT 1 FROM audits").fetchone():
            return
        key = uid()
        db.execute("INSERT INTO audits VALUES (?,?,?,?,?,?,?,?,?,?)",
                   (key, "Distribuidora Horizonte S.A.S.", "distribuidora horizonte s.a.s.", "2025-12-31",
                    DEMO_SENDER, DEMO_REPLY, 7, 5, 0, now()))
        for user, role in zip(DEMO_USERS, ("owner", "reviewer", "preparer")):
            db.execute("INSERT INTO members VALUES (?,?,?,?)", (key, user, DEMO_USERS[user], role))


def create_app(config=None):
    app = Flask(__name__)
    mode = os.getenv("CIRC_MODE", "demo")
    app.config.update(
        MODE=mode, DATA_ROOT=os.getenv("CIRC_DATA_DIR", str(ROOT / "data")),
        SECRET_KEY=os.getenv("CIRC_SECRET") or (secrets.token_hex(32) if mode == "demo" else None),
        MAX_CONTENT_LENGTH=12_000_000, MAX_FORM_MEMORY_SIZE=250_000,
        SESSION_COOKIE_HTTPONLY=True, SESSION_COOKIE_SAMESITE="Lax",
        PERMANENT_SESSION_LIFETIME=timedelta(hours=8), SOFFICE=os.getenv("CIRC_SOFFICE") or which("soffice"),
    )
    app.config.update(config or {})
    mode = app.config["MODE"]
    demo = mode == "demo"
    if mode not in {"demo", "graph"}:
        raise RuntimeError("CIRC_MODE debe ser demo o graph.")
    app.config.update(SESSION_COOKIE_NAME=f"circular_{mode}", SESSION_COOKIE_SECURE=not demo)
    graph = None
    oauth = None
    tenant = None
    senders, replies = {DEMO_SENDER}, {DEMO_REPLY}
    grants = {DEMO_SENDER: {"laura", "mateo"}}
    pilot_to = set()
    writes = demo
    if not demo:
        if len(app.config["SECRET_KEY"] or "") < 32:
            raise RuntimeError("Configura CIRC_SECRET con una clave aleatoria de al menos 32 caracteres.")
        tenant = uuid_string(os.environ["CIRC_TENANT"])
        public_url = os.environ["CIRC_PUBLIC_URL"].rstrip("/")
        if not public_url.startswith("https://"):
            raise RuntimeError("CIRC_PUBLIC_URL debe usar HTTPS.")
        oauth = OAuth(app)
        oauth.register(name="entra", client_id=uuid_string(os.environ["CIRC_WEB_CLIENT"]),
                       client_secret=os.environ["CIRC_WEB_SECRET"],
                       server_metadata_url=f"https://login.microsoftonline.com/{tenant}/v2.0/.well-known/openid-configuration",
                       client_kwargs={"scope": "openid profile", "code_challenge_method": "S256"})
        graph = Graph(tenant, uuid_string(os.environ["CIRC_MAIL_CLIENT"]), os.environ["CIRC_MAIL_SECRET"],
                      os.getenv("CIRC_INBOX_FOLDER", "inbox"))
        senders, replies = env_list("CIRC_SENDERS"), env_list("CIRC_REPLIES")
        if not senders or not replies or not all(address(item) for item in senders | replies):
            raise RuntimeError("Configura CIRC_SENDERS y CIRC_REPLIES con buzones válidos.")
        grants = {email.lower(): {uuid_string(oid) for oid in ids}
                  for email, ids in json.loads(os.getenv("CIRC_MAIL_GRANTS", "{}")).items()}
        pilot_to = env_list("CIRC_PILOT_TO")
        writes = os.getenv("CIRC_ENABLE_GRAPH_SEND") == "1"
        if writes and (not pilot_to or not all(address(item) for item in pilot_to)):
            raise RuntimeError("El piloto Graph requiere direcciones internas exactas en CIRC_PILOT_TO.")

    def can_send(person, sender, recipient):
        return writes and person in grants.get(sender, set()) and (demo or recipient in pilot_to)

    store = Store(app.config["DATA_ROOT"], mode)
    mailer = MailService(store, can_send, graph)
    app.extensions["circular_store"] = store
    app.extensions["circular_mail"] = mailer
    if demo:
        seed(store)

    @app.before_request
    def identity():
        if "csrf" not in session:
            session["csrf"] = secrets.token_urlsafe(32)
        if request.method == "POST":
            supplied = request.form.get("csrf", "")
            if not compare_digest(session["csrf"], supplied):
                abort(400, "El formulario venció. Recarga la página y vuelve a intentarlo.")
        g.actor = session.get("actor")
        if demo and not g.actor:
            g.actor = {"id": "laura", "label": DEMO_USERS["laura"]}
        if not g.actor and request.endpoint not in {"login", "callback", "static", "favicon"}:
            return redirect(url_for("login"))

    @app.after_request
    def headers(response):
        response.headers["Cache-Control"] = "no-store"
        response.headers["X-Content-Type-Options"] = "nosniff"
        response.headers["Referrer-Policy"] = "same-origin"
        response.headers["X-Frame-Options"] = "SAMEORIGIN"
        response.headers["Content-Security-Policy"] = (
            "default-src 'self'; base-uri 'none'; form-action 'self'; frame-ancestors 'self'; object-src 'none'")
        return response

    @app.context_processor
    def context():
        return dict(demo=demo, demo_users=DEMO_USERS, csrf=session.get("csrf"), actor=g.get("actor"),
                    states=STATES, categories=CATEGORIES, out_states=OUT_STATES, out_kinds=OUT_KINDS,
                    actions=ACTIONS, roles=ROLES, graph_write=writes)

    @app.template_filter("fecha")
    def local_date(value):
        if not value:
            return "—"
        if len(value) == 10:
            return date.fromisoformat(value).strftime("%d/%m/%Y")
        return datetime.fromisoformat(value).astimezone(LOCAL).strftime("%d/%m/%Y %H:%M")

    @app.errorhandler(400)
    @app.errorhandler(403)
    @app.errorhandler(404)
    @app.errorhandler(413)
    def error(exc):
        messages = {403: "Tu usuario no tiene permiso para esta acción.",
                    404: "La página o el registro solicitado no está disponible.",
                    413: "El archivo supera el tamaño máximo permitido."}
        return render_template("error.html", message=messages.get(exc.code, exc.description), active=""), exc.code

    @app.get("/favicon.ico")
    def favicon():
        return "", 204

    @app.route("/acceso")
    def login():
        if demo:
            return redirect(url_for("home"))
        if request.args.get("entrar"):
            return oauth.entra.authorize_redirect(public_url + url_for("callback"))
        return render_template("login.html", active="")

    @app.route("/acceso/callback")
    def callback():
        if demo:
            abort(404)
        try:
            claims = oauth.entra.authorize_access_token()["userinfo"]
            if uuid_string(claims["tid"]) != tenant:
                abort(403)
            identity_id = uuid_string(claims["oid"])
        except (ValueError, KeyError, TypeError):
            abort(403)
        except OAuthError:
            abort(400, "No se pudo verificar el inicio de sesión corporativo.")
        session.clear()
        session.permanent = True
        session["actor"] = {"id": identity_id, "label": claims.get("preferred_username") or claims.get("name") or identity_id}
        return redirect(url_for("home"))

    @app.post("/sesion")
    def switch():
        if demo:
            user = request.form.get("usuario", "")
            if user not in DEMO_USERS:
                abort(400)
            session.clear()
            session["actor"] = {"id": user, "label": DEMO_USERS[user]}
        else:
            session.clear()
        return redirect(url_for("home"))

    def membership(db, audit_id, allowed=None):
        audit = db.execute("""SELECT a.*, m.role FROM audits a JOIN members m ON m.audit_id=a.id
                            WHERE a.id=? AND m.person=?""", (audit_id, g.actor["id"])).fetchone()
        if not audit:
            abort(404)
        if allowed and audit["role"] not in allowed:
            abort(403)
        return audit

    def case_access(db, case_id, allowed=None):
        row = case_row(db, case_id)
        if not row:
            abort(404)
        return row, membership(db, row["audit_id"], allowed)

    def mailbox_review(db, mailbox):
        audits = db.execute("SELECT id FROM audits WHERE reply=? OR sender=?", (mailbox, mailbox)).fetchall()
        if not audits:
            abort(404)
        for audit in audits:
            membership(db, audit["id"], {"owner", "reviewer"})

    def may_review_mailbox(db, mailbox):
        try:
            mailbox_review(db, mailbox)
        except (Forbidden, NotFound):
            return False
        return True

    def manual_messages(db, audit):
        messages = {}
        for mailbox in {audit["reply"], audit["sender"]}:
            if not may_review_mailbox(db, mailbox):
                continue
            for message in db.execute("""SELECT * FROM messages WHERE reply=? AND case_id IS NULL
                                       AND id NOT IN (SELECT message_id FROM dismissed_messages) AND (? OR kind='bounce')""", (mailbox, mailbox == audit["reply"])):
                messages[message["id"]] = message
        return sorted(messages.values(), key=lambda msg: msg["received"], reverse=True)

    def notice(action):
        @wraps(action)
        def wrapped(*args, **kwargs):
            try:
                return action(*args, **kwargs)
            except (Issue, GraphError) as exc:
                flash(str(exc), "error")
                if "case_id" in kwargs:
                    return redirect(url_for("detail", case_id=kwargs["case_id"]))
                if "audit_id" in kwargs:
                    endpoint = ("prepare" if request.endpoint in
                                {"upload", "apply_import", "letter_settings", "bulk_sign"} else "follow")
                    return redirect(url_for(endpoint, audit_id=kwargs["audit_id"]))
                return redirect(url_for("home"))
        return wrapped

    def audit_cases(db, audit_id):
        rows = db.execute("""SELECT c.*, m.label AS responsible FROM cases c LEFT JOIN members m
                          ON m.audit_id=c.audit_id AND m.person=c.owner WHERE c.audit_id=? ORDER BY c.third,c.id""",
                          (audit_id,)).fetchall()
        result = []
        for row in rows:
            item = dict(row)
            item["pending"] = pending_mail(db, row["id"])
            item["label"], item["action"] = status_info(row, item["pending"])
            result.append(item)
        return result

    @app.get("/")
    def home():
        with store.tx() as db:
            audits = db.execute("""SELECT a.*,m.role FROM audits a JOIN members m ON m.audit_id=a.id
                                WHERE m.person=? ORDER BY a.cutoff DESC,a.company""", (g.actor["id"],)).fetchall()
            cards = []
            work = {"ready": [], "follow": [], "review": []}
            manual_seen = set()
            for audit in audits:
                cases = audit_cases(db, audit["id"])
                manual = manual_messages(db, audit)
                ready = [item for item in cases if item["status"] == "ready" and not item["pending"]]
                follow = [item for item in cases if item["status"] in {"waiting", "bounce", "partial"} or item["pending"]]
                review = [item for item in cases if item["status"] in {"review", "partial"}]
                for section, items in (("ready", ready), ("follow", follow), ("review", review)):
                    for item in items:
                        due = item["next_due"] if section == "follow" else None
                        work[section].append(dict(name=item["third"], detail=item["label"],
                                                  url=url_for("detail", case_id=item["id"]), due=due))
                for message in manual:
                    if message["id"] not in manual_seen:
                        manual_seen.add(message["id"])
                        work["review"].append(dict(name=message["subject"], detail="Por vincular",
                                                   url=url_for("follow", audit_id=audit["id"], filtro="revision") + "#mensajes",
                                                   due=None))
                cards.append(dict(audit=audit, ready=len(ready), follow=len(follow),
                                  review=len(review) + len(manual), count=len(cases)))
            work["follow"].sort(key=lambda item: item["due"] or "")
        return render_template("home.html", cards=cards, work=work, senders=sorted(senders),
                               replies=sorted(replies), active="home")

    def days(data, field):
        try:
            number = int(data.get(field, ""))
            if 1 <= number <= 365:
                return number
        except ValueError:
            pass
        raise Issue("El plazo y el intervalo deben estar entre 1 y 365 días.")

    @app.post("/auditorias")
    @notice
    def create_audit():
        data = request.form
        company = " ".join(data.get("company", "").split())
        if not company or len(company) > 150:
            raise Issue("Indica el nombre de la compañía, con hasta 150 caracteres.")
        try:
            cutoff = date.fromisoformat(data.get("cutoff", "")).isoformat()
        except ValueError as exc:
            raise Issue("Indica una fecha de corte válida.") from exc
        sender, reply = data.get("sender"), data.get("reply")
        if sender not in senders or reply not in replies:
            raise Issue("Elige buzones configurados por TI.")
        audit_id = uid()
        with store.tx(write=True) as db:
            old = db.execute("SELECT id FROM audits WHERE company_key=? AND cutoff=?", (company.casefold(), cutoff)).fetchone()
            if old:
                membership(db, old["id"])
                return redirect(url_for("prepare", audit_id=old["id"]))
            db.execute("INSERT INTO audits VALUES (?,?,?,?,?,?,?,?,?,?)",
                       (audit_id, company, company.casefold(), cutoff, sender, reply,
                        days(data, "wait"), days(data, "interval"), int(data.get("require") == "yes"), now()))
            db.execute("INSERT INTO members VALUES (?,?,?,?)",
                       (audit_id, g.actor["id"], g.actor["label"], "owner"))
        flash("Auditoría creada. Ya puedes cargar la muestra.", "success")
        return redirect(url_for("prepare", audit_id=audit_id))

    @app.post("/auditorias/<audit_id>/equipo")
    @notice
    def team(audit_id):
        with store.tx(write=True) as db:
            membership(db, audit_id, {"owner"})
            person = request.form.get("person", "").strip()
            role = request.form.get("role", "")
            if demo:
                if person not in DEMO_USERS:
                    raise Issue("Selecciona un integrante de demostración.")
                label = DEMO_USERS[person]
            else:
                try:
                    person = uuid_string(person)
                except ValueError as exc:
                    raise Issue("Indica el identificador de objeto de Microsoft Entra del integrante.") from exc
                label = request.form.get("label", "").strip()[:150] or person
            if role not in {"reviewer", "preparer", "remove"} or person == g.actor["id"]:
                raise Issue("Selecciona otro integrante y un permiso válido.")
            existing = db.execute("SELECT role FROM members WHERE audit_id=? AND person=?", (audit_id, person)).fetchone()
            if existing and existing["role"] == "owner":
                raise Issue("El permiso de administración de la persona que creó la auditoría se conserva.")
            if role == "remove":
                db.execute("DELETE FROM members WHERE audit_id=? AND person=?", (audit_id, person))
            else:
                db.execute("""INSERT INTO members VALUES (?,?,?,?) ON CONFLICT(audit_id,person)
                           DO UPDATE SET role=excluded.role,label=excluded.label""", (audit_id, person, label, role))
        flash("Acceso a la auditoría actualizado.", "success")
        return redirect(url_for("follow", audit_id=audit_id))

    @app.post("/auditorias/<audit_id>/plazos")
    @notice
    def deadlines(audit_id):
        wait, interval = days(request.form, "wait"), days(request.form, "interval")
        with store.tx(write=True) as db:
            audit = membership(db, audit_id, {"owner"})
            db.execute("UPDATE audits SET wait_days=?,interval_days=? WHERE id=?", (wait, interval, audit_id))
            for row in audit_cases(db, audit_id):
                if row["status"] != "waiting" or row["pending"]:
                    continue
                last = db.execute("""SELECT purpose,sent_at FROM outbox WHERE case_id=? AND state='sent'
                                  ORDER BY sent_at DESC LIMIT 1""", (row["id"],)).fetchone()
                if not last:
                    continue
                explicit = json.loads(row["source"])["values"].get("FechaLimiteRespuesta")
                due = row["due"]
                if not explicit and wait != audit["wait_days"]:
                    first = db.execute("""SELECT MAX(sent_at) FROM outbox WHERE case_id=? AND state='sent'
                                        AND purpose IN ('letter','corrected')""", (row["id"],)).fetchone()[0]
                    due = schedule_at(first, wait)
                next_due = schedule_at(last["sent_at"], interval) if last["purpose"] == "reminder" else due
                update(db, row, due=due, next_due=next_due)
                event(db, row["id"], g.actor["label"], "Plazos actualizados", f"Plazo {wait} días · intervalo {interval} días")
        flash("Se guardaron los plazos de seguimiento.", "success")
        return redirect(url_for("follow", audit_id=audit_id))

    @app.get("/muestra.xlsx")
    def sample():
        return send_file(SAMPLE, as_attachment=True, download_name="Muestra ficticia.xlsx")

    @app.get("/terceros.xlsx")
    def third_template():
        return send_file(BytesIO(export_rows(list(THIRD_FIELDS.values()), [], "Terceros")),
                         as_attachment=True, download_name="Terceros.xlsx")

    def read_letter_settings(db, audit_id):
        settings = db.execute("SELECT * FROM audit_letter_settings WHERE audit_id=?", (audit_id,)).fetchone()
        return (settings["company_code"], json.loads(settings["defaults"])) if settings else ("", {})

    @app.post("/auditorias/<audit_id>/datos-cartas")
    @notice
    def letter_settings(audit_id):
        with store.tx(write=True) as db:
            membership(db, audit_id, {"owner"})
            code = request.form.get("company_code", "").strip()
            if code and not re.fullmatch(r"[A-Za-z0-9]{1,20}", code):
                raise Issue("Usa una sigla de hasta 20 letras sin tilde o números.")
            defaults = {}
            for key, label in LETTER_DEFAULTS.items():
                value = request.form.get(key, "").strip()
                if not value:
                    continue
                if len(value) > 150:
                    raise Issue(f"{label}. Usa hasta 150 caracteres.")
                if key == "DestinatarioCliente" and not address(value):
                    raise Issue(f"{label}. Escribe una sola dirección de correo válida.")
                if key in DATES:
                    try:
                        value = read_date(value).isoformat()
                    except ValueError as exc:
                        raise Issue(f"{label}. {exc}") from exc
                defaults[key] = value
            db.execute("""INSERT INTO audit_letter_settings (audit_id, company_code, defaults) VALUES (?,?,?)
                          ON CONFLICT(audit_id) DO UPDATE SET
                          company_code=excluded.company_code, defaults=excluded.defaults""",
                       (audit_id, code.upper(), json.dumps(defaults)))
        flash("Datos de las cartas actualizados.", "success")
        return redirect(url_for("prepare", audit_id=audit_id))

    @app.get("/auditorias/<audit_id>/preparar")
    @notice
    def prepare(audit_id):
        with store.tx() as db:
            audit = membership(db, audit_id)
            code, defaults = read_letter_settings(db, audit_id)
            cases = audit_cases(db, audit_id)
            batch_id = request.args.get("carga")
            batch = db.execute("SELECT * FROM imports WHERE id=? AND audit_id=? AND person=?",
                               (batch_id, audit_id, g.actor["id"])).fetchone() if batch_id else None
            if batch_id and not batch:
                abort(404)
            preview = proposed_rows(db, audit, json.loads(batch["rows"])) if batch and not batch["committed"] else None
        return render_template("prepare.html", audit=audit, cases=cases, batch=batch, preview=preview,
                               active="prepare", code=code, defaults=defaults, dates=DATES, types=TYPES,
                               third_fields=THIRD_FIELDS, letter_defaults=LETTER_DEFAULTS)

    @app.post("/auditorias/<audit_id>/importar")
    @notice
    def upload(audit_id):
        with store.tx() as db:
            membership(db, audit_id)
            _, defaults = read_letter_settings(db, audit_id)
        if request.form.get("manual") == "1":
            values = {key: request.form.get(key, "").strip() for key in THIRD_FIELDS}
            rows = [(1, with_letter_defaults(values, defaults), [])]
            name = "Registro manual"
        else:
            file = request.files.get("excel")
            if not file or not file.filename.lower().endswith(".xlsx"):
                raise Issue("Selecciona una muestra en formato .xlsx.")
            rows = worksheet_rows(file.read(), defaults)
            name = Path(file.filename).name[:150]
        if not rows:
            raise Issue("No hay terceros en la hoja Terceros o dentro de la tabla tblConfirmaciones.")
        batch_id = uid()
        with store.tx(write=True) as db:
            membership(db, audit_id)
            db.execute("INSERT INTO imports VALUES (?,?,?,?,?,?,0)",
                       (batch_id, audit_id, g.actor["id"], name, json.dumps(rows), now()))
        return redirect(url_for("prepare", audit_id=audit_id, carga=batch_id))

    @app.post("/auditorias/<audit_id>/cargas/<batch_id>/aplicar")
    @notice
    def apply_import(audit_id, batch_id):
        with store.tx(write=True) as db:
            audit = membership(db, audit_id)
            batch = db.execute("SELECT * FROM imports WHERE id=? AND audit_id=? AND person=?",
                               (batch_id, audit_id, g.actor["id"])).fetchone()
            if not batch:
                abort(404)
            if batch["committed"]:
                flash("La carga ya fue aplicada.", "success")
            else:
                count = import_rows(db, audit, json.loads(batch["rows"]), g.actor, batch["name"])
                db.execute("UPDATE imports SET committed=1 WHERE id=?", (batch_id,))
                flash(f"{count['changed']} generados o actualizados · {count['kept']} conservados · Filas por corregir: {count['errors']}.", "success")
        return redirect(url_for("prepare", audit_id=audit_id))

    @app.get("/auditorias/<audit_id>/cartas.zip")
    def letter_zip(audit_id):
        output = BytesIO()
        with store.tx() as db, ZipFile(output, "w", ZIP_DEFLATED) as archive:
            membership(db, audit_id)
            rows = db.execute("""SELECT c.id,c.ext_id,c.third,f.bytes FROM cases c
                                 JOIN files f ON f.id=c.letter WHERE c.audit_id=? ORDER BY c.third,c.id""",
                              (audit_id,))
            for row in rows:
                archive.writestr(letter_filename(row), row["bytes"])
        output.seek(0)
        return send_file(output, as_attachment=True, download_name="Cartas Word.zip")

    @app.post("/auditorias/<audit_id>/firmas")
    @notice
    def bulk_sign(audit_id):
        uploads = [file for file in request.files.getlist("pdfs") if file.filename]
        errors = []
        saved = 0
        with store.tx(write=True) as db:
            membership(db, audit_id)
            if not uploads or len(uploads) > 50:
                raise Issue("Selecciona entre 1 y 50 PDF firmados.")
            cases = db.execute("SELECT * FROM cases WHERE audit_id=?", (audit_id,)).fetchall()
            references = [(letter_reference(row).upper(), Path(letter_filename(row)).stem.upper(), row)
                          for row in cases]
            seen = set()
            for file in uploads:
                stem = Path(file.filename).stem.upper()
                matches = [case for ref, letter_stem, case in references if stem in {ref, letter_stem}]
                if not matches:
                    matches = [case for ref, _, case in references if stem.endswith("_" + ref)]
                row = matches[0] if len(matches) == 1 else None
                name = secure_filename(file.filename)
                try:
                    if not row:
                        raise Issue("ID no encontrado o ambiguo en esta auditoría.")
                    if row["signed"] or row["id"] in seen:
                        raise Issue("Ya existe una firma. Se conservó el archivo registrado.")
                    raw = file.read()
                    if (not name.lower().endswith(".pdf") or not raw.startswith(b"%PDF-")
                            or b"%%EOF" not in raw[-2048:] or len(raw) > 2_500_000):
                        raise Issue("Usa un PDF de hasta 2,5 MB.")
                    add_signed(db, row, name, raw, "application/pdf", g.actor["label"])
                    seen.add(row["id"])
                    saved += 1
                except Issue as exc:
                    errors.append(f"{name[:70] or 'Archivo'}. {exc}")
        flash(f"PDF incorporados: {saved}. PDF por revisar: {len(errors)}.", "success" if saved else "error")
        for error in errors[:5]:
            flash(error, "error")
        if len(errors) > 5:
            flash("Se muestran los primeros cinco archivos por revisar.", "error")
        return redirect(url_for("prepare", audit_id=audit_id))

    @app.get("/auditorias/<audit_id>/seguimiento")
    def follow(audit_id):
        with store.tx() as db:
            audit = membership(db, audit_id)
            cases = audit_cases(db, audit_id)
            pending = manual_messages(db, audit)
            members = db.execute("SELECT * FROM members WHERE audit_id=? ORDER BY label", (audit_id,)).fetchall()
            eligible = {}
            for message in pending:
                eligible[message["id"]] = db.execute("""
                    SELECT c.id,c.third,c.email,a.company FROM cases c JOIN audits a ON a.id=c.audit_id
                    WHERE (a.reply=? OR (? AND a.sender=?)) AND c.first_sent IS NOT NULL ORDER BY a.company,c.third
                    """, (message["reply"], message["kind"] == "bounce", message["reply"])).fetchall()
        selected = request.args.get("filtro", "")
        scopes = {
            "revision": lambda c: c["status"] in {"review", "partial"},
            "pendientes": lambda c: c["status"] in {"waiting", "bounce", "partial"} or bool(c["pending"]),
        }
        visible = [c for c in cases if scopes[selected](c)] if selected in scopes else cases
        return render_template("follow.html", audit=audit, cases=visible, all_count=len(cases), members=members,
                               manual=pending, eligible=eligible, selected=selected, active="follow")

    @app.post("/auditorias/<audit_id>/sincronizar")
    @notice
    def sync(audit_id):
        with store.tx() as db:
            audit = membership(db, audit_id, {"owner", "reviewer"})
        mailer.sync(audit["reply"])
        flash("Bandeja sincronizada y envíos pendientes conciliados.", "success")
        return redirect(url_for("follow", audit_id=audit_id))

    @app.post("/auditorias/<audit_id>/respuestas/<message_id>")
    @notice
    def link_message(audit_id, message_id):
        with store.mail_lock(), store.tx(write=True) as db:
            audit = membership(db, audit_id, {"owner", "reviewer"})
            message = db.execute("""SELECT * FROM messages WHERE id=? AND case_id IS NULL
                                 AND id NOT IN (SELECT message_id FROM dismissed_messages)""", (message_id,)).fetchone()
            if not message or (message["reply"] != audit["reply"] and
                               (message["kind"] != "bounce" or message["reply"] != audit["sender"])):
                abort(404)
            mailbox_review(db, message["reply"])
            if request.form.get("decision") == "dismiss":
                db.execute("INSERT INTO dismissed_messages VALUES (?,?,?)", (message_id, g.actor["label"], now()))
                flash("El mensaje quedó archivado como ajeno a la circularización.", "success")
                return redirect(url_for("follow", audit_id=audit_id))
            row, _ = case_access(db, request.form.get("case", ""), {"owner", "reviewer"})
            kind = request.form.get("kind", "")
            matching_mailbox = row["reply"] == message["reply"] or (
                message["kind"] == "bounce" and row["sender"] == message["reply"])
            if not matching_mailbox or not row["first_sent"] or kind not in CATEGORIES:
                raise Issue("Selecciona un caso enviado que use este buzón y una clasificación.")
            db.execute("UPDATE messages SET case_id=?,kind=? WHERE id=?", (row["id"], kind, message_id))
            mailer.apply_response(db, row, kind, message["subject"], message["sender"],
                                  message["received"], message["eml"], g.actor["label"])
            event(db, row["id"], g.actor["label"], "Respuesta vinculada manualmente", message["manual"])
        flash("Respuesta vinculada al caso.", "success")
        return redirect(url_for("detail", case_id=row["id"]))

    def excel_amount(value):
        if value is None:
            return None
        amount = Decimal(value)
        return amount if len(amount.normalize().as_tuple().digits) <= 15 else value

    @app.get("/auditorias/<audit_id>/exportar")
    def export(audit_id):
        with store.tx() as db:
            audit = membership(db, audit_id)
            result = []
            for row in audit_cases(db, audit_id):
                latest = db.execute("SELECT title,at FROM events WHERE case_id=? ORDER BY id DESC LIMIT 1",
                                    (row["id"],)).fetchone()
                sent = db.execute("SELECT recipient,sent_at,message_id FROM outbox WHERE case_id=? AND state='sent' ORDER BY sent_at DESC LIMIT 1",
                                  (row["id"],)).fetchone()
                link = url_for("detail", case_id=row["id"], _external=demo)
                evidence = link if demo else public_url + link
                result.append([row["ext_id"] or row["id"], row["third"], row["kind"], row["email"], row["internal_email"],
                               row["responsible"] or row["owner"], row["label"], latest["title"] if latest else "",
                               local_date(latest["at"]) if latest else "", row["action"], local_date(row["due"]),
                               local_date(row["next_due"]), evidence, audit["sender"], sent["recipient"] if sent else "",
                               sent["message_id"] if sent else "", local_date(row["response_at"]), row["currency"],
                               *(excel_amount(row[k]) for k in ("book", "informed", "difference")),
                               row["notes"], row["conclusion"]])
        columns = ["ID de circularización", "Tercero", "Tipo", "Correo de contacto", "Destinatario interno", "Responsable",
                   "Estado", "Última gestión", "Fecha de gestión", "Próxima acción", "Vencimiento", "Próximo recordatorio",
                   "Referencia a la evidencia", "Buzón de salida", "Destinatario efectivo", "ID del mensaje", "Última respuesta",
                   "Moneda", "Saldo en libros", "Saldo informado", "Diferencia", "Observaciones", "Conclusión"]
        return send_file(BytesIO(export_rows(columns, result)), as_attachment=True, download_name=f"Seguimiento-{audit['cutoff']}.xlsx")

    @app.get("/casos/<case_id>")
    def detail(case_id):
        with store.tx() as db:
            row, audit = case_access(db, case_id)
            file = db.execute("SELECT id,name,mime,sha FROM files WHERE id=?", (row["selected"],)).fetchone()
            events = db.execute("""SELECT e.*,f.name FROM events e LEFT JOIN files f ON f.id=e.file_id WHERE e.case_id=?
                                 ORDER BY e.id DESC""", (case_id,)).fetchall()
            outgoing = db.execute("SELECT * FROM outbox WHERE case_id=? ORDER BY requested DESC", (case_id,)).fetchall()
            answers = db.execute("SELECT * FROM messages WHERE case_id=? ORDER BY received DESC", (case_id,)).fetchall()
            attachments = db.execute("""SELECT mf.message_id,f.id,f.name FROM message_files mf JOIN files f ON f.id=mf.file_id
                                      JOIN messages m ON m.id=mf.message_id WHERE m.case_id=?""", (case_id,)).fetchall()
            members = db.execute("SELECT * FROM members WHERE audit_id=? ORDER BY label", (audit["id"],)).fetchall()
            pending = pending_mail(db, case_id)
            label, action = status_info(row, pending)
        return render_template("detail.html", row=row, audit=audit, file=file, events=events, outgoing=outgoing,
                               answers=answers, attachments=attachments, members=members, pending=pending, state_label=label,
                               next_action=action, source=json.loads(row["source"]),
                               preview=bool(app.config["SOFFICE"] and row["selected"] == row["letter"]),
                               permitted=can_send(g.actor["id"], row["sender"], row["email"]), active="detail")

    def file_access(db, file_id):
        query = """SELECT case_id FROM events WHERE file_id=? UNION SELECT id FROM cases WHERE selected=? OR letter=?
                   UNION SELECT case_id FROM messages WHERE eml=? AND case_id IS NOT NULL
                   UNION SELECT m.case_id FROM message_files mf JOIN messages m ON m.id=mf.message_id
                         WHERE mf.file_id=? AND m.case_id IS NOT NULL"""
        cases = db.execute(query, (file_id,) * 5).fetchall()
        for ref in cases:
            if db.execute("""SELECT 1 FROM cases c JOIN members m ON m.audit_id=c.audit_id
                          WHERE c.id=? AND m.person=?""", (ref[0], g.actor["id"])).fetchone():
                return
        manual = db.execute("""SELECT m.reply FROM messages m LEFT JOIN message_files mf ON mf.message_id=m.id
                             WHERE m.case_id IS NULL AND (m.eml=? OR mf.file_id=?)""", (file_id, file_id)).fetchone()
        if not manual:
            abort(404)
        mailbox_review(db, manual["reply"])

    @app.get("/archivos/<file_id>")
    def evidence(file_id):
        with store.tx() as db:
            file_access(db, file_id)
            file = db.execute("SELECT * FROM files WHERE id=?", (file_id,)).fetchone()
            generated = db.execute("""SELECT 1 FROM events WHERE file_id=?
                                   AND title IN ('Carta generada','Contacto corregido')""", (file_id,)).fetchone()
        if not file:
            abort(404)
        inline = request.args.get("ver") == "1"
        if inline and generated and file["mime"] == DOCX and app.config["SOFFICE"]:
            with TemporaryDirectory(prefix="circular-preview-") as directory:
                path = Path(directory)
                document = path / "Carta.docx"
                document.write_bytes(file["bytes"])
                try:
                    subprocess.run([app.config["SOFFICE"], f"-env:UserInstallation={(path / 'perfil').as_uri()}",
                                    "--headless", "--convert-to", "pdf", "--outdir", directory, str(document)],
                                   capture_output=True, check=True, timeout=45)
                    raw = (path / "Carta.pdf").read_bytes()
                except (OSError, subprocess.SubprocessError):
                    abort(400, "La vista previa no está disponible. Descarga la carta para revisarla.")
            return send_file(BytesIO(raw), mimetype="application/pdf", download_name="Vista previa de carta.pdf")
        pdf = file["mime"] == "application/pdf"
        return send_file(BytesIO(file["bytes"]), mimetype=file["mime"], download_name=file["name"],
                         as_attachment=not (inline and pdf))

    @app.post("/casos/<case_id>/<operation>")
    @notice
    def case_action(case_id, operation):
        dispatch_id = None
        sync_mailbox = None
        alert = "Cambios guardados."
        with store.tx(write=True) as db:
            allowed = None if operation == "firmar" else {"owner", "reviewer"}
            row, audit = case_access(db, case_id, allowed)
            data = request.form
            if operation == "firmar":
                file = request.files.get("signed")
                if not file:
                    raise Issue("Selecciona la carta firmada en PDF o DOCX.")
                name = secure_filename(file.filename)
                raw = file.read()
                if len(raw) > 2_500_000:
                    raise Issue("La carta firmada admite hasta 2,5 MB para su envío.")
                if name.lower().endswith(".docx"):
                    with office_zip(raw, "word/document.xml") as archive:
                        if "word/vbaProject.bin" in archive.namelist():
                            raise Issue("Usa una carta DOCX sin macros.")
                    mime = DOCX
                elif name.lower().endswith(".pdf") and raw.startswith(b"%PDF-"):
                    mime = "application/pdf"
                else:
                    raise Issue("La carta firmada debe ser un PDF o DOCX válido.")
                add_signed(db, row, name, raw, mime, g.actor["label"])
                alert = "Versión firmada guardada. Revisa el nuevo archivo antes de autorizar."
            elif operation == "autorizar":
                if not can_send(g.actor["id"], row["sender"], row["email"]):
                    abort(403)
                if data.get("checked") != "yes":
                    raise Issue("Confirma que revisaste la carta y el destinatario.")
                authorize(db, row, data.get("file"), data.get("email"), data.get("sha"), g.actor)
                alert = "Carta y destinatario autorizados."
            elif operation in {"enviar", "faltantes"}:
                if not can_send(g.actor["id"], row["sender"], row["email"]):
                    abort(403)
                if operation == "enviar":
                    shown = data.get("file") or row["selected"]
                    if shown != row["selected"]:
                        raise Issue("La versión de carta cambió. Verifica el archivo actual.")
                    purpose = "corrected" if row["revised_email"] else "letter"
                    op = f"carta:{shown}"
                    existing = db.execute("SELECT id,state FROM outbox WHERE case_id=? AND op=?", (case_id, op)).fetchone()
                    if existing and existing["state"] == "canceled":
                        raise Issue("El intento fue cancelado. Incorpora una nueva versión y autorízala antes de volver a intentar.")
                    dispatch_id = queue(db, row, purpose, op, g.actor)
                else:
                    missing = data.get("missing", "").strip()
                    if len(missing) > 3000:
                        raise Issue("Resume lo faltante en hasta 3.000 caracteres.")
                    stamp = data.get("revision", "")
                    op = f"faltantes:{stamp}"
                    existing = db.execute("SELECT id FROM outbox WHERE case_id=? AND op=?", (case_id, op)).fetchone()
                    if existing:
                        dispatch_id = existing["id"]
                    elif stamp != row["last_at"]:
                        raise Issue("El caso cambió. Revisa la última respuesta antes de enviar.")
                    else:
                        dispatch_id = queue(db, row, "missing", op, g.actor, missing)
            elif operation == "conciliar":
                sync_mailbox = row["reply"]
                alert = "Se consultó el buzón. El resultado figura en los correos del caso."
            elif operation == "evaluar":
                assessment(db, row, data, g.actor["label"])
            elif operation == "contacto":
                correct_contact(db, row, data.get("email", ""), g.actor["label"])
                alert = "Contacto corregido. Revisa y autoriza la nueva carta."
            elif operation == "responsable":
                member = db.execute("SELECT * FROM members WHERE audit_id=? AND person=?",
                                    (audit["id"], data.get("person"))).fetchone()
                if not member:
                    raise Issue("Selecciona un integrante de esta auditoría.")
                update(db, row, owner=member["person"])
                event(db, case_id, g.actor["label"], "Responsable actualizado", member["label"])
            elif operation == "simular":
                if not demo:
                    abort(404)
                simulate(db, row, data.get("kind", ""))
                sync_mailbox = row["reply"]
                alert = "Respuesta ficticia recibida y sincronizada."
            else:
                abort(404)
        if dispatch_id:
            mailer.dispatch(dispatch_id)
            with store.tx() as db:
                state = db.execute("SELECT state FROM outbox WHERE id=?", (dispatch_id,)).fetchone()["state"]
            alert = "Correo registrado en la bandeja local." if demo and state == "sent" else OUT_STATES[state]
        if sync_mailbox:
            mailer.sync(sync_mailbox)
        flash(alert, "success")
        return redirect(url_for("detail", case_id=case_id))

    return app


def serve():
    from waitress import serve as run

    logging.basicConfig(level=logging.INFO)
    app = create_app()
    store = app.extensions["circular_store"]
    mailer = app.extensions["circular_mail"]

    def worker():
        delay = max(10, int(os.getenv("CIRC_POLL_SECONDS", "60")))
        while True:
            with store.tx() as db:
                mailboxes = db.execute("SELECT DISTINCT reply FROM audits").fetchall()
            for row in mailboxes:
                try:
                    mailer.run(row["reply"])
                except Exception as exc:
                    LOG.warning("No se completó la sincronización del buzón (%s).", type(exc).__name__)
            sleep(delay)

    Thread(target=worker, name="circular-correo", daemon=True).start()
    host = os.getenv("CIRC_HOST", "127.0.0.1")
    port = int(os.getenv("CIRC_PORT", "8080"))
    run(app, host=host, port=port, max_request_body_size=12_000_000, threads=8)
