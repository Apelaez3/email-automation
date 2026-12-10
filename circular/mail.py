"""Bandeja local y Microsoft Graph. La base registra el intento antes de enviar."""
from base64 import b64encode
from datetime import datetime, timezone
from email import policy
from email.message import EmailMessage
from email.parser import BytesParser
from email.utils import format_datetime, parseaddr
import json
import logging
import re
from urllib.parse import quote

import msal
import requests
from lxml import html

from .office import Issue
from .store import case_row, digest, event, file_add, now, uid
from .workflow import CATEGORIES, mark_sent, pending_mail, queue, update

LOG = logging.getLogger(__name__)
TAG = re.compile(r"\[CIRC-([0-9a-f]{32})\]", re.I)
MESSAGE_REF = re.compile(r"<[^<>\s]+>")
CONFIRMATION = re.compile(r"circularizaci|confirmaci[oó]n|confirmation", re.I)
GRAPH = "https://graph.microsoft.com/v1.0"
SYSTEM = "Bandeja de respuestas"


class GraphError(RuntimeError):
    def __init__(self, status):
        super().__init__(f"Microsoft Graph no completó la operación ({status}).")
        self.status = status


def email_details(raw):
    return BytesParser(policy=policy.default).parsebytes(raw)


def body_text(message):
    body = message.get_body(preferencelist=("plain", "html"))
    if not body:
        return ""
    text = body.get_content(errors="replace")
    if body.get_content_subtype() == "html" and text.strip():
        document = html.fromstring(text)
        for hidden in document.xpath(".//script | .//style | .//head"):
            hidden.drop_tree()
        for element in document.xpath(".//p | .//div | .//tr | .//br | .//li"):
            element.tail = "\n" + (element.tail or "")
        text = document.text_content()
    return text.strip()[:12000]


def classify(message, demo):
    if message.get_content_type() == "multipart/report" and message.get_param("report-type") == "delivery-status":
        return "bounce"
    if any(p.get_content_type() == "message/delivery-status" for p in message.walk()):
        return "bounce"
    automatic = str(message.get("Auto-Submitted", "")).lower().strip()
    subject = str(message.get("Subject", ""))
    sender = parseaddr(str(message.get("From", "")))[1].lower()
    if sender.startswith(("postmaster@", "mailer-daemon@")) and re.match(
            r"^(?:undeliverable|no se pudo entregar|delivery status notification|non-delivery)", subject, re.I):
        return "bounce"
    if (automatic.startswith(("auto-replied", "auto-generated")) or message.get("X-Autoreply")
            or message.get("X-Autorespond") or message.get("X-MS-Exchange-Inbox-Rules-Loop")
            or re.match(r"^(?:respuesta autom[aá]tica|automatic reply|out of office|fuera de la oficina)\s*:",
                        subject, re.I)):
        return "auto"
    if demo and message.get("X-Demo-Parcial") == "yes":
        return "partial"
    return "answer"


def exact_copy(raw, mail, file):
    message = email_details(raw)
    targets = [item.addr_spec.lower() for item in message["To"].addresses] if message["To"] else []
    replies = [item.addr_spec.lower() for item in message["Reply-To"].addresses] if message["Reply-To"] else []
    additional = any(message.get_all(key) for key in ("Cc", "Bcc", "Resent-To", "Resent-Cc", "Resent-Bcc"))
    from_address = parseaddr(str(message.get("From", "")))[1].lower()
    if targets != [mail["recipient"]] or replies != [mail["reply"]] or additional or from_address != mail["sender"]:
        return False
    attachments = list(message.iter_attachments())
    if file is None:
        return not attachments
    return len(attachments) == 1 and digest(attachments[0].get_payload(decode=True) or b"") == file["sha"]


def attachment_bytes(part):
    data = part.get_payload(decode=True)
    if data is not None:
        return data
    if part.is_multipart() and part.get_payload():
        return part.get_payload()[0].as_bytes(policy=policy.SMTP)
    return part.as_bytes(policy=policy.SMTP)


def make_eml(mail, file):
    email = EmailMessage(policy=policy.SMTP)
    email["From"] = mail["sender"]
    email["To"] = mail["recipient"]
    email["Reply-To"] = mail["reply"]
    email["Subject"] = mail["subject"]
    email["Date"] = format_datetime(datetime.now(timezone.utc))
    email["Message-ID"] = f"<{mail['id']}@circularizacion.invalid>"
    email["X-Circularizacion-Operacion"] = mail["id"]
    email.set_content(mail["body"])
    if file:
        maintype, subtype = file["mime"].split("/", 1)
        email.add_attachment(file["bytes"], maintype=maintype, subtype=subtype, filename=file["name"])
    return email.as_bytes()


class Graph:
    def __init__(self, tenant, client, secret, inbox_folder="inbox"):
        self.credentials = (tenant, client, secret)
        self.connection = None
        self.inbox_folder = inbox_folder

    def call(self, method, path, *, payload=None, mime=False, allow_missing=False):
        url = path if path.startswith("https://") else GRAPH + path
        if not url.startswith(GRAPH + "/"):
            raise GraphError("URL inesperada")
        try:
            if self.connection is None:
                tenant, client, secret = self.credentials
                self.connection = msal.ConfidentialClientApplication(
                    client, authority=f"https://login.microsoftonline.com/{tenant}", client_credential=secret,
                    timeout=20)
            token = self.connection.acquire_token_for_client(["https://graph.microsoft.com/.default"])
            if "access_token" not in token:
                raise GraphError("credenciales o permisos")
            headers = {"Authorization": f"Bearer {token['access_token']}", "Prefer": 'IdType="ImmutableId"'}
            if payload is not None:
                headers["Content-Type"] = "text/plain"
            response = requests.request(method, url, headers=headers, data=payload, timeout=(6, 20), allow_redirects=False)
        except (requests.RequestException, ValueError) as exc:
            raise GraphError("conexión") from exc
        if allow_missing and response.status_code == 404:
            return None
        if response.status_code not in (200, 201, 202, 204):
            raise GraphError(response.status_code)
        return response.content if mime else response.json() if response.content else {}

    @staticmethod
    def mailbox(address):
        return "/users/" + quote(address, safe="")

    def message(self, address, identifier):
        return self.mailbox(address) + "/messages/" + quote(identifier, safe="")

    def create(self, mail, raw):
        return self.call("POST", self.mailbox(mail["sender"]) + "/messages", payload=b64encode(raw))["id"]

    def submit(self, mail):
        self.call("POST", self.message(mail["sender"], mail["graph_id"]) + "/send")

    def get(self, address, identifier):
        return self.call("GET", self.message(address, identifier) + "?$select=id,isDraft,parentFolderId,internetMessageId,sentDateTime", allow_missing=True)

    def mime(self, address, identifier):
        return self.call("GET", self.message(address, identifier) + "/$value", mime=True)

    def drafts(self, mail):
        subject = mail["subject"].replace("'", "''")
        query = quote(f"subject eq '{subject}'", safe="")
        link = f"{self.mailbox(mail['sender'])}/mailFolders/drafts/messages?$filter={query}&$select=id,internetMessageHeaders"
        while link:
            page = self.call("GET", link)
            for entry in page["value"]:
                raw = self.mime(mail["sender"], entry["id"])
                if email_details(raw).get("X-Circularizacion-Operacion") == mail["id"]:
                    yield entry["id"]
            link = page.get("@odata.nextLink")

    def sent_folder(self, address):
        return self.call("GET", self.mailbox(address) + "/mailFolders/sentitems?$select=id")["id"]

    def delta(self, mailbox, cursor, *, reply_folder=True):
        folder = quote(self.inbox_folder if reply_folder else "inbox", safe="")
        return self.call("GET", cursor or f"{self.mailbox(mailbox)}/mailFolders/{folder}/messages/delta?$select=id,subject,receivedDateTime,conversationId,from")


class MailService:
    def __init__(self, store, can_send, graph=None):
        self.store = store
        self.can_send = can_send
        self.graph = graph

    def _target(self, db, cid, mailbox, bounce):
        return db.execute("""SELECT c.id,c.email,c.status,c.first_sent FROM cases c JOIN audits a ON a.id=c.audit_id
                           WHERE c.id=? AND (a.reply=? OR (? AND a.sender=?))""",
                          (cid, mailbox, bounce, mailbox)).fetchone()

    def _ingest(self, db, mailbox, transport_id, raw, received):
        message = email_details(raw)
        reference = str(message.get("Message-ID", "")).strip()
        if db.execute("""SELECT 1 FROM messages WHERE reply=? AND (transport_id=? OR
                      (message_id=? AND message_id<>'' AND sender=?))""",
                      (mailbox, transport_id, reference, parseaddr(str(message.get("From", "")))[1].lower())).fetchone():
            return
        subject = str(message.get("Subject", "(Sin asunto)"))
        sender = parseaddr(str(message.get("From", "")))[1].lower()
        refs = {ref for key in ("In-Reply-To", "References") for ref in MESSAGE_REF.findall(str(message.get(key, "")))}
        tags = set(TAG.findall(subject.lower()))
        kind = classify(message, not self.graph)
        bounce = kind == "bounce"
        if bounce:
            for part in message.walk():
                if part.get_content_type() == "message/rfc822" and part.is_multipart():
                    original = part.get_payload()[0]
                    if original.get("Message-ID"):
                        refs.add(str(original["Message-ID"]))
                    tags.update(TAG.findall(str(original.get("Subject", "")).lower()))
                elif part.get_content_type() == "message/delivery-status" and part.is_multipart():
                    for section in part.get_payload():
                        refs.update(MESSAGE_REF.findall(str(section.get("Original-Message-ID", ""))))
                elif part.get_content_type() == "text/rfc822-headers":
                    original = email_details(attachment_bytes(part))
                    tags.update(TAG.findall(str(original.get("Subject", "")).lower()))
                    if original.get("Message-ID"):
                        refs.add(str(original["Message-ID"]))
        matches = {}
        authenticated_bounce = set()
        for ref in refs:
            for out in db.execute("""SELECT * FROM outbox WHERE (reply=? OR (? AND sender=?))
                                   AND message_id=? AND state='sent'""", (mailbox, bounce, mailbox, ref)):
                matches[out["case_id"]] = self._target(db, out["case_id"], mailbox, bounce)
                if out["recipient"] == matches[out["case_id"]]["email"]:
                    authenticated_bounce.add(out["case_id"])
        for tag in tags:
            case = self._target(db, tag, mailbox, bounce)
            if case:
                matches[tag] = case
        weak_matches = db.execute("""SELECT c.id FROM cases c JOIN audits a ON a.id=c.audit_id
                                    WHERE a.reply=? AND c.email=? AND c.first_sent<=?""",
                                  (mailbox, sender, received)).fetchall() if not matches and not tags else []
        reply_configured = db.execute("SELECT 1 FROM audits WHERE reply=?", (mailbox,)).fetchone()
        if not matches and (tags or not reply_configured or not weak_matches and not CONFIRMATION.search(subject)):
            return
        linked = None
        manual = None
        if len(matches) == 1:
            case = next(iter(matches.values()))
            if case["first_sent"] and (sender == case["email"] or kind == "bounce" and case["id"] in authenticated_bounce):
                linked = case["id"]
            else:
                manual = "El remitente cambió o el envío todavía está por conciliar."
        else:
            manual = "Varias referencias posibles." if matches else "No se encontró una referencia de caso."
        file_id = file_add(db, "Respuesta-original.eml", "message/rfc822", raw, SYSTEM)
        identifier = uid()
        db.execute("""INSERT INTO messages(id,reply,transport_id,message_id,sender,subject,body,received,kind,case_id,manual,candidates,eml)
                    VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?)""",
                   (identifier, mailbox, transport_id, reference, sender, subject, body_text(message),
                    received, kind, linked, manual, " ".join(matches or [item["id"] for item in weak_matches]), file_id))
        for index, part in enumerate(message.iter_attachments(), 1):
            evidence = file_add(db, part.get_filename() or f"Anexo-{index}", part.get_content_type(),
                                attachment_bytes(part), SYSTEM)
            db.execute("INSERT INTO message_files VALUES (?,?)", (identifier, evidence))
        if linked:
            self.apply_response(db, case_row(db, linked), kind, subject, sender, received, file_id, SYSTEM)

    @staticmethod
    def apply_response(db, row, kind, subject, sender, received, file_id, actor):
        changes = {"response_at": max(received, row["response_at"] or received)}
        if row["status"] != "closed":
            if kind in {"answer", "partial"} and row["first_sent"]:
                changes.update(status="partial" if kind == "partial" else "review", next_due=None)
            elif kind == "bounce" and row["status"] == "waiting":
                changes.update(status="bounce", next_due=None)
        update(db, row, **changes)
        event(db, row["id"], actor, f"Respuesta recibida · {CATEGORIES[kind].lower()}",
              f"{subject}\nDe {sender} · {received}", file_id)

    def _sync(self, mailbox):
        if not self.graph:
            with self.store.tx(write=True) as db:
                incoming = db.execute("SELECT * FROM demo_inbox WHERE reply=? AND done=0 ORDER BY at", (mailbox,)).fetchall()
                for item in incoming:
                    self._ingest(db, mailbox, item["id"], item["eml"], item["at"])
                    db.execute("UPDATE demo_inbox SET done=1 WHERE id=?", (item["id"],))
                return len(incoming)
        with self.store.tx() as db:
            saved = db.execute("SELECT next_link FROM cursors WHERE mailbox=?", (mailbox,)).fetchone()
            audits = db.execute("SELECT created,reply FROM audits WHERE reply=? OR sender=?", (mailbox, mailbox)).fetchall()
        oldest = min(row["created"] for row in audits)
        reply_folder = any(row["reply"] == mailbox for row in audits)
        cursor = saved[0] if saved else None
        seen = 0
        while True:
            try:
                page = self.graph.delta(mailbox, cursor, reply_folder=reply_folder)
            except GraphError as exc:
                if exc.status != 410 or not cursor:
                    raise
                cursor = None
                continue
            incoming = []
            for item in page["value"]:
                received = item.get("receivedDateTime")
                if "@removed" in item or not received:
                    continue
                received = datetime.fromisoformat(received.replace("Z", "+00:00")).astimezone(timezone.utc).isoformat(timespec="microseconds")
                if received < oldest:
                    continue
                with self.store.tx() as db:
                    processed = db.execute("SELECT 1 FROM messages WHERE reply=? AND transport_id=?", (mailbox, item["id"])).fetchone()
                if processed:
                    continue
                try:
                    raw = self.graph.mime(mailbox, item["id"])
                except GraphError as exc:
                    if exc.status == 404:
                        continue
                    raise
                incoming.append((item["id"], raw, received))
            cursor = page.get("@odata.nextLink")
            with self.store.tx(write=True) as db:
                for identifier, raw, received in incoming:
                    self._ingest(db, mailbox, identifier, raw, received)
                db.execute("""INSERT INTO cursors VALUES (?,?) ON CONFLICT(mailbox)
                           DO UPDATE SET next_link=excluded.next_link""", (mailbox, cursor or page["@odata.deltaLink"]))
            seen += len(incoming)
            if not cursor:
                return seen

    def _permitted(self, db, mail, row):
        member = db.execute("SELECT role FROM members WHERE audit_id=? AND person=?",
                            (row["audit_id"], mail["person"])).fetchone()
        return member and member["role"] != "preparer" and self.can_send(mail["person"], mail["sender"], mail["recipient"])

    @staticmethod
    def _manual_hold(db, row):
        return db.execute("""SELECT 1 FROM messages WHERE reply=? AND case_id IS NULL
                          AND id NOT IN (SELECT message_id FROM dismissed_messages)
                          AND (candidates LIKE ? OR sender=?) AND kind IN ('answer','partial','bounce') LIMIT 1""",
                          (row["reply"], f"%{row['id']}%", row["email"])).fetchone() or db.execute(
                              """SELECT 1 FROM messages WHERE reply=? AND case_id IS NULL
                          AND id NOT IN (SELECT message_id FROM dismissed_messages)
                                 AND candidates LIKE ? AND kind='bounce' LIMIT 1""",
                              (row["sender"], f"%{row['id']}%")).fetchone()

    def _eligible(self, db, mail, row):
        if not self._permitted(db, mail, row) or mail["recipient"] != row["email"]:
            return False
        if mail["purpose"] in {"letter", "corrected"}:
            return (row["status"] == "ready" and row["approved_file"] == mail["attachment"]
                    and row["approved_actor"] == mail["person"] and row["approved_email"] == mail["recipient"])
        if mail["purpose"] == "reminder":
            return (row["status"] == "waiting" and bool(row["next_due"]) and row["next_due"] <= now()
                    and not self._manual_hold(db, row))
        return row["status"] == "partial"

    def _set_uncertain(self, mail, reason):
        with self.store.tx(write=True) as db:
            db.execute("UPDATE outbox SET state='uncertain',note=? WHERE id=?", (reason, mail["id"]))

    def _reconcile(self, mail, file):
        if not mail["graph_id"]:
            matches = list(self.graph.drafts(mail))
            if len(matches) == 1:
                with self.store.tx(write=True) as db:
                    db.execute("UPDATE outbox SET graph_id=?,state='queued',note=NULL WHERE id=?", (matches[0], mail["id"]))
            else:
                self._set_uncertain(mail, "No se encontró un borrador único. TI debe comprobar el buzón antes de habilitar otro intento.")
            return
        item = self.graph.get(mail["sender"], mail["graph_id"])
        if not item or item.get("isDraft") or item.get("parentFolderId") != self.graph.sent_folder(mail["sender"]):
            self._set_uncertain(mail, "Aún no se confirma el mensaje en Enviados. El intento queda disponible para conciliación.")
            return
        raw = self.graph.mime(mail["sender"], mail["graph_id"])
        if not exact_copy(raw, mail, file):
            self._set_uncertain(mail, "El mensaje de Enviados difiere del destinatario o adjunto autorizado. Requiere investigación.")
            return
        reference = item.get("internetMessageId") or f"Graph:{mail['graph_id']}"
        sent = item.get("sentDateTime") or now()
        sent = datetime.fromisoformat(sent.replace("Z", "+00:00")).astimezone(timezone.utc).isoformat(timespec="microseconds")
        with self.store.tx(write=True) as db:
            evidence = file_add(db, "Correo-enviado.eml", "message/rfc822", raw, mail["actor"])
            mark_sent(db, mail, reference, evidence, sent)

    def _deliver(self, identifier, synchronized=False):
        with self.store.tx() as db:
            mail = db.execute("SELECT * FROM outbox WHERE id=?", (identifier,)).fetchone()
            if not mail or mail["state"] in {"sent", "canceled"}:
                return
            file = db.execute("SELECT * FROM files WHERE id=?", (mail["attachment"],)).fetchone()
        if self.graph and mail["state"] != "queued":
            self._reconcile(mail, file)
            return
        if mail["purpose"] in {"reminder", "missing"} and not synchronized:
            self._sync_for_reply(mail["reply"])
        with self.store.tx(write=True) as db:
            row = case_row(db, mail["case_id"])
            if not self._eligible(db, mail, row):
                db.execute("UPDATE outbox SET state='canceled',note=? WHERE id=?",
                           ("Cambió el caso o el permiso de envío.", identifier))
                event(db, row["id"], "Sistema", "Correo cancelado", "Cambió el caso o el permiso de envío.")
                return
            raw = make_eml(mail, file)
            if not self.graph:
                ref = str(email_details(raw)["Message-ID"])
                evidence = file_add(db, "Correo-enviado.eml", "message/rfc822", raw, mail["actor"])
                mark_sent(db, mail, ref, evidence, now())
                return
            if not mail["graph_id"]:
                db.execute("UPDATE outbox SET state='drafting' WHERE id=?", (identifier,))
        try:
            graph_id = mail["graph_id"] or self.graph.create(mail, raw)
            with self.store.tx(write=True) as db:
                db.execute("UPDATE outbox SET graph_id=?,state='queued' WHERE id=?", (graph_id, identifier))
                mail = db.execute("SELECT * FROM outbox WHERE id=?", (identifier,)).fetchone()
            draft = self.graph.get(mail["sender"], graph_id)
            if not draft or not draft.get("isDraft"):
                self._reconcile(mail, file)
                return
            if not exact_copy(self.graph.mime(mail["sender"], graph_id), mail, file):
                with self.store.tx(write=True) as db:
                    db.execute("UPDATE outbox SET state='canceled',note=? WHERE id=?",
                               ("El borrador difiere de la autorización. Revisa el buzón y la carta.", identifier))
                    event(db, mail["case_id"], "Sistema", "Borrador rechazado", "Los destinatarios o el adjunto difieren de la autorización.")
                return
            with self.store.tx(write=True) as db:
                if not self._eligible(db, mail, case_row(db, mail["case_id"])):
                    db.execute("UPDATE outbox SET state='canceled',note=? WHERE id=?",
                               ("Cambió el caso o el permiso de envío.", identifier))
                    return
                db.execute("UPDATE outbox SET state='submitting',note=NULL WHERE id=?", (identifier,))
            self.graph.submit(mail)
            self._reconcile(mail, file)
        except GraphError:
            with self.store.tx() as db:
                state = db.execute("SELECT state FROM outbox WHERE id=?", (identifier,)).fetchone()["state"]
            if state != "queued":
                self._set_uncertain(mail, "Outlook no confirmó el resultado. Se verificará el buzón antes de cualquier reintento.")
            raise

    def dispatch(self, identifier):
        with self.store.mail_lock():
            self._deliver(identifier)

    def _sync_for_reply(self, mailbox):
        with self.store.tx() as db:
            senders = db.execute("SELECT DISTINCT sender FROM audits WHERE reply=? AND sender<>?",
                                 (mailbox, mailbox)).fetchall()
        return self._sync(mailbox) + sum(self._sync(row["sender"]) for row in senders)

    def sync(self, mailbox):
        with self.store.mail_lock():
            self._reconcile_pending(mailbox)
            return self._sync_for_reply(mailbox)

    def _reconcile_pending(self, mailbox):
        with self.store.tx() as db:
            identifiers = db.execute("""SELECT id FROM outbox WHERE reply=? AND
                                     state IN ('drafting','submitting','uncertain')""", (mailbox,)).fetchall()
        for row in identifiers:
            self._deliver(row["id"])

    def run(self, mailbox):
        with self.store.mail_lock():
            self._reconcile_pending(mailbox)
            self._sync_for_reply(mailbox)
            with self.store.tx(write=True) as db:
                due = db.execute("""SELECT c.id FROM cases c JOIN audits a ON a.id=c.audit_id
                                  WHERE a.reply=? AND c.status='waiting' AND c.next_due<=?""",
                                 (mailbox, now())).fetchall()
                for item in due:
                    row = case_row(db, item["id"])
                    if pending_mail(db, row["id"]) or self._manual_hold(db, row):
                        continue
                    pseudo_mail = {"person": row["approved_actor"], "sender": row["sender"], "recipient": row["email"]}
                    if self._permitted(db, pseudo_mail, row):
                        queue(db, row, "reminder", "general:" + row["next_due"],
                              {"id": row["approved_actor"], "label": row["approved_by"]})
                queued = db.execute("SELECT id FROM outbox WHERE reply=? AND state='queued' ORDER BY requested",
                                    (mailbox,)).fetchall()
            for item in queued:
                self._deliver(item["id"], synchronized=True)


def simulate(db, row, kind):
    last = db.execute("SELECT * FROM outbox WHERE case_id=? AND state='sent' ORDER BY requested DESC LIMIT 1",
                      (row["id"],)).fetchone()
    if not last or kind not in {*CATEGORIES, "changed"}:
        raise Issue("Primero envía la carta. Después elige un ejemplo de respuesta.")
    message = EmailMessage(policy=policy.SMTP)
    message["From"] = {"bounce": "postmaster@demo.invalid", "changed": "equipo-alterno@demo.invalid"}.get(kind, last["recipient"])
    mailbox = last["sender"] if kind == "bounce" else row["reply"]
    message["To"] = mailbox
    message["Subject"] = f"Re: {last['subject']}"
    message["In-Reply-To"] = last["message_id"]
    message["References"] = last["message_id"]
    identifier = uid()
    message["Message-ID"] = f"<{identifier}@demo.invalid>"
    message["Date"] = format_datetime(datetime.now(timezone.utc))
    if kind == "auto":
        message["Auto-Submitted"] = "auto-replied"
        message.set_content("Estoy de vacaciones. Regresaré la próxima semana.")
    elif kind == "bounce":
        message["Auto-Submitted"] = "auto-generated"
        message.set_type("multipart/report")
        message.set_param("report-type", "delivery-status")
        details = EmailMessage()
        details.set_content("El buzón de destino rechazó la entrega. Verifique la dirección.")
        message.attach(details)
    else:
        if kind == "partial":
            message["X-Demo-Parcial"] = "yes"
        message.set_content("Adjuntamos el saldo informado. Queda pendiente el detalle de anticipos."
                            if kind == "partial" else "Confirmamos el saldo y enviamos el soporte solicitado.")
        message.add_attachment(b"Concepto,Valor,Moneda\r\nSaldo confirmado,1250000,COP\r\n",
                               maintype="text", subtype="csv", filename="Soporte-confirmacion-ficticio.csv")
    db.execute("INSERT INTO demo_inbox(id,reply,eml,at) VALUES (?,?,?,?)",
               (identifier, mailbox, message.as_bytes(), now()))
