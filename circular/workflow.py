from collections import Counter
from datetime import datetime, timedelta
from decimal import Decimal, InvalidOperation
import json
import re

from .office import LETTER_CODES, Issue, address, fill_letter, letter_values, read_date, validate
from .store import case_row, digest, event, file_add, json_text, now, uid

DOCX = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
STATES = {
    "prepared": "Por revisar y autorizar", "ready": "Listo para enviar",
    "waiting": "Pendiente de respuesta", "review": "Respuesta por revisar",
    "partial": "Respuesta parcial", "bounce": "Rebote · corregir contacto", "closed": "Cerrado",
}
ACTIONS = {
    "prepared": "Revisar carta y destinatario", "ready": "Enviar carta",
    "waiting": "Esperar respuesta o hacer seguimiento", "review": "Evaluar la evidencia",
    "partial": "Pedir únicamente lo faltante", "bounce": "Corregir el contacto y autorizar otra carta",
    "closed": "Consultar la evidencia",
}
CATEGORIES = {"answer": "Sustantiva", "partial": "Parcial", "bounce": "Rebote", "auto": "Automática"}
OUT_STATES = {
    "queued": "En cola", "drafting": "Preparando en Outlook", "submitting": "Verificando en Enviados",
    "sent": "Enviado", "canceled": "Cancelado", "uncertain": "Pendiente de conciliación",
}
OUT_KINDS = {"letter": "Carta inicial", "reminder": "Recordatorio general", "missing": "Solicitud de faltantes",
             "corrected": "Carta a contacto corregido"}


def schedule_at(at, days):
    return (datetime.fromisoformat(at) + timedelta(days=days)).isoformat(timespec="microseconds")


def update(db, row, **fields):
    fields["last_at"] = now()
    setters = ", ".join(f"{key}=?" for key in fields)
    db.execute(f"UPDATE cases SET {setters} WHERE id=?", (*fields.values(), row["id"]))


def status_info(row, pending=None):
    if pending and pending["state"] != "sent":
        return OUT_STATES[pending["state"]], "Conciliar con el buzón" if pending["state"] != "queued" else "Procesar correo en cola"
    if row["status"] == "waiting" and row["next_due"] and row["next_due"] <= now():
        return "Seguimiento vencido", "Sincronizar y enviar recordatorio"
    return STATES[row["status"]], ACTIONS[row["status"]]


def proposed_rows(db, audit, rows):
    staged = []
    for number, original, initial in rows:
        values = dict(original)
        errors = [*initial, *validate(values, audit)]
        external = values.get("_IdCircularizacion", "")
        kind = values["TIPO DE CARTA"]
        third = values.get("NombreTercero", "")
        identity = f"{kind}:{' '.join(third.casefold().split())}"
        key = "id:" + external.casefold() if external else "tercero:" + identity
        if len(external) > 120:
            errors.append("_IdCircularizacion. Usa un identificador estable de hasta 120 caracteres.")
        business = {k: v for k, v in values.items() if not k.startswith("_") and k not in {"ZIP_Comprimido"}}
        old = db.execute("SELECT * FROM cases WHERE audit_id=? AND case_key=?", (audit["id"], key)).fetchone()
        if not old and external:
            old = db.execute("""SELECT * FROM cases WHERE audit_id=? AND lower(ext_id)=?
                                AND case_key LIKE 'tercero:%'""", (audit["id"], external.lower())).fetchone()
        result = "Crear caso"
        if old:
            key = old["case_key"]
            old_source = json.loads(old["source"])
            if old_source["values"] == business:
                result = "Sin cambios · conserva historial"
            elif old["first_sent"] or old["revised_email"] or old["status"] == "closed" or pending_mail(db, old["id"]):
                result = "Conservar caso gestionado · no se cambian sus datos"
            elif old["kind"] != kind or old["third"].casefold() != third.casefold():
                errors.append("_IdCircularizacion. Ya pertenece a otro tercero o tipo. Conserva su identificador original.")
            else:
                result = "Actualizar caso · requiere nueva revisión"
        staged.append(dict(number=number, values=values, business=business, errors=errors, key=key,
                           external=external, kind=kind, third=third, result=result))
    counts = Counter(item["key"] for item in staged)
    for item in staged:
        if counts[item["key"]] > 1:
            item["errors"].append("_IdCircularizacion. Asigna un identificador distinto y estable a cada caso repetido.")
    return staged


def letter_reference(row):
    identifier = row["ext_id"]
    return identifier if re.fullmatch(r"[A-Za-z0-9][A-Za-z0-9_-]{0,119}", identifier) else row["id"]


def letter_filename(row):
    name = re.sub(r"[^\w-]+", "_", row["third"])[:70].strip("_-") or "Tercero"
    return f"{name}_{letter_reference(row)}.docx"


def next_letter_id(kind, company_code, cutoff, reserved, counters):
    prefix = f"{LETTER_CODES[kind]}-{company_code}-{read_date(cutoff):%Y%m}-"
    if prefix not in counters:
        suffixes = (identifier[len(prefix):] for identifier in reserved if identifier.startswith(prefix))
        counters[prefix] = max((int(value) for value in suffixes if re.fullmatch(r"[0-9]+", value)), default=0)
    counters[prefix] += 1
    identifier = f"{prefix}{counters[prefix]:03d}"
    reserved.add(identifier)
    return identifier


def import_rows(db, audit, rows, actor, upload_name):
    count = Counter()
    staged = proposed_rows(db, audit, rows)
    settings = db.execute("SELECT company_code FROM audit_letter_settings WHERE audit_id=?",
                          (audit["id"],)).fetchone()
    code = settings["company_code"] if settings else ""
    reserved = {item["external"].upper() for item in staged if item["external"] and not item["errors"]}
    reserved.update(row[0].upper() for row in db.execute("SELECT ext_id FROM cases WHERE audit_id=?", (audit["id"],)))
    counters = {}
    for item in staged:
        if item["errors"]:
            count["errors"] += 1
            continue
        if item["result"].startswith(("Sin cambios", "Conservar caso")):
            count["kept"] += 1
            continue
        case_id = uid()
        old = db.execute("SELECT * FROM cases WHERE audit_id=? AND case_key=?",
                         (audit["id"], item["key"])).fetchone()
        if old:
            case_id = old["id"]
        external = old["ext_id"] if old else item["external"]
        if code and not old and not external:
            external = next_letter_id(item["kind"], code, audit["cutoff"], reserved, counters)
        business = item["business"]
        raw = fill_letter(item["kind"], letter_values(business, audit))
        letter = file_add(db, letter_filename({"id": case_id, "ext_id": external, "third": item["third"]}),
                          DOCX, raw, actor["label"])
        source = dict(values=business, row=item["number"], book=upload_name,
                      legacy={k: v for k, v in item["values"].items() if k.startswith("_") and v})
        details = dict(kind=item["kind"], third=item["third"], email=business["CorreoContacto"].lower(),
                       internal_email=business.get("DestinatarioCliente", "").lower(), source=json_text(source),
                       status="prepared", letter=letter, selected=letter)
        if old:
            update(db, old, **details, signed=0, approved_file=None, approved_email=None, approved_actor=None,
                   approved_by=None, approved_at=None)
        else:
            details |= dict(id=case_id, audit_id=audit["id"], case_key=item["key"],
                            ext_id=external, owner=actor["id"], last_at=now())
            names = ", ".join(details)
            placeholders = ",".join("?" for _ in details)
            db.execute(f"INSERT INTO cases ({names}) VALUES ({placeholders})", tuple(details.values()))
        event(db, case_id, actor["label"], "Carta generada", f"{upload_name} · fila {item['number']}", letter)
        count["changed"] += 1
    return count


def add_signed(db, row, name, raw, mime, actor):
    ensure_editable(db, row)
    file_id = file_add(db, name, mime, raw, actor)
    update(db, row, selected=file_id, signed=1, status="prepared", approved_file=None,
           approved_actor=None, approved_by=None, approved_email=None, approved_at=None)
    event(db, row["id"], actor, "Versión firmada incorporada", name, file_id)


def ensure_editable(db, row):
    if row["status"] not in {"prepared", "ready"} or pending_mail(db, row["id"]):
        raise Issue("La carta ya está en gestión. Revisa su historial antes de intentar modificarla.")


def authorize(db, row, shown_file, shown_email, shown_sha, actor):
    ensure_editable(db, row)
    if row["selected"] != shown_file or row["email"] != shown_email:
        raise Issue("La carta o el destinatario cambiaron. Abre la versión actual antes de autorizar.")
    file = db.execute("SELECT * FROM files WHERE id=?", (shown_file,)).fetchone()
    if not file or shown_sha != file["sha"] or digest(file["bytes"]) != shown_sha:
        raise Issue("No se pudo verificar la versión mostrada. Vuelve a abrir la carta.")
    if row["require_signature"] and not row["signed"]:
        raise Issue("Incorpora la versión firmada antes de autorizar.")
    if row["status"] == "ready" and row["approved_actor"] == actor["id"]:
        return
    update(db, row, status="ready", approved_file=shown_file, approved_email=shown_email,
           approved_actor=actor["id"], approved_by=actor["label"], approved_at=now())
    event(db, row["id"], actor["label"], "Envío autorizado",
          f"Para {shown_email}\nDesde {row['sender']}\nSHA-256 {shown_sha}", shown_file)


def pending_mail(db, case_id):
    return db.execute("""SELECT * FROM outbox WHERE case_id=? AND state IN ('queued','drafting','submitting','uncertain')
                        ORDER BY requested LIMIT 1""", (case_id,)).fetchone()


def queue(db, row, purpose, op, actor, missing=""):
    previous = db.execute("SELECT id FROM outbox WHERE case_id=? AND op=?", (row["id"], op)).fetchone()
    if previous:
        return previous["id"]
    if pending_mail(db, row["id"]):
        raise Issue("Ya existe un correo pendiente para este caso. Concilia el envío antes de continuar.")
    letter = purpose in {"letter", "corrected"}
    if letter and (row["status"] != "ready" or row["selected"] != row["approved_file"]
                   or row["email"] != row["approved_email"] or row["approved_actor"] != actor["id"]):
        raise Issue("El envío requiere la autorización vigente del usuario que revisó esta carta.")
    if purpose == "reminder" and (row["status"] != "waiting" or not row["next_due"] or row["next_due"] > now()):
        raise Issue("El recordatorio general ya no corresponde a este caso.")
    if purpose == "missing" and (row["status"] != "partial" or not missing.strip()):
        raise Issue("Marca la respuesta como parcial e indica qué información falta.")
    identifier = f"[CIRC-{row['id']}]"
    title = {
        "letter": "Solicitud de confirmación", "corrected": "Solicitud de confirmación",
        "reminder": "Recordatorio de confirmación", "missing": "Información pendiente de confirmación",
    }[purpose]
    subject = f"{title} · {row['company']} {identifier}"
    body = {
        "letter": "Adjuntamos la carta de confirmación para su revisión y respuesta.",
        "corrected": "Adjuntamos la carta de confirmación para su revisión y respuesta.",
        "reminder": "Agradecemos su respuesta a la solicitud de confirmación enviada previamente.",
        "missing": f"Agradecemos la respuesta recibida. Por favor, remita únicamente lo siguiente:\n\n{missing}",
    }[purpose]
    if purpose in {"letter", "corrected", "reminder"}:
        deadline = (row["due"] if purpose == "reminder"
                    else json.loads(row["source"])["values"].get("FechaLimiteRespuesta"))
        if deadline:
            body += f"\n\nFecha límite de respuesta: {read_date(deadline[:10]).strftime('%d/%m/%Y')}."
    body += f"\n\nPor favor, conserve la referencia {identifier} al responder a {row['reply']}.\n\nEquipo de auditoría"
    mail_id = uid()
    db.execute("""INSERT INTO outbox (id,case_id,op,purpose,state,sender,reply,recipient,subject,body,actor,
                authorized_at,person,attachment,requested) VALUES (?,?,?,?,'queued',?,?,?,?,?,?,?,?,?,?)""",
               (mail_id, row["id"], op, purpose, row["sender"], row["reply"], row["email"], subject, body,
                actor["label"], row["approved_at"] if letter else now(), actor["id"],
                row["approved_file"] if letter else None, now()))
    event(db, row["id"], actor["label"], "Correo en cola", f"{title} · {row['email']}")
    update(db, row, **({"missing": missing} if purpose == "missing" else {}))
    return mail_id


def mark_sent(db, mail, ref, file_id, sent_at):
    db.execute("UPDATE outbox SET state='sent',message_id=?,eml=?,sent_at=?,note=NULL WHERE id=?",
               (ref, file_id, sent_at, mail["id"]))
    row = case_row(db, mail["case_id"])
    if mail["purpose"] in {"letter", "corrected"} and row["status"] == "ready":
        deadline = json.loads(row["source"])["values"].get("FechaLimiteRespuesta")
        due = f"{deadline}T23:59:59.999999-05:00" if deadline else schedule_at(sent_at, row["wait_days"])
        due = datetime.fromisoformat(due).astimezone(datetime.fromisoformat(sent_at).tzinfo).isoformat(timespec="microseconds")
        update(db, row, status="waiting", first_sent=row["first_sent"] or sent_at, due=due, next_due=due)
    elif mail["purpose"] == "reminder" and row["status"] == "waiting":
        update(db, row, next_due=schedule_at(sent_at, row["interval_days"]))
    else:
        update(db, row)
    event(db, row["id"], mail["actor"], "Correo enviado",
          f"{OUT_KINDS[mail['purpose']]}\nDesde {mail['sender']} · Para {mail['recipient']}\nReferencia {ref}", file_id)


def correct_contact(db, row, email, actor):
    if row["status"] != "bounce" or pending_mail(db, row["id"]):
        raise Issue("El contacto puede corregirse cuando se confirma un rebote y termina la conciliación.")
    email = email.strip().lower()
    if not address(email) or email == row["email"]:
        raise Issue("Indica una dirección válida y distinta del contacto que rebotó.")
    values = json.loads(row["source"])["values"]
    values["CorreoContacto"] = email
    output = fill_letter(row["kind"], letter_values(values, row))
    letter = file_add(db, letter_filename(row), DOCX, output, actor)
    update(db, row, email=email, revised_email=email, letter=letter, selected=letter, signed=0,
           status="prepared", approved_file=None, approved_email=None, approved_actor=None,
           approved_by=None, approved_at=None)
    event(db, row["id"], actor, "Contacto corregido", f"{row['email']} → {email}", letter)


def parse_amount(raw):
    raw = raw.strip().replace(",", ".")
    if not raw:
        return None
    if not re.fullmatch(r"-?\d{1,16}(?:\.\d{1,4})?", raw):
        raise Issue("Escribe los saldos sin separadores de miles y con hasta cuatro decimales.")
    try:
        return Decimal(raw)
    except InvalidOperation as exc:
        raise Issue("Revisa el valor de los saldos.") from exc


def assessment(db, row, form, actor):
    if row["status"] == "closed":
        raise Issue("La evaluación del caso cerrado está disponible en su historial.")
    books, informed = parse_amount(form.get("book", "")), parse_amount(form.get("informed", ""))
    currency = form.get("currency", "").strip().upper()
    if (books is not None or informed is not None or currency) and not re.fullmatch("[A-Z]{3}", currency):
        raise Issue("Indica una moneda de tres letras, por ejemplo COP.")
    difference = informed - books if books is not None and informed is not None else None
    notes = form.get("notes", "").strip()
    conclusion = form.get("conclusion", "").strip()
    missing = form.get("missing", "").strip()
    if len(notes) > 5000 or len(conclusion) > 5000 or len(missing) > 3000:
        raise Issue("Reduce la extensión de la evaluación o de la información faltante.")
    action = form.get("decision", "save")
    status = row["status"]
    if action == "partial":
        if status not in {"review", "partial"} or not missing:
            raise Issue("Para registrar una respuesta parcial, escribe qué información falta.")
        status = "partial"
    elif action == "close":
        if not row["first_sent"] or not conclusion or form.get("sufficient") != "yes":
            raise Issue("Para cerrar, registra la conclusión y confirma que la evidencia es suficiente.")
        if pending_mail(db, row["id"]):
            raise Issue("Concilia el correo pendiente antes de cerrar el caso.")
        status = "closed"
    update(db, row, status=status, book=str(books) if books is not None else None, currency=currency,
           informed=str(informed) if informed is not None else None, difference=str(difference) if difference is not None else None,
           notes=notes, conclusion=conclusion, missing=missing,
           next_due=None if status in {"partial", "closed"} else row["next_due"])
    title = {"close": "Caso cerrado · evidencia suficiente", "partial": "Respuesta evaluada como parcial"}.get(action, "Evaluación guardada")
    summary = f"Libros {books if books is not None else '—'} · Informado {informed if informed is not None else '—'} {currency}"
    event(db, row["id"], actor, title, "\n".join(filter(None, (summary, notes, conclusion, missing))))
