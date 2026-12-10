from concurrent.futures import ThreadPoolExecutor
from email.message import EmailMessage
from io import BytesIO
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
from zipfile import ZipFile

from lxml import etree
from openpyxl import load_workbook

from circular.mail import GraphError, MailService, email_details, simulate
from circular.office import ROOT, WORD, controls, required_fields, word_parts
from circular.store import Store, case_row, now
from circular.web import DEMO_REPLY, DEMO_SENDER, SAMPLE, create_app
from circular.workflow import queue


class WorkflowTests(unittest.TestCase):
    def setUp(self):
        temp = TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.config = {"MODE": "demo", "DATA_ROOT": temp.name, "SECRET_KEY": "pruebas", "TESTING": True}
        self.app = create_app(self.config)
        self.store = self.app.extensions["circular_store"]
        self.mailer = self.app.extensions["circular_mail"]
        self.client = self.app.test_client()
        self.client.get("/")
        with self.store.tx() as db:
            self.audit = db.execute("SELECT * FROM audits").fetchone()["id"]
        self.prefix = f"/auditorias/{self.audit}"

    def post(self, path, data=None, client=None, follow=True):
        client = client or self.client
        with client.session_transaction() as session:
            token = session["csrf"]
        return client.post(path, data={"csrf": token, **(data or {})}, follow_redirects=follow)

    def load(self):
        preview = self.post(self.prefix + "/importar", {"excel": (BytesIO(SAMPLE.read_bytes()), SAMPLE.name)}, follow=False)
        page = self.client.get(preview.location)
        self.assertIn("Por corregir", page.text)
        self.assertIn("CorreoContacto (correo-por-corregir)", page.text)
        batch = preview.location.split("carga=")[1]
        return self.post(self.prefix + f"/cargas/{batch}/aplicar").text

    def fetch(self, identifier):
        with self.store.tx() as db:
            return case_row(db, identifier)

    def cases(self):
        with self.store.tx() as db:
            return db.execute("SELECT * FROM cases ORDER BY ext_id").fetchall()

    def approval_data(self, row):
        with self.store.tx() as db:
            sha = db.execute("SELECT sha FROM files WHERE id=?", (row["selected"],)).fetchone()[0]
        return {"file": row["selected"], "sha": sha, "email": row["email"], "checked": "yes"}

    def send(self, row):
        path = f"/casos/{row['id']}"
        result = self.post(path + "/autorizar", self.approval_data(row))
        self.assertIn("Carta y destinatario autorizados", result.text)
        return self.post(path + "/enviar", {"file": row["selected"]})

    def response(self, row, kind):
        return self.post(f"/casos/{row['id']}/simular", {"kind": kind})

    def test_reimport_two_concurrent_sends_and_word_controls(self):
        self.assertIn("4 generados", self.load())
        first = self.cases()
        self.assertIn("4 conservados", self.load())
        self.assertEqual([r["id"] for r in first], [r["id"] for r in self.cases()])
        for row in first[:2] + first[2:3]:
            path = f"/casos/{row['id']}"
            rendered = self.client.get(path)
            self.assertIn("Descargar carta", rendered.text)
            self.post(path + "/autorizar", self.approval_data(row))

            def click():
                with self.app.test_client() as client:
                    client.get("/")
                    return self.post(path + "/enviar", {"file": row["selected"]}, client=client).status_code

            with ThreadPoolExecutor(2) as executor:
                self.assertEqual([200, 200], list(executor.map(lambda _: click(), range(2))))
            with self.store.tx() as db:
                outgoing = db.execute("SELECT * FROM outbox WHERE case_id=?", (row["id"],)).fetchall()
                self.assertEqual(len(outgoing), 1)
                self.assertEqual(outgoing[0]["state"], "sent")
                raw = db.execute("SELECT bytes FROM files WHERE id=?", (row["selected"],)).fetchone()[0]
                eml = db.execute("SELECT bytes FROM files WHERE id=?", (outgoing[0]["eml"],)).fetchone()[0]
            email = email_details(eml)
            self.assertEqual(email["To"].addresses[0].addr_spec, row["email"])
            self.assertEqual(email["Reply-To"].addresses[0].addr_spec, DEMO_REPLY)
            self.assertEqual(len(list(email.iter_attachments())), 1)
            self.assertEqual(next(email.iter_attachments()).get_payload(decode=True), raw)
            with ZipFile(ROOT / f"{row['kind']}.docx") as template, ZipFile(BytesIO(raw)) as generated:
                self.assertEqual(template.namelist(), generated.namelist())
                for name in template.namelist():
                    if name != "word/document.xml":
                        self.assertEqual(template.read(name), generated.read(name))
                original = etree.fromstring(template.read("word/document.xml"))
                document = etree.fromstring(generated.read("word/document.xml"))
                values = [(field, "".join(node.text or "" for node in contents.iter(WORD + "t")))
                          for field, _, contents in controls(document)]
                self.assertEqual(sum(field == "NombreCompaniaAuditada" for field, _ in values),
                                 required_fields(row["kind"])["NombreCompaniaAuditada"])
                self.assertTrue(all(self.fetch(row["id"])["company"] == value for key, value in values
                                    if key == "NombreCompaniaAuditada"))
                self.assertIn(("NombreTercero", row["third"]), values)
                self.assertIn(("CorreoContacto", row["email"]), values)
                self.assertIn(("CorreoSeniorAuditoria", DEMO_REPLY), values)
                for part in (original, document):
                    for _, control, content in controls(part):
                        for text in content.iter(WORD + "t"):
                            text.text = ""
                        prop = control.find(WORD + "sdtPr")
                        marker = prop.find(WORD + "showingPlcHdr")
                        if marker is not None:
                            prop.remove(marker)
                self.assertEqual(etree.tostring(original), etree.tostring(document))
        with ZipFile(ROOT / "BANCOS.docx") as bank:
            texts = [text.text for _, part in word_parts(bank) for text in part.iter(WORD + "t")]
            self.assertIn("cuenta[s]", "".join(t or "" for t in texts))

    def test_responses_reminders_and_close_after_restart(self):
        self.load()
        partial, auto, bounce, complete = self.cases()
        for row in (partial, auto, bounce, complete):
            self.assertIn("Correo registrado en la bandeja local", self.send(row).text)
        with self.store.tx(write=True) as db:
            db.execute("UPDATE cases SET next_due='2000-01-01T00:00:00.000000+00:00'")
            for row, kind in ((partial, "partial"), (auto, "auto"), (bounce, "bounce"), (complete, "answer")):
                simulate(db, case_row(db, row["id"]), kind)
        self.mailer.run(DEMO_REPLY)
        with self.store.tx() as db:
            states = {r["id"]: r["status"] for r in db.execute("SELECT id,status FROM cases")}
            reminders = db.execute("SELECT case_id FROM outbox WHERE purpose='reminder'").fetchall()
            self.assertEqual([row["case_id"] for row in reminders], [auto["id"]])
            self.assertEqual(db.execute("SELECT COUNT(*) FROM messages").fetchone()[0], 4)
        self.assertEqual([states[r["id"]] for r in (partial, auto, bounce, complete)],
                         ["partial", "waiting", "bounce", "review"])
        revised = self.post(f"/casos/{bounce['id']}/contacto", {"email": "compra@correccion.demo.invalid"})
        self.assertIn("Contacto corregido", revised.text)
        self.send(self.fetch(bounce["id"]))
        decision = self.fetch(partial["id"])
        missing = {"revision": decision["last_at"], "missing": "Detalle de anticipos"}
        for _ in range(2):
            self.post(f"/casos/{partial['id']}/faltantes", missing)
        with self.store.tx() as db:
            item = db.execute("SELECT * FROM outbox WHERE purpose='missing'").fetchall()
            self.assertEqual(len(item), 1)
            self.assertIsNone(item[0]["attachment"])
            self.assertIn("Detalle de anticipos", item[0]["body"])
            self.assertIsNone(case_row(db, partial["id"])["next_due"])
        self.response(partial, "answer")
        app = create_app(self.config)
        other = app.test_client()
        other.get("/")
        self.post("/sesion", {"usuario": "mateo"}, client=other)
        path = f"/casos/{partial['id']}"
        detail = other.get(path)
        self.assertIn("Soporte-confirmacion-ficticio.csv", detail.text)
        self.assertIn("Línea de tiempo", detail.text)
        close = {"decision": "close", "conclusion": "Soportes revisados", "book": "1249000",
                 "informed": "1250000", "currency": "COP", "sufficient": "yes"}
        self.post(path + "/evaluar", close, client=other)
        self.assertEqual(self.fetch(partial["id"])["status"], "closed")
        self.assertEqual(self.fetch(partial["id"])["difference"], "1000")
        export = other.get(self.prefix + "/exportar")
        book = load_workbook(BytesIO(export.data), data_only=True)
        self.assertEqual(book.active.max_row, 5)
        self.assertTrue(any(row[6] == "Cerrado" for row in list(book.active.values)[1:]))

    def test_permission_manual_review_and_signed_attachment(self):
        self.load()
        row = self.cases()[0]
        path = f"/casos/{row['id']}"
        with self.store.tx(write=True) as db:
            db.execute("UPDATE audits SET require_signature=1")
            original = db.execute("SELECT bytes FROM files WHERE id=?", (row["letter"],)).fetchone()[0]
        self.assertIn("Incorpora la versión firmada", self.post(path + "/autorizar", self.approval_data(row)).text)
        self.post("/sesion", {"usuario": "ines"})
        self.assertEqual(self.post(path + "/autorizar", self.approval_data(row)).status_code, 403)
        binary = BytesIO(original)
        with ZipFile(binary, "a") as output:
            output.comment = b"Version firmada ficticia"
        signed = binary.getvalue()
        self.post(path + "/firmar", {"signed": (BytesIO(signed), "Firma de prueba.docx")})
        changed = self.fetch(row["id"])
        self.assertNotEqual(changed["selected"], row["selected"])
        self.post("/sesion", {"usuario": "laura"})
        self.assertIn("La carta o el destinatario cambiaron", self.post(path + "/autorizar", self.approval_data(row)).text)
        self.send(changed)
        self.response(row, "changed")
        with self.store.tx() as db:
            mail = db.execute("SELECT * FROM messages").fetchone()
            self.assertIsNone(mail["case_id"])
            evidence = db.execute("SELECT f.bytes FROM files f JOIN outbox o ON o.eml=f.id").fetchone()[0]
        self.assertEqual(next(email_details(evidence).iter_attachments()).get_payload(decode=True), signed)
        self.post("/sesion", {"usuario": "ines"})
        self.assertEqual(self.client.get(f"/archivos/{mail['eml']}").status_code, 403)
        self.post("/sesion", {"usuario": "mateo"})
        self.post(self.prefix + f"/respuestas/{mail['id']}", {"case": row["id"], "kind": "answer"})
        self.assertEqual(self.fetch(row["id"])["status"], "review")
        with self.store.tx(write=True) as db:
            db.execute("DELETE FROM members WHERE audit_id=? AND person='mateo'", (self.audit,))
        self.assertEqual(self.client.get(path).status_code, 404)
        self.assertEqual(self.client.get(f"/archivos/{changed['selected']}").status_code, 404)
        other = Store(Path(self.config["DATA_ROOT"]), "graph")
        with other.tx() as db:
            self.assertEqual(db.execute("SELECT count(*) FROM cases").fetchone()[0], 0)

    def test_incremental_graph_archives_html_and_uses_saved_cursor(self):
        self.load()
        row = self.cases()[0]
        self.send(row)
        with self.store.tx() as db:
            sent = db.execute("SELECT * FROM outbox").fetchone()
        reply = EmailMessage()
        reply["Message-ID"] = "<respuesta-interna@example.invalid>"
        reply["From"] = row["email"]
        reply["To"] = DEMO_REPLY
        reply["In-Reply-To"] = sent["message_id"]
        reply["Subject"] = "Respuesta para el equipo"
        reply.set_content("<p>Adjunto el <strong>saldo</strong>.</p>", subtype="html")
        reply.add_attachment(b"evidencia", maintype="application", subtype="octet-stream", filename="Soporte.bin")

        class FakeGraph:
            def __init__(self):
                self.cursors = []

            def delta(self, mailbox, cursor, **_):
                self.cursors.append((mailbox, cursor))
                if mailbox == DEMO_REPLY and cursor in (None, "cursor-1"):
                    page = {"value": [{"id": "graph-in-1", "receivedDateTime": now()}]}
                    page["@odata.nextLink" if cursor is None else "@odata.deltaLink"] = "cursor-1" if cursor is None else "cursor-2"
                    return page
                return {"value": [], "@odata.deltaLink": f"fin:{mailbox}"}

            def mime(self, mailbox, identifier):
                return reply.as_bytes()

        graph = FakeGraph()
        mailer = MailService(self.store, lambda *args: False, graph)
        mailer.sync(DEMO_REPLY)
        MailService(self.store, lambda *args: False, graph).sync(DEMO_REPLY)
        self.assertIn((DEMO_REPLY, "cursor-2"), graph.cursors)
        self.assertTrue(any(mailbox == DEMO_SENDER for mailbox, _ in graph.cursors))
        with self.store.tx() as db:
            self.assertEqual(db.execute("SELECT COUNT(*) FROM messages").fetchone()[0], 1)
            self.assertEqual(db.execute("SELECT body FROM messages").fetchone()[0], "Adjunto el saldo.")
            self.assertEqual(db.execute("SELECT COUNT(*) FROM message_files").fetchone()[0], 1)
        self.assertEqual(self.fetch(row["id"])["status"], "review")

    def test_graph_uncertainty_is_reconciled_without_another_submit(self):
        class FakeGraph:
            def __init__(self):
                self.submits = 0
                self.confirmed = False

            def create(self, mail, raw):
                self.raw = raw
                return "immutable-id"

            def get(self, email, identifier):
                return {"isDraft": not self.confirmed, "parentFolderId": "sent" if self.confirmed else "draft",
                        "internetMessageId": "<prueba@interno.invalid>", "sentDateTime": now()}

            def mime(self, email, identifier):
                return self.raw

            def submit(self, mail):
                self.submits += 1
                raise GraphError("conexión")

            def sent_folder(self, email):
                return "sent"

        self.load()
        row = self.cases()[0]
        self.post(f"/casos/{row['id']}/autorizar", self.approval_data(row))
        with self.store.tx(write=True) as db:
            item = queue(db, case_row(db, row["id"]), "letter", "graph-test", {"id": "laura", "label": "Laura Méndez"})
        graph = FakeGraph()
        mailer = MailService(self.store, lambda *args: True, graph)
        with self.assertRaises(GraphError):
            mailer.dispatch(item)
        mailer.dispatch(item)
        self.assertEqual(graph.submits, 1)
        with self.store.tx() as db:
            self.assertEqual(db.execute("SELECT state FROM outbox WHERE id=?", (item,)).fetchone()[0], "uncertain")
        graph.confirmed = True
        mailer.dispatch(item)
        mailer.dispatch(item)
        with self.store.tx() as db:
            self.assertEqual(db.execute("SELECT state FROM outbox WHERE id=?", (item,)).fetchone()[0], "sent")
        self.assertEqual(graph.submits, 1)


if __name__ == "__main__":
    unittest.main()
