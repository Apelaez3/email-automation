"""Importa la tabla de Excel y rellena los controles etiquetados de Word."""
from collections import Counter
from datetime import date, datetime
from functools import lru_cache
from io import BytesIO
from pathlib import Path
import re
from zipfile import BadZipFile, ZipFile

from lxml import etree
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils.cell import range_boundaries
from openpyxl.utils.exceptions import InvalidFileException

ROOT = Path(__file__).resolve().parent.parent
LETTER_CODES = {
    "CLIENTES": "CXC", "PROVEEDORES": "CXP", "ABOGADOS": "ABO", "BANCOS": "BAN",
    "INVERSIONES": "INV", "SEGUROS": "SEG", "VINCULADOS": "VIN",
}
TYPES = tuple(LETTER_CODES)
TRACKING = {"ZIP_Comprimido"}
WORD = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
ADDRESS = re.compile(r"[A-Z0-9.!#$%&'*+/=?^_\x60{|}~-]+@[A-Z0-9](?:[A-Z0-9-]*[A-Z0-9])?(?:\.[A-Z0-9](?:[A-Z0-9-]*[A-Z0-9])?)+", re.I | re.ASCII)
DATES = {"FechaCorte", "FechaIniciodeCorte", "FechaFinaldecorte", "FechaLimiteRespuesta", "FechaEmision"}
THIRD_FIELDS = {
    "_IdCircularizacion": "ID de circularización",
    "TIPO DE CARTA": "Tipo de carta",
    "NombreTercero": "Nombre o razón social del tercero",
    "NombreContacto": "Nombre del funcionario destinatario",
    "CargoContacto": "Cargo del funcionario",
    "CorreoContacto": "Correo electrónico del destinatario",
    "DireccionTercero": "Dirección del tercero",
    "TelefonoTercero": "Teléfono del tercero",
    "CiudadTercero": "Ciudad del tercero",
}
LETTER_DEFAULTS = {
    "CiudadCompania": "Ciudad de la compañía",
    "NitCompaniaAuditada": "NIT de la compañía",
    "NombreRepresentanteLegal": "Representante legal",
    "CargoFirmante": "Cargo del firmante",
    "DestinatarioCliente": "Correo del cliente para firma",
    "FechaEmision": "Fecha de emisión",
    "FechaIniciodeCorte": "Inicio del periodo",
    "FechaFinaldecorte": "Fin del periodo",
    "PeriodoAuditado": "Periodo auditado",
    "FechaLimiteRespuesta": "Fecha límite de respuesta",
}
REQUIRED_HEADERS = {"TIPO DE CARTA", "NombreTercero", "CorreoContacto"}


class Issue(ValueError):
    pass


def address(value):
    return bool(value and len(value) <= 254 and ADDRESS.fullmatch(value)
                and not value.startswith(".") and ".." not in value and ".@" not in value)


def read_date(value):
    for fmt in ("%Y-%m-%d", "%d/%m/%Y"):
        try:
            return datetime.strptime(value, fmt).date()
        except ValueError:
            pass
    raise ValueError("Usa una fecha de Excel o dd/mm/aaaa.")


def cell_text(value):
    if isinstance(value, datetime):
        return value.date().isoformat()
    if isinstance(value, date):
        return value.isoformat()
    return "" if value is None else str(value).strip()


def office_zip(raw, kind):
    try:
        archive = ZipFile(BytesIO(raw))
        if (kind not in archive.namelist() or len(archive.infolist()) > 5000
                or sum(item.file_size for item in archive.infolist()) > 100_000_000):
            archive.close()
            raise Issue("El archivo de Office no es válido o supera el tamaño admitido.")
        return archive
    except BadZipFile as exc:
        raise Issue("El archivo de Office no se puede abrir. Guarda una copia en el formato solicitado.") from exc


def worksheet_rows(raw, defaults=None):
    with office_zip(raw, "xl/workbook.xml"):
        pass
    try:
        with BytesIO(raw) as source:
            book = load_workbook(source, data_only=False, keep_links=False)
            try:
                tables = [(sheet, sheet.tables["tblConfirmaciones"]) for sheet in book
                          if "tblConfirmaciones" in sheet.tables]
                if len(tables) == 1:
                    sheet, table = tables[0]
                    left, top, right, bottom = range_boundaries(table.ref)
                    return sheet_rows(sheet, left, top, right, bottom - (table.totalsRowCount or 0), {})
                if not tables and "Terceros" in book:
                    sheet = book["Terceros"]
                    aliases = {label: key for key, label in THIRD_FIELDS.items()}
                    rows = sheet_rows(sheet, 1, 1, sheet.max_column, sheet.max_row, aliases)
                    return [(number, with_letter_defaults(values, defaults or {}), errors)
                            for number, values, errors in rows]
                raise Issue("Usa una sola tabla tblConfirmaciones o la hoja Terceros de la plantilla simplificada.")
            finally:
                book.close()
    except (BadZipFile, InvalidFileException, KeyError, ValueError, TypeError, OSError, etree.XMLSyntaxError) as exc:
        if isinstance(exc, Issue):
            raise
        raise Issue("Excel no pudo leer la tabla. Abre el archivo y guárdalo como .xlsx.") from exc


def sheet_rows(sheet, left, top, right, bottom, aliases):
    if bottom - top > 2000 or right - left + 1 > 100:
        raise Issue("La hoja admite hasta 2.000 filas por carga y 100 columnas.")
    headers = [cell_text(sheet.cell(top, col).value) for col in range(left, right + 1)]
    headers = [aliases.get(header, header) for header in headers]
    if len(set(headers)) != len(headers) or not REQUIRED_HEADERS.issubset(headers):
        raise Issue("Revisa los encabezados. Incluye el tipo de carta, el nombre del tercero y el correo de contacto sin duplicarlos.")
    result = []
    for number, cells in enumerate(sheet.iter_rows(min_row=top + 1, max_row=bottom,
                                                   min_col=left, max_col=right), top + 1):
        values = {key: cell_text(cell.value) for key, cell in zip(headers, cells) if key}
        if not any(value for key, value in values.items() if not key.startswith("_") and key not in TRACKING):
            continue
        errors = [f"{key} ({cell_text(cell.value)[:90]}). Pega un valor válido en lugar de una fórmula o error."
                  for key, cell in zip(headers, cells)
                  if key and (not key.startswith("_") or key == "_IdCircularizacion")
                  and key not in TRACKING and cell.data_type in {"f", "e"}]
        result.append((number, values, errors))
    return result


def with_letter_defaults(values, defaults):
    return {**values, **{key: value for key, value in defaults.items() if not values.get(key)}}


def word_parts(archive):
    for name in archive.namelist():
        if re.fullmatch(r"word/(?:document|header\d*|footer\d*|footnotes|endnotes)\.xml", name):
            parser = etree.XMLParser(resolve_entities=False, no_network=True)
            yield name, etree.fromstring(archive.read(name), parser)


def controls(root):
    for control in root.iter(WORD + "sdt"):
        tag = control.find(f"{WORD}sdtPr/{WORD}tag")
        content = control.find(WORD + "sdtContent")
        if tag is not None and tag.get(WORD + "val") and content is not None:
            yield tag.get(WORD + "val"), control, content


@lru_cache(maxsize=7)
def required_fields(kind):
    with ZipFile(ROOT / f"{kind}.docx") as archive:
        return Counter(key for _, root in word_parts(archive) for key, _, _ in controls(root))


def letter_values(values, audit):
    return {
        **values,
        "NombreCompaniaAuditada": audit["company"],
        "FechaCorte": audit["cutoff"],
        "CorreoAsistenteAuditoria": audit["reply"],
        "CorreoSeniorAuditoria": audit["reply"],
    }


def fill_letter(kind, values):
    if kind not in TYPES:
        raise Issue("Selecciona un tipo de carta habilitado.")
    missing = [key for key in required_fields(kind) if not values.get(key)]
    if missing:
        raise Issue("Completa los controles de la carta: " + ", ".join(missing))
    output = BytesIO()
    with ZipFile(ROOT / f"{kind}.docx") as source, ZipFile(output, "w") as target:
        changed = {}
        for name, root in word_parts(source):
            fields = list(controls(root))
            for key, control, content in fields:
                nodes = list(content.iter(WORD + "t"))
                if not nodes:
                    raise Issue(f"Revisa el control de Word {key}. Debe contener texto editable.")
                value = values[key]
                if key in DATES:
                    value = read_date(value).strftime("%d/%m/%Y")
                nodes[0].text = value
                for node in nodes[1:]:
                    node.text = ""
                properties = control.find(WORD + "sdtPr")
                placeholder = properties.find(WORD + "showingPlcHdr")
                if placeholder is not None:
                    properties.remove(placeholder)
            if fields:
                changed[name] = etree.tostring(root, encoding="UTF-8", xml_declaration=True, standalone=True)
        for item in source.infolist():
            target.writestr(item, changed[item.filename] if item.filename in changed else source.read(item))
    return output.getvalue()


def validate(values, audit):
    kind = values.get("TIPO DE CARTA", "").upper()
    errors = []
    if kind not in TYPES:
        errors.append(f"TIPO DE CARTA ({kind or 'vacío'}). Selecciona uno de los siete tipos disponibles.")
    for field in ("CorreoContacto", "DestinatarioCliente"):
        value = values.get(field, "")
        if (field == "CorreoContacto" or value) and not address(value):
            errors.append(f"{field} ({value or 'vacío'}). Escribe una sola dirección de correo válida.")
    for field, expected in (("NombreCompaniaAuditada", audit["company"]), ("FechaCorte", audit["cutoff"])):
        value = values.get(field)
        if value and field == "NombreCompaniaAuditada" and " ".join(value.casefold().split()) != expected.casefold():
            errors.append(f"{field} ({value}). Debe coincidir con {expected}, la compañía de esta auditoría.")
    for field in sorted(DATES):
        value = values.get(field)
        if value:
            try:
                actual = read_date(value).isoformat()
                if field == "FechaCorte" and actual != audit["cutoff"]:
                    errors.append(f"FechaCorte ({value}). Usa el corte {audit['cutoff']} o selecciona la auditoría correcta.")
                values[field] = actual
            except ValueError as exc:
                errors.append(f"{field} ({value}). {exc}")
    mapped = letter_values(values, audit)
    if kind in TYPES:
        for field in required_fields(kind):
            if not mapped.get(field) and field != "CorreoContacto":
                errors.append(f"{field} (vacío). Completa la celda para rellenar la carta.")
    if (mapped.get("FechaIniciodeCorte") and mapped.get("FechaFinaldecorte")
            and not any(item.startswith("Fecha") for item in errors)
            and mapped["FechaIniciodeCorte"] > mapped["FechaFinaldecorte"]):
        errors.append("FechaIniciodeCorte. Debe ser anterior o igual a FechaFinaldecorte.")
    if any(len(v) > 500 for k, v in values.items() if not k.startswith("_")):
        errors.append("Hay un dato de más de 500 caracteres. Reduce el texto de las celdas de la carta.")
    values["TIPO DE CARTA"] = kind
    return errors


def export_rows(headers, rows, title="Seguimiento"):
    book = Workbook()
    sheet = book.active
    sheet.title = title
    sheet.sheet_view.showGridLines = False
    sheet.freeze_panes = "C2"
    sheet.append(headers)
    for row in rows:
        sheet.append(row)
        for cell in sheet[sheet.max_row]:
            if isinstance(cell.value, str):
                cell.data_type = "s"
    for column in sheet.columns:
        first = column[0]
        first.fill = PatternFill("solid", fgColor="183247")
        first.font = Font(name="Calibri", color="FFFFFF", bold=True)
        first.alignment = Alignment(wrap_text=True, vertical="center")
        width = max(len(str(c.value or "")) for c in column)
        sheet.column_dimensions[first.column_letter].width = min(65, max(14, width + 3))
    sheet.row_dimensions[1].height = 28
    sheet.auto_filter.ref = sheet.dimensions
    buffer = BytesIO()
    book.save(buffer)
    return buffer.getvalue()
