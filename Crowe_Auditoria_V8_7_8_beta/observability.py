import json
import logging
import sqlite3
import sys
import time
import uuid
from collections import Counter
from dataclasses import dataclass, field
from datetime import datetime, timezone
from logging.handlers import RotatingFileHandler
from pathlib import Path

from flask import g, got_request_exception, has_request_context, request
from content_security import ContentBlocked


SERVICE = 'circularizaciones'
VERSION = Path(__file__).with_name('VERSION').read_text(encoding='ascii').strip()
LOG_MAX_BYTES = 1024 * 1024
LOG_BACKUPS = 3
HTTP_METHODS = frozenset(('GET', 'HEAD', 'POST', 'PUT', 'PATCH', 'DELETE', 'OPTIONS', 'CONNECT', 'TRACE'))
LOG_FIELDS = frozenset((
    'request_id', 'route', 'method', 'status_code', 'duration_ms', 'error_type',
    'com_code', 'missing_module', 'exception_class', 'cycle_id', 'mode', 'started_at', 'finished_at', 'outcome', 'counts', 'error_count', 'errors',
))

SYNC_COUNTS = {
    'sent_scanned': 'Correos enviados examinados',
    'sent_recovered': 'Envíos recuperados',
    'sent_archived': 'Evidencias de envío asociadas',
    'received_scanned': 'Correos recibidos examinados',
    'subject_matched': 'Coincidencias por ID',
    'discarded_by_date': 'Descartados por fecha',
    'received_archived': 'Correos recibidos archivados',
}
SYNC_ERRORS = {
    'sync': 'Ejecución del ciclo',
    'outlook_unavailable': 'Outlook no disponible',
    'sent_folder': 'Acceso a elementos enviados',
    'sent_item': 'Procesamiento de correo enviado',
    'send_reconciliation': 'Conciliación de intentos de envío',
    'incoming_evidence': 'Archivo de evidencia recibida',
    'content_security': 'Contenido bloqueado o pendiente de verificación',
    'inbox_item': 'Procesamiento de correo recibido',
    'inbox_subfolder': 'Acceso a subcarpeta',
    'account_unavailable': 'Cuenta original no disponible',
    'inbox': 'Acceso a bandeja de entrada',
    'reminder': 'Envío de recordatorio',
}
ERROR_LABELS = {
    'outlook_com': 'comunicación con Outlook',
    'sqlite': 'acceso a SQLite',
    'filesystem': 'acceso a archivos',
    'dependency_missing': 'dependencia ausente',
    'invalid_data': 'datos o configuración inválidos',
    'content_security': 'verificación de contenido',
    'unexpected': 'error inesperado',
}


@dataclass
class SyncDiagnostics:
    counts: dict = field(default_factory=lambda: dict.fromkeys(SYNC_COUNTS, 0))
    errors: Counter = field(default_factory=Counter)


def utc_now():
    return datetime.now(timezone.utc)


def duration_ms(start):
    return round((time.perf_counter() - start) * 1000, 2)


def error_type(error):
    if isinstance(error, ContentBlocked):
        return 'content_security'
    if type(error).__module__ == 'pywintypes' and type(error).__name__ == 'com_error':
        return 'outlook_com'
    if isinstance(error, sqlite3.Error):
        return 'sqlite'
    if isinstance(error, OSError):
        return 'filesystem'
    if isinstance(error, ImportError):
        return 'dependency_missing'
    if isinstance(error, (ValueError, TypeError, KeyError)):
        return 'invalid_data'
    return 'unexpected'


class JsonFormatter(logging.Formatter):
    def format(self, record):
        return json.dumps({
            'timestamp': datetime.fromtimestamp(record.created, timezone.utc).isoformat(timespec='milliseconds'),
            'level': record.levelname,
            'event': record.msg,
            'service': SERVICE,
            'version': VERSION,
            'environment': 'local',
            **{key: value for key, value in record.fields.items() if key in LOG_FIELDS and value is not None},
        }, ensure_ascii=False, separators=(',', ':'))


class LocalLogHandler(RotatingFileHandler):
    reported_write_error = False

    def __init__(self, path):
        super().__init__(path, maxBytes=LOG_MAX_BYTES, backupCount=LOG_BACKUPS, encoding='utf-8', delay=True)
        self.setFormatter(JsonFormatter())

    def handleError(self, record):
        if not self.reported_write_error:
            self.reported_write_error = True
            print('No se pudo escribir el log local de la aplicación.', file=sys.stderr)


def log_event(logger, event, level=logging.INFO, **fields):
    if has_request_context() and 'request_id' in g:
        fields['request_id'] = g.request_id
    logger.log(level, event, extra={'fields': fields})


def install_http_logging(app, path):
    logger = logging.Logger(SERVICE, level=logging.INFO)
    handler = LocalLogHandler(path)
    handler.addFilter(lambda record: not app.testing)
    logger.addHandler(handler)

    # The default access and exception logs include the raw path or traceback.
    logging.getLogger('werkzeug').disabled = True
    app.logger.disabled = True

    @app.before_request
    def start_request():
        g.request_id = uuid.uuid4().hex
        g.request_started = time.perf_counter()

    def classify_exception(sender, exception, **kwargs):
        g.request_error_type = error_type(exception)

    got_request_exception.connect(classify_exception, app, weak=False)

    @app.after_request
    def finish_request(response):
        response.headers['X-Request-ID'] = g.request_id
        if request.endpoint == 'static':
            return response

        status = response.status_code
        fields = {
            'route': request.url_rule.rule if request.url_rule else '<sin_ruta>',
            'method': request.method if request.method in HTTP_METHODS else 'OTHER',
            'status_code': status,
            'duration_ms': duration_ms(g.request_started),
        }
        level = logging.INFO
        if status >= 500:
            level = logging.ERROR
            fields['error_type'] = g.get('request_error_type', 'server_error')
        elif status >= 400:
            level = logging.WARNING
            fields['error_type'] = 'client_error'
        log_event(logger, 'http.request.completed', level, **fields)
        return response

    return logger
