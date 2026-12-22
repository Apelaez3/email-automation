"""Local antivirus checks and an outbound/inbound mail link policy."""
from html.parser import HTMLParser
import os
from pathlib import Path
import re
import shutil
import subprocess
from tempfile import TemporaryDirectory
from urllib.parse import parse_qs, urlsplit


FORMS_HOSTS = frozenset({'forms.office.com', 'forms.microsoft.com', 'forms.cloud.microsoft'})
DNS_HOST = re.compile(r'(?:[a-z0-9](?:[a-z0-9-]{0,61}[a-z0-9])?\.)+[a-z0-9](?:[a-z0-9-]{0,61}[a-z0-9])?')
MAX_FILE_BYTES = 100 * 1024 * 1024
WEB_URL = re.compile(r"""(?<![@\w])(?:https?://|www\.)[^\s<>"']+""", re.I)
CSS_URL = re.compile(r"""url\(\s*['"]?(.*?)['"]?\s*\)""", re.I | re.S)
URL_ATTRIBUTES = {'href', 'src', 'background', 'action', 'formaction', 'poster'}


class ContentBlocked(ValueError):
    """The file or link could not be accepted under the content policy."""


def scan_files(paths):
    files = [Path(path).resolve() for path in paths]
    if not files:
        return
    configured = os.getenv('CROWE_CLAMSCAN')
    scanner = Path(configured) if configured else Path(shutil.which('clamscan') or '')
    if not scanner.is_absolute() or not scanner.is_file():
        raise ContentBlocked('Antivirus no disponible. Configura ClamAV con la ruta absoluta de clamscan.')
    if any(path.stat().st_size > MAX_FILE_BYTES for path in files):
        raise ContentBlocked('El archivo supera el límite de análisis de 100 MiB.')
    try:
        result = subprocess.run(
            [str(scanner), '--no-summary', '--alert-encrypted=yes', '--alert-exceeds-max=yes',
             '--max-filesize=100M', '--max-scantime=0', *map(str, files)],
            stdin=subprocess.DEVNULL, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
            timeout=120, creationflags=subprocess.CREATE_NO_WINDOW if os.name == 'nt' else 0,
        )
    except (OSError, subprocess.TimeoutExpired) as exc:
        raise ContentBlocked('El antivirus no pudo completar el análisis. Revisa su instalación y vuelve a intentar.') from exc
    if result.returncode == 1:
        raise ContentBlocked('Archivo bloqueado por el antivirus. Consulta a TI antes de usarlo.')
    if result.returncode:
        raise ContentBlocked('El antivirus no pudo verificar el archivo. Revisa el motor y su base de firmas.')


def scan_bytes(raw, suffix):
    if len(raw) > MAX_FILE_BYTES:
        raise ContentBlocked('El archivo supera el límite de análisis de 100 MiB.')
    with TemporaryDirectory(prefix='crowe-analisis-') as staging:
        path = Path(staging) / ('archivo' + suffix)
        path.write_bytes(raw)
        scan_files([path])


def read_checked_upload(stream, suffix):
    raw = stream.read(MAX_FILE_BYTES + 1)
    scan_bytes(raw, suffix)
    return raw


def trusted_https(url, hosts):
    # urlsplit removes certain control characters. Reject them before parsing.
    if any(character.isspace() or ord(character) < 32 for character in url) or '\\' in url:
        return None
    try:
        parsed = urlsplit(url)
    except ValueError:
        return None
    if parsed.scheme == 'https' and parsed.netloc.lower() in hosts:
        return parsed
    return None


def valid_forms_url(url):
    parsed = trusted_https(url, FORMS_HOSTS)
    if not parsed:
        return False
    query = {key.lower(): values for key, values in parse_qs(parsed.query).items()}
    if {'sharetoken', 'token'} & query.keys():
        return False
    return bool(re.fullmatch(r'/r/[A-Za-z0-9_-]+/?', parsed.path, re.I)
                or (parsed.path.lower() == '/pages/responsepage.aspx' and query.get('id')))


class MailLinks(HTMLParser):
    def __init__(self, hosts):
        super().__init__()
        self.hosts = hosts

    def check(self, value, *, inline_image=False):
        value = value.strip()
        if not value or value.startswith('#'):
            return
        if inline_image and re.fullmatch(r'cid:[A-Za-z0-9._@%+-]+', value, re.I):
            return
        if re.fullmatch(r'mailto:[^\s<>@?:/]+@[\w.-]+\.[A-Za-z]{2,}', value, re.I):
            return
        if not trusted_https(value, self.hosts):
            raise ContentBlocked('Correo bloqueado. Contiene un enlace fuera de los destinos HTTPS autorizados.')

    def handle_starttag(self, tag, attributes):
        if tag in {'base', 'embed', 'form', 'frame', 'iframe', 'object', 'script', 'svg'}:
            raise ContentBlocked('Correo bloqueado. Contiene contenido activo que la aplicación no admite.')
        for name, value in attributes:
            if name.startswith('on') or name in {'srcdoc', 'srcset'} or (
                tag == 'meta' and name == 'http-equiv' and (value or '').casefold().strip() == 'refresh'
            ):
                raise ContentBlocked('Correo bloqueado. Contiene contenido activo que la aplicación no admite.')
            if value and name in URL_ATTRIBUTES:
                self.check(value, inline_image=name == 'src' and tag in {'img', 'v:imagedata'})
            if value and name == 'style':
                self.handle_data(value)

    def handle_data(self, text):
        for url in CSS_URL.findall(text):
            self.check(url)
        for url in WEB_URL.findall(text):
            self.check(url.rstrip('.,;:!?)]}>'))

    def handle_comment(self, text):
        conditional = re.match(r'^\s*\[if [^]]+\]>(.*)<!\[endif\]\s*$', text, re.I | re.S)
        if conditional:
            nested = MailLinks(self.hosts)
            nested.feed(conditional.group(1))
            nested.close()


def check_mail_links(html_body, plain_body=''):
    configured = {name.strip().lower() for name in
                  os.getenv('CROWE_TRUSTED_LINK_HOSTS', '').split(',') if name.strip()}
    if any(not DNS_HOST.fullmatch(host) for host in configured):
        raise ContentBlocked('La lista de destinos autorizados contiene un nombre de dominio inválido.')
    parser = MailLinks(FORMS_HOSTS | configured)
    parser.feed(html_body or '')
    parser.close()
    parser.handle_data(plain_body or '')


def extract_attachments(mail, folder):
    paths = []
    for index in range(1, mail.Attachments.Count + 1):
        attachment = mail.Attachments.Item(index)
        name = re.sub(r'[^\w. -]', '_', str(attachment.FileName)).rstrip(' .') or 'adjunto'
        path = folder / f'{index}_{name[:150]}'
        attachment.SaveAsFile(str(path))
        paths.append(path)
    return paths
