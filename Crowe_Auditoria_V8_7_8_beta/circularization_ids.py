import re
from datetime import datetime


LETTER_CODES = {
    'PROVEEDORES': 'CXP',
    'CLIENTES': 'CXC',
    'BANCOS': 'BAN',
    'ABOGADOS': 'ABO',
    'INVERSIONES': 'INV',
    'SEGUROS': 'SEG',
    'VINCULADOS': 'VIN',
}
COMPANY_CODE_FIELD = 'SiglaCompaniaAuditada'
COMPANY_CODE_PATTERN = r'[A-Za-z0-9]{1,20}'
ID_PATTERN = r'[A-Z0-9][A-Z0-9_-]{0,79}'


def normalize_company_code(value):
    if not re.fullmatch(COMPANY_CODE_PATTERN, value):
        raise ValueError('Indique una sigla de hasta 20 letras o números, sin espacios ni guiones.')
    return value.upper()


def initialize_reservations(connection):
    connection.execute('create table if not exists ids_circularizacion (id text not null primary key collate nocase)')
    tables = {name for name, in connection.execute("select name from sqlite_master where type='table'")}
    sources = (('registros', 'id'), ('seguimiento', 'id'), ('firmas', 'id'), ('respuesta_meta', 'id'),
               ('correos_recibidos', 'caso'), ('intentos_envio', 'caso'))
    for table, column in sources:
        if table in tables:
            connection.execute(f'insert or ignore into ids_circularizacion (id) select {column} from {table}')


def reserve_id(connection, identifier):
    return connection.execute('insert or ignore into ids_circularizacion values (?)', (identifier,)).rowcount == 1


def next_circularization_id(connection, letter_type, company_code, cutoff, counters):
    date = datetime.strptime(cutoff, '%d/%m/%Y')
    prefix = f'{LETTER_CODES[letter_type]}-{company_code}-{date.year:04d}{date.month:02d}-'
    if prefix not in counters:
        matching = connection.execute('select id from ids_circularizacion where id like ?', (prefix + '%',))
        suffixes = (identifier[len(prefix):] for identifier, in matching)
        counters[prefix] = max((int(suffix) for suffix in suffixes if re.fullmatch(r'[0-9]+', suffix)), default=0)

    counters[prefix] += 1
    identifier = f'{prefix}{counters[prefix]:03d}'
    if not re.fullmatch(ID_PATTERN, identifier):
        raise ValueError('El consecutivo supera la longitud disponible para el ID.')
    if not reserve_id(connection, identifier):
        raise ValueError('El ID generado ya está reservado. Vuelva a importar el lote.')
    return identifier
