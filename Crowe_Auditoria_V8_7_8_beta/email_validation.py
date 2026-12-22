import re
from functools import lru_cache

@lru_cache(maxsize=512)
def domain_issue(domain):
    try:
        import dns.resolver
        import dns.exception
    except ImportError:
        return 'No se dispone de verificación DNS'
    try:
        resolver=dns.resolver.Resolver(); resolver.lifetime=2
        mx=resolver.resolve(domain,'MX')
        if all(str(x.exchange)=='.' for x in mx): return 'Dominio no admite correo'
        return ''
    except dns.resolver.NXDOMAIN: return 'Dominio inexistente'
    except dns.resolver.NoAnswer:
        for typ in ('A','AAAA'):
            try: resolver.resolve(domain,typ); return ''
            except (dns.resolver.NoAnswer,dns.resolver.NXDOMAIN): pass
            except dns.exception.DNSException: return 'DNS no verificable; revise la conexión'
        return 'Dominio sin MX ni dirección IP'
    except dns.exception.DNSException: return 'DNS no verificable; revise la conexión'

def issue(email, network=True, approved=False):
    if not email: return 'Correo vacío'
    if email.count('@')!=1: return 'Debe contener exactamente un símbolo @'
    local,domain=email.rsplit('@',1); domain=domain.lower()
    if len(email)>254 or len(local)>64 or not re.fullmatch(r"[A-Za-z0-9.!#$%&'*+/=?^_`{|}~-]+",local) or local.startswith('.') or local.endswith('.') or '..' in local: return 'Parte local incorrecta'
    if not re.fullmatch(r'(?:[a-z0-9](?:[a-z0-9-]{0,61}[a-z0-9])?\.)+[a-z]{2,63}',domain): return 'Dominio incorrecto o incompleto'
    if not approved and domain == 'crowe.com': return 'Verifique dominio corporativo: ¿crowe.com.co?'
    if not approved and domain in {'gmal.com','gmial.com','gmai.com','hotmial.com','outlok.com','yaho.com'}: return 'Posible error de digitación del dominio'
    problem = domain_issue(domain) if network else ''
    return '' if approved and is_uncertain(problem) else problem

def is_uncertain(problem):
    return problem in ("DNS no verificable; revise la conexión", "No se dispone de verificación DNS")

def retry_dns():
    domain_issue.cache_clear()

def require(email, approved=False):
    problem=issue(email, approved=approved)
    if problem: raise ValueError(f'{email}: {problem}')


def approved_issue(email, approved=False):
    return issue(email, approved=approved)


def require_team(email):
    problem=issue(email)
    if problem and not is_uncertain(problem): raise ValueError(f"{email}: {problem}")
