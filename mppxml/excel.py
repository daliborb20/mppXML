import unicodedata
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP

from openpyxl import load_workbook

from .model import Red

MAIN_REQUIRED = ['konto', 'duguje', 'potražuje', 'poslovni partner', 'dokument', 'datum promene', 'opis']
OPTIONAL = ['rok plaćanja', 'datum nastanka dpo', 'valuta', 'kurs', 'devizni iznos']

ALT_MAP = {
    'potražuje': ['potrazuje', 'potrazue', 'potrazuj'],
    'duguje': ['dug', 'duznik'],
    'datum promene': ['datum', 'datum_promene', 'datum promjena', 'datum prom', 'datumpromene', 'datprom'],
    'poslovni partner': ['partner', 'poslovni_partner', 'poslovnipartner'],
    'rok plaćanja': ['rok placanja', 'rok', 'valuta placanja', 'rok_placanja'],
    'datum nastanka dpo': ['datum dpo', 'dpo', 'datum_nastanka_dpo', 'datum prometa'],
    'valuta': ['sifra valute', 'oznaka valute'],
    'kurs': ['srednji kurs', 'kurs nbs'],
    'devizni iznos': ['devizni_iznos', 'iznos u valuti', 'iznos u devizama', 'dev iznos'],
}

FIELD_OF = {
    'konto': 'konto', 'duguje': 'duguje', 'potražuje': 'potrazuje', 'poslovni partner': 'partner',
    'dokument': 'dokument', 'datum promene': 'datum', 'opis': 'opis',
    'rok plaćanja': 'rok_placanja', 'datum nastanka dpo': 'datum_dpo',
    'valuta': 'valuta', 'kurs': 'kurs', 'devizni iznos': 'devizni_iznos',
}

# Oznake valuta sa kursne liste NBS → numerička šifra (ISO 4217) koju MPP upisuje u <Valuta>
SIFRE_VALUTA = {
    'EUR': 978, 'AUD': 36, 'CAD': 124, 'CNY': 156, 'CZK': 203, 'DKK': 208, 'HUF': 348, 'INR': 356,
    'JPY': 392, 'KWD': 414, 'NOK': 578, 'RUB': 643, 'SEK': 752, 'CHF': 756, 'AED': 784, 'MKD': 807,
    'GBP': 826, 'USD': 840, 'BYN': 933, 'RON': 946, 'TRY': 949, 'BAM': 977, 'PLN': 985, 'ATS': 40,
    'BEF': 56, 'FIM': 246, 'FRF': 250, 'DEM': 280, 'GRD': 300, 'IEP': 372, 'ITL': 380, 'LUF': 442,
    'PTE': 620, 'ESP': 724,
}

DATE_FORMATS = ['%d.%m.%Y', '%d.%m.%Y.', '%d/%m/%Y', '%d-%m-%Y', '%Y-%m-%d', '%d.%m.%y', '%d.%m.%y.',
                '%Y-%m-%d %H:%M:%S', '%Y-%m-%dT%H:%M:%S']

PARA = Decimal('0.01')


def normalize_header(h):
    return str(h if h is not None else '').strip().lower()


def bez_kvacica(s):
    s = s.replace('đ', 'dj').replace('Đ', 'Dj')
    return ''.join(c for c in unicodedata.normalize('NFKD', s) if not unicodedata.combining(c))


def kljuc(s):
    """Oblik teksta za poređenje: bez kvačica, velikih slova i viška razmaka."""
    return ' '.join(bez_kvacica(str(s)).casefold().split())


def is_empty(x):
    return x is None or (isinstance(x, float) and x != x) or str(x).strip() == ''


def tekst(x):
    if is_empty(x):
        return ''
    if isinstance(x, float) and x.is_integer():
        x = int(x)
    return str(x).strip()


def norm_konto(s):
    s = tekst(s).replace(' ', '')
    for ch in ['.', '-', '/', '\\']:
        s = s.replace(ch, '')
    return s


def find_columns(columns, required, optional=()):
    normalized = {}
    for c in columns:
        normalized.setdefault(kljuc(c), c)
    mapping, missing = {}, []
    for col in list(required) + list(optional):
        found = None
        for a in [col] + ALT_MAP.get(col, []):
            if kljuc(a) in normalized:
                found = normalized[kljuc(a)]
                break
        if found is not None:
            mapping[col] = found
        elif col in required:
            missing.append(col)
    return mapping, missing


def parse_valuta(x):
    """Numerička šifra valute: 978, '978' ili 'EUR' → 978; None za praznu ćeliju, ValueError inače."""
    if is_empty(x):
        return None
    s = tekst(x).upper()
    if s.isdigit() and 0 < int(s) < 1000:
        return int(s)
    if s in SIFRE_VALUTA:
        return SIFRE_VALUTA[s]
    raise ValueError(f"'{x}' nije poznata valuta (upišite šifru, npr. 978, ili oznaku, npr. EUR)")


def parse_kurs(x):
    """Kurs sa najviše 6 decimala (ne zaokružuje se na pare); None za praznu ćeliju, ValueError inače."""
    if is_empty(x):
        return None
    q = _decimal(x, 'kurs')
    if q <= 0:
        raise ValueError(f"'{x}' nije ispravan kurs")
    return q.quantize(Decimal('0.000001'), rounding=ROUND_HALF_UP)


def _decimal(x, naziv='iznos'):
    if isinstance(x, bool):
        raise ValueError(f"'{x}' nije {naziv}")
    if isinstance(x, (int, float, Decimal)):
        q = Decimal(repr(x)) if isinstance(x, float) else Decimal(x)
    else:
        s = str(x).strip().replace(' ', '').replace(' ', '')
        if ',' in s and '.' in s:
            if s.rfind(',') > s.rfind('.'):
                s = s.replace('.', '').replace(',', '.')
            else:
                s = s.replace(',', '')
        elif ',' in s:
            s = s.replace(',', '.')
        try:
            q = Decimal(s)
        except InvalidOperation:
            raise ValueError(f"'{x}' nije {naziv}") from None
    if not q.is_finite():
        raise ValueError(f"'{x}' nije {naziv}")
    return q


def parse_amount(x):
    """Iznos zaokružen na pare; None za praznu ćeliju, ValueError ako nije broj."""
    if is_empty(x):
        return None
    return _decimal(x, 'iznos').quantize(PARA, rounding=ROUND_HALF_UP)


def parse_date(x):
    """Datum; None za praznu ćeliju, ValueError ako nije datum."""
    if is_empty(x):
        return None
    if isinstance(x, datetime):
        return x.date()
    if isinstance(x, date):
        return x
    if isinstance(x, (int, float)) and not isinstance(x, bool):
        # datum upisan u ćeliju koja nije formatirana kao datum (Excel redni broj dana)
        if 20000 <= x <= 80000:
            return date(1899, 12, 30) + timedelta(days=int(x))
        raise ValueError(f"'{x}' nije datum")
    s = str(x).strip()
    for fmt in DATE_FORMATS:
        try:
            return datetime.strptime(s, fmt).date()
        except ValueError:
            continue
    raise ValueError(f"'{x}' nije datum (očekuje se npr. 31.12.2026)")


@dataclass
class Tabela:
    kolone: list
    vrednosti: list = field(default_factory=list)  # (broj reda u Excelu, vrednosti ćelija)
    redovi: list = field(default_factory=list)
    nedostaju: list = field(default_factory=list)


def ucitaj_xlsx(path):
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        it = wb.active.iter_rows(values_only=True)
        header = next(it, None)
        if header is None:
            return Tabela(kolone=[], nedostaju=list(MAIN_REQUIRED))
        n = len(header)
        while n and is_empty(header[n - 1]):
            n -= 1
        kolone = [tekst(h) or f'kolona {i + 1}' for i, h in enumerate(header[:n])]
        tabela = Tabela(kolone=kolone)
        mapping, tabela.nedostaju = find_columns(kolone, MAIN_REQUIRED, OPTIONAL)
        index = {FIELD_OF[col]: kolone.index(name) for col, name in mapping.items()}
        for excel_row, cells in enumerate(it, start=2):
            cells = list(cells[:n]) + [None] * (n - len(cells))
            if all(is_empty(c) for c in cells):
                continue
            tabela.vrednosti.append((excel_row, cells))
            tabela.redovi.append(Red(broj=excel_row, **{f: cells[i] for f, i in index.items()}))
        return tabela
    finally:
        wb.close()
