import xml.etree.ElementTree as ET
from datetime import date, timedelta

# ID-jevi u fajlu su lokalni (isto kao u aplikaciji za putne naloge, inc/mpp_xml.php): služe samo da
# povežu stavke sa nalogom, kontom i partnerom unutar fajla. MPP pri uvozu (mAS-iu.dll, konfiguracija
# "uvozNalogaZaKnjizenje") konto traži po (kontni plan, broj), a partnera po (preduzeće OTVORENO u MPP-u,
# šifra dosijea); postojećeg partnera ne menja, a nalog i stavke dobijaju ID-jeve iz baze.
NALOG_ID = 900000
KONTO_ID = 700000
PARTNER_ID = 800000

# Šifarnik iz MPP konfiguracije uvoza (templateKolone pp_poslovni_partner): pp_poslovni_partner.tip_partnera → naziv.
# Ako se element izostavi, MPP novog partnera upisuje kao pravno lice; -1 (nije zadato) se izostavlja.
TIP_PARTNERA = {
    0: 'PravnoLiceKojeSeNeFinansiraIzBudzeta',
    1: 'PravnoLiceKojeSeFinansiraIzBudzeta',
    2: 'Preduzetnik',
    3: 'StranoPredstavnistvo',
    5: 'FizickoLice',
    6: 'VojskaRepublikeSrbije',
    7: 'PoljoprivrednoGazdinstvo',
    8: 'Ambasada',
}


def _poslednja_nedelja(godina, mesec):
    d = date(godina, mesec, 31)
    return d - timedelta(days=(d.weekday() + 1) % 7)


def mpp_datum(d):
    """Ponoć po srpskom vremenu, sa letnjim/zimskim pomakom kao u MPP izvozu."""
    letnje = _poslednja_nedelja(d.year, 3) < d <= _poslednja_nedelja(d.year, 10)
    return f"{d.isoformat()}T00:00:00{'+02:00' if letnje else '+01:00'}"


def _sub(parent, tag, value):
    """Dodaje element; None se izostavlja, a prazan tekst daje prazan element (kao u MPP izvozu)."""
    if value is None:
        return
    ET.SubElement(parent, tag).text = str(value) if str(value) != '' else None


def build_xml(nalog):
    root = ET.Element('Dokumenti')

    tip = ET.SubElement(root, 'Tip_naloga_za_knjiženje')
    _sub(tip, 'fk_nk_tip_naloga_za_knjizenje_id', nalog.tip.id)
    _sub(tip, 'Naziv', nalog.tip.naziv)
    _sub(tip, 'Skraćeni_x0020_naziv', nalog.tip.skraceni_naziv)

    # lokalni ID partnera po šifri dosijea, a konta po broju, redom kojim se prvi put javljaju u stavkama
    partner_id, konto_id = {}, {}
    for s in nalog.stavke:
        if s.partner:
            partner_id.setdefault(s.partner.sifra, (PARTNER_ID + len(partner_id) + 1, s.partner))
        konto_id.setdefault(s.konto.broj, (KONTO_ID + len(konto_id) + 1, s.konto))

    for pid, p in partner_id.values():
        el = ET.SubElement(root, 'Poslovni_partneri')
        _sub(el, 'pp_poslovni_partner_id', pid)
        _sub(el, 'Šifra_x0020_dosijea', p.sifra)
        _sub(el, 'Naziv', p.naziv)
        _sub(el, 'Adresa', p.adresa)
        _sub(el, 'Mesto', p.mesto)
        _sub(el, 'Država', p.drzava)
        _sub(el, 'E-mail', p.e_mail)
        _sub(el, 'Pib', p.pib)
        _sub(el, 'Pdv_x0020_obveznik', p.pdv_obveznik)
        _sub(el, 'Identifikacioni_x0020_broj', p.maticni_broj)
        _sub(el, 'Tip_x0020_partnera', TIP_PARTNERA.get(p.tip_partnera))
        _sub(el, 'Status', 'Pasivan' if p.pasivan else 'Aktivan')
        _sub(el, 'Poštanski_x0020_broj', p.postanski_broj)

    for kid, k in konto_id.values():
        el = ET.SubElement(root, 'Konto')
        _sub(el, 'fk_kp_konto_id', kid)
        _sub(el, 'Broj', k.broj)
        _sub(el, 'Naziv', k.naziv)
        _sub(el, 'Dozvoljeno_x0020_knjiženje', int(k.dozvoljeno_knjizenje))
        _sub(el, 'Devizni', int(k.devizni))

    el = ET.SubElement(root, 'Nalog_za_knjiženje')
    _sub(el, 'Šifra_x0020_preduzeca', nalog.sifra_preduzeca)
    _sub(el, 'fk_nk_nalog_za_knjizenje_id', NALOG_ID)
    _sub(el, 'Status', 2)
    _sub(el, 'tip_x0020_id', nalog.tip.id)
    _sub(el, 'Tip', nalog.tip.naziv)
    _sub(el, 'Broj', f'<{NALOG_ID}>')
    _sub(el, 'Org_x0020_broj', f'<{NALOG_ID}>')
    _sub(el, 'Datum', mpp_datum(nalog.datum))
    _sub(el, 'Napomena', nalog.napomena)
    _sub(el, 'Spoljni_x0020_broj', nalog.spoljni_broj)

    for s in nalog.stavke:
        el = ET.SubElement(root, 'Stavka_naloga_za_knjizenje')
        _sub(el, 'fk_nk_stavka_naloga_za_knjizenje_id', NALOG_ID + s.rb)
        _sub(el, 'fk_nk_nalog_za_knjizenje_id', NALOG_ID)
        _sub(el, 'fk_kp_konto_id', konto_id[s.konto.broj][0])
        _sub(el, 'pp_poslovni_partner_id', partner_id[s.partner.sifra][0] if s.partner else None)
        _sub(el, 'Redni_x0020_broj', s.rb)
        _sub(el, 'Datum_x0020_promene', mpp_datum(s.datum_promene))
        _sub(el, 'Datum_x0020_nastanka_x0020_dpo', mpp_datum(s.datum_dpo) if s.datum_dpo else None)
        _sub(el, 'Rok_x0020_plaćanja', mpp_datum(s.rok_placanja) if s.rok_placanja else None)
        _sub(el, 'Broj_x0020_dokumenta', s.dokument or None)
        _sub(el, 'Duguje', f'{s.duguje:.4f}' if s.duguje else None)
        _sub(el, 'Potrazuje', f'{s.potrazuje:.4f}' if s.potrazuje else None)
        _sub(el, 'Opis', s.opis or None)
        _sub(el, 'Subanalitika', '')
        # devizni konto (redosled kao u MPP izvozu: Valuta, Kurs, D_duguje / D_potrazuje)
        if s.valuta is not None:
            _sub(el, 'Valuta', s.valuta)
            _sub(el, 'Kurs', mpp_kurs(s.kurs))
            _sub(el, 'D_x0020_duguje', f'{s.d_duguje:.4f}' if s.d_duguje else None)
            _sub(el, 'D_x0020_potrazuje', f'{s.d_potrazuje:.4f}' if s.d_potrazuje else None)
    return root


def mpp_kurs(k):
    """Kurs sa najmanje 4 i najviše 6 decimala: 117.5367, 0.321675 (HUF/JPY za 1 jedinicu)."""
    if k is None:
        return None
    s = f'{k:.6f}'
    while s.endswith('0') and len(s.split('.')[1]) > 4:
        s = s[:-1]
    return s


def write_xml(nalog, path):
    root = build_xml(nalog)
    ET.indent(root, space='  ')
    ET.ElementTree(root).write(path, encoding='utf-8', xml_declaration=True)
