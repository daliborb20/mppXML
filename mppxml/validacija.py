from decimal import Decimal

from .excel import is_empty, kljuc, norm_konto, parse_amount, parse_date, parse_kurs, parse_valuta, tekst
from .model import GRESKA, UPOZORENJE, Nalog, Poruka, Stavka

MAX_DOKUMENT = 50
MAX_OPIS = 1000
MAX_NAPOMENA = 200
MAX_SPOLJNI_BROJ = 50


class PartnerIndex:
    """Pronalazi partnera po šifri dosijea, PIB-u, matičnom broju / JMBG-u ili nazivu (tim redom).

    Šifra dosijea je prva jer po njoj MPP pri uvozu povezuje partnera iz XML-a sa partnerom u bazi.
    """

    def __init__(self, partneri):
        self._sifra, self._pib, self._mb, self._naziv = {}, {}, {}, {}
        for p in partneri:
            for index, value in ((self._sifra, p.sifra), (self._pib, p.pib), (self._mb, p.maticni_broj),
                                 (self._naziv, p.naziv)):
                if not is_empty(value):
                    index.setdefault(kljuc(value), []).append(p)

    def find(self, value):
        """Vraća listu pogodaka: prazna = nema ga, više od jednog = nejasno."""
        k = kljuc(tekst(value))
        for index in (self._sifra, self._pib, self._mb, self._naziv):
            if k in index:
                return index[k]
        # matični broj (8 cifara) ili JMBG (13) upisan u ćeliju formatiranu kao broj gubi početnu nulu
        if not isinstance(value, str) and k.isdigit():
            for duzina in (8, 13):
                if len(k) < duzina and k.zfill(duzina) in self._mb:
                    return self._mb[k.zfill(duzina)]
        return []


def devizni_podaci(r, broj, duguje, potrazuje, greska, poruke):
    """Valuta, kurs i devizni iznos za red na deviznom kontu; (None, None, None) ako nisu upisani."""
    vrednosti = {}
    for naziv, polje, parse in (('valuta', r.valuta, parse_valuta), ('kurs', r.kurs, parse_kurs),
                                ('devizni iznos', r.devizni_iznos, parse_amount)):
        try:
            vrednosti[naziv] = parse(polje)
        except ValueError as e:
            greska(f'{naziv}: {e}')
            return None, None, None
    valuta, kurs, d_iznos = vrednosti['valuta'], vrednosti['kurs'], vrednosti['devizni iznos']
    if valuta is None and kurs is None and d_iznos is None:
        poruke.append(Poruka(UPOZORENJE, f"konto '{broj}' je devizni, a valuta, kurs i devizni iznos nisu upisani; "
                                         'prenosi se samo iznos u dinarima', r.broj))
        return None, None, None
    if valuta is None or kurs is None or d_iznos is None:
        greska(f"konto '{broj}' je devizni: upišite i valutu, i kurs, i devizni iznos")
        return None, None, None
    if duguje and potrazuje:
        greska(f"konto '{broj}' je devizni: devizni iznos se upisuje samo uz duguje ili samo uz potražuje")
        return None, None, None
    dinarski = duguje or potrazuje or Decimal(0)
    preracun = (d_iznos * kurs).quantize(Decimal('0.01'))
    if abs(preracun - dinarski) > Decimal('0.05'):
        poruke.append(Poruka(UPOZORENJE, f'devizni iznos × kurs = {preracun}, a iznos u dinarima je {dinarski}', r.broj))
    return valuta, kurs, d_iznos


def napravi_nalog(redovi, konta, partneri, sifra_preduzeca, tip, napomena, plan=None):
    """Od redova iz XLSX-a pravi nalog. Vraća (nalog, poruke); XML se sme pisati samo ako nema grešaka."""
    poruke = []
    stavke = []
    index = partneri if isinstance(partneri, PartnerIndex) else PartnerIndex(partneri)

    for r in redovi:
        greske = []

        def greska(t):
            greske.append(Poruka(GRESKA, t, r.broj))

        def iznos(x, naziv):
            try:
                return parse_amount(x)
            except ValueError as e:
                greska(f'{naziv}: {e}')
                return None

        def datum(x, naziv):
            try:
                return parse_date(x)
            except ValueError as e:
                greska(f'{naziv}: {e}')
                return None

        duguje = iznos(r.duguje, 'duguje')
        potrazuje = iznos(r.potrazuje, 'potražuje')
        ima_iznos = bool(duguje) or bool(potrazuje)

        broj = norm_konto(r.konto)
        konto = konta.get(broj)
        hint = ''
        if broj and not isinstance(r.konto, str) and ('0' + broj) in konta:
            hint = (f" — postoji konto '0{broj}'; ćelija je verovatno broj pa je izgubljena početna nula "
                    '(formatirajte kolonu kao tekst)')
        if not broj:
            if not ima_iznos and not greske:
                poruke.append(Poruka(UPOZORENJE, 'red bez konta i iznosa je preskočen', r.broj))
                continue
            greska('konto nije upisan')
        elif konto is None:
            greska(f"konto '{broj}' ne postoji u izabranom kontnom planu{hint}")
        elif not konto.dozvoljeno_knjizenje:
            greska(f"na konto '{broj}' nije dozvoljeno knjiženje (sintetički konto){hint}")

        if not ima_iznos and not greske:
            poruke.append(Poruka(UPOZORENJE, 'red bez iznosa je preskočen', r.broj))
            continue

        d_prom = datum(r.datum, 'datum promene')
        if d_prom is None and is_empty(r.datum):
            greska('datum promene nije upisan')
        rok = datum(r.rok_placanja, 'rok plaćanja')
        dpo = datum(r.datum_dpo, 'datum nastanka dpo')

        partner = None
        if not is_empty(r.partner):
            nadjeni = index.find(r.partner)
            if not nadjeni:
                greska(f"poslovni partner '{tekst(r.partner)}' nije pronađen kod ovog preduzeća "
                       '(traži se po šifri dosijea, PIB-u, matičnom broju / JMBG-u ili nazivu)')
            elif len(nadjeni) > 1:
                sifre = ', '.join(f"'{p.sifra}'" for p in nadjeni)
                greska(f"poslovni partner '{tekst(r.partner)}' nije jednoznačan; upišite šifru partnera: {sifre}")
            elif is_empty(nadjeni[0].sifra):
                greska(f"poslovni partner '{nadjeni[0].naziv}' nema šifru dosijea u MPP-u, "
                       'a MPP pri uvozu partnera traži po šifri; upišite je u MPP-u')
            else:
                partner = nadjeni[0]
                if partner.pasivan:
                    poruke.append(Poruka(UPOZORENJE, f"poslovni partner '{partner.naziv}' je pasivan", r.broj))

        dokument = tekst(r.dokument)
        if konto is not None and konto.po_dokumentu and (is_empty(r.partner) or not dokument):
            nedostaje = ' i '.join(n for n, prazno in (('poslovni partner', is_empty(r.partner)),
                                                     ('dokument', not dokument)) if prazno)
            poruke.append(Poruka(UPOZORENJE, f"konto '{broj}' se zatvara po dokumentu, a nije upisan {nedostaje}; "
                                             'stavka se neće moći zatvoriti', r.broj))
        if len(dokument) > MAX_DOKUMENT:
            greska(f'dokument ima {len(dokument)} znakova, MPP prima najviše {MAX_DOKUMENT}')
        opis = tekst(r.opis)
        if len(opis) > MAX_OPIS:
            greska(f'opis ima {len(opis)} znakova, MPP prima najviše {MAX_OPIS}')

        # devizni konto: valuta, kurs i iznos u valuti (za ostala konta se ove kolone ne prenose)
        valuta = kurs = d_iznos = None
        if konto is not None and konto.devizni:
            valuta, kurs, d_iznos = devizni_podaci(r, broj, duguje, potrazuje, greska, poruke)

        if greske:
            poruke.extend(greske)
            continue
        stavke.append(Stavka(rb=len(stavke) + 1, red=r.broj, konto=konto, datum_promene=d_prom,
                             duguje=duguje or None, potrazuje=potrazuje or None, partner=partner,
                             dokument=dokument, opis=opis, rok_placanja=rok, datum_dpo=dpo,
                             valuta=valuta, kurs=kurs,
                             d_duguje=d_iznos if d_iznos is not None and duguje else None,
                             d_potrazuje=d_iznos if d_iznos is not None and not duguje else None))

    if not stavke:
        if not any(p.nivo == GRESKA for p in poruke):
            poruke.append(Poruka(GRESKA, 'u XLSX-u nema nijedne stavke sa iznosom'))
        return None, poruke

    napomena = (napomena or '').strip() or 'Generisano iz XLSX'
    spoljni_broj = napomena
    if len(napomena) > MAX_NAPOMENA:
        poruke.append(Poruka(UPOZORENJE, f'napomena je skraćena na {MAX_NAPOMENA} znakova'))
        napomena = napomena[:MAX_NAPOMENA]
    if len(spoljni_broj) > MAX_SPOLJNI_BROJ:
        poruke.append(Poruka(UPOZORENJE, f'spoljni broj je skraćen na {MAX_SPOLJNI_BROJ} znakova'))
        spoljni_broj = spoljni_broj[:MAX_SPOLJNI_BROJ]

    nalog = Nalog(sifra_preduzeca=sifra_preduzeca, tip=tip, datum=stavke[0].datum_promene,
                  napomena=napomena, spoljni_broj=spoljni_broj, stavke=stavke)

    if plan is not None:
        van = [s.red for s in stavke if not plan.vazi_na(s.datum_promene)]
        if van:
            poruke.append(Poruka(UPOZORENJE, f"datum promene je van perioda kontnog plana '{plan.naziv}' "
                                             f'({len(van)} stavki, prva u redu {van[0]})'))
    if nalog.razlika != Decimal(0) and not ima_gresaka(poruke):
        poruke.append(Poruka(UPOZORENJE, f'nalog nije u ravnoteži: duguje {nalog.ukupno_duguje}, '
                                         f'potražuje {nalog.ukupno_potrazuje}, razlika {nalog.razlika}'))
    return nalog, poruke


def ima_gresaka(poruke):
    return any(p.nivo == GRESKA for p in poruke)
