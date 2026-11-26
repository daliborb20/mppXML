from dataclasses import dataclass, field
from datetime import date
from decimal import Decimal
from typing import Optional

GRESKA = 'GREŠKA'
UPOZORENJE = 'UPOZORENJE'


@dataclass(frozen=True)
class Preduzece:
    id: int
    sifra: str
    naziv: str


@dataclass(frozen=True)
class KontniPlan:
    id: int
    naziv: str
    vazi_od: Optional[date]
    vazi_do: Optional[date]

    def vazi_na(self, d):
        return (self.vazi_od is None or self.vazi_od <= d) and (self.vazi_do is None or d <= self.vazi_do)


@dataclass(frozen=True)
class TipNaloga:
    id: int
    naziv: str
    skraceni_naziv: str


@dataclass(frozen=True)
class Konto:
    id: int
    broj: str
    naziv: str
    dozvoljeno_knjizenje: bool
    devizni: bool
    po_dokumentu: bool = False  # zatvaranje po dokumentu (kupci, dobavljači): treba partner i broj dokumenta


@dataclass(frozen=True)
class Partner:
    id: int
    sifra: str
    naziv: str
    pib: str = ''
    maticni_broj: str = ''
    adresa: Optional[str] = None
    mesto: Optional[str] = None
    drzava: Optional[str] = None
    e_mail: Optional[str] = None
    postanski_broj: Optional[str] = None
    pdv_obveznik: Optional[int] = None
    tip_partnera: Optional[int] = None
    pasivan: bool = False


@dataclass
class Red:
    """Jedan red iz XLSX-a, vrednosti onakve kakve su u ćelijama."""
    broj: int  # broj reda u Excelu
    konto: object = None
    duguje: object = None
    potrazuje: object = None
    partner: object = None
    dokument: object = None
    datum: object = None
    opis: object = None
    rok_placanja: object = None
    datum_dpo: object = None
    valuta: object = None          # šifra valute (978) ili oznaka (EUR)
    kurs: object = None
    devizni_iznos: object = None


@dataclass
class Stavka:
    rb: int
    red: int
    konto: Konto
    datum_promene: date
    duguje: Optional[Decimal] = None
    potrazuje: Optional[Decimal] = None
    partner: Optional[Partner] = None
    dokument: str = ''
    opis: str = ''
    rok_placanja: Optional[date] = None
    datum_dpo: Optional[date] = None
    # samo za devizni konto: numerička šifra valute (ISO 4217), kurs i iznos u valuti
    valuta: Optional[int] = None
    kurs: Optional[Decimal] = None
    d_duguje: Optional[Decimal] = None
    d_potrazuje: Optional[Decimal] = None


@dataclass
class Nalog:
    sifra_preduzeca: str
    tip: TipNaloga
    datum: date
    napomena: str
    spoljni_broj: str
    stavke: list = field(default_factory=list)

    @property
    def ukupno_duguje(self):
        return sum((s.duguje or Decimal(0) for s in self.stavke), Decimal(0))

    @property
    def ukupno_potrazuje(self):
        return sum((s.potrazuje or Decimal(0) for s in self.stavke), Decimal(0))

    @property
    def razlika(self):
        return self.ukupno_duguje - self.ukupno_potrazuje


@dataclass(frozen=True)
class Poruka:
    nivo: str
    tekst: str
    red: Optional[int] = None

    def __str__(self):
        gde = f'red {self.red}: ' if self.red else ''
        return f'{self.nivo} — {gde}{self.tekst}'
