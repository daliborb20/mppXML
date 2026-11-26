import unittest
from datetime import date
from decimal import Decimal

from mppxml.model import GRESKA, UPOZORENJE, Konto, KontniPlan, Partner, Red, TipNaloga
from mppxml.validacija import ima_gresaka, napravi_nalog

TIP = TipNaloga(4, 'Izlazni računi', 'IR')
KONTA = {
    '2040': Konto(39167, '2040', 'Kupci u zemlji', True, False),
    '6142': Konto(40968, '6142', 'Prihodi od usluga', True, False),
    '0272': Konto(1, '0272', 'Ulaganja', True, False),
    '20': Konto(2, '20', 'Sintetika', False, False),
    '2050': Konto(3, '2050', 'Kupci u inostranstvu', True, True),
}
PREDUZETNIK = Partner(2232, 'Primer PR', 'PETAR PETROVIĆ PREDUZETNIK PRIMER PR', pib='100000009', maticni_broj='60000001')
PARTNERI = [
    PREDUZETNIK,
    Partner(1, 'A1', 'Dupli naziv', pib='100000001'),
    Partner(2, 'A2', 'Dupli naziv', pib='100000002'),
    Partner(3, 'STARI', 'Stari partner', pib='100000003', pasivan=True),
]
PLAN = KontniPlan(12, 'Plan 2026', date(2026, 1, 1), date(2026, 12, 31))


def red(broj, konto, duguje=None, potrazuje=None, partner=None, datum='08.09.2026', dokument='R1', opis='x', **kw):
    return Red(broj=broj, konto=konto, duguje=duguje, potrazuje=potrazuje, partner=partner, datum=datum,
               dokument=dokument, opis=opis, **kw)


def napravi(redovi, **kw):
    return napravi_nalog(redovi, KONTA, PARTNERI, 'PRIMER DOO', TIP, kw.pop('napomena', 'n'), **kw)


def tekstovi(poruke, nivo):
    return [p.tekst for p in poruke if p.nivo == nivo]


class NapraviNalogTest(unittest.TestCase):
    def test_ispravan_nalog(self):
        nalog, poruke = napravi([red(2, '2040', duguje=140845.2, partner='100000009'),
                                 red(3, 6142, potrazuje='140.845,20', partner='primer pr')], plan=PLAN)
        self.assertEqual(poruke, [])
        self.assertEqual(nalog.datum, date(2026, 9, 8))
        self.assertEqual([s.rb for s in nalog.stavke], [1, 2])
        self.assertEqual(nalog.stavke[0].konto.id, 39167)
        self.assertEqual(nalog.stavke[0].duguje, Decimal('140845.20'))
        self.assertIsNone(nalog.stavke[0].potrazuje)
        self.assertIs(nalog.stavke[0].partner, PREDUZETNIK)
        self.assertIs(nalog.stavke[1].partner, PREDUZETNIK)
        self.assertEqual(nalog.razlika, 0)

    def test_partner_se_nalazi_po_pibu_maticnom_sifri_i_nazivu(self):
        for vrednost in ('100000009', 100000009, 100000009.0, '60000001', 'PRIMER PR',
                         'Petar Petrovic preduzetnik  primer pr'):
            nalog, poruke = napravi([red(2, '2040', duguje=1, partner=vrednost)])
            self.assertFalse(ima_gresaka(poruke), vrednost)
            self.assertIs(nalog.stavke[0].partner, PREDUZETNIK)

    def test_sifra_dosijea_ima_prednost_i_vraca_se_izgubljena_nula(self):
        jmbg = Partner(10, '0101990000000', 'Fizičko lice', maticni_broj='0101990000000', tip_partnera=5)
        firma = Partner(11, 'Firma', 'Firma doo', pib='100000011', maticni_broj='07851804')
        po_sifri = Partner(12, '100000011', 'Partner kome je šifra isto što i tuđi PIB')
        partneri = PARTNERI + [jmbg, firma, po_sifri]
        for vrednost, ocekivan in (('100000011', po_sifri), (7851804, firma), (101990000000, jmbg),
                                   ('0101990000000', jmbg)):
            nalog, poruke = napravi_nalog([red(2, '2040', duguje=1, partner=vrednost)], KONTA, partneri,
                                          'PRIMER DOO', TIP, 'n')
            self.assertFalse(ima_gresaka(poruke), vrednost)
            self.assertIs(nalog.stavke[0].partner, ocekivan, vrednost)
        # tekst '7851804' je svesno upisan bez nule: ne dopunjava se
        _, poruke = napravi_nalog([red(2, '2040', duguje=1, partner='7851804')], KONTA, partneri, 'X', TIP, 'n')
        self.assertIn('nije pronađen', tekstovi(poruke, GRESKA)[0])

    def test_konto_koji_se_zatvara_po_dokumentu_bez_partnera_je_upozorenje(self):
        konta = dict(KONTA, **{'4350': Konto(9, '4350', 'Dobavljači u zemlji', True, False, po_dokumentu=True)})
        nalog, poruke = napravi_nalog([red(2, '4350', potrazuje=10, dokument=''), red(3, '4350', duguje=10, partner='PRIMER PR')],
                                      konta, PARTNERI, 'X', TIP, 'n')
        self.assertFalse(ima_gresaka(poruke))
        self.assertEqual(len(nalog.stavke), 2)
        upozorenja = tekstovi(poruke, UPOZORENJE)
        self.assertEqual(len(upozorenja), 1)
        self.assertIn('nije upisan poslovni partner i dokument', upozorenja[0])

    def test_partner_bez_sifre_dosijea_je_greska(self):
        partneri = [Partner(20, '', 'Bez šifre', pib='100000020')]
        _, poruke = napravi_nalog([red(2, '2040', duguje=1, partner='100000020')], KONTA, partneri, 'X', TIP, 'n')
        self.assertIn('nema šifru dosijea', tekstovi(poruke, GRESKA)[0])

    def test_nepoznat_i_nejednoznacan_partner_su_greske(self):
        _, poruke = napravi([red(2, '2040', duguje=1, partner='Nepostojeći'),
                             red(3, '2040', duguje=1, partner='Dupli naziv')])
        greske = tekstovi(poruke, GRESKA)
        self.assertEqual(len(greske), 2)
        self.assertIn('nije pronađen', greske[0])
        self.assertIn("'A1', 'A2'", greske[1])

    def test_pasivan_partner_je_upozorenje(self):
        nalog, poruke = napravi([red(2, '2040', duguje=1, potrazuje=1, partner='STARI')])
        self.assertFalse(ima_gresaka(poruke))
        self.assertIn('pasivan', tekstovi(poruke, UPOZORENJE)[0])

    def test_greske_po_redu(self):
        _, poruke = napravi([
            red(2, '9999', duguje=1),
            red(3, '20', duguje=1),
            red(4, None, duguje=1),
            red(5, '2040', duguje='abc'),
            red(6, '2040', duguje=1, datum='nije datum'),
            red(7, '2040', duguje=1, datum=None),
            red(8, '2040', duguje=1, dokument='x' * 51),
            red(9, 272, duguje=1),
        ])
        po_redu = {p.red: p.tekst for p in poruke if p.nivo == GRESKA}
        self.assertEqual(sorted(po_redu), [2, 3, 4, 5, 6, 7, 8, 9])
        self.assertIn('ne postoji u izabranom kontnom planu', po_redu[2])
        self.assertIn('nije dozvoljeno knjiženje', po_redu[3])
        self.assertIn('konto nije upisan', po_redu[4])
        self.assertIn('nije iznos', po_redu[5])
        self.assertIn('nije datum', po_redu[6])
        self.assertIn('datum promene nije upisan', po_redu[7])
        self.assertIn('najviše 50', po_redu[8])
        self.assertIn("postoji konto '0272'", po_redu[9])
        self.assertEqual(tekstovi(poruke, UPOZORENJE), [])

    def test_izgubljena_nula_kada_kraci_konto_postoji_kao_sinteticki(self):
        konta = dict(KONTA, **{'272': Konto(9, '272', 'Sintetika', False, False)})
        _, poruke = napravi_nalog([red(2, 272, duguje=1)], konta, PARTNERI, 'X', TIP, 'n')
        self.assertIn("postoji konto '0272'", tekstovi(poruke, GRESKA)[0])

    def test_red_sa_greskom_ne_ulazi_u_nalog(self):
        nalog, poruke = napravi([red(2, '2040', duguje=100), red(3, '9999', potrazuje=100)])
        self.assertTrue(ima_gresaka(poruke))
        self.assertEqual(len(nalog.stavke), 1)

    def test_red_bez_iznosa_se_preskace_uz_upozorenje(self):
        nalog, poruke = napravi([red(2, '2040', duguje=100), red(3, '6142', potrazuje=100),
                                 red(4, '2040', duguje=0), red(5, None, opis='samo komentar')])
        self.assertFalse(ima_gresaka(poruke))
        self.assertEqual(len(nalog.stavke), 2)
        self.assertEqual([p.red for p in poruke], [4, 5])

    def test_neravnoteza_je_upozorenje_sa_razlikom(self):
        nalog, poruke = napravi([red(2, '2040', duguje=100.005), red(3, '6142', potrazuje=100)])
        self.assertFalse(ima_gresaka(poruke))
        self.assertEqual(nalog.razlika, Decimal('0.01'))
        self.assertIn('razlika 0.01', tekstovi(poruke, UPOZORENJE)[0])

    def test_devizni_konto_i_datum_van_plana_su_upozorenja(self):
        nalog, poruke = napravi([red(2, '2050', duguje=1, potrazuje=1, datum='31.12.2025')], plan=PLAN)
        self.assertFalse(ima_gresaka(poruke))
        upozorenja = tekstovi(poruke, UPOZORENJE)
        self.assertIn('devizni', upozorenja[0])
        self.assertIn('van perioda kontnog plana', upozorenja[1])

    def test_devizni_konto_sa_valutom_kursom_i_iznosom(self):
        # kao u MPP izvozu: 200 EUR po kursu 117,5367 = 23.507,34 RSD na potražnoj strani
        nalog, poruke = napravi([
            red(2, '6142', duguje='23507,34'),
            red(3, '2050', potrazuje='23507,34', valuta='EUR', kurs='117,5367', devizni_iznos='200'),
        ])
        self.assertFalse(ima_gresaka(poruke))
        self.assertEqual(tekstovi(poruke, UPOZORENJE), [])
        s = nalog.stavke[1]
        self.assertEqual((s.valuta, s.kurs, s.d_potrazuje, s.d_duguje), (978, Decimal('117.5367'), Decimal('200.00'), None))
        self.assertIsNone(nalog.stavke[0].valuta)

    def test_devizni_iznos_na_dugovnoj_strani_i_sifra_valute(self):
        nalog, poruke = napravi([red(2, '2050', duguje=1175.37, valuta=978, kurs=117.5367, devizni_iznos=10),
                                 red(3, '6142', potrazuje=1175.37)])
        self.assertFalse(ima_gresaka(poruke))
        self.assertEqual((nalog.stavke[0].valuta, nalog.stavke[0].d_duguje, nalog.stavke[0].d_potrazuje),
                         (978, Decimal('10.00'), None))

    def test_devizne_kolone_se_ne_prenose_za_dinarski_konto(self):
        nalog, poruke = napravi([red(2, '6142', duguje=100, valuta='EUR', kurs='117', devizni_iznos='1'),
                                 red(3, '2040', potrazuje=100)])
        self.assertFalse(ima_gresaka(poruke))
        self.assertIsNone(nalog.stavke[0].valuta)

    def test_nepotpuni_ili_neispravni_devizni_podaci_su_greska(self):
        _, poruke = napravi([red(2, '2050', potrazuje=100, valuta='EUR', devizni_iznos='1')])
        self.assertIn('upišite i valutu, i kurs, i devizni iznos', tekstovi(poruke, GRESKA)[0])
        _, poruke = napravi([red(2, '2050', potrazuje=100, valuta='XYZ', kurs='1', devizni_iznos='1')])
        self.assertIn('nije poznata valuta', tekstovi(poruke, GRESKA)[0])
        _, poruke = napravi([red(2, '2050', potrazuje=100, valuta='EUR', kurs='0', devizni_iznos='1')])
        self.assertIn('nije ispravan kurs', tekstovi(poruke, GRESKA)[0])

    def test_devizni_iznos_puta_kurs_razlicit_od_dinarskog_je_upozorenje(self):
        _, poruke = napravi([red(2, '2050', potrazuje=100, valuta='EUR', kurs='117', devizni_iznos='1'),
                             red(3, '6142', duguje=100)])
        self.assertFalse(ima_gresaka(poruke))
        self.assertIn('devizni iznos × kurs = 117.00', tekstovi(poruke, UPOZORENJE)[0])

    def test_nema_stavki(self):
        nalog, poruke = napravi([red(2, '2040')])
        self.assertIsNone(nalog)
        self.assertTrue(ima_gresaka(poruke))

    def test_spoljni_broj_se_skracuje(self):
        nalog, poruke = napravi([red(2, '2040', duguje=1, potrazuje=1)], napomena='n' * 60)
        self.assertEqual(len(nalog.napomena), 60)
        self.assertEqual(len(nalog.spoljni_broj), 50)
        self.assertEqual(len(tekstovi(poruke, UPOZORENJE)), 1)

    def test_storno_i_oba_iznosa(self):
        nalog, poruke = napravi([red(2, '2040', duguje=-50, potrazuje=-50)])
        self.assertEqual(poruke, [])
        self.assertEqual(nalog.stavke[0].duguje, Decimal('-50.00'))
        self.assertEqual(nalog.stavke[0].potrazuje, Decimal('-50.00'))


if __name__ == '__main__':
    unittest.main()
