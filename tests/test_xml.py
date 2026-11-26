import os
import tempfile
import unittest
import xml.etree.ElementTree as ET
from datetime import date
from decimal import Decimal

from mppxml.model import Konto, Nalog, Partner, Stavka, TipNaloga
from mppxml.xml_writer import build_xml, mpp_datum, mpp_kurs, write_xml

# Redosled elemenata iz naloga izvezenog iz MPP-a (Uvoz i izvoz / Dokumenti / Izvoz dokumenata).
MPP_IZVOZ = {
    'Tip_naloga_za_knjiženje': ['fk_nk_tip_naloga_za_knjizenje_id', 'Naziv', 'Skraćeni_x0020_naziv'],
    'Poslovni_partneri': ['pp_poslovni_partner_id', 'Šifra_x0020_dosijea', 'Naziv', 'Adresa', 'Mesto', 'Država',
                          'E-mail', 'Pib', 'Pdv_x0020_obveznik', 'Identifikacioni_x0020_broj', 'Tip_x0020_partnera',
                          'Status', 'Poštanski_x0020_broj'],
    'Konto': ['fk_kp_konto_id', 'Broj', 'Naziv', 'Dozvoljeno_x0020_knjiženje', 'Devizni'],
    'Nalog_za_knjiženje': ['Šifra_x0020_preduzeca', 'fk_nk_nalog_za_knjizenje_id', 'Status', 'tip_x0020_id', 'Tip',
                           'Broj', 'Org_x0020_broj', 'Datum', 'Napomena', 'Spoljni_x0020_broj'],
    'stavka duguje': ['fk_nk_stavka_naloga_za_knjizenje_id', 'fk_nk_nalog_za_knjizenje_id', 'fk_kp_konto_id',
                      'pp_poslovni_partner_id', 'Redni_x0020_broj', 'Datum_x0020_promene',
                      'Datum_x0020_nastanka_x0020_dpo', 'Rok_x0020_plaćanja', 'Broj_x0020_dokumenta', 'Duguje',
                      'Opis', 'Subanalitika'],
    'stavka potražuje': ['fk_nk_stavka_naloga_za_knjizenje_id', 'fk_nk_nalog_za_knjizenje_id', 'fk_kp_konto_id',
                         'pp_poslovni_partner_id', 'Redni_x0020_broj', 'Datum_x0020_promene', 'Broj_x0020_dokumenta',
                         'Potrazuje', 'Opis', 'Subanalitika'],
}


def primer():
    partner = Partner(2232, 'Partner d.o.o.', 'PARTNER DOO', pib='100000001', maticni_broj='20000001',
                      adresa='Ulica 1', mesto='Mesto', drzava='Srbija', e_mail='', postanski_broj='11000',
                      pdv_obveznik=1, tip_partnera=0)
    k1 = Konto(39167, '2040', 'Потраживања од купаца', True, False)
    k2 = Konto(40968, '6142', 'Приходи од вршења услуга', True, False)
    d = date(2026, 9, 8)
    return Nalog('PRIMER DOO', TipNaloga(4, 'Izlazni računi', 'IR'), d, 'Napomena', 'Rč 37/26', stavke=[
        Stavka(1, 2, k1, d, duguje=Decimal('140845.20'), partner=partner, dokument='Rč 37/26 {37}',
               opis='kupci u zemlji', rok_placanja=d, datum_dpo=d),
        Stavka(2, 3, k2, d, potrazuje=Decimal('140845.20'), partner=partner, dokument='Rč 37/26 {37}', opis='prihod'),
    ])


class XmlTest(unittest.TestCase):
    def test_struktura_je_ista_kao_u_mpp_izvozu(self):
        root = build_xml(primer())
        self.assertEqual(root.tag, 'Dokumenti')
        self.assertEqual([el.tag for el in root],
                         ['Tip_naloga_za_knjiženje', 'Poslovni_partneri', 'Konto', 'Konto', 'Nalog_za_knjiženje',
                          'Stavka_naloga_za_knjizenje', 'Stavka_naloga_za_knjizenje'])
        for tag in ('Tip_naloga_za_knjiženje', 'Poslovni_partneri', 'Konto', 'Nalog_za_knjiženje'):
            self.assertEqual([c.tag for c in root.find(tag)], MPP_IZVOZ[tag], tag)
        duguje, potrazuje = root.findall('Stavka_naloga_za_knjizenje')
        self.assertEqual([c.tag for c in duguje], MPP_IZVOZ['stavka duguje'])
        self.assertEqual([c.tag for c in potrazuje], MPP_IZVOZ['stavka potražuje'])

    def test_vrednosti(self):
        root = build_xml(primer())
        stavka = root.find('Stavka_naloga_za_knjizenje')
        self.assertEqual(stavka.findtext('Duguje'), '140845.2000')
        self.assertEqual(stavka.findtext('Datum_x0020_promene'), '2026-09-08T00:00:00+02:00')
        self.assertIsNone(stavka.find('Subanalitika').text)
        partner = root.find('Poslovni_partneri')
        self.assertEqual(partner.findtext('Šifra_x0020_dosijea'), 'Partner d.o.o.')
        self.assertEqual(partner.findtext('Tip_x0020_partnera'), 'PravnoLiceKojeSeNeFinansiraIzBudzeta')
        self.assertEqual(partner.findtext('Status'), 'Aktivan')
        self.assertIsNone(partner.find('E-mail').text)
        nalog = root.find('Nalog_za_knjiženje')
        self.assertEqual(nalog.findtext('tip_x0020_id'), '4')
        self.assertEqual(nalog.findtext('Tip'), 'Izlazni računi')
        self.assertEqual(nalog.findtext('Broj'), '<900000>')
        ids = [s.findtext('fk_nk_nalog_za_knjizenje_id') for s in root.findall('Stavka_naloga_za_knjizenje')]
        self.assertEqual(ids, [nalog.findtext('fk_nk_nalog_za_knjizenje_id')] * 2)

    def test_id_jevi_su_lokalni_i_povezuju_stavke_sa_partnerom_i_kontom(self):
        # MPP ID-jeve iz fajla ne upisuje: partnera traži po šifri dosijea, konto po broju (kao inc/mpp_xml.php)
        nalog = primer()
        drugi = Partner(17, '0202990000000', 'Fizičko lice', maticni_broj='0202990000000', tip_partnera=5)
        nalog.stavke.append(Stavka(3, 4, nalog.stavke[0].konto, nalog.datum, duguje=Decimal('1'), partner=drugi))
        root = build_xml(nalog)
        partneri = {p.findtext('Šifra_x0020_dosijea'): p.findtext('pp_poslovni_partner_id')
                    for p in root.findall('Poslovni_partneri')}
        konta = {k.findtext('Broj'): k.findtext('fk_kp_konto_id') for k in root.findall('Konto')}
        self.assertEqual(partneri, {'Partner d.o.o.': '800001', '0202990000000': '800002'})
        self.assertEqual(konta, {'2040': '700001', '6142': '700002'})
        veze = [(s.findtext('fk_kp_konto_id'), s.findtext('pp_poslovni_partner_id'))
                for s in root.findall('Stavka_naloga_za_knjizenje')]
        self.assertEqual(veze, [('700001', '800001'), ('700002', '800001'), ('700001', '800002')])

    def test_stavka_bez_partnera_tip_i_status_partnera(self):
        nalog = primer()
        nalog.stavke[0].partner = None
        nalog.stavke[1].partner = Partner(5, 'FL', 'Fizičko lice', tip_partnera=5, pasivan=True)
        root = build_xml(nalog)
        prva, druga = root.findall('Stavka_naloga_za_knjizenje')
        self.assertIsNone(prva.find('pp_poslovni_partner_id'))
        self.assertEqual(druga.findtext('pp_poslovni_partner_id'), '800001')
        partner = root.find('Poslovni_partneri')
        self.assertEqual(partner.findtext('Tip_x0020_partnera'), 'FizickoLice')
        self.assertEqual(partner.findtext('Status'), 'Pasivan')

    def test_nepoznat_tip_partnera_se_izostavlja(self):
        nalog = primer()
        nalog.stavke[1].partner = nalog.stavke[0].partner = Partner(5, 'X', 'X', tip_partnera=-1)
        self.assertIsNone(build_xml(nalog).find('Poslovni_partneri').find('Tip_x0020_partnera'))

    def test_devizna_stavka_kao_u_mpp_izvozu(self):
        # MPP izvoz (konto 463021, devizni): ... Potrazuje, Opis, Subanalitika, Valuta, Kurs, D_x0020_potrazuje
        nalog = primer()
        nalog.stavke[1].konto = Konto(40136, '463021', 'Obaveze za dnevnice - u devizama', True, True)
        nalog.stavke[1].partner = None
        nalog.stavke[1].valuta, nalog.stavke[1].kurs, nalog.stavke[1].d_potrazuje = 978, Decimal('117.5367'), Decimal('200')
        root = build_xml(nalog)
        dug, pot = root.findall('Stavka_naloga_za_knjizenje')
        self.assertEqual([c.tag for c in pot][-6:], ['Potrazuje', 'Opis', 'Subanalitika', 'Valuta', 'Kurs', 'D_x0020_potrazuje'])
        self.assertEqual((pot.findtext('Valuta'), pot.findtext('Kurs'), pot.findtext('D_x0020_potrazuje')),
                         ('978', '117.5367', '200.0000'))
        self.assertIsNone(dug.find('Valuta'))   # dinarski konto: bez deviznih polja
        self.assertEqual([c.tag for c in dug], MPP_IZVOZ['stavka duguje'])

    def test_mpp_kurs(self):
        self.assertEqual(mpp_kurs(Decimal('117.536700')), '117.5367')
        self.assertEqual(mpp_kurs(Decimal('0.321675')), '0.321675')
        self.assertEqual(mpp_kurs(Decimal('100')), '100.0000')

    def test_mpp_datum_letnje_i_zimsko_vreme(self):
        self.assertEqual(mpp_datum(date(2026, 1, 15)), '2026-01-15T00:00:00+01:00')
        self.assertEqual(mpp_datum(date(2026, 3, 29)), '2026-03-29T00:00:00+01:00')  # sat se pomera u 02:00
        self.assertEqual(mpp_datum(date(2026, 3, 30)), '2026-03-30T00:00:00+02:00')
        self.assertEqual(mpp_datum(date(2026, 10, 25)), '2026-10-25T00:00:00+02:00')  # sat se vraća u 03:00
        self.assertEqual(mpp_datum(date(2026, 10, 26)), '2026-10-26T00:00:00+01:00')
        self.assertEqual(mpp_datum(date(2025, 10, 15)), '2025-10-15T00:00:00+02:00')

    def test_write_xml_je_utf8_i_cita_se_nazad(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = os.path.join(tmp, 'nalog.xml')
            write_xml(primer(), path)
            with open(path, encoding='utf-8') as f:
                self.assertTrue(f.readline().startswith("<?xml version='1.0' encoding='utf-8'?>"))
            root = ET.parse(path).getroot()
        self.assertEqual(root.find('Konto').findtext('Naziv'), 'Потраживања од купаца')
        self.assertEqual(root.find('Nalog_za_knjiženje').findtext('Šifra_x0020_preduzeca'), 'PRIMER DOO')


if __name__ == '__main__':
    unittest.main()
