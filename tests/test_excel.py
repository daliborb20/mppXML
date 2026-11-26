import os
import tempfile
import unittest
from datetime import date, datetime
from decimal import Decimal

from openpyxl import Workbook

from mppxml.excel import (MAIN_REQUIRED, OPTIONAL, find_columns, norm_konto, parse_amount, parse_date, parse_kurs,
                          parse_valuta, ucitaj_xlsx)

TEMPLATE = os.path.join(os.path.dirname(os.path.dirname(__file__)), 'template_knjizenje_sa_kontom.xlsx')


class ParseAmountTest(unittest.TestCase):
    def test_prazno(self):
        for x in (None, '', '   ', float('nan')):
            self.assertIsNone(parse_amount(x))

    def test_broj_iz_excela_se_zaokruzuje_na_pare(self):
        self.assertEqual(parse_amount(413532.9411764706), Decimal('413532.94'))
        self.assertEqual(parse_amount(62029.941176470595), Decimal('62029.94'))
        self.assertEqual(parse_amount(2.675), Decimal('2.68'))
        self.assertEqual(parse_amount(0.1 + 0.2), Decimal('0.30'))
        self.assertEqual(parse_amount(351503), Decimal('351503.00'))

    def test_tekst_u_srpskom_i_engleskom_formatu(self):
        self.assertEqual(parse_amount('1.234,56'), Decimal('1234.56'))
        self.assertEqual(parse_amount('1,234.56'), Decimal('1234.56'))
        self.assertEqual(parse_amount('1234,5'), Decimal('1234.50'))
        self.assertEqual(parse_amount(' 1 234,56 '), Decimal('1234.56'))
        self.assertEqual(parse_amount('-500'), Decimal('-500.00'))

    def test_tekst_koji_nije_iznos_je_greska(self):
        for x in ('abc', '12,3,4x', True):
            with self.assertRaises(ValueError):
                parse_amount(x)


class ParseDateTest(unittest.TestCase):
    def test_formati(self):
        d = date(2026, 9, 8)
        for x in (datetime(2026, 9, 8), d, '08.09.2026', '8.9.2026.', '08/09/2026', '2026-09-08',
                  '2026-09-08 00:00:00', '08.09.26'):
            self.assertEqual(parse_date(x), d, x)

    def test_redni_broj_dana(self):
        self.assertEqual(parse_date(45945), date(2025, 10, 15))

    def test_prazno_i_neispravno(self):
        self.assertIsNone(parse_date(None))
        self.assertIsNone(parse_date('  '))
        for x in ('31.02.2026', 'juče', 5):
            with self.assertRaises(ValueError):
                parse_date(x)


class KontoIKoloneTest(unittest.TestCase):
    def test_norm_konto(self):
        self.assertEqual(norm_konto('0272'), '0272')
        self.assertEqual(norm_konto(4659), '4659')
        self.assertEqual(norm_konto(4659.0), '4659')
        self.assertEqual(norm_konto(' 204-0 '), '2040')
        self.assertEqual(norm_konto(None), '')

    def test_find_columns(self):
        cols = ['Konto', 'DUGUJE', 'Potrazuje', 'Partner', 'dokument', 'Datum', 'opis', 'Rok plaćanja']
        mapping, missing = find_columns(cols, MAIN_REQUIRED, OPTIONAL)
        self.assertEqual(missing, [])
        self.assertEqual(mapping['potražuje'], 'Potrazuje')
        self.assertEqual(mapping['poslovni partner'], 'Partner')
        self.assertEqual(mapping['datum promene'], 'Datum')
        self.assertEqual(mapping['rok plaćanja'], 'Rok plaćanja')
        self.assertNotIn('datum nastanka dpo', mapping)

    def test_devizne_kolone_su_opcione(self):
        cols = list(MAIN_REQUIRED) + ['Valuta', 'Kurs', 'Devizni iznos', 'valuta plaćanja']
        mapping, missing = find_columns(cols, MAIN_REQUIRED, OPTIONAL)
        self.assertEqual(missing, [])
        self.assertEqual((mapping['valuta'], mapping['kurs'], mapping['devizni iznos']), ('Valuta', 'Kurs', 'Devizni iznos'))
        self.assertEqual(mapping['rok plaćanja'], 'valuta plaćanja')   # "valuta plaćanja" ostaje rok, ne valuta

    def test_parse_valuta_i_kurs(self):
        self.assertEqual([parse_valuta(v) for v in (978, '978', 978.0, 'eur', ' RON ', None)], [978, 978, 978, 978, 946, None])
        with self.assertRaises(ValueError):
            parse_valuta('XYZ')
        self.assertEqual(parse_kurs('117,5367'), Decimal('117.5367'))
        self.assertEqual(parse_kurs(0.321675), Decimal('0.321675'))
        self.assertEqual(parse_amount('1 234,56'), Decimal('1234.56'))   # neprelomni razmak iz Excela
        for los in ('0', '-1', 'abc'):
            with self.assertRaises(ValueError):
                parse_kurs(los)

    def test_find_columns_nedostaje(self):
        _, missing = find_columns(['konto', 'duguje'], MAIN_REQUIRED)
        self.assertEqual(missing, ['potražuje', 'poslovni partner', 'dokument', 'datum promene', 'opis'])


class UcitajXlsxTest(unittest.TestCase):
    def test_template(self):
        t = ucitaj_xlsx(TEMPLATE)
        self.assertEqual(t.kolone, MAIN_REQUIRED)
        self.assertEqual(t.nedostaju, [])
        prvi = t.redovi[0]
        self.assertEqual(prvi.broj, 2)
        self.assertEqual(prvi.konto, '0272')
        self.assertEqual(parse_amount(prvi.duguje), Decimal('413532.94'))
        self.assertEqual(parse_date(prvi.datum), date(2025, 10, 15))
        self.assertEqual(prvi.opis, 'Službenost')

    def test_prazni_redovi_se_preskacu_a_broj_reda_ostaje(self):
        wb = Workbook()
        ws = wb.active
        ws.append(MAIN_REQUIRED + [None, None])
        ws.append(['2040', 100, None, '100000009', 'R1', datetime(2026, 1, 5), 'a'])
        ws.append([None] * 7)
        ws.append(['6142', None, 100, None, 'R1', datetime(2026, 1, 5), 'b'])
        with tempfile.TemporaryDirectory() as tmp:
            path = os.path.join(tmp, 't.xlsx')
            wb.save(path)
            t = ucitaj_xlsx(path)
        self.assertEqual(t.kolone, MAIN_REQUIRED)
        self.assertEqual([r.broj for r in t.redovi], [2, 4])
        self.assertEqual(t.redovi[0].partner, '100000009')


if __name__ == '__main__':
    unittest.main()
