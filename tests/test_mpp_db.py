import unittest
from datetime import date

from mppxml.model import KontniPlan
from mppxml.mpp_db import connection_string, predlozi_plan, server_target

P2025 = KontniPlan(8, 'Kontni plan za 2025. godinu', date(2025, 1, 1), date(2025, 12, 31))
P2026 = KontniPlan(11, 'Kontni plan za 2026. godinu', date(2026, 1, 1), date(2026, 12, 31))
P2026_TP = KontniPlan(12, 'Plan preduzeća 2026', date(2026, 1, 1), date(2026, 12, 31))
PLANOVI = [P2026_TP, P2026, P2025]


class KonekcijaTest(unittest.TestCase):
    def test_server_target(self):
        self.assertEqual(server_target('localhost', 'PSIT2005', '1433'), 'localhost\\PSIT2005')
        self.assertEqual(server_target('GTRS24MPP', '', '1433'), 'GTRS24MPP,1433')
        self.assertEqual(server_target(' srv ', '', ''), 'srv')

    def test_connection_string(self):
        cs = connection_string('ODBC Driver 18 for SQL Server', 'srv', 'mAS2')
        self.assertEqual(cs, 'DRIVER={ODBC Driver 18 for SQL Server};SERVER=srv;DATABASE=mAS2;'
                             'Trusted_Connection=Yes;Encrypt=No;TrustServerCertificate=Yes;')
        cs = connection_string('SQL Server', 'srv', 'mAS2', windows_auth=False, username='sa', password='a;b}c')
        self.assertEqual(cs, 'DRIVER={SQL Server};SERVER=srv;DATABASE=mAS2;UID=sa;PWD={a;b}}c};')


class PredloziPlanTest(unittest.TestCase):
    def test_prednost_ima_plan_vezan_za_preduzece(self):
        self.assertIs(predlozi_plan(PLANOVI, {12}, {11, 12}, date(2026, 9, 8)), P2026_TP)

    def test_inace_plan_u_kojem_preduzece_ima_najvise_naloga(self):
        self.assertIs(predlozi_plan(PLANOVI, set(), [8, 11, 12], date(2026, 9, 8)), P2026)
        self.assertIs(predlozi_plan(PLANOVI, set(), [12, 11], date(2026, 9, 8)), P2026_TP)
        self.assertIs(predlozi_plan(PLANOVI, {12}, [8], date(2025, 3, 1)), P2025)

    def test_bez_plana_koji_vazi_nema_predloga(self):
        self.assertIsNone(predlozi_plan(PLANOVI, {12}, [11], date(2024, 1, 1)))
        self.assertIsNone(predlozi_plan(PLANOVI, set(), [], date(2026, 1, 1)))


if __name__ == '__main__':
    unittest.main()
