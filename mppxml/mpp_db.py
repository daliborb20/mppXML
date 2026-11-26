from .model import Konto, KontniPlan, Partner, Preduzece, TipNaloga

try:
    import pyodbc
except Exception:
    pyodbc = None

DRIVERS = ['ODBC Driver 18 for SQL Server', 'ODBC Driver 17 for SQL Server',
           'SQL Server Native Client 11.0', 'SQL Server']


def server_target(server, instance='', port=''):
    server, instance, port = server.strip(), instance.strip(), str(port).strip()
    if instance:
        return f'{server}\\{instance}'
    if port:
        return f'{server},{port}'
    return server


def connection_string(driver, target, database, windows_auth=True, username='', password=''):
    cs = f'DRIVER={{{driver}}};SERVER={target};DATABASE={database};'
    if windows_auth:
        cs += 'Trusted_Connection=Yes;'
    else:
        cs += 'UID=' + username + ';PWD={' + password.replace('}', '}}') + '};'
    if driver.startswith('ODBC Driver 18'):
        cs += 'Encrypt=No;TrustServerCertificate=Yes;'
    elif driver.startswith('ODBC Driver 17'):
        cs += 'TrustServerCertificate=Yes;'
    return cs


def connect(server, instance='', port='', database='mAS2', windows_auth=True, username='', password='',
            log=lambda msg: None):
    if not pyodbc:
        raise RuntimeError("pyodbc nije instaliran. 'pip install pyodbc'")
    target = server_target(server, instance, port)
    try:
        available = list(pyodbc.drivers())
    except Exception:
        available = []
    log(f'Dostupni ODBC driveri: {available}')
    last = None
    for drv in DRIVERS:
        if available and drv not in available:
            continue
        auth = 'Windows auth' if windows_auth else f'SQL auth, user={username}'
        log(f"Pokušavam ODBC driver: '{drv}' → SERVER={target}; DATABASE={database} ({auth})")
        try:
            cn = pyodbc.connect(connection_string(drv, target, database, windows_auth, username, password), timeout=5)
            log(f"ODBC uspeh sa driverom: '{drv}'")
            return cn
        except Exception as e:
            last = e
            log(f"ODBC neuspeh sa '{drv}': {e}")
    raise RuntimeError(f'Konekcija na {target} nije uspela: {last}' if last
                       else 'Nije pronađen nijedan ODBC driver za SQL Server.')


def _rows(cn, sql, *params):
    cur = cn.cursor()
    try:
        cur.execute(sql, *params)
        return cur.fetchall()
    finally:
        cur.close()


def _date(x):
    return x.date() if hasattr(x, 'date') else x


def _str(x):
    return None if x is None else str(x).strip()


def load_preduzeca(cn):
    rows = _rows(cn, 'SELECT cp_preduzece_id, sifra, naziv FROM dbo.cp_preduzece ORDER BY sifra')
    return [Preduzece(int(r[0]), _str(r[1]) or '', _str(r[2]) or '') for r in rows]


def load_tipovi(cn):
    rows = _rows(cn, 'SELECT fk_nk_tip_naloga_za_knjizenje_id, naziv, skraceni_naziv '
                     'FROM dbo.fk_nk_tip_naloga_za_knjizenje ORDER BY fk_nk_tip_naloga_za_knjizenje_id')
    return [TipNaloga(int(r[0]), _str(r[1]) or '', _str(r[2]) or '') for r in rows]


def load_planovi(cn):
    rows = _rows(cn, 'SELECT fk_kp_kontni_plan_id, naziv, vazi_od, vazi_do FROM dbo.fk_kp_kontni_plan '
                     'ORDER BY vazi_od DESC, fk_kp_kontni_plan_id DESC')
    return [KontniPlan(int(r[0]), _str(r[1]) or '', _date(r[2]), _date(r[3])) for r in rows]


def load_planovi_preduzeca(cn, preduzece_id):
    """Vraća id-jeve (planova vezanih za preduzeće, planova u kojima preduzeće već ima naloge).

    Korišćeni planovi su poređani po broju naloga, od najviše korišćenog.
    """
    vezani = _rows(cn, 'SELECT fk_kp_kontni_plan_id FROM dbo.fk_kp_kontni_plan_cp_preduzece '
                       'WHERE cp_preduzece_id = ?', preduzece_id)
    korisceni = _rows(cn, 'SELECT fk_kp_kontni_plan_id FROM dbo.fk_nk_nalog_za_knjizenje '
                          'WHERE cp_preduzece_id = ? GROUP BY fk_kp_kontni_plan_id '
                          'ORDER BY COUNT(*) DESC, fk_kp_kontni_plan_id DESC', preduzece_id)
    return {int(r[0]) for r in vezani}, [int(r[0]) for r in korisceni]


def load_konta(cn, plan_id):
    """Konta jednog kontnog plana: broj → Konto. Isti broj u drugom planu ima drugi id."""
    rows = _rows(cn, 'SELECT fk_kp_konto_id, broj, naziv, dozvoljeno_knjizenje, devizni, zatvaranje_po_dokumentu '
                     'FROM dbo.fk_kp_konto WHERE fk_kp_kontni_plan_id = ?', plan_id)
    konta = {}
    for r in rows:
        broj = (_str(r[1]) or '').replace(' ', '')
        if broj:
            konta[broj] = Konto(int(r[0]), broj, _str(r[2]) or '', bool(r[3]), bool(r[4]), bool(r[5]))
    return konta


def load_partneri(cn, preduzece_id):
    rows = _rows(cn, 'SELECT pp_poslovni_partner_id, sifra, naziv, pib, identifikacioni_broj, adresa, mesto, drzava, '
                     'e_mail, postanski_broj, pdv_obveznik, tip_partnera, pasivan FROM dbo.pp_poslovni_partner '
                     'WHERE cp_preduzece_id = ?', preduzece_id)
    # šifra dosijea ide u XML tačno kako je u bazi: po njoj MPP pri uvozu pronalazi partnera
    return [Partner(id=int(r[0]), sifra='' if r[1] is None else str(r[1]), naziv=_str(r[2]) or '', pib=_str(r[3]) or '',
                    maticni_broj=_str(r[4]) or '', adresa=_str(r[5]), mesto=_str(r[6]), drzava=_str(r[7]),
                    e_mail=_str(r[8]), postanski_broj=_str(r[9]), pdv_obveznik=r[10], tip_partnera=r[11],
                    pasivan=bool(r[12])) for r in rows]


def predlozi_plan(planovi, vezani, korisceni, datum):
    """Kontni plan koji važi na dan `datum`; prednost imaju planovi vezani za preduzeće, pa oni najviše korišćeni."""
    vaze = {p.id: p for p in planovi if datum is None or p.vazi_na(datum)}
    for pid in [i for i in vaze if i in vezani] + list(korisceni):
        if pid in vaze:
            return vaze[pid]
    return None
