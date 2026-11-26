import os
import tkinter as tk
import traceback
from datetime import date, datetime
from tkinter import filedialog, messagebox, ttk
from tkinter.scrolledtext import ScrolledText

from . import config, mpp_db
from .excel import parse_date, ucitaj_xlsx
from .model import GRESKA
from .validacija import PartnerIndex, ima_gresaka, napravi_nalog
from .xml_writer import write_xml

NIJE_UCITANO = '(Nije učitano)'


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title('Dalibor Bogicevic: PSIT MPP XLSX u XML generator')
        self.geometry('1400x1000')
        self.minsize(1100, 800)

        # --- Stilovi ---
        self.setup_styles()

        self.configure(bg='#e0e8f0')

        # --- Promenljive ---
        cfg = config.load()
        self.xlsx_path = tk.StringVar()
        self.out_path = tk.StringVar()
        self.napomena = tk.StringVar(value='Generisano iz XLSX')
        self.tip_naloga_var = tk.StringVar(value=NIJE_UCITANO)
        self.preduzece_var = tk.StringVar(value=NIJE_UCITANO)
        self.plan_var = tk.StringVar(value=NIJE_UCITANO)
        self.sql_server = tk.StringVar(value=cfg['server'])
        self.sql_instance = tk.StringVar(value=cfg['instance'])
        self.sql_port = tk.StringVar(value=cfg['port'])
        self.sql_database = tk.StringVar(value=cfg['database'])
        self.sql_windows_auth = tk.BooleanVar(value=cfg['windows_auth'])
        self.sql_username = tk.StringVar(value=cfg['username'])
        self.sql_password = tk.StringVar(value='')
        self.status = tk.StringVar(value='Spremno. Povežite se sa SQL Serverom i odaberite XLSX.')

        self._saved_preduzece = cfg['preduzece']
        self.tabela = None
        self.preduzeca = []
        self.tipovi = []
        self.planovi = []
        self.vezani_planovi = set()
        self.korisceni_planovi = []
        self.partneri = None
        self._konta_cache = {}
        self._plan_manual = False

        # --- Glavni okvir ---
        main_frame = ttk.Frame(self, padding="15", style='App.TFrame')
        main_frame.pack(fill=tk.BOTH, expand=True)
        main_frame.grid_columnconfigure(0, weight=1)
        main_frame.grid_rowconfigure(3, weight=2)  # Preview
        main_frame.grid_rowconfigure(4, weight=3)  # Provera / Log

        # --- Gornji deo: Podaci i SQL ---
        top_section = ttk.Frame(main_frame, style='App.TFrame')
        top_section.grid(row=0, column=0, sticky='ew', pady=(0, 10))
        top_section.grid_columnconfigure(1, weight=1)

        # --- Okvir za osnovne podatke (levo) ---
        input_frame = ttk.LabelFrame(top_section, text="Osnovni Podaci", padding="10")
        input_frame.grid(row=0, column=0, sticky='ns', padx=(0, 10))
        pad = {'padx': 5, 'pady': 4}

        ttk.Label(input_frame, text='Ulazni XLSX:').grid(row=0, column=0, sticky='w', **pad)
        ttk.Entry(input_frame, textvariable=self.xlsx_path, width=50).grid(row=1, column=0, sticky='ew', **pad)
        ttk.Button(input_frame, text='Odaberi…', command=self.choose_xlsx).grid(row=1, column=1, sticky='ew', **pad)

        ttk.Label(input_frame, text='Preduzeće:').grid(row=2, column=0, sticky='w', **pad)
        self.preduzece_combo = ttk.Combobox(input_frame, textvariable=self.preduzece_var, state='readonly', width=48)
        self.preduzece_combo.grid(row=3, column=0, columnspan=2, sticky='ew', **pad)
        self.preduzece_combo.bind('<<ComboboxSelected>>', lambda e: self.on_preduzece())

        ttk.Label(input_frame, text='Kontni plan:').grid(row=4, column=0, sticky='w', **pad)
        self.plan_combo = ttk.Combobox(input_frame, textvariable=self.plan_var, state='readonly', width=48)
        self.plan_combo.grid(row=5, column=0, columnspan=2, sticky='ew', **pad)
        self.plan_combo.bind('<<ComboboxSelected>>', lambda e: self.on_plan(manual=True))

        ttk.Label(input_frame, text='Tip naloga:').grid(row=6, column=0, sticky='w', **pad)
        self.tip_combo = ttk.Combobox(input_frame, textvariable=self.tip_naloga_var, state='readonly', width=48)
        self.tip_combo.grid(row=7, column=0, columnspan=2, sticky='ew', **pad)

        # --- SQL okvir (desno) ---
        sql_frame = ttk.LabelFrame(top_section, text="SQL Server Konekcija", padding="10")
        sql_frame.grid(row=0, column=1, sticky='nsew')
        sql_frame.grid_columnconfigure(1, weight=1)
        sql_frame.grid_columnconfigure(3, weight=1)

        ttk.Label(sql_frame, text='Server:').grid(row=0, column=0, sticky='e', **pad)
        ttk.Entry(sql_frame, textvariable=self.sql_server).grid(row=0, column=1, sticky='ew', **pad)
        ttk.Label(sql_frame, text='Instance:').grid(row=0, column=2, sticky='e', **pad)
        ttk.Entry(sql_frame, textvariable=self.sql_instance).grid(row=0, column=3, sticky='ew', **pad)
        ttk.Label(sql_frame, text='Port:').grid(row=0, column=4, sticky='e', **pad)
        ttk.Entry(sql_frame, textvariable=self.sql_port, width=8).grid(row=0, column=5, sticky='w', **pad)

        ttk.Checkbutton(sql_frame, text='Windows autentikacija', variable=self.sql_windows_auth).grid(row=1, column=0, columnspan=2, sticky='w', **pad)
        ttk.Label(sql_frame, text='Korisnik:').grid(row=2, column=0, sticky='e', **pad)
        ttk.Entry(sql_frame, textvariable=self.sql_username).grid(row=2, column=1, sticky='ew', **pad)
        ttk.Label(sql_frame, text='Lozinka:').grid(row=2, column=2, sticky='e', **pad)
        ttk.Entry(sql_frame, textvariable=self.sql_password, show='*').grid(row=2, column=3, sticky='ew', **pad)
        ttk.Label(sql_frame, text='Baza:').grid(row=2, column=4, sticky='e', **pad)
        ttk.Entry(sql_frame, textvariable=self.sql_database, width=15).grid(row=2, column=5, sticky='w', **pad)

        btn_frame = ttk.Frame(sql_frame)
        btn_frame.grid(row=3, column=0, columnspan=6, sticky='e', pady=(10, 0))
        ttk.Button(btn_frame, text='Poveži i učitaj iz SQL', command=self.connect).pack(side=tk.LEFT, padx=5)

        # --- Akcije i izlaz ---
        action_frame = ttk.LabelFrame(main_frame, text="Izlaz i Generisanje", padding="10")
        action_frame.grid(row=1, column=0, sticky='ew', pady=10)
        action_frame.grid_columnconfigure(1, weight=1)

        ttk.Label(action_frame, text='Napomena / Spoljni broj:').grid(row=0, column=0, sticky='w', **pad)
        self.napomena_entry = ttk.Entry(action_frame, textvariable=self.napomena)
        self.napomena_entry.grid(row=0, column=1, columnspan=3, sticky='ew', **pad)

        ttk.Label(action_frame, text='Izlazni XML:').grid(row=1, column=0, sticky='w', **pad)
        ttk.Entry(action_frame, textvariable=self.out_path).grid(row=1, column=1, columnspan=2, sticky='ew', **pad)
        ttk.Button(action_frame, text='Sačuvaj kao…', command=self.choose_xml).grid(row=1, column=3, padx=5)

        ttk.Button(action_frame, text='Proveri', command=self.proveri).grid(row=2, column=2, pady=(10, 0), sticky='e')
        ttk.Button(action_frame, text='Generiši XML', command=self.generate, style='Accent.TButton').grid(row=2, column=3, pady=(10, 0), padx=5, sticky='e')

        # --- Statusna linija ---
        ttk.Label(main_frame, textvariable=self.status, style='Status.TLabel').grid(row=2, column=0, sticky='ew', pady=5)

        # --- Pregled (Preview) ---
        preview_frame = ttk.LabelFrame(main_frame, text="Pregled XLSX (prvih 20 redova)", padding="10")
        preview_frame.grid(row=3, column=0, sticky='nsew', pady=5)
        self.tree = ttk.Treeview(preview_frame, show='headings', height=5)
        yscroll = ttk.Scrollbar(preview_frame, orient='vertical', command=self.tree.yview)
        xscroll = ttk.Scrollbar(preview_frame, orient='horizontal', command=self.tree.xview)
        self.tree.configure(yscrollcommand=yscroll.set, xscrollcommand=xscroll.set)

        yscroll.pack(side='right', fill='y')
        xscroll.pack(side='bottom', fill='x')
        self.tree.pack(fill='both', expand=True)

        # --- Provera i log ---
        self.tabs = ttk.Notebook(main_frame)
        self.tabs.grid(row=4, column=0, sticky='nsew', pady=5)

        check_frame = ttk.Frame(self.tabs, padding="10")
        self.tabs.add(check_frame, text='Provera')
        self.check = ttk.Treeview(check_frame, show='headings', columns=('red', 'nivo', 'poruka'), height=8)
        for col, text, width, stretch in (('red', 'Red', 70, False), ('nivo', 'Nivo', 130, False), ('poruka', 'Poruka', 900, True)):
            self.check.heading(col, text=text)
            self.check.column(col, width=width, stretch=stretch, anchor='w')
        self.check.tag_configure(GRESKA, foreground='#c62828')
        cscroll = ttk.Scrollbar(check_frame, orient='vertical', command=self.check.yview)
        self.check.configure(yscrollcommand=cscroll.set)
        cscroll.pack(side='right', fill='y')
        self.check.pack(fill='both', expand=True)

        log_frame = ttk.Frame(self.tabs, padding="10")
        self.tabs.add(log_frame, text='Log (uživo)')
        self.log = ScrolledText(log_frame, height=10, wrap='word', state='disabled', relief='flat',
                                bg='#ffffff', fg='#333333', font=('Consolas', 10))
        self.log.pack(fill='both', expand=True)

    def setup_styles(self):
        """Konfiguriše stilove za moderan izgled aplikacije."""
        BG_COLOR = '#e0e8f0'
        FRAME_BG = '#f7f9fc'
        TEXT_COLOR = '#333333'
        BUTTON_BG = '#0078d7'
        BUTTON_FG = '#ffffff'
        BUTTON_HOVER = '#005a9e'
        ACCENT_BG = '#28a745'
        ACCENT_HOVER = '#218838'
        ENTRY_BG = '#ffffff'
        FONT_NORMAL = ('Segoe UI', 10)
        FONT_BOLD = ('Segoe UI', 10, 'bold')
        FONT_TITLE = ('Segoe UI', 11, 'bold')

        style = ttk.Style(self)
        style.theme_use('clam')

        # Okviri
        style.configure('App.TFrame', background=BG_COLOR)
        style.configure('TFrame', background=FRAME_BG)

        # LabelFrame
        style.configure('TLabelframe', background=FRAME_BG, bordercolor='#c0c8d0', relief='solid', borderwidth=1)
        style.configure('TLabelframe.Label', background=FRAME_BG, foreground=TEXT_COLOR, font=FONT_TITLE, padding=(10, 5))

        # Label
        style.configure('TLabel', background=FRAME_BG, foreground=TEXT_COLOR, font=FONT_NORMAL, padding=5)
        style.configure('Status.TLabel', background=BG_COLOR, foreground='#555555', font=('Segoe UI', 9))

        # Entry i Combobox
        style.configure('TEntry', font=FONT_NORMAL, fieldbackground=ENTRY_BG, bordercolor='#999999', lightcolor=FRAME_BG, darkcolor=FRAME_BG, padding=5)
        style.map('TEntry', bordercolor=[('focus', BUTTON_BG)])
        style.configure('TCombobox', font=FONT_NORMAL, fieldbackground=ENTRY_BG, selectbackground=BUTTON_BG, selectforeground=BUTTON_FG, bordercolor='#999999', padding=5)
        self.option_add('*TCombobox*Listbox.font', FONT_NORMAL)

        # Dugmad
        style.configure('TButton', font=FONT_BOLD, background=BUTTON_BG, foreground=BUTTON_FG, padding=(10, 5), borderwidth=0, relief='flat')
        style.map('TButton', background=[('active', BUTTON_HOVER), ('!disabled', BUTTON_BG)])

        style.configure('Accent.TButton', font=FONT_BOLD, background=ACCENT_BG, foreground=BUTTON_FG, padding=(15, 8))
        style.map('Accent.TButton', background=[('active', ACCENT_HOVER), ('!disabled', ACCENT_BG)])

        # Checkbutton
        style.configure('TCheckbutton', background=FRAME_BG, font=FONT_NORMAL, foreground=TEXT_COLOR)
        style.map('TCheckbutton', indicatorcolor=[('selected', BUTTON_BG), ('!selected', '#cccccc')], background=[('active', '#e5e5e5')])

        # Notebook
        style.configure('TNotebook', background=BG_COLOR, borderwidth=0)
        style.configure('TNotebook.Tab', font=FONT_BOLD, padding=(12, 6), background='#d0d8e0', foreground=TEXT_COLOR)
        style.map('TNotebook.Tab', background=[('selected', FRAME_BG)])

        # Treeview
        style.configure("Treeview", background="#ffffff", foreground=TEXT_COLOR, rowheight=28, fieldbackground="#ffffff", font=FONT_NORMAL, borderwidth=1, relief='solid')
        style.map('Treeview', background=[('selected', '#0078d7')], foreground=[('selected', '#ffffff')])
        style.configure("Treeview.Heading", background="#d0d8e0", foreground=TEXT_COLOR, font=FONT_BOLD, padding=8, relief='flat')
        style.map("Treeview.Heading", background=[('active', '#c0c8d0')])

    def _log(self, msg):
        try:
            self.log.configure(state='normal')
            self.log.insert('end', f"{datetime.now().strftime('%H:%M:%S')}  {msg}\n")
            self.log.see('end')
            self.log.configure(state='disabled')
        except Exception:
            pass

    def _error(self, title, e):
        self._log(title + '\n' + ''.join(traceback.format_exception_only(type(e), e)).strip())
        messagebox.showerror('Greška', f'{title}:\n{e}')

    # --- Fajlovi ---

    def choose_xlsx(self):
        path = filedialog.askopenfilename(title='Odaberite XLSX', filetypes=[('Excel', '*.xlsx')])
        if path:
            self.xlsx_path.set(path)
            self.out_path.set(os.path.splitext(path)[0] + '.xml')
            self._log(f'Odabran XLSX: {path}')
            self.load_preview()

    def choose_xml(self):
        path = filedialog.asksaveasfilename(title='Sačuvaj XML kao', defaultextension='.xml', filetypes=[('XML', '*.xml')])
        if path:
            self.out_path.set(path)
            self._log(f'Odabrana izlazna putanja: {path}')

    def load_preview(self):
        try:
            self.tabela = ucitaj_xlsx(self.xlsx_path.get())
        except Exception as e:
            self.tabela = None
            self._error('Ne može da učita XLSX', e)
            return
        t = self.tabela
        self.show_preview(t)
        self._show_poruke([])
        self.status.set(f'Učitan XLSX. Redova: {len(t.redovi)}')
        self._log(f'XLSX učitan. Kolone: {t.kolone}. Redova (ukupno): {len(t.redovi)}')
        if t.nedostaju:
            self._log(f'UPOZORENJE: Nedostaju kolone: {t.nedostaju}')
        if not self._plan_manual:
            self.suggest_plan()

    def show_preview(self, t):
        for c in self.tree.get_children():
            self.tree.delete(c)
        self.tree['columns'] = t.kolone
        for col in t.kolone:
            self.tree.heading(col, text=col)
            self.tree.column(col, width=140, stretch=True)
        for _, cells in t.vrednosti[:20]:
            self.tree.insert('', 'end', values=['' if v is None else self._cell(v) for v in cells])

    @staticmethod
    def _cell(v):
        if isinstance(v, datetime):
            return v.strftime('%d.%m.%Y')
        return str(v)

    # --- SQL ---

    def _open_sql(self):
        return mpp_db.connect(self.sql_server.get(), self.sql_instance.get(), self.sql_port.get(),
                              self.sql_database.get().strip(), self.sql_windows_auth.get(),
                              self.sql_username.get().strip(), self.sql_password.get(), log=self._log)

    def _save_config(self):
        try:
            config.save({'server': self.sql_server.get().strip(), 'instance': self.sql_instance.get().strip(),
                         'port': self.sql_port.get().strip(), 'database': self.sql_database.get().strip(),
                         'windows_auth': bool(self.sql_windows_auth.get()), 'username': self.sql_username.get().strip(),
                         'preduzece': self._saved_preduzece})
        except OSError as e:
            self._log(f'Podešavanja nisu sačuvana: {e}')

    def connect(self):
        try:
            cn = self._open_sql()
            try:
                self.preduzeca = mpp_db.load_preduzeca(cn)
                self.tipovi = mpp_db.load_tipovi(cn)
                self.planovi = mpp_db.load_planovi(cn)
            finally:
                cn.close()
        except Exception as e:
            self._error('Neuspešna konekcija', e)
            return
        self._konta_cache = {}
        self._log(f'Učitano: preduzeća {len(self.preduzeca)}, tipova naloga {len(self.tipovi)}, kontnih planova {len(self.planovi)}')
        if not self.preduzeca:
            messagebox.showwarning('Info', 'Nije pronađeno nijedno preduzeće u cp_preduzece.')
            return

        self.tip_combo.configure(values=[f'{t.id} — {t.naziv}' for t in self.tipovi])
        if self.tipovi:
            self.tip_combo.current(0)
        self.plan_combo.configure(values=[self._plan_text(p) for p in self.planovi])
        self.preduzece_combo.configure(values=[f'{p.sifra} — {p.naziv}' for p in self.preduzeca])
        sifre = [p.sifra for p in self.preduzeca]
        self.preduzece_combo.current(sifre.index(self._saved_preduzece) if self._saved_preduzece in sifre else 0)
        self.status.set(f'Povezano. Preduzeća: {len(self.preduzeca)}')
        self.on_preduzece()

    @staticmethod
    def _plan_text(p):
        od = p.vazi_od.strftime('%d.%m.%Y') if p.vazi_od else '…'
        do = p.vazi_do.strftime('%d.%m.%Y') if p.vazi_do else '…'
        return f'{p.naziv} ({od} – {do})'

    def _selected(self, combo, items):
        i = combo.current()
        return items[i] if 0 <= i < len(items) else None

    def on_preduzece(self):
        preduzece = self._selected(self.preduzece_combo, self.preduzeca)
        if preduzece is None:
            return
        try:
            cn = self._open_sql()
            try:
                self.vezani_planovi, self.korisceni_planovi = mpp_db.load_planovi_preduzeca(cn, preduzece.id)
                self.partneri = PartnerIndex(mpp_db.load_partneri(cn, preduzece.id))
            finally:
                cn.close()
        except Exception as e:
            self.partneri = None
            self._error('Neuspešno učitavanje podataka preduzeća', e)
            return
        self._saved_preduzece = preduzece.sifra
        self._save_config()
        self._log(f"Preduzeće '{preduzece.sifra}': vezani kontni planovi {sorted(self.vezani_planovi)}, "
                  f'korišćeni {self.korisceni_planovi}')
        self._plan_manual = False
        self.suggest_plan()

    def _first_date(self):
        for r in (self.tabela.redovi if self.tabela else []):
            try:
                d = parse_date(r.datum)
            except ValueError:
                continue
            if d:
                return d
        return None

    def suggest_plan(self):
        if not self.planovi:
            return
        d = self._first_date() or date.today()
        plan = mpp_db.predlozi_plan(self.planovi, self.vezani_planovi, self.korisceni_planovi, d)
        if plan is None:
            self.plan_combo.set('(Odaberite kontni plan)')
            self.status.set(f'Nema kontnog plana ovog preduzeća koji važi na dan {d:%d.%m.%Y} — odaberite ga ručno.')
            self._log(self.status.get())
            return
        self.plan_combo.current(self.planovi.index(plan))
        self.on_plan()

    def on_plan(self, manual=False):
        if manual:
            self._plan_manual = True
        plan = self._selected(self.plan_combo, self.planovi)
        if plan is None:
            return None
        if plan.id not in self._konta_cache:
            try:
                cn = self._open_sql()
                try:
                    self._konta_cache[plan.id] = mpp_db.load_konta(cn, plan.id)
                finally:
                    cn.close()
            except Exception as e:
                self._error('Neuspelo učitavanje konta iz SQL', e)
                return None
        konta = self._konta_cache[plan.id]
        self.status.set(f"Kontni plan '{plan.naziv}': {len(konta)} konta")
        self._log(self.status.get())
        return konta

    # --- Provera i generisanje ---

    def _show_poruke(self, poruke):
        for c in self.check.get_children():
            self.check.delete(c)
        for p in sorted(poruke, key=lambda p: (p.nivo != GRESKA, p.red or 0)):
            self.check.insert('', 'end', values=(p.red or '', p.nivo, p.tekst), tags=(p.nivo,))

    def proveri(self):
        """Proverava XLSX prema bazi. Vraća (nalog, poruke) ili None ako provera nije moguća."""
        if self.tabela is None:
            messagebox.showwarning('Upozorenje', 'Prvo učitaj XLSX.')
            return None
        if self.tabela.nedostaju:
            messagebox.showerror('Greška', 'Nedostaju kolone: ' + ', '.join(self.tabela.nedostaju))
            return None
        preduzece = self._selected(self.preduzece_combo, self.preduzeca)
        tip = self._selected(self.tip_combo, self.tipovi)
        plan = self._selected(self.plan_combo, self.planovi)
        if preduzece is None or tip is None or self.partneri is None:
            messagebox.showwarning('Upozorenje', 'Prvo se poveži sa SQL Serverom i odaberi preduzeće.')
            return None
        if plan is None:
            messagebox.showwarning('Upozorenje', 'Odaberi kontni plan.')
            return None
        konta = self.on_plan()
        if konta is None:
            return None

        nalog, poruke = napravi_nalog(self.tabela.redovi, konta, self.partneri, preduzece.sifra, tip,
                                      self.napomena.get(), plan=plan)
        self._show_poruke(poruke)
        self.tabs.select(0)
        for p in poruke:
            self._log(str(p))
        gresaka = sum(1 for p in poruke if p.nivo == GRESKA)
        if nalog is not None:
            self.status.set(f'Provera: stavki {len(nalog.stavke)}, duguje {nalog.ukupno_duguje}, '
                            f'potražuje {nalog.ukupno_potrazuje}, razlika {nalog.razlika}. '
                            f'Grešaka: {gresaka}, upozorenja: {len(poruke) - gresaka}.')
        else:
            self.status.set(f'Provera: nijedna stavka nije ispravna. Grešaka: {gresaka}.')
        self._log(self.status.get())
        return nalog, poruke

    def generate(self):
        try:
            result = self.proveri()
            if result is None:
                return
            nalog, poruke = result
            if nalog is None or ima_gresaka(poruke):
                messagebox.showerror('Greška', 'XML nije generisan jer XLSX ima grešaka.\n'
                                               'Ispravi redove navedene u kartici „Provera”.')
                return
            if nalog.razlika != 0 and not messagebox.askyesno(
                    'Nalog nije u ravnoteži',
                    f'Duguje: {nalog.ukupno_duguje}\nPotražuje: {nalog.ukupno_potrazuje}\n'
                    f'Razlika: {nalog.razlika}\n\nIpak generisati XML?'):
                self._log('Generisanje otkazano: nalog nije u ravnoteži.')
                return
            out_path = self.out_path.get() or (os.path.splitext(self.xlsx_path.get())[0] + '.xml')
            self.out_path.set(out_path)
            write_xml(nalog, out_path)
            self._log(f'GENERISANO OK: {out_path}. Stavki: {len(nalog.stavke)}.')
            messagebox.showinfo('Gotovo', f'XML generisan:\n{out_path}\n\nStavki: {len(nalog.stavke)}\n'
                                          f'Duguje: {nalog.ukupno_duguje}\nPotražuje: {nalog.ukupno_potrazuje}')
        except Exception as e:
            self._log('Greška u generate()\n' + traceback.format_exc())
            messagebox.showerror('Greška', f'Neuspeh generisanja XML-a:\n{e}')


def main():
    App().mainloop()


if __name__ == '__main__':
    main()
