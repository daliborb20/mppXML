# CONVERTOR XLSX U XML


#### PROGRAM OMOGUĆAVA PRETVARANJE XLSX FAJLA U XML FAJL KOJI JE MOGUĆE UČITATATI U PSIT MPP2

### PREDUSLOVI
1. Instaliran 64-bitni Python programski jezik, link za preuzimanje: https://www.python.org/downloads/windows/
2. Instaliran 64-bitni ODBC drajver. Link za preuzimanje: https://learn.microsoft.com/en-us/sql/connect/odbc/download-odbc-driver-for-sql-server?view=sql-server-ver17

### POKRETANJE IZ IZVORNOG KODA
```
pip install -r requirements.txt
python xlsxTOxml.py
```
Testovi: `python -m unittest discover -s tests -t .`

Kod je u folderu `mppxml`:
- `excel.py` – čitanje XLSX fajla, iznosi, datumi, konta
- `mpp_db.py` – čitanje preduzeća, kontnih planova, konta, partnera i tipova naloga iz MPP baze (samo čitanje)
- `validacija.py` – provera svakog reda i ravnoteže naloga
- `xml_writer.py` – pisanje XML-a u obliku koji MPP izvozi
- `gui.py` – prozor programa

### ŠTA PROGRAM PROVERAVA
XML se pravi samo ako u XLSX fajlu nema grešaka. Greške se vide u kartici PROVERA, sa brojem reda u Excelu.
- konto mora postojati u izabranom kontnom planu i mora dozvoljavati knjiženje
- poslovni partner se upisuje kao šifra dosijea, PIB, matični broj / JMBG ili naziv (traži se tim redom) i mora postojati kod izabranog preduzeća. Ako ima više partnera sa istim PIB-om ili nazivom, upisati šifru dosijea. Matični broj ili JMBG upisan kao broj, kome je Excel odsekao početnu nulu, program i dalje prepoznaje
- partner se prenosi u XML zajedno sa nalogom; MPP ga pri uvozu povezuje sa postojećim partnerom **po šifri dosijea** u preduzeću koje je otvoreno u MPP-u i ne menja ga
- na kontima koja se zatvaraju po dokumentu (kupci, dobavljači) program upozorava ako nisu upisani poslovni partner ili dokument
- iznosi se zaokružuju na dve decimale; ako nalog nije u ravnoteži, program pita da li ipak da napravi XML
- datum promene je obavezan
- kolone `rok plaćanja` i `datum nastanka dpo` nisu obavezne
- za **devizni konto** mogu se upisati i kolone `valuta` (šifra, npr. 978, ili oznaka, npr. EUR), `kurs` i `devizni iznos`; prenose se u nalog za knjiženje uz iznos u dinarima. Ako se izostave, prenosi se samo iznos u dinarima (uz upozorenje). Za konta koja nisu devizna ove kolone se ne prenose


### PODEŠAVANJE KONEKCIJE (slika 1)
Konekciju ka SQL Serveru je neophodno podesiti kako bi program preuzeo podatke o kontnom planu, kao i preduzećima.
Način podešavanja je sledeći
1. Otvoriti program za administraciju: MPP 2.4 Administracija
2. U delu RAD SA BAZOM/PARAMETRI POVEZIVANJA, nalazi se naziv servera
3. U delu PORTOVI/PORT NA KOME RADI SERVER nalazi se broj porta koji je neophodno uneti u program
4. Kliknuti na dugme POVEŽI I UČITAJ IZ SQL; program učitava preduzeća, kontne planove i tipove naloga i pamti podešavanja konekcije (lozinka se ne pamti)

### RAD SA PROGRAMOM
1. Spremti XLSX fajl u kojem su evidentirane poslovne promene. Nacrt Excel fajla mora biti preuzet sa ovog sajta  -  template_knjizenje_sa_kontom.xlsx (slika 3)
2. U delu programa ULAZNI XLSX, učitati xlsx fajl (slika 4)
3. Ukoliko je program ispravno učitao xlsx fajl, isit će biti prikazan u delu PREGLED XLSX (prvih 20 redova) (slika 5)
4. Izabrati PREDUZEĆE i TIP NALOGA. KONTNI PLAN program predlaže prema datumu promene; proveriti da li je predložen ispravan plan
5. Kliknuti na dugme PROVERI i ispraviti greške navedene u kartici PROVERA
6. U delu IZLAZ I GENERISANJE kliknuti na dugme GENERIŠI XML (slika 6). XML se podrazumevano čuva pored XLSX fajla

### UVOZ XML U MPP
1. U MPP-u otvoriti **isto preduzeće** koje je izabrano u programu. MPP nalog upisuje u otvoreno preduzeće, i samo u njemu traži konta i poslovne partnere
2. Generiran XML fajl se učitava u delu programa UVOZ I IZVOZ/DOKUMENTI/UVOZ DOKUMENATA (slika 7)
3. U čarobnjaku kliknuti na dugme SLEDEĆE (slika 8)
4. U delu IZBOR ŽELJENOG UVOZA, izabrati NALOG ZA KNJIŽENJE (slika 9)
5. Izabrati putanju do XML fajla (slika 10)
6. Ako MPP prijavi da se šifre preduzeća ne poklapaju, **prekinuti uvoz**: u MPP-u je otvoreno drugo preduzeće, pa bi nalog bio upisan u pogrešno preduzeće, a partneri ne bi bili pronađeni. Otvoriti pravo preduzeće i ponoviti uvoz
7. Selektovati fajl (slika 11), i kliknuti na sledeće dok MPP ne učita fajl
8. Proveriti učitan nalog za knjiženje i poslovne partnere na stavkama


### 
<img width="909" height="602" alt="image" src="https://github.com/user-attachments/assets/7bacdbd5-9b2c-4837-9e27-9ad43d335510" />

<img width="1395" height="1027" alt="image" src="https://github.com/user-attachments/assets/aeb34677-b81f-4dc4-977f-523f3e54e9e8" />

<img width="594" height="271" alt="image" src="https://github.com/user-attachments/assets/2395b877-00ca-42db-a4c6-7d77a05d3000" />

<img width="1054" height="628" alt="image" src="https://github.com/user-attachments/assets/1206d78e-d3cb-4c48-a0e3-084db5120012" />

<img width="468" height="304" alt="image" src="https://github.com/user-attachments/assets/f9b05a32-511e-4697-b9a2-89c31b389461" />

<img width="1378" height="289" alt="image" src="https://github.com/user-attachments/assets/e61da020-1c49-43c4-b0ac-22686caa62a2" />

<img width="1370" height="216" alt="image" src="https://github.com/user-attachments/assets/f6b8345b-9113-48f4-b9c4-5342e95e4848" />

<img width="524" height="276" alt="image" src="https://github.com/user-attachments/assets/da71f6de-5439-4df7-bec0-eb477bcb0054" />

<img width="741" height="555" alt="image" src="https://github.com/user-attachments/assets/e67e061f-bddb-42c1-aeef-f82be4934f72" />

<img width="792" height="564" alt="image" src="https://github.com/user-attachments/assets/6dbe008b-ebd7-45da-af21-b3f43bfb46bd" />

<img width="730" height="549" alt="image" src="https://github.com/user-attachments/assets/8ea642d3-bdd2-4ca4-9495-a02e074fa3c4" />

<img width="1257" height="308" alt="image" src="https://github.com/user-attachments/assets/b5f45721-e884-494f-8eaa-d42585b4bb9a" />

<img width="985" height="739" alt="image" src="https://github.com/user-attachments/assets/02235aef-a507-4e0e-821d-7165e0ed98ad" />




