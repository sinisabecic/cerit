# Cer IT - izvorni kod

Cer IT je WPF aplikacija u PowerShellu (**PowerShell 7.6, pwsh.exe, .NET 10** - od 4.0.0; ranije Windows PowerShell 5.1) za rad sa Pantheon ERP bazom (CEROVO).
Izvorni kod je podijeljen na module, a korisnicima se i dalje isporučuje **jedan fajl** (`CerIT.exe` ili `CerIT.ps1` + `config.ini`).

## Struktura

```
CerIT\
├─ CerIT.ps1                 pokretanje iz izvornog koda (razvoj)
├─ Pokreni.bat, Testiraj.bat, Build.bat
├─ src\                      moduli (učitavaju se redom, po broju u nazivu)
├─ xaml\                     izgled prozora (62 fajlova, styles.xaml = zajednički stilovi)
├─ sql\                      SQL upiti (116 fajlova; mogu se otvoriti i pokrenuti u SSMS-u)
├─ resursi\                  šablon za config.ini, ikonica, fontovi Inter (macOS izgled) i Figtree (PDF iz Cer IT-a, 4.6.0) - SIL OFL, CerPdf.cs i CerGif.cs (C#),
│                            ikonice-sektora.txt (biblioteka ikonica sektora; Lucide, ISC - Lucide-LICENSE.txt),
│                            CerKod.dll.gz (uređivač koda; AvalonEdit, MIT - AvalonEdit-LICENSE.txt, izvor alati\editor),
│                            zanimljivosti.txt (Da li ste znali? na Početnoj, 4.1.0 / 4.2.0),
│                            nacrti-ispisa.xml (nacrti izgleda dokumenata za PDF i štampu, 4.3.0; 18 nacrta od 4.6.0; svoji pored config.ini, 4.7.0 i iz koda oblika)
├─ alati\
│  ├─ Build-CerIT.ps1        sastavljanje izdanja u jedan fajl -> dist\CerIT.ps1 (i dist\CerIT.exe)
│  ├─ editor\                izvor uređivača koda (CerKod.cs, 4.9.0) i njegov prevod
│  ├─ CerPokretac.cs         CerIT.exe: pokretac za PowerShell 7.6 (4.0.0)
│  └─ Test-CerIT.ps1         provjere prije izdanja
├─ dist\                     sastavljena izdanja
├─ CHANGELOG.md              istorija verzija
└─ README.md
```

## Moduli

| Modul | Redova | Sadržaj |
|---|---:|---|
| `00-Zaglavlje.ps1` | 627 | Opis aplikacije i istorija verzija (samo komentar). |
| `01-Osnova.ps1` | 656 | Podrazumijevane vrijednosti, Win32 (runas /netonly, naslovna traka), jedna instanca. |
| `02-Konfiguracija.ps1` | 833 | config.ini (čitanje, šablon, upis), licenca i dozvole, nalog, lozinka (DPAPI), način prijave Windows / SQL (3.47.0), logotipi; Set-IniSection - zamjena cijele sekcije (3.53.0). |
| `03-Stilovi.ps1` | 21 | Fluent stilovi svih prozora (xaml/styles.xaml). |
| `04-Teme.ps1` | 862 | Teme: osnova × boja (Cer IT svijetla / tamna - novi izgled 3.69.0, macOS teme, 27 osnova u 4.2.0), font (SF Pro / ugrađeni Inter), veličina prikaza, stil prozora, zasebna boja vrha prozora (4.2.0); primjena na prozore. |
| `05-Zajednicko.ps1` | 624 | Zajedničke funkcije: prozori (moderna traka, dugmad prozora uz ivicu kao u Windowsu), poruke i obavještenja, audit log. |
| `06-Excel-i-email.ps1` | 5180 | Izvoz u Excel (.xlsx bez Excela, izbor izgleda i pregled tabele, slike artikala u ćelijama), standardni prozor Pošalji na e-mail (primaoci, CC, BCC iz Kontakata, izgled priloga sa pregledom), meniji (Popup), dugme Izvoz (Excel / PDF), oblik ispisa PDF-a, izbor kolona, SQL (netonly); desni klik kroz cijelu aplikaciju (tabele i polja za tekst); filter u zaglavlju kolone u svim tabelama (3.44.0); izvoz u više fajlova po koloni (3.45.0), pravilo za nazive fajlova, Slika artikla i više priloga u mejlu (3.46.0); Pošalji na e-mail - prilog PDF / Excel / oba, PDF istim C# motorom kao server (3.63.0). |
| `07-Dijalozi.ps1` | 194 | Prozor za potvrdu i obavještenje (4.2.0: kartica na zatamnjenom prozoru, ikonica vrste radnje); obavještenje sa rezultatom (3.48.0); unos jednog teksta (4.7.0). |
| `08-Prijava.ps1` | 5 | Prozor za prijavu. |
| `09-Launcher.ps1` | 1363 | Početna stranica: glavne radnje, kartice u grupama bočnog menija i Stanje prema licenci (3.70.0); vremenska prognoza (Open-Meteo, 3.71.0); Da li ste znali? - zanimljivosti (4.1.0; 4.2.0: red sa prognozom, vidjene, dopuna sa interneta); prijava Windows / SQL Server autentifikacija (3.47.0). |
| `10-Sesije.ps1` | 651 | Sesije i odjava (KILL). |
| `11-Automatska-odjava.ps1` | 509 | Serverska automatska odjava (panel i kolona). |
| `12-Negativne-zalihe.ps1` | 452 | Negativne zalihe po skladištima. |
| `13-Sesije-kartice.ps1` | 607 | Kartice prozora Sesije: Pantheonova automatska odjava, serverske odjave danas. |
| `14-Operacije.ps1` | 117 | Prozor Operacije i prozor za izbor (kupac, nosilac troška). |
| `15-Operacije-SQL.ps1` | 68 | SQL upiti modula Operacije (sql/*.sql). |
| `16-Operacije-kolone.ps1` | 226 | Kolone tabela u Operacijama. |
| `17-Operacije-pomocne.ps1` | 566 | Pomoćne funkcije Operacija: konekcija, tabele sa kvačicama, izbor, spisak ID-eva (samo ispravni ID-evi iz teksta). |
| `18-Webshop-i-Artikli.ps1` | 714 | Artikli (pretraga, izmjene, kolone; kolone atributa - Kolone - Atributi, 3.64.0; izmjena bilo kog atributa, 3.65.0); Webshop (ID-evi) je od 3.34.4 skriven iz menija. |
| `19-Slike.ps1` | 1985 | Slike artikala (stranica Slike); kolona Slika artikla u Artiklima (sličice u pozadini, keš u privremenom folderu, klik = slika preko cijelog ekrana) i slike za izvoz (Excel / PDF / mejl); Uvoz slika prevlačenjem (3.44.0); Izvoz slika u folder - original ili obrađene: dimenzije, popunjavanje, JPG / PNG / WEBP / BMP, kvalitet, izoštravanje, pregled prije / poslije (3.52.0; WEBP preko `cwebp.exe`); moji šabloni izvoza u Brzom izboru, bijela pozadina samo dopunjuje proporciju (3.53.0); prevlačenje slika na tabelu Artikli / Slike (3.66.0). |
| `20-Dokumenti.ps1` | 555 | Dokumenti (tHE_Move): pretraga, identi, vrste, kolone, nosilac troška, kupac. |
| `21-Narudzbe.ps1` | 204 | Narudžbenice (tHE_Order): period kao u Dokumentima, identi artikala (3.56.0); kalendar u poljima datuma. |
| `22-Dokument-izgled.ps1` | 6 | Prozori dokumenta i PDF / štampe (XAML). |
| `23-PDF-i-stampa.ps1` | 1660 | PDF i štampa: predračun / račun, popis, iznos slovima, zaglavlje iz Pantheona; nacrti izgleda (4.3.0: Klasičan + 5 novih, pregled prve strane u prozoru, izbor po vrsti dokumenta; 4.6.0: 18 nacrta, 16 boja, font po izboru, ugrađeni Figtree i Inter; 4.7.0: stil po ulozi polja u svom nacrtu). |
| `24-Dokument-prozor.ps1` | 496 | Prozor dokumenta: nivelacija, popis, stavke, nosilac troška, kupac. |
| `25-Operacije-UI.ps1` | 285 | Dugme X u poljima pretrage, spisak ID-eva (lijepljenje, dugme Proširi - prozor sa formaterom i provjerom u bazi) i ostalo zajedničko za Operacije. |
| `26-Artikal-prozor.ps1` | 937 | Prozor artikla: osnovni podaci, opis, polja po želji, atributi, slika, zaliha, kalkulacija. |
| `27-Cijene-i-akcije.ps1` | 1098 | Cijene i akcije: dokumenti (nivelacije + dokumenti Cer IT-a) sa stavkama, cijene po objektima, uvoz i uklanjanje akcijskih popusta, vraćanje po dokumentu. |
| `28-Izvjestaji.ps1` | 7070 | Izvještaji komercijalistima: pravila, tipovi, slanje (server Posalji-Izvjestaje.ps1 1.49.0 - način plaćanja, 4.17.0; stavke analitike u mejlu, 4.16.0; bez nedjelje, 4.15.0; bez priloga i stilovi tabele u mejlu, 4.14.0; boje gradova, 4.13.0; spisak računa u dokumentu, 4.12.0; računi iz obračuna, 4.11.0; obračun po gradovima, 4.10.0; Fiskalizovan DA, 4.4.0; tema tabele i za grupe, 4.3.0; izgled tabele u kartici Dokument u prilogu - gotovi stilovi, 27 boja, gustina - i zaglavlje firme, 19 tema kartica, 3.74.0; zarada bez nevažećih nabavnih cijena, 3.69.0; sektori u bazi i prozor Sektori, nosilac troška sa spiska u Obračunu, 3.68.0; sektor - obilježje izvještaja i kalendar tačnih datuma slanja, 3.67.0; zarada (RUC) i izgled kartica sa pregledom, 3.66.0; kolona Slika artikla, akcijske kolone, Marža %, više priloga u jednom mejlu); Zadnja slanja - dvoklik = Detalji slanja: mejl, prilog i podaci iz njega, greška, snimak pravila (3.54.0); tip Prati artikal - izbor artikala, šta se prati, PDF / Excel (3.58.0); prilog PDF / Excel za sve tipove, Prodaja - izbor artikala i kolone u dokumentu, dugme Ponovo mi pošalji izvještaj (Podešavanja slanja, Provjeri prijem) (3.60.0); Obračun - spisak artikala, Dokument u prilogu u kartici izgleda tabele i pregled PDF strane, prozor čekanja pokazuje šta server radi (3.61.0); kartica Dokument u prilogu kao Prati artikal, kolone po izboru u Obračunu, Bez prodaje i Vlastitom upitu (3.62.0); kartice u mejlu i animacije po izboru, faza servera dok se čeka (3.64.0). |
| `29-Potpis-u-mejlovima.ps1` | 1087 | Potpis u mejlovima: lijepljenje (Outlook, Word, web), Outlook .htm, slike kao cid, pregled, probni mejl; logo na karticama analitike i baneri (promocije) - slajder (animirani GIF) ili jedan ispod drugog (3.63.0); bez reda linkova ispod slajdera (3.67.0); Preuzmi potpis... - ZIP za ručno podešavanje potpisa (3.68.0). |
| `30-Podesavanja.ps1` | 924 | Podešavanja (config.ini) i izgled; vrh prozora i Da li ste znali? (4.2.0); zauzeće fajlova zanimljivosti i zaglavlje menija u boji vrha (4.3.0). |
| `31-Sifarnici.ps1` | 368 | Šifarnici: Korisnici, Objekti, Kupci, Kontakt osobe, SQL prijave, Načini dostave (pregled, kolone, izmjena označenih); telefoni u pretrazi u bilo kom zapisu (3.46.0). |
| `32-Sifarnici-stavka.ps1` | 2960 | Prozor stavke šifarnika: pregled i izmjena sa provjerama; Korisnici: novi korisnik, aktiviraj / deaktiviraj, obriši (3.46.0); Kontakt osobe: nova kontakt osoba; SQL prijave: forma (3.47.0), izmjena naziva prijave (3.56.0), novo korisničko ime korisnika Pantheona (3.57.0); SQL prijave: uloge u bazi i na serveru kvačicama; Kupci: novi kupac, obriši; Kontakt osobe: obriši (3.48.0); Kupci: nova šifra kupca sa svim vezama (3.59.0). |
| `33-Kompanija.ps1` | 4712 | Kompanija: vlastita firma, zaglavlje ispisa, oblici ispisa, sva polja; oblici ispisa - pregled FastReport oblika, nacrti 2027, uređivač XML-a sa pregledom uživo, upis i kopija kao original (4.4.0); kartica Kolone i polja (kolone, redovi i trake ispod stavke, redoslijed, prostor, niža stavka) i klik na pregled = tag u kodu (4.5.0); brisanje oblika sa rezervnom kopijom i vraćanjem, kartica Analiza (performanse za PDF i Excel, Poravnaj u kodu), font po izboru (4.6.0); brisanje zaštićenih uz kvačicu, preimenovanje, nacrt iz koda, zamjena fonta u kodu, vidljiva pretraga, pregled bez pada na jednom polju (4.7.0); kartica Stil polja, tekst se ne siječe pri promjeni fonta i veličine (4.8.0). |
| `34-Podaci.ps1` | 784 | Problemi i Kontakti u bazi: konekcija, upis, uvoz (XML), Excel, PDF, meniji (Popup), šabloni, e-mail. |
| `35-Problemi.ps1` | 434 | Problemi i rješenja (dbo._CerIT_Problemi): pretraga, dijalog, uvoz sa ključem, meniji. |
| `36-Kontakti.ps1` | 550 | Kontakti (dbo._CerIT_Kontakti): pretraga, filteri, dijalog, uvoz sa ključem po broju, meniji. |
| `36-Mreza.ps1` | 1008 | Računari na mreži (4.18.0): koji su računari upaljeni, po lokacijama; mreže iz config.ini `[Mreze]`; ping u pozadini, nazivi iz NetBIOS-a, sesija Pantheona, DNS-a i Active Directoryja. |
| `36-Racunari-radnje.ps1` | 442 | Radnje nad računarima na mreži (4.20.0): gašenje, restart, otkazivanje, Wake-on-LAN, poruka, podaci, udaljena radna površina; zaštita servera, provjera naziva prije gašenja. |
| `37-Azuriranje.ps1` | 482 | Ažuriranje aplikacije iz baze (dbo._CerIT_Verzije): provjera, zamjena fajla, objava verzije. |
| `38-Navigacija.ps1` | 2634 | Pretraga cijele aplikacije (polje u traci, Ctrl+K): vrste pretrage (čipovi, Tab), nedavne pretrage, pretraga u bazi dok se kuca (artikli, dokumenti i narudžbenice po broju; 3.56.0), prekidač SQL, gašenje na klik van polja; spisak ID-eva - formatiranje pri lijepljenju, polje u više redova, artikli redom kao u spisku (3.59.0); ident uz Dokumenti / Narudžbenice - svi dokumenti sa artiklom, naziv - prvo Pretraži artikle po nazivu (3.60.0); jedan prozor (stranice na istom mjestu, X = izlaz) i zajednički bočni meni sa Pretraži meni, kartice Početne (3.70.0); stranica modula kao child prozor Početne (3.71.0). |
| `39-Kontekst-meni.ps1` | 248 | Desni klik: radnje modula za tabele (otvori, dokumenti / narudžbenice / akcije sa artiklom - bilo kad, dokumenti kupca, SQL prijave: promijeni naziv, odjavi, izmjene nad označenim, Artikli: Deaktiviraj / Ukloni sa Webshopa; Kupci: novi / promijeni šifru / obriši; Kontakt osobe: obriši); zajednički meni je u 06. |
| `40-Logovi.ps1` | 1406 | Operacije - Logovi (3.55.0): ko je šta radio u Pantheonu - upit sastavljen prema tabelama i indeksima baze (LogMeta.sql: SysLog, Dnevnik događaja, ispisi, novi zapisi, `_Undo` istorija, obrisani ključevi; svaki izvor u TRY / CATCH), uzastopne izmjene = jedna radnja, rečenice, filteri (period, korisnik, dokument, ident), vrste radnji sa brojem, pretraga. |
| `41-Logovi-detalji.ps1` | 772 | Logovi - detalji radnje: staro → novo po poljima (iz `_Undo`: red istorije = stanje prije, sljedeći red ili zapis = poslije), istorija zapisa, nazivi polja Pantheona; bez lozinki / PIN-ova / slika. |
| `42-Rucni-SQL.ps1` | 440 | Ručni SQL upit (3.56.0): provjera samo čitanje (SELECT / WITH, bez izmjena, procedura, transakcija, GO; #privremene i @tabele dozvoljene), izvršavanje u pozadini (READ UNCOMMITTED, Poništi, 50.000 redova po rezultatu), prozor sa editorom, rezultatima po karticama, porukama, izvozom i kopiranjem. |
| `43-Start.ps1` | 233 | Prijava (Windows / SQL) / odjava / izlaz, provjera nove verzije, start aplikacije. |

Moduli su doslovni isječci jedne skripte, podijeljeni na granicama naredbi. Učitavaju se u **isti opseg**
(dot-source), pa se ponašaju potpuno isto kao jedan fajl: funkcije i promjenljive iz ranijih modula vide se u kasnijim.
Redoslijed je važan: modul smije na najvišem nivou koristiti samo ono što je definisano u modulima prije njega
(u funkcijama, koje se izvršavaju tek na klik, smije koristiti sve).

## Rad

Najlakše preko `.bat` fajlova u korijenu foldera (dvoklik):

| Fajl | Šta radi |
|---|---|
| `Pokreni.bat` | pokreće aplikaciju iz izvornog koda (moduli iz `src\`), za probu izmjena |
| `Testiraj.bat` | provjere izvornog koda (bez pokretanja aplikacije i bez baze) |
| `Build.bat` | provjere, pa izdanje `dist\CerIT.ps1` i `dist\CerIT.exe` (pokretač za PowerShell 7.6) |

Sva tri `.bat` fajla koriste **pwsh.exe 7.6** (PATH ili `%ProgramFiles%\PowerShell\7`). Za `.exe` ne treba ništa dodatno
(csc iz .NET Frameworka 4.x je na svakom Windowsu). Ikona `.exe`-a je `%APPDATA%\CerIT\ikona.ico` ili `resursi\CerIT.ico`.
`config.ini` se uvijek koristi iz foldera u kome je `.ps1` ili `.exe`.

Isto, ručno iz PowerShella:

**Pokretanje iz izvornog koda** (za razvoj; `config.ini` se koristi iz foldera `CerIT\`):

```
pwsh.exe -STA -NoProfile -ExecutionPolicy Bypass -File .\CerIT.ps1
```

**Provjere** (sintaksa, kodiranje, resursi, XAML - i učitavanje svakog prozora u WPF-u, boje teme, imena elemenata, funkcije, sastavljanje):

```
pwsh.exe -STA -NoProfile -ExecutionPolicy Bypass -File .\alati\Test-CerIT.ps1
```

**Izdanje** (jedan fajl, isti oblik kao do sada):

```
pwsh.exe -NoProfile -ExecutionPolicy Bypass -File .\alati\Build-CerIT.ps1 -Exe
```

Od 3.68.0 izdanje je bez komentara (uklanjaju se preko PowerShell tokenizera; provjera da je niz tokena ostao isti) i sa
**paketom resursa**: svi XAML, SQL, CSS, C# i slike idu u jedan sabijeni (Deflate) base64 blok na vrhu fajla, a `Get-CerPack`
ih raspakuje pri pokretanju (oko 0,1 s). Fajl je oko trećine manji i antivirus ga brže pregleda. Za čitljivo izdanje
(komentari i resursi kao ranije): `Build-CerIT.ps1 -Citljivo`.

Rezultat je `dist\CerIT.ps1` (i `dist\CerIT.exe`). Verzija nije u nazivu fajla: čita se iz `$AppVersion` u `src\01-Osnova.ps1`, a .exe je ima i u svojstvima fajla.
Izdanje se instalira kao i ranije: zamijeni se `.ps1` pored `config.ini`.

## Postupak za novu verziju

1. Izmjena u odgovarajućem modulu (`src\`), prozoru (`xaml\`) ili upitu (`sql\`).
2. `$AppVersion` u `src\01-Osnova.ps1` i opis u `src\00-Zaglavlje.ps1` (Istorija) i `CHANGELOG.md`.
3. `alati\Test-CerIT.ps1` - mora proći bez grešaka.
4. Probno pokretanje: `CerIT.ps1` (izvorni kod) ili sastavljeni `dist\CerIT.ps1`.
5. `alati\Build-CerIT.ps1` i isporuka fajla iz `dist\`.

## Pravila (konvencije)

- **Kodiranje:** svi `.ps1` fajlovi su UTF-8 **sa BOM-om** (Windows PowerShell 5.1 bez BOM-a pogrešno čita č, ć, ž, š, đ; i od 4.0.0 ga mora pročitati da bi se prebacio u pwsh 7.6).
- **PowerShell 7.6, sintaksa 5.1:** bez `??`, `?.`, `&&`, `||` i ternarnog `? :` (Test-CerIT 2b).
  `.xaml` i `.sql` se čitaju kao UTF-8 bez obzira na BOM. Prelom reda: CRLF.
- **Imena fajlova:** bez rezervisanih imena Windowsa (`CON`, `PRN`, `AUX`, `NUL`, `COM1`-`COM9`, `LPT1`-`LPT9`), ni sa
  ekstenzijom (npr. `prn.xaml` ne može postojati na Windowsu). `Test-CerIT.ps1` to provjerava.
- **Resursi:** prozor ili upit se iz koda učitava sa `$imeXaml = Get-CerText 'xaml\ime.xaml'` ili
  `$sqlIme = Get-CerText 'sql\Ime.sql'` - uvijek u jednom redu, na najvišem nivou modula.
  Build taj red zamjenjuje sadržajem fajla. Red u resursu ne smije počinjati sa `'@`.
- **XAML:** sve boje su `{DynamicResource ...Brush}` (tema ih mijenja u hodu); stilovi iz `styles.xaml` su
  `{StaticResource ...}`; `__RES__` u prozoru zamjenjuje se stilovima pri otvaranju.
- **Prefiksi promjenljivih po modulu:** `m`/`ln` prijava i Launcher, `s` Sesije, `w` Negativne zalihe, `o` Operacije
  (`oa` Artikli, `od` Dokumenti, `oo` Narudžbe...), `k` Šifarnici, `p` Podešavanja, `f` Kompanija.
  Zajedničko stanje aplikacije je u `$state`.
- **SQL:** parametri (nikad spajanje teksta od korisnika), bez `BEGIN/COMMIT TRANSACTION`; izmjene uz potvrdu sa spiskom
  i upis u audit log; poslije važnih upisa ponovo čitanje i provjera.
- **Upiti i UI:** upiti idu kroz `Invoke-OSql` (pozadinski runspace, prozor ostaje živ, indikator učitavanja).

## Sigurnost

- `config.ini` sadrži šifrovanu lozinku (DPAPI, samo za istog Windows korisnika) i ne stavlja se u Git ni dijeli.
- Kompanija: prije svake izmjene zaglavlja, slika i podataka vlastite firme pravi se rezervna kopija u
  `%APPDATA%\CerIT\Rezervne kopije`.

## Problemi i rješenja, Kontakti (tabele u bazi)

Od verzije 3.16 podaci su u bazi: `dbo._CerIT_Problemi` i `dbo._CerIT_Kontakti`. Tabele pravi
`SETUP_-_Cer_IT_problemi_i_kontakti.sql` (jednom, na serveru, u Pantheon bazi; može se pokrenuti ponovo). Svaka izmjena se
odmah upisuje u bazu; ko je i kada dodao i zadnji mijenjao zapis piše u samoj tabeli (Windows korisnik). Istovremena izmjena
istog zapisa sa dva računara se prepoznaje (`rowversion`) i aplikacija pita čija verzija ostaje. Nema lokalnih fajlova ni
rezervnih kopija. Podaci iz 3.14 / 3.15 (`problemi.json`, `kontakti.json`) se nude za prenos pri prvom otvaranju modula
dok je tabela prazna; fajl poslije prenosa dobija nastavak `.preneseno`.

Uvoz iz Excela ima ključ: kod Kontakata mobilni broj (kolona B), kod Problema broj problema (kolona A). Novi zapisi se
dodaju, postojeći dopunjuju (prazna ćelija ne briše ništa). Isti mobilni broj ne može imati dva kontakta - to čuva i baza
(jedinstveni indeks iz SETUP-a). Šablon za uvoz i izvoz u Excel imaju isti raspored kolona.

## Cijene i akcije (dokumenti akcija u bazi)

Od verzije 3.25 svaki uvoz akcija iz Excela, svako uklanjanje akcijskih popusta i svako vraćanje se upisuje kao dokument
Cer IT-a: `dbo._CerIT_Akcije` (zaglavlje) i `dbo._CerIT_AkcijeStavke` (artikal + objekat, kolona Akcijski popust prije i
poslije). Tabele pravi `server\SETUP_-_Cer_IT_akcije.sql` (jednom, na serveru; može se pokrenuti ponovo). Bez njih uvoz i
uklanjanje nisu dozvoljeni. Prikaz Dokumenti pokazuje te dokumente zajedno sa nivelacijama iz Pantheona; vraćanje vraća
samo cijene koje od tog dokumenta niko nije mijenjao. Mijenja se samo kolona Akcijski popust (anDiscount, adDiscountBegin,
adDiscountEnd, po izboru cijene sa popustom); Cijena 3 (anWSPrice2) nikad - ako je triger promijeni, SQL je odmah vraća.

## SQL prijave i evidencija izmjena (veza sa korisnikom Pantheona)

Od verzije 3.49 SQL prijava koja nije korisnik Pantheona (npr. administratorska `ADMIN`, samo SQL autentifikacija)
se u Šifarnici - SQL prijave može povezati sa korisnikom Pantheona (npr. `MARKO`). Veze su u `dbo._CerIT_Prijave`
(`server\SETUP_-_Cer_IT_prijave.sql`, jednom na serveru; može se pokrenuti ponovo). Pri prijavi Cer IT pročita vezu i
upisuje korisnika u `SESSION_CONTEXT` svake konekcije (`CerIT.Korisnik`); upiti Cer IT-a koji pišu `anUserIns` / `anUserChg`
uzimaju njega, a bez veze korisnika Pantheona iste prijave (`$CerUidSql`). Izmjene artikala iz Cer IT-a (Artikli - izmjena,
prozor artikla, Webshop, slike) upisuju i `adTimeChg` / `anUserChg`. Prijava koja je i sama korisnik Pantheona ne treba vezu.
Lozinku korisnika Pantheona mijenja samo Pantheon (čuva je šifrovanu) - Cer IT je ne postavlja.
Brisanje prijave (3.50): `DROP LOGIN`, pa po izboru korisnici te prijave u svim bazama i veza; korisnika Pantheona briše
Korisnici - Obriši. Više označenih prijava (3.51, Opcije / desni klik): uloge u bazi, uloge na serveru, brisanje - izmjene
uloga su samo `ALTER ROLE` / `ALTER SERVER ROLE` (bez `ALTER LOGIN`, lozinka se ne dira); korisnik Pantheona ostaje u
PAUserRole ili PAAdminRole.

## Izvještaji - detalji slanja (log slanja u bazi)

Od verzije 3.54 (server `Posalji-Izvjestaje.ps1` 1.25.0) skripta na serveru za svako slanje upisuje i detalje u
`dbo._Izvjestaji_LogDetalji` (`server\SETUP_-_Cer_IT_log_slanja.sql`, jednom na serveru; može se pokrenuti ponovo): naslov,
primaoce, tekst mejla sa potpisom, prilog (više priloga = .zip), snimak pravila, fazu i punu grešku, trajanje, računar,
verziju skripte i ko je tražio ručno slanje. U Cer IT-u: Izvještaji - Zadnja slanja, dvoklik na red. Prilog i tekst mejla
se čuvaju `dbo._Izvjestaji_Postavke.anDanaPriloga` dana (prazno = 60; 0 = prilozi se ne čuvaju); ostali detalji ostaju. Bez
tabele sve radi kao prije (samo osnovni log).

## Logovi Pantheona (Operacije, 3.55.0)

Stranica **Logovi** samo čita zapise koje Pantheon već vodi - ništa se ne upisuje i ne mijenja šema baze:
`tPA_SysLog` (prijave), `tPA_sysLogEvents` (Dnevnik događaja - otvaranja), `tPA_ReportLog` (ispisi), `adTimeIns` / `anUserIns`
osnovnih tabela (novi zapisi), `_Undo` tabele (izmjene i brisanja; red istorije čuva vrijednosti **prije** izmjene,
`_dl_LastCh` = kada, `_dl_TypeCh` = U / D, `_dl_UserCh` = ko) i `tPA_PrimaryKeyStringDeletes` (obrisani ključevi).
Okidači `_Undo` rade samo za izmjene iz Pantheona, pa izmjene iz Cer IT-a ili SQL-a ostaju samo kao zadnja izmjena (`adTimeChg` / `anUserChg`).
Upit se sastavlja u aplikaciji (`New-OLogQuery`) prema `sql\LogMeta.sql` (postojeće tabele, kolone, vodeće kolone indeksa,
veličina): velike tabele istorije se čitaju samo po vremenu ili ključu dokumenta, male po periodu; svaki izvor je u svom
`TRY` / `CATCH`; privremene tabele su u kolaciji baze (`COLLATE DATABASE_DEFAULT`). Detalji (`New-OLogDetailSql`) čitaju
istoriju jednog zapisa i porede susjedne verzije. Imena korisnika su iz `tHE_SetSubjContact` (`sql\LogKorisnici.sql`).

## Pretraga aplikacije i ručni SQL upit (3.56.0)

Polje pretrage u traci (Ctrl+K) traži u podacima koji su već učitani (moduli, kontakti, korisnici, kontakt osobe, SQL prijave,
kupci, objekti, izvještaji, problemi) i - u pozadini, kad se kucanje smiri - u bazi (`sql\GsTrazi.sql`: artikli po identu,
nazivu, šifri i barkodu; dokumenti i narudžbenice po broju; `READ UNCOMMITTED`, samo čitanje). Novo slovo poništava prethodni
upit (`SqlCommand.Cancel`), poseban runspace - ne čeka se i ne blokira rad. Vrste pretrage (čipovi, Tab / Shift+Tab) suze
pretragu na jednu grupu. Nedavno otvoreni rezultati se čuvaju samo na računaru korisnika
(`%APPDATA%\CerIT\pretraga-istorija.json`, najviše 30; prikaz 6).

Prekidač **SQL** (samo administrator): upit se prije slanja provjerava (`Test-CerSqlManual` u `42-Rucni-SQL.ps1`) - mora
početi sa SELECT / WITH (DECLARE, SET, IF, BEGIN, PRINT), a ne smije imati izmjene baze, procedure, transakcije ni GO
(komentari, tekst pod navodnicima i [nazivi] se ne gledaju; #privremene i @tabele su dozvoljene). Rezultat je u prozoru
*Ručni SQL upit* (do 50.000 redova po rezultatu, poruke, izvoz, kopiranje); upit i ishod idu u audit log.

## Novo korisničko ime korisnika Pantheona (3.57.0)

Korisnik Pantheona se na SQL Server prijavljuje svojim korisničkim imenom (`tHE_SetSubjContact.acUserId` = naziv SQL prijave),
pa se ime mijenja na oba mjesta zajedno (`sql\KSqlLoginRename.sql`, iz Korisnici ili SQL prijave): `ALTER LOGIN … WITH NAME`,
`ALTER USER … WITH NAME` u bazama, pa u svakoj bazi gdje je korisnik Pantheona sve tabele sa kolonom `acUserId` /
`acUserIdRLS` (pronalaze se iz `sys.columns`; bez `_Undo` i `_CerIT_` tabela), samo redovi tog korisnika (uz `anUserId` =
njegov Id). Lozinka se ne dira. Prije izmjene: korisnik bez sesija, novi naziv nigdje ne postoji (prijava, korisnik baze,
korisnik Pantheona, ijedan red tih tabela), samo ASCII (dio kolona je `varchar`), prava UPDATE / ALTER ANY USER. Bez
transakcije: koraci se pamte i, ako jedan ne uspije, urađeni se vraćaju obrnutim redom (svaki korak u rezultatu i audit logu).
Korisnici prijave se preimenuju i u `master` / `msdb`; prazna šema istog naziva (bez prava, nije podrazumijevana drugima) se
zamjenjuje šemom novog naziva. Svoja prijava (Cer IT u SQL načinu prijave): poslije uspjeha `Update-CerOwnSqlLogin` mijenja
`$state.SqlUser` (sve nove konekcije - `Pooling = false`), `config.ini [Prijava] SqlNalog` i polje na prijavi (prvo `IniSaved`,
da se zapamćena lozinka ne obriše).

## Prodaja, prilog i ponovno slanje (3.60.0)

Prodaja (`PROD_*`): artikli u tabeli kao Prati artikal (`Initialize-ORepSalesArt`, `Show-ORepArtPicker ... 'PRODAJA'`) i ident po
obrascu (`RuIdenti`) se čuvaju zajedno u `acParametri.identi` (zarez; do 2000 artikala). Kolone u dokumentu (`acParametri.kolone`,
ključevi kao `$SalesColCat` / `$SalesColAllowed` u skripti; bez ključa = osnovne `$SalesColDefault`), `slikaPx` kad je Slika.
Svi tipovi osim Prati artikal: `acParametri.format` (PDF / OBA; bez ključa = Excel) i `orijentacija` (USPRAVNO; bez ključa =
položena); u skripti `Write-ReportOut` / `Send-ReportOut` (Excel -> PDF `Write-CerPdf`). Ponovno slanje: kolone
`_Izvjestaji_Postavke` iz `SETUP_-_Cer_IT_ponovno_slanje.sql` (`anPonovi`, `acImapServer`, `anImapPort`, `anImapSsl` 1 = SSL,
2 = STARTTLS, 0 = bez, `anPonoviMin`; server upisuje `adPonoviKrug` / `acPonoviKrug`). Dugme u mejlu je `mailto:` na adresu
pošiljaoca sa naslovom `CERIT-R<pravilo>-<HMAC>` (ključ `ponovi.kljuc`, DPAPI na serveru); skripta u svakom krugu čita
nepročitane poruke (IMAP, `CerImap`), provjerava potpis, pošiljaoca (primalac ili CC pravila) i razmak, upisuje zahtjev
(`PRAVILO`, `acUserIns` = `Mejl: ...`) i označava poruku pročitanom. Provjeri prijem = zahtjev `IMAP`.
Ctrl+K: `Get-CerGsDocIdents` -> `GsTrazi.sql` `@dids` (dokumenti / narudžbenice sa artiklom, najnoviji prvi).

3.61.0: spisak artikala je zajednički kod (`Initialize-ORepArtList`, `$r.AL`; prefiks kontrola `RuS` = Prodaja, `RuOA` = Obračun);
Obračun ga čuva kao niz `acParametri.identi` (server 1.28.0: `@idl` u `$sqlObracun`, app: `sql\RepObrCheck.sql`). Izbor formata
(`RuFmtPanel`) i zaglavlje pregleda (`RuPrevHead`) su u skrivenoj kartici `RuFmtCard` i `Move-ORepFmtPanel` ih pri otvaranju premjesti
u karticu izgleda tipa (`$RepLayCards`); `Update-ORepLayCardFormat` mijenja naslov, dodatke i pregled; `Show-ORepPdfPreview` crta
pregled PDF strane iz iste specifikacije kao `Show-OXlsxPreview`. Server 1.28.0: PDF u C# (`[CerPdf]::Write`, isti izlaz kao PowerShell
1.27.0), zahtjev u obradi `acStatus` = RADI / CEKA (poruka u `acPoruka`; aplikacija je prikazuje u `Wait-ORepRequests`), ostali RADI na
početku kruga -> GREŠKA.

3.62.0: kartica Dokument u prilogu - `Move-ORepFmtPanel` premješta `RuFmtSeg` ispod naslova kartice tipa, `RuFmtOrientPanel` u
`Ru?OrientHost` (pored Raspored redova), `RuFmtHint` i `RuPrevHead` iznad pregleda. Kolone: `New-ORepColCard` / `Set-ORepColCardItems`
(`$r.OCC` Obračun - `acParametri.kolone`, ključevi `$RepObrColCat` = `$ObrColCat` u skripti; `$r.QCC` Vlastiti upit -
`acParametri.bezKolona`), Bez prodaje u kartici prodaje (`Get-ORepSalesColSpec`, `acParametri.koloneNeprodati` = `$UnsoldColCat`).
Artikli - Akcija (atribut): `sql\OpArtOutlet.sql` sa `@attName` (Outlet / Akcija), vrijednost različita od prazne dodaje atribut.

## Izgled tabela, animacije i efekti (3.72.0)

Izgled tabele (06 i `Posalji-Izvjestaje.ps1`, isti kod): `$TblThemes` (9 tema u 3.72.0, 27 od 3.74.0: Base, Deep, Light, Zebra), `$TblHeads`
(PUNO / SVIJETLO / LINIJA / SIVO), `$TblGrids` (BEZ / REDOVI / MREZA); `Get-TblLook` daje boje ili `$null` (kao ranije).
`$TblLook` čitaju `Write-Xlsx` (na kraju `Set-XlsxTblLook`: novi font, podloga i okvir za stil zaglavlja - drugi `xf` u
`cellXfs`, `dxfs` i `conditionalFormatting` na listovima sa `autoFilter`: `MOD(ROW(),2)=1` za osjenčene redove - ne kad tabela
ima boje grupa - i `TRUE` za linije) i `Write-CerPdf` (`CerPdfOpt.HeadBg`, `HeadFg`, `HeadLine`, `HeadLineW`, `ZebraBg`,
`GridColor`, `Grid` -1 / 0 / 1 / 2; akcent = Base). Cer IT: `$TblLook` iz config.ini `[Izvoz] Tabela*` (`$TblIni`, 02), ide i u
pozadinski runspace (`Get-XlsxBgVars`); `Export-CerPdf` (34, Microsoft Print to PDF) uzima `$opt.Look` ili `$TblLook`.
Server: `Get-RuleParams` / `Get-WatchParams` postave `$script:TblLook = Get-RuleTblLook` (acParametri.izgledTabele).
Izbor: `New-CerTblPicker` (06; krugovi tema - `Get-CerTblSwatchTemplate`, zaglavlje, linije, redovi, mali pregled
`New-CerTblMiniPreview`) u Podešavanjima (`TblHostP`, `-Preview`), prozorima za mejl / izvoz (`MlTblHost`, `Save-CerTblPref`),
PDF ispisu (`PoTblHost`, `-Simple`) i pravilu (`RuTblHost`, `Get-ORepTblLook`; pregledi `Show-ORepPdfPreview` /
`Show-OXlsxPreview` imaju parametar `$Look`: 'AUTO' = `$TblLook`, `$null` = kao ranije).

Animacije i efekti (05): `$state.AnimOn`, `AnimSpeed` (0,6 / 1 / 1,6), `CardLift`, `BadgeMode` iz config.ini
`[Izgled]` (`$FxIni`, 02). `Test-CerAnimOn` (i Windows: `ClientAreaAnimation`), `Get-CerAnimDur`, `New-CerAnim` (CubicEase).
Polje u kome se piše ima samo ivicu u boji teme (`AccentBrush`, 1,5 px); sjaj oko polja iz 3.72 je uklonjen u 4.1.0. `Add-CerLift` / `Set-CerLift` (kartice Početne), `Invoke-CerAppear` (stranica u
`Show-CerPage`, Početna pri povratku, prognoza). Bedževi: `BadgeCell`, `AkcBadgeCell`, `LogBadgeCell` imaju `PillBg` sa
`Opacity = BadgeFillOpacity` i `BadgePad` (resursi u styles.xaml, `Set-WindowTheme` ih postavi prema `BadgeMode`).

## PowerShell 7.6 i pokretač CerIT.exe (4.0.0)

Cer IT radi na **PowerShellu 7.6+** (pwsh.exe, .NET 10 LTS, podrška do novembra 2028). `01-Osnova.ps1` na početku provjeri verziju:
u Windows PowerShellu 5.1 (ili starijem PowerShellu 7) potraži pwsh 7.6 (`Find-CerPwsh`: registar
`HKLM\SOFTWARE\Microsoft\PowerShellCore\InstalledVersions`, Program Files, PATH, Microsoft Store) i pokrene isti fajl u njemu
(`CERIT_RELAUNCH` sprječava petlju), inače poruka sa uputstvom (`winget install --id Microsoft.PowerShell --source winget`). Zato
izvorni kod mora ostati čitljiv i za 5.1: `Test-CerIT` (2b) odbija `??`, `?.`, `&&`, `||` i ternarni `? :`.

**CerIT.exe** (`alati\CerPokretac.cs`, C# 5) prevodi `Build-CerIT.ps1 -Exe` csc-om iz .NET Frameworka 4.x
(`%WINDIR%\Microsoft.NET\Framework64\v4.0.30319\csc.exe`). `dist\CerIT.ps1` je ugrađen kao gzip resurs `CerIT.ps1.gz`, a verzija
fajla je `$AppVersion` (objava je provjerava). Pri pokretanju se skripta raspakuje u `%LOCALAPPDATA%\CerIT\app\CerIT-<verzija>-<hash>.ps1`
(SHA-256 pri svakom pokretanju, stare verzije se brišu). Zatim se pokrene
`pwsh -NoLogo -NoProfile -NonInteractive -STA -ExecutionPolicy Bypass -WindowStyle Hidden -Command ". ([scriptblock]::Create(...))"` sa
`CreateNoWindow`. Skripta se izvršava u globalnom opsegu, kao ranije u ps2exe-u, pa izvršna politika za fajlove ne smeta.
`CERIT_EXE` je putanja `.exe`-a (`$CerExe`: `config.ini`, ažuriranje, prečica), a `CERIT_SCRIPT` raspakovana skripta. Greška u prvih
20 s ide u `%LOCALAPPDATA%\CerIT\pokretac.log` i u poruku.

Razlike prema 5.1 koje kod pokriva:

- `NetCredContext` koristi `ImpersonateLoggedOnUser` / `RevertToSelf` (nema `WindowsImpersonationContext`).
- `Add-CerType` sa referencama dodaje sklopove iz `$PSHOME\ref` (PowerShell 7 tada ne dodaje svoje). Ključ keša sadrži verziju
  PowerShella i .NET-a.
- `$PSDefaultParameterValues['ConvertFrom-Json:DateKind'] = 'String'` (datumi ostaju tekst).
- Procesi (pomoćni program ažuriranja, ponovno pokretanje) idu preko `ProcessStartInfo` sa `CreateNoWindow`, bez konzole.

Stil kontrola **Windows 11 Fluent** (`Update-CerFluent`, 04): iz `PresentationFramework.Fluent` (Themes/Fluent.Light ili .Dark,
prema temi) u novi rječnik idu sve boje, četke i imenovani stilovi, a od podrazumijevanih stilova samo `$CerFluentTypes`. Bez
Window, TextBlock, DataGrid i ostalih: zaglavlje kolone ima filter. Rječnik se doda u resurse aplikacije poslije `styles.xaml`, pa
ima prednost. `Set-CerFluentAccent` četke u boji akcenta Windowsa (`SystemColors.AccentColor*`) prebaci na nijanse akcenta Cer IT-a.
Prati temu i akcent (`Set-WindowTheme`); `[Izgled] Kontrole = FLUENT`.
4.1.0: rječnik se učita prije prvog prozora (kraj 05), pa i prozori napravljeni na početku dobiju Fluent; uz podrazumijevane
stilove dobiju ga i imenovani stilovi Cer IT-a `AccentButton`, `BtnBase` (DefaultButtonStyle) i `MultiLineBox`
(DefaultTextBoxStyle). Bez stilova u resursima aplikacije (`$SharedStyles`) Fluent se ne uključuje (stilovi po prozoru bi imali
prednost); svaka greška ide u audit.log (`FLUENT STIL: ...`), a uspjeh sa brojem stilova (`FLUENT ucitan`) - i u napomenu
u Podešavanjima (`Update-PCtlHint`).

Server `Posalji-Izvjestaje.ps1` (1.49.0) radi u oba; posao SQL Server Agenta može ostati na `powershell.exe` ili preći na
`"C:\Program Files\PowerShell\7\pwsh.exe" -NoProfile -ExecutionPolicy Bypass -File "C:\CEROVO\Izvjestaji\Posalji-Izvjestaje.ps1"`.

## Windows 11 ponašanje, gotovi stilovi tabela i zaglavlje firme (3.74.0)

Animacije prozora: `NoTransitions` (DWMWA_TRANSITIONS_FORCEDISABLED) samo za stranicu ugrađenu u Početnu (`Add-Chrome`, 05), pa
minimizovanje / uvećanje imaju sistemsku animaciju. Snap Layouts: `[CerSnap]::Attach` (01, `Add-MacChrome` kad je dugme Uvećaj
uključeno) - `WM_NCHITTEST` nad dugmetom vraća `HTMAXBUTTON` (child stranica `HTTRANSPARENT`, pa odgovara Početna), dugme dobije
`Selector.IsSelected` (izgled kao hover u šablonu `CaptionButton`), `WM_NCLBUTTONUP` podigne `Click`; `Update-CerPageZoomGlyph` (38).
Prelaz stranica: `Invoke-CerTransition` (05; ULAZ / KLIZANJE / UVECANJE / PRETAPANJE / BEZ, ExponentialEase, `-Inner` = pola
pomaka) iz `Show-CerPage`, `Invoke-FadeIn` (04: kartice i stranice modula) i povratka na Početnu; `$state.PageTrans` iz
`[Izgled] PrelazStranica`. Meniji: `PopupAnimation="{DynamicResource CerPopupAnim}"` (`Set-WindowTheme`: Fade / None).
Liste: implicitni stilovi `ListBox` i `ListBoxItem` u styles.xaml (bez njih tekst je bio `SystemColors.ControlTextBrush`).

Tabele: `$TblDens` (NORMALNO / ZBIJENO / PROZRACNO; `Get-TblLook` peti parametar - `PdfFont` / `PdfPad`, Excel visina reda 20),
zaglavlja TAMNO i OKVIR (`HeadBox`: okvir ćelija zaglavlja u Excelu, `CerPdfOpt.HeadBox` u PDF-u). Nove boje imaju samo Base -
`Get-TblMix` izračuna Deep, Light i Zebra. Izbor: `New-CerTblPicker` - `$TblPresets` (pločice `Get-CerTblTileTemplate`,
`New-CerTblMiniPreview -Tiny`), krugovi boja, Zaglavlje / Linije / Gustina, prekidač redova. Pravilo: `RuTblPanel` (izgled tabele i
`RuFirmSeg`) premješta `Move-ORepFmtPanel` ispred `RuFmtHint`, kod Prati artikal `Initialize-ORepTblPick -Watch` ispod `RuWFmtHint`;
čuva se `acParametri.izgledTabele.gustina` i `acParametri.zaglavljeFirme` (PRVA / SVAKA; `Get-ORepFirmNum`). Pregledi
`Show-ORepPdfPreview` / `Show-OXlsxPreview` imaju `-Firm` (`New-CerFirmPreview`: logo i tekst iz `Get-PrnCompanyDb` kad su učitani).

Zaglavlje firme na serveru: `Get-RuleFirmHead` (u `Get-RuleParams` / `Get-WatchParams`, `$script:FirmHead`), podaci jednom po
pokretanju `Get-FirmHeadData` (`tPA_SysParam`: `acCompanyPrtTextA` / `B` - RTF u tekst `ConvertFrom-CerRtfText`, i bez Windows
Formsa; logo `acCompanyImage`, inače `acCustomLogoImage` - `ConvertTo-FirmLogo`: JPEG za PDF, PNG za Excel, do 600 px). PDF:
`CerPdfOpt.FirmHead` 1 / 2, `FirmLogo`, `FirmTextA`, `FirmTextB` (`firm` u `CerPdf.Write`: logo lijevo, tekst desno, linija; bez
CEROVO u uglu te strane). Excel: `Set-XlsxLetterhead` (06 i server, prije `Set-XlsxTblLook`) - list se pomjeri za 2 reda (ćelije,
dimenzija, zamrznuti dio, filter, spojene ćelije, sidra slika, `_FilterDatabase`), red 1 = spojene ćelije sa tekstom desno, logo
`oneCellAnchor` u postojećem ili novom crtežu (`xl/media/cer_firma.png`). Teme kartica: 19 (`$AnaThemes` = `$RepLookThemes`).

## Pravi jedan prozor (3.71.0)

`$state.OneWin` (config.ini `[Izgled] JedanProzor`, podrazumijevano 1; `$OneWinStart` u 02). Prozor modula se pri prvom prikazu
pretvori u **child prozor** Početne (`Initialize-CerChild`, 38): bez okvira, trake zadataka i najmanje veličine, unutrašnji meni
i dugme Početna skriveni, pa `[WinChrome]::MakeChild` (01: `SetParent`, `WS_CHILD`, bez `WS_POPUP` / naslova / okvira). Položaj:
`Update-CerChildPos` - dio Početne desno od bočnog menija (`$state.CerHostEl`, element koji je bio sadržaj Početne prije menija),
preračunat u piksele (`TransformToDevice`), `[WinChrome]::PlaceChild`; prati `SizeChanged` tog dijela (`Register-CerShellEvents`).
`Show-CerPage` (iz `Show-CerMain`): potvrda napuštanja, ugradnja, prikaz nove stranice iznad stare, zatvaranje stare (`Close-CerPage`
= `Close` uz `CerNavClosing`), fokus u stranicu (`[WinChrome]::FocusHwnd`), naslov Početne = naslov stranice (`Set-CerShellTitle`).
`$state.CerPageWin` = trenutna stranica, `$state.CerChild` = id prozora -> HWND. Za stranicu je "gornji" prozor Početna:
`Get-CerTopWin` / `Get-CerOwner` (05; vlasnik svih dijaloga - `.Owner = (Get-CerOwner X)`, pomjeranje i dugmad macOS trake),
`Test-CerWinActive` (umjesto `IsActive`: stranica je aktivna kad je Početna aktivna). Bočni meni postoji samo u Početni
(`Get-CerSidePageWin`, `Update-CerSideSel`). Child stranica nema staklo (`Set-WindowCaption`: puna pozadina). Ako ugradnja ne
uspije, `$state.OneWin = $false` do kraja rada (način iz 3.70) i zapis u audit.log.

Vremenska prognoza (09): kartica `WxCardL` u `launcher.xaml`, `$CerWxWorker` u posebnom runspace-u (poznata mjesta u Crnoj Gori
bez upita, inače Open-Meteo geocoding; Open-Meteo forecast, rezerva MET Norway; `HttpWebRequest` - sistemski proxy, `[Pocetna] Proxy`,
bez proxyja, način koji proradi u `$global:CerWxMode`; razlog greške u `$state.Wx.Detail` i audit.log; timeout 10 s, brojevi u URL-u `InvariantCulture`), `$state.WxPoll` (250 ms)
preuzme rezultat, `Update-CerWxView` iscrta (ikonice su vektorske, `Get-CerWxIconXaml`, WMO šifre u `Get-CerWxKind`).
Keš 30 minuta, poslije greške 10 minuta; `Set-CerWxConfig` (Podešavanja - Početna) upisuje `[Pocetna] Vrijeme` / `Grad`.

Da li ste znali? (09, 4.1.0 / 4.2.0): kartica `FactCardL` u `launcher.xaml`, u mrežici `HomeTopL` zajedno sa prognozom
(`Update-CerHomeTop`: u redu, ispod / iznad, ili u `FactBottomL` na dnu Početne; u redu samo kad su obje vidljive i širina je bar
860). `resursi\zanimljivosti.txt` (UTF-8, tab): redovi `@tema` (ključ, naziv, boja, Lucide putanja 24 × 24) i zanimljivosti (tema,
pitanje ili prazno, naslov, tekst, izvor, više = https adresa ili pojam za pretragu `sh.wikipedia.org`; preuzete imaju i sedmu
kolonu - porijeklo). `Read-CerFacts` / `Get-CerFactData` (ugrađene + `%LOCALAPPDATA%\CerIT\zanimljivosti-online.txt`, bez duplikata
po ključu `Get-CerFactKey`), `Reset-CerFactOrder` (nasumično ili redom, iste teme ne idu zaredom, prvo nevidjene -
`zanimljivosti-vidjene.txt`), `Show-CerFact`, `Update-CerFactView`, `$state.FactTimer` (250 ms, samo uz automatsku smjenu).
Podešavanja: `$FactCfgDefs` (02) → `$state.Fact.Cfg`, `Set-CerFactOpt` / `Invoke-CerFactOptChanged`; odjeljak `CardFactP` u `set.xaml`
(`Initialize-PFact`, `Update-PFact`, 30). Dopuna: `$CerFactWorker` u posebnom runspace-u (Wikipedia bs REST `feed/onthisday`, Wikipedia sr
`action=parse` šablona Da li ste znali + preslovljavanje u latinicu, dodatna zbirka sa `[Pocetna] ZanimljivostiUrl`; proxy kao prognoza,
odgovor do 4 MB), `$state.FactPoll` preuzme rezultat, `Add-CerFactOnline` doda nove u fajl; `Test-CerFactDue` / `$state.FactNetTimer`
(30 min). Testovi bez WPF-a: čitanje, podešavanja, redoslijed, vidjene, trajanje, adrese, radnik sa lažnim odgovorima, spajanje.

Prozor za potvrdu (07, 4.2.0): `dialog.xaml` je providan prozor bez okvira (`AllowsTransparency`) preko sadržaja vlasnika
(položaj iz `PointToScreen` + `TransformFromDevice`) sa zatamnjenjem `DimBrush` i karticom; bez vlasnika - samo kartica na sredini.
`New-CerDlg` (vrsta danger / confirm / info / error / ok, boja i Lucide ikonica - `Get-CerDlgIcon` po riječima naslova i dugmeta),
`Show-CerDlg` (animacija ulaska, klik van kartice je protrese). `Show-Confirm`, `Show-ConfirmCheck` i `Show-CerInfo` zadržavaju
isti poziv i rezultat. `Add-Chrome` se ne poziva (boja pozadine prozora bi pokvarila providnost).

Vrh prozora (04, 4.2.0): `Get-CerBarLook` (boja trake = mješavina boje trake teme i izabrane boje po nijansi; tekst bijeli ili crni po
boljem kontrastu na oba kraja prelaza), `Set-CerBarRes` stavi četke (`AppBarBrush`, `TextBrush`, `MutedBrush`, `ControlBrush`...) u resurse
elementa `TitleBar` svakog prozora, `Sync-CerPopupRes` vrati rezultatima pretrage boje prozora; `Set-WindowCaption` boji i naslovnu traku
Windowsa. `Set-AppBar` upisuje `[Izgled] VrhBoja` / `VrhNijansa` / `VrhPrelaz`.

Oblici ispisa (33, 4.4.0): `Get-FrDbReport` (`sql\FirmaRepOne.sql`) čita oblik, `ConvertFrom-FReportData` raspakuje, a
`ConvertFrom-FrBytes` daje tekst (UTF-8 ili bajt po bajt ISO-8859-1; `ConvertTo-FrBytes` vraća iste bajtove). `Read-FrReport`
čita TfrxReport XML (strane, trake, memo, linije, oblici, slike iz `Picture.PropData`; `get_Name()` jer PowerShell za XML
element sa atributom Name vraća atribut). `Invoke-FrRenderPage` crta stranu kroz Px* (trake po položaju, trake sa podacima
ponovljene, podnožje na dnu; izrazi `[x."polje"]` kao `‹polje›`). `Get-FrRoles` + `Convert-FrDesign` mijenjaju samo atribute
(`Set-FrAttrs`: regex po `Name`, ostatak teksta netaknut; dvaput isti nacrt = isti kod). `Copy-FrDbReport`: kolone iz
`sys.columns` (bez identity / izračunatih), `INSERT ... SELECT ... WHERE NOT EXISTS` za tPA_Reports, tPA_ReportDocType,
tPA_ReportsUserSecurity i tPA_ReportsUserGroupSecurity, svaki korak za sebe (bez transakcije). Prozor: `xaml\oblik.xaml`.

Brisanje oblika (33, 4.6.0): `Get-FRepDeletePlan` (`sql\FirmaRepDelCheck.sql`: anCanDelete, anDefault, veze, prava, meni `tPA_SysReport*`,
ostale reference iz `tPA_SysRef` i stranih ključeva dinamički; `sql\FirmaRepDelLog.sql` broj štampi sa `NOLOCK`, 25 s), `Save-FRepDeleteBackup`
(`sql\FirmaRepBackup.sql` -> DataSet `CerITObrisaniOblik` sa šemom, čitanje nazad), `sql\FirmaRepDelete.sql` (bez transakcije: prava,
veze, red; uslovi ponovo u WHERE), `Restore-FRepLinks` / `Restore-FRepDeleted` (`Add-FRepRows`: kolone = presjek kopije i tabele bez
identity / izračunatih, tip parametra iz `sys.columns`, `NOT EXISTS`, po 40 redova). `Import-FRepFiles` prepoznaje korijen kopije.
4.7.0: zaštićen (anCanDelete = 0) nije prepreka nego oznaka `Prot` u planu; briše se samo uz kvačicu (`Show-ConfirmCheck`), `@f = 1`
u `FirmaRepDelete.sql`. `Rename-FRep` (`Show-CerPrompt` iz 07): `UPDATE tPA_Reports SET acName, adTimeChg, anUserChg`.

Nacrt iz koda i fontovi (33, 4.7.0): `Get-FrDesignFromCode` - za svaku ulogu iz `Get-FrRoles` najčešći font, debljina, boja, pozadina i
okvir (`Get-FrMode`), linije i oblici; boja nacrta = najčešća zasićena boja (`Get-FrHexInfo`), raspored za PDF najbliži ugrađenim.
`Save-FrDesignToFile` / `Remove-FrDesignFromFile` (`nacrti-ispisa.xml` pored `config.ini`, element `uloga`), `Get-PrnDesignRoles` (23) čita
uloge, `Convert-FrDesign` ih primjenjuje kad postoje. `Get-FrFontUse` + `Convert-FrFontSwap` (samo `\sFont.Name="..."`, bez simbola i
barkoda za "sve"). Pretraga: `Find-FrEdText` + `Update-FrFindMark` (Canvas iznad TextBox-a, `GetRectFromCharacterIndex`). Pregled:
`Write-FrObjectSafe` (greška polja -> crveni okvir, `$p.Errs`), `New-FrPageBitmap` najviše 14000 px visine.

Stil polja i visina teksta (33, 4.8.0): `Get-FrStyleTargets` (kolone iz `Get-FrTables`, redovi i trake ispod stavke, sva polja po trakama),
`Convert-FrStyle` (samo atributi izabranih polja, samo stvarne promjene; `ParentFont="False"` uz font trake), `Get-FrStyleNow`, `Get-FrDocColors`.
Kartica: `Initialize-FrStyleUi`, `Get-FrStOpts`, `Build-FrStyleList`, `Select-FrStObject` (klik na pregled), `Invoke-FrStyleApply`, `Undo-FrStyle`.
`Repair-FrTextFit` (stari i novi kod): za polja sa promijenjenim fontom / veličinom `Get-FrFitBase` (visina slova u cijelim poenima,
ćelija fonta iz `Get-FrFontCell` - GDI+ ili tabela, razmak redova, poravnanje, rastezanje, broj redova) i `Get-FrFitFix` (koliko više treba
zadnjem redu i čime: LineSpacing, Height / Top, visina trake). Zovu ga `Convert-FrFontSwap`, `Convert-FrStyle` i `Convert-FrDesign`.

Analiza (33, 4.6.0): `Get-FrPerf` - trake po stavci (`Get-FrRowBands`: trake sa podacima + Child lanac), `sqlexp` po stavci
(`Get-FrSqlField`, isti red više puta; 4.6.1: i u procedurama skripte koje te trake / polja pozivaju - `Get-FrScriptProc`), slike, RTF, ugnježdene trake sa podacima, skripte (prazne procedure iz `ScriptText`),
`[TotalPages#]`, Excel mreža (`Get-FrGridStat`: različite x-ivice vs grupe na 3 px), fontovi, nekorišteni dataseti; ocjena 100 - 25 / 10 / 3
po nalazu. `Get-FrAlignPlan` + `Convert-FrAlign`: polja kolone dobiju Left / Width natpisa iz zaglavlja (razlika do 6 px).

Uređivač koda (33, 4.9.0): `Cer.CodeBox` = AvalonEdit 6.3.2 (MIT) + `alati\editor\CerKod.cs`, preveden u `resursi\CerKod.dll.gz` (`alati\editor\Build-Editor.ps1`, samo kad se mijenja).
`Import-CerKod` ga učitava iz memorije, `Initialize-FrCodeBox` pravi. Kod se mijenja sa `SetCode` (ostaje u Ctrl+Z), učitava sa `LoadCode`. Uvećanje: `Set-FrZoom`, `Update-FrZoom`, cijeli ekran `Show-FrFull`
(prozor se sakrije, ne zatvori). Uvoz: `Show-FRepImport`, `Read-FRepImpFile` (fajl), `Update-FRepImpPlan` (radnja), `Invoke-FRepImport` (upis). Ikonice dugmadi: `Set-CerBtnIcon` (07).

Analiza za štampu (33, 4.8.2): `Get-FrPrint` - isti oblik rezultata kao `Get-FrPerf`, ocjena 100 - 25 / 8 / 2 po nalazu. Geometrija u px (96 dpi) prema
papiru i marginama; tekst: `Get-FrTextW` (GDI+, rezerva širine Ariala) + `Measure-FrLines` + `Get-FrFontCell`; podloga ispod teksta po redoslijedu crtanja,
kontrast `Get-FrContrast`; `Test-FrPrinted` (Visibility bez bita 4 / Printable). Preskače polja čiji je tekst isto što i ime (puni ih Pantheon), crte i razmake
za popunjavanje, i parove koje skripta uključuje / isključuje. `Get-FrPrintScore` (bajtovi) za spisak i potvrdu uvoza.

Komprimovani oblici (33, 4.8.2): `Test-FrPkz`, `ConvertFrom-FrPkz`, `ConvertTo-FrPkz` (zaglavlje originala + zlib, provjera raspakivanjem), `ConvertTo-FrStore`
(XML -> zapis koji oblik već ima; zovu ga uvoz, `Write-FrEdDb` i `Invoke-FrEdCopy`), `Test-FrWritable`, `Get-FrBackupExt`. Pretraga: `Get-FRepQuery` ->
`FirmaRepList.sql` (`@m`, `@k` tačne šifre, `@p` početak šifre, `@t` tekst). Decimalni zarez: `Get-FrNum` čita, `Set-FrAttrs` piše kao što oblik već ima.

Bočni meni (38, 4.8.2): `Set-CerSide` (širina, skupljen, `-Save` -> `[Izgled] MeniSirina` / `MeniSkupljen`), `Set-CerSideLook` (jedan prozor), `Move-CerSideGrip`
(prevlačenje `SbGrip`); Ctrl+B kroz `CerKeys.CtrlB` (01). Stranica modula prati širinu kroz `CerHostEl.SizeChanged`.

Fontovi nacrta (23, 4.6.0): `$PrnFonts` (H / HS = font i stil naslova, Own = ugrađen, Off = Office), `Initialize-PrnFonts`
(Figtree iz paketa u `%LOCALAPPDATA%\CerIT\Fontovi\Figtree-2.001`, Inter iz `Initialize-AppFont`; `PrivateFontCollection`),
`Get-PxFont` uzima ugrađeni font (stil kojeg nema -> bez kurziva / običan), `Get-PrnWinFont` (`$PrnWinSub`) za Pantheonov oblik,
`Get-PrnFontList` (instalirani Windows fontovi + ugrađeni osim za Pantheon). `Opts.Font` u rendereru; mapa po vrsti `vrsta:NACRT:boja:font`.

Kolone i polja (33, 4.5.0): `Get-FrTables` - za svaku traku sa podacima zaglavlje (najbliža TfrxHeader iznad, inače najveća grupa
natpisa u traci iznad), podnožje (TfrxFooter ispod); kolona = objekti prvog reda trake (preklapanje > 50 %) + natpisi i zbirovi koji
je pokrivaju (>= 40 %), okomite linije uz desnu ivicu ili unutar kolone; redovi ispod stavke = ostali objekti trake; trake ispod
stavke = Child lanac. `Convert-FrColumns` (izbor `@{ Hide; Order; Give; Squeeze }`): kolone se slažu od lijeve ivice tabele sa
svojim širinama i razmacima (bez izbora = isti tekst), sakrivene u ovoj sesiji ispadaju iz reda i njihova širina ide koloni `Give`,
zadnja kolona doseže do desne ivice; zbijanje briše pojaseve trake koje su zauzimali samo upravo sakriveni redovi (`Merge-FrSpans`).
Sve kroz `Set-FrAttrs`. Klik: `Write-FrObject` puni `$p.Hits` (stoti dio inca), `Find-FrHit` bira najmanji objekat pod tačkom,
`Get-FrTagRange` nalazi oznaku po `Name`. `Get-FrSqlField` čita `sqlexp('select polje from tabela ...')`.

Obračun po gradovima (28 i server, 4.10.0 / 1.42.0): `acParametri.izgled = GRADOVI`, `gradovi = [{ naziv, objekti }]` (redoslijed kolona),
`gradIznos = BezPDV` (bez ključa = sa PDV), `gradRed = dani / vrsta / klas / artikal` (bez ključa = samo UKUPNO). Server: `Get-ObrGrad`,
`Get-ObrGradSql` (isti `#b` kao detaljni obračun, zbir po redu i objektu), `New-ObrGradTable` (zaokruživanje tek na kraju),
`Invoke-ObrGradReport`. App: `$RepGradDef`, `Update-ORepGradRows`, `Set-ORepGradPreset`; `RepObrCheck.sql` vraća ukupno i zbir po objektu.

Računi u obračunu (28, 4.11.0; `xaml\repRacuni.xaml`): `Get-ORepObrDocsSql` pravi upit od `RepObrCheck.sql` (isti uslovi, zbir po dokumentu),
`Get-ORepObrQuery` daje iste parametre provjeri i spisku. Spisak uz izvještaj: `acParametri.racuni` = `DOK` (isti dokument) ili `true` (poseban Excel),
`racuniOblik` = `164 / BOJE / KARTICE / OBICNA` (server 1.44.0, `New-ObrGradDocs`; `Write-Xlsx` `$extra.More`, `Write-CerPdf` `$o.Next`).
Boje gradova: `gradBoje = false` isključuje, `gradovi[].boja` = izabrana (server 1.45.0: `$GradColors`, `Set-XlsxColHex`, `$extra.ColHex`,
`$extra.Pal`; app: `$RepGradColors` - ista lista; paleta: `Show-ORepGradPalette`).

Analitika u tekstu mejla: `mejlAnalitika = { stavke, prvih }` (server 1.48.0: `$MailAnaItems`, `Get-MailAnaHtml`, `Get-MailAnaItemsHtml`; app: `$RepMaItems`,
`Update-ORepMa`). Ključevi moraju biti isti u oba spiska.
`placanje` ima svoj upit (`$SalesDimSql['placanje']`): iznos računa se dijeli po `tHE_MoveCash`, inače po načinu iz zaglavlja `tHE_Move`.

Bez nedjelje: `bezNedjelje = true` (server 1.47.0: `Get-Period`, `Set-PeriodNames`, `Add-NoSundaySql`; app: `Test-ORepNoSun`, `Add-ORepNoSundaySql`).

Mejl bez priloga: `prilog = false`. Tabela u mejlu: `mejlTabela = { stil, redova }`, stil `KLASICNA` (bez ključa), `LINIJE`, `ZEBRA`, `MREZA`,
`TAMNO`, `ZBIJENA`, a po gradovima i `REDOVI`, `KARTICE` (server 1.46.0: `Get-MailTbl`, `New-MailTblHtml`, `Get-MailTableHtml`, `Get-ObrGradHtml`;
app: `$RepMailStyles`, `Update-ORepMail`).

Fiskalizovan DA (28 i server, 4.4.0 / 1.41.0): `acParametri.fiskalizovano` (bez ključa = DA), `@fisk` u `$sqlSales`, `$sqlUnsold`,
`$sqlObracun`, `$sqlWatch` i u provjerama (`RepSalesCheck.sql`, `RepUnsoldCheck.sql`, `RepObrCheck.sql`): `ISNULL(m.acFiskPrintNo, '') <> ''`.

Nacrti izgleda dokumenata (23, 4.3.0): `Invoke-PrnPage` za `Opts.Design` različit od `KLASIK` pozove `Invoke-PrnPageX`
(klasičan kod je netaknut; popis ostaje klasičan). Nacrti iz `resursi\nacrti-ispisa.xml` i `nacrti-ispisa.xml` pored config.ini
(`Get-PrnDesigns`: font, fontNaslov, naslovStil, velicina, akcent, akcent2, zaglavlje KARTICA / MINIMAL / CENTAR / TRAKA / STRIPE,
tabela ZEBRA / LINIJE / TAMNA / PILL / DUPLA, zbir KARTICA / LINIJE / TRAKA, uglovi). `Initialize-PxDesign` napravi boje, fontove
(nepostojeći font → Segoe UI) i tekstove; `Write-PxTop*` (prva strana), `Write-PxTopSmall` (sljedeće), `Write-PxTableHead`,
`Write-PxTotals`, `Write-PxTax`, `Write-PxFooter`. Crta se kroz `Write-PxText` / `Add-PxFill` / `Add-PxBox` / `Add-PxLine` /
`Add-PxLogo` (System.Drawing; `$state.Prn.Rec` = snimak koraka - test bez Windowsa provjerava sve strane, svaku stavku tačno jednom
i tekst unutar strane). Pregled u prozoru: `New-PrnPageBitmap` (prva strana u Bitmap 100 dpi, umanjeno), `ConvertTo-PrnImageSource`;
kartice nacrta, boje (`$PrnAccents`) i `Set-PrnDesignFor` → config.ini `[Ispis] Nacrti` (`vrsta:NACRT:RRGGBB;...`).

Tema za grupe (06 i server, 4.3.0 / 1.40.0): `Get-TblLook ... $grupe` → `Grupe`; `Get-TblGroupPal` daje boje grupa za Excel
(isti broj boja kao `$XlsxPalette`, jer od njega zavise indeksi stilova; sa temom naizmjenično dvije nijanse teme), jezičci listova
i trake grupa u PDF-u u osnovnoj boji teme. Pravilo: `acParametri.izgledTabele.grupe = true` (kvačica `RuTblGroups`).

## Jedan prozor i zajednički bočni meni (3.70.0)

Početna (`$lnWin`) i prozori modula ostaju posebni WPF prozori (kod modula se ne mijenja), ali se ponašaju kao jedan
(38, `Show-CerMain`): ciljna stranica preuzme položaj, veličinu i uvećanje trenutne (`Copy-CerBounds`), prikaže se, pa se
trenutni modul zatvori (`Close` uz `$state.CerNavClosing` - čišćenje kao ranije, `Show-Home` tada ne radi ništa), a Početna
se samo sakrije. Bez `CerNavClosing` je `Show-Home` = X / Alt+F4 na stranici modula = `Exit-App`. `Open-CerModule` prije
klika na pločicu pita `Confirm-CerLeave` (Kompanija: nesačuvane izmjene; `$state.CerLeaveOk` važi do kraja prelaska).
`Show-ToolWindow` (04) = `Show-CerMain`. Zajednička najmanja veličina `$CerMinW` / `$CerMinH`, osnovna veličina `$state.CerDesign`
(Početna; `Set-ToolWindowSize`). Glavni prozori bez animacije Windowsa (`[WinChrome]::NoTransitions`, `Add-Chrome`).

Bočni meni: `xaml\rail.xaml` (šablon sa oznakama `ITEMS` / `BOTTOM`), stavke iz `$CerSideItems` (`Initialize-CerSideItems`:
grupe, moduli, stranice Operacija iz `$oNav`, sekcije Šifarnika / Kompanije iz `$kNav` / `$fNav` kao podstavke). Pravi se kad se
stranica prvi put prikaže (`Initialize-CerSide`: jedan `XamlReader.Parse`, unutrašnji meni stranice se skloni - `Hide-CerInnerNav`,
dugme Početna i znak u traci - `Hide-CerTitleHome`). `Update-CerSide` = vidljivost (licenca, podstavke na svojoj stranici, filter
"Pretraži meni"), `Update-CerSideSel` = oznaka (Tag `Sel` / `Open`), `Invoke-CerSideItem` = klik / Enter. Kartice Početne:
`Get-CerHomeXaml` / `Update-CerHome` iz istog spiska (u `HomeGroupsL`). Stare pločice modula u `launcher.xaml` su skrivene, a
otvaranje modula i dalje ide preko njih.

Izvještaji: `Update-ORep` uzima rezultat upita sa `Invoke-OSql ... -PassThru` (ne `$state.ORes`), provjeri DataSet, pravilo po
pravilo u `try`, greška u audit.log sa mjestom (`Get-CerErrWhere`); jedno učitavanje u isto vrijeme (`$state.ORepBusy`).
`Flush-UI`: završetak okvira dobija svoj `DispatcherFrame` (ranije zajednički `$state.Frame` - ugniježđeno čekanje je ostavljalo
spoljni upit da čeka zauvijek). Indikator "Učitavam..." u polju pretrage se više ne prikazuje (`Update-CerBgView`).

## Novi izgled (3.69.0)

Teme `Moderna` (Cer IT svijetla) i `ModernaTamna` (Cer IT tamna) u `$ThemeBases` (04): tokeni iz nacrta, plus `PrimaryBrush` /
`PrimaryHoverBrush` / `PrimaryPressedBrush` / `OnPrimaryBrush` (glavno dugme - stil `AccentButton`), `NavSelTextBrush` (tekst izabrane
stavke menija), `GridHeaderBrush` (zaglavlje tabele); `ComboChevBrush` / `ComboChevTextBrush` (strelica padajuceg spiska) odredi
`Get-ThemePalette`. Ostale teme dobijaju iste ključeve iz akcenta, pa izgledaju kao ranije. Jednokratni prelazak: `[Izgled] Redizajn`
u config.ini (prazno = pri pokretanju se upiše Moderna / ModernaTamna prema dosadašnjoj temi, Cerovo, Inter i `Redizajn = 3.69`).
`styles.xaml`: zaobljenja 8 (dugmad, polja), 14 (kartice, `TileButton`), novi stilovi `SideNavButton` (Tag `Sel`), `QuickRow`,
`Card` i `RailButton`; kartice sa `CardBrush` u prozorima 12 px (8 gdje sadržaj dodiruje ivicu kartice).

Launcher (`launcher.xaml`, 09, 43): bočna navigacija i brze akcije (`$lnNav`, vidljivost prema licenci kao kartice; klik u 38:
`Invoke-CerLauncherNav`, `Open-CerOPage`), stanje veze i kartica Stanje (`Update-LauncherState`). Prozori modula: `Add-CerRail` (38)
ubaci `xaml\rail.xaml` lijevo od sadržaja (unutar okvira macOS stila, uvećanje prikaza prelazi na novi korijen, prozor +64 px),
`Update-CerRailSel` označi trenutni modul, `Invoke-CerRailHome` = dugme Početna tog prozora.

Zarada (RUC) na serveru: `$sqlNabApply` (CROSS APPLY u `#b` prodaje i Obračuna) - nabavna vrijednost stavke samo uz ispravnu
`anStockPrice` (0 = usluga; inače pozitivna, ispod 1e9 i najviše 50 × vrijednost bez PDV; stavka bez prodajne vrijednosti do 100.000),
neispravna = vrijednost bez PDV (zarada 0), `NabLosih` u zbiru i `Get-NabNote` (napomena u mejlu). Provjera: `server\READ_-_Neispravne_nabavne_cijene.sql`.

## Sektori u bazi, nosilac troška, preuzimanje potpisa, brzina (3.68.0)

Sektori: tabela `dbo._Izvjestaji_Sektori` (`server\SETUP_-_Cer_IT_sektori.sql`; kolone `acKljuc` PK, `acNaziv`, `acBoja`,
`acSvijetla`, `acIkona` - SVG putanja 24 x 24, `acRijeci` - riječi za predlog, `anRedoslijed`, `anAktivan`; `DELETE_-_Cer_IT_sektori.sql`
je uklanja). SETUP upiše 7 ugrađenih sektora. Bez tabele sve radi kao u 3.67 (ugrađeni `$RepSectors` / `$Sectors`).
`sql\RepLoad.sql` vraća šesti rezultat (sektori) i kolonu `Sektori` u prvom; Cer IT: `Set-ORepSectors`, `Read-ORepSectors`,
`Show-ORepSectors` (`xaml\repSektori.xaml`: spisak, boje, biblioteka ikonica sa pretragom, Uvezi SVG, putanja, riječi, aktivan,
redoslijed, novi / obriši - brisanje nije dozvoljeno ako ga koristi neko pravilo), upis bez transakcije (`UPDATE ... IF @@ROWCOUNT = 0
INSERT`, brisanje uklonjenih ključeva). `ConvertFrom-ORepSvg`: viewBox 0 0 24 24, path / circle / ellipse / rect / line / polyline /
polygon / g, bez transformacija. Server: `Read-Sectors` (poslije `Read-TypeNames`) zamijeni `$script:Sectors` iz baze. Biblioteka:
`resursi\ikonice-sektora.txt` (ključ, naziv, riječi za pretragu, putanja; 7 Cer IT + 184 Lucide, licenca `resursi\Lucide-LICENSE.txt`,
link *licenca* u prozoru Sektori).

Obračun izdatih računa - nosilac troška: `sql\RepObrLists.sql` vraća treći rezultat (`tHE_CostDrv`: šifra, naziv); `RuObrNos` je
ComboBox sa unosom (`Set-ORepNosList`, `Get-ORepNosValue`: izabrana stavka = šifra, upisan tekst ide kakav je). Filter u
`RepObrCheck.sql` i skripti: `mi.acCostDrv LIKE @nos` ili naziv nosioca sadrži tekst (ranije samo šifra, pa upisan naziv nije
nalazio ništa).

Preuzimanje potpisa (`Invoke-SigDownload`, dugme *Preuzmi potpis...*): ZIP sa `Potpis.htm` + `Potpis_files\` (Outlook za Windows),
`Potpis (jedan fajl).html` (slike ugrađene - za novi Outlook, web i Gmail: otvori, označi sve, kopiraj, zalijepi u podešavanje
potpisa), `Potpis.txt` i `Uputstvo.txt`. Isti HTML kao pri čuvanju (`ConvertTo-SigMailHtml` + `Build-SigBanners`).

Brzina: `Add-CerType` (01, i u skripti) prevodi C# jednom i čuva DLL u `%LOCALAPPDATA%\CerIT\kes` (skripta: `kes` pored nje); ključ je
SHA256 koda, referenci i verzije PowerShella / .NET-a, stari DLL istog tipa se briše; ako keš ne radi, prevod u memoriji kao ranije.
Tabele: virtualizacija kolona i recikliranje redova (`styles.xaml`). `pokretanje.log` (`Write-StartLog`): vrijeme prije skripte
(pokretanje .exe-a, provjera antivirusa, mreža), host (exe / ps1), lokacija (lokalni / mrežni disk / UNC) i C# (iz keša / prevod).

## GitHub i povjerljivi podaci (3.67.1)

Repozitorij je javan: u kodu i dokumentaciji nema adresa servera, naloga, lozinki ni imena zaposlenih. Povjerljivo je samo u
fajlovima koji ne idu na GitHub (`.gitignore`): `config.ini` (aplikacija), `Posalji-Izvjestaje.ini` (server: `Server = <server,port>`,
`Baza = <naziv baze>` - čita se na početku skripte ako nisu dati `-Server` / `-Database`), `smtp.lozinka` (DPAPI), `dist\`, `Skripte\`.
`.gitattributes` (`* -text`) čuva fajlove bajt za bajt (UTF-8 BOM i CRLF su obavezni za PowerShell 5.1).

`Posalji-na-GitHub.bat` (pored `Build.bat`) šalje sadržaj foldera na GitHub (`sinisabecic/cerit`, grana `main`). Prvi put napravi
`.git` u folderu (treba Git for Windows; nudi instalaciju preko winget-a), a folder na mrežnom disku sam doda u `safe.directory`;
prijava na GitHub ide kroz browser (Git Credential Manager), samo prvi put. Svaki put: zadnja verzija sa GitHub-a postaje osnova
(`git reset --mixed origin/main` - fajlovi u folderu se ne diraju), pa je razlika tačno ono što je u folderu drugačije: nema
sudaranja sa slanjem iz Claude sesije, jer Claude iste fajlove upisuje i u folder. Prije slanja: spisak izmjena, provjera zabranjenih
fajlova i dodatih redova (interna IP adresa, mejl adresa osim `@firma.com`, lozinka) - ako nešto nađe, ništa ne šalje; zatim opis
(podrazumijevano verzija i vrijeme) i potvrda D/N. Autor commita je `sinisabecic` sa GitHub noreply adresom (bez lične adrese).

## Sektor - obilježje, kalendar slanja, kartice iste visine (3.67.0)

Sektor: `acParametri.sektor` (ključ iz `$Sectors` u skripti = `$RepSectors` u Cer IT-u - test `t_look`: naziv, boja, svijetla boja,
SVG putanja 24 x 24 i riječi za predlog), `izgledKartica.ikona` (`BEDZ` / `VODENI` / `UZ_NAZIV` / `ZAGLAVLJE` / `BEZ`) i `ikonaBoja`
(`SEKTOR` / `TEMA`). Crtanje: `CerIcon` na kraju `resursi\CerPdf.cs` - parser SVG putanje (M L H V C S Q T A Z) u izlomljene linije,
`Pdf()` (PDF operatori, okrugli krajevi) i `Png()` (sopstveni rasterizer i PNG enkoder, bez System.Drawing). Skripta: `Get-RuleSector`,
`Get-AnaLook` (`Sek`, `Ikona`, `IkonaBoja`, `MarkCol`), `Get-SectorImg` (PNG po stilu i boji, keš `$script:MarkImages`, cid
`cerit-sek-*@cerovo`; `Get-MailImages` ih dodaje, uz mejl idu samo upotrijebljene), `Get-AnaKpiCard` (znak u krugu / vodeni žig kao
`background-image` / znak uz naziv), `Get-AnaHtml` (naziv sektora u naslovu). PDF: `CerPdfOpt.MarkPath / MarkColor / MarkName /
MarkWater` (znak pored naslova, vodeni žig `/GW`), `CerPdfAna.MarkPath / MarkColor / MarkName / MarkStyle` (`/GC`, `/GD`); `/ExtGState`
samo kad ima znaka (tabela bez sektora je bajt za bajt ista). Excel: `$extra.Mark` (PNG u `oneCellAnchor` desno od zaglavlja,
`tabColor`). Cer IT: `RuSekBox` / `RuSekChips`, `Update-ORepSekState`, `Get-ORepSectorSuggest`, `New-ORepSekIcon` / `New-ORepSekBadge`
(WPF Path), pregled u `New-ORepLookCard` i naslov `RuLookPill`; `$RepMarkNeed` = 1.33.0.

Kalendar: `acParametri.datumi` = `['yyyy-MM-dd HH:mm', ...]`; skripta `Get-RuleDates` i `Get-DueTime` (slotovi dana u sedmici samo
ako je dan izabran, plus današnji tačni datumi). Cer IT: `RuDateCal` (višestruki izbor, prošli dani zatvoreni), `Initialize-ORepDates`,
`Update-ORepDateList` (vremena po datumu), `Get-ORepDateList`, `Format-ORepSchedule` (kolona Dani i log); bez dana u sedmici je
dozvoljeno ako ima datuma.

Kartice iste visine: naziv u `<div>` visine 30 px (dva reda, `overflow:hidden`, duži nazivi 10.5 px). Potpis: `Build-SigBanners` bez
reda linkova ispod slajdera; skripta `Remove-SigBannerLinks` ga skida iz ranije sačuvanog `acPotpisHtml`. Futer PDF-a: `$DocOrg`.

## Zarada (RUC), izgled kartica, Outlook, prevlačenje slika (3.66.0)

Server 1.32.0: `#b` u prodaji i obračunu ima `anNab` = `anQty * anStockPrice` (nabavna vrijednost stavke, kao Pantheonovi pregledi
RVC); zbirovi (`Nabavna`) u glavnom upitu, zbiru i `$sqlSalesDim`. `Get-ProfitInfo` (RUC, marža %, RUC na nabavnu %),
`Get-ProfitMailHtml` (istaknut iznos u mejlu), `Get-ProfitFoot` (Excel: `$extra.Foot` - redovi ispod tabele zadnjeg lista, stilovi
`$XS.Foot*` / `$XS.Prof*` poslije AkcR palete), `ConvertTo-PdfStrip` (PDF: `CerPdfOpt.Strip`, traka ispod naslova prve strane).
Kartica `New-ProfitKpi` (`Profit = $true`), grafikon `New-ProfitChart` (`Profit = $true`). Kolone `Nabavna`, `RUC`, `Marza` u
`$SalesColCat` / `$ObrColCat` (i `$RepSalesColCat` / `$RepObrColCat` u Cer IT-u - test `t_cat`). `acParametri.zarada = false` isključuje.

Izgled: `Get-AnaLook` (`acParametri.izgledKartica`: tema, stil, animacija, hover, puls, ugao, sjenka, logo, outlook; bez ključa kao
1.31.0, `animacije = false` = bez animacije i efekta), teme `$AnaThemes` (+ `$AnaProfit`: ZARADA, ZLATO, GUBITAK), `Get-AnaCss`,
`Get-AnaSkin`, `Get-AnaKpiCard` (vraća Html, Inner, Skin), `Get-AnaVmlCard` (Outlook za Windows: `v:roundrect` u `<!--[if mso]>`,
HTML kartice u `<!--[if !mso]><!-->`; `Get-MailDocument` dodaje VML prostore imena i `PixelsPerInch` 96). PDF: `CerPdfAna.Pal / Style /
Radius / NoMark / Bar / ProfitBar`, `CerPdfKpi.Pal`, prelazi kao `/Sh0`, `/Sh1` ... (tabela bez analitike je bajt za bajt ista).
Cer IT: `$RepLookThemes` / `$RepLookProfit` (iste boje kao skripta - test `t_look`), `Initialize-ORepKpi`, `Update-ORepLookPreview`
(WPF kartice kao u mejlu), `Invoke-ORepLookPlay` / `Invoke-ORepLookHover` (animacija i efekat u pregledu), `Get-ORepLookParams`.

Prevlačenje slika: `DropHostOA` / `DropHostOP` (AllowDrop) sa prekrivačem `DropOA` / `DropOP`; `Initialize-OPicDrop`,
`Get-ODropText`; `Show-OPicImport $Files`, `Add-OPicImpFiles $paths`. Ident je uvijek naziv fajla, bez obzira na red ispod miša (4.17.1).

## Analitika u PDF-u, kartice po izboru, faze servera, kolone atributa (3.64.0)

PDF: `CerPdfOpt.Ana` (`CerPdfAna` - `CerPdfKpi` Label / Value / Badge / Sub, `CerPdfChart` Type / Title / Cats / Vals / Labels, Colors) crta
`AnaDraw` / `Chart` u `resursi\CerPdf.cs` (prelaz prve kartice = shading `/ShK`); PowerShell pravi objekat iz analitike sa
`ConvertTo-PdfAna` (brojevi kao u tabeli). Server: `Write-ReportOut` daje analitiku PDF-u i Excelu samo kad je `acParametri.analitika`;
analitika se računa i za kartice (`acParametri.kartice`, bez ključa = analitika), mejl: `Get-AnaMailHtml` -> `Get-AnaHtml $ana $where $anim`
(`acParametri.animacije` = false -> `$AnaCssStatic`, kartice bez klasa). Cer IT: `RuKpiPanel` (spremište `RuFmtCard`) se premješta
ispod Analitike tipa (`Move-ORepFmtPanel`); `Initialize-ORepKpi` / `Update-ORepKpiState`, `$RepKpiNeed` = 1.31.0.
Faze: `Set-ReqPhase` (poruka zahtjeva u obradi, ostali neobrađeni = CEKA), `Close-ReqPhase` (trajanje faza u `izvjestaji.log`);
Cer IT (`Wait-ORepRequests`) za zahtjev bez statusa pokazuje poruku zahtjeva koji server upravo radi. Artikli i zalihe: `$sqlItems`
prvo puni `@it` (artikli pravila), izvedene tabele (zaliha, cijene, akcija, atributi, barkod) su ograničene na `@it`.
Artikli - Atributi: `sql\OpArtAttrList.sql` (spisak, jednom po bazi), `sql\OpArtAttrVals.sql` (vrijednosti za artikle iz tabele,
`Add-OArtAttrValues` poslije pretrage i u `Update-OArtRow`); kolone `Atr_<anQid>` (`Get-OArtAttrCol`), izbor po nazivu u
`[Operacije] ArtikliAtributi`.

3.65.0: Izmjena atributa - `$state.OAOps` = `$ArtOps` + atributi iz baze (`Update-OArtAttrOps`, isti spisak kao kolone; bez Brend /
Outlet / Akcija - `$OArtAttrOwnOps`), stavka po indeksu `Get-OArtOp` (naslov sekcije = `sep`). Upis: `sql\OpArtAttrSet.sql`
(`@att` = anQid, `@val`; acType novog reda = najčešći acType tog atributa, inače 1); lista vrijednosti `OpArtListVals.sql` `@kind = 'atr'`.

## Pošalji na e-mail - PDF, kartice analitike, logo i baneri (3.63.0)

Pošalji na e-mail (tabela iz aplikacije, `Send-GridEmail`): `Initialize-MailFormat` / `Update-MailFmtState` (`MlFmtSeg`, `Get-MailFmt`
= PDF / XLSX / OBA; `config.ini` `[Izvoz] EmailFormat`, `EmailPdfStrana`). `New-MailGridXlsx` završava kroz `Write-MailTable` (Excel,
PDF ili oba; `$a.Pdf` u `$MailBgWorker`); PDF = `ConvertTo-PdfData` + `Write-CerPdf` -> `[CerPdf]::Write` iz `resursi\CerPdf.cs` -
**isti fajl** je ugrađen u `Posalji-Izvjestaje.ps1` (kod izmjene PDF-a mijenjati oba). Oba = zip sa `.pdf` i `.xlsx` (`New-MailBothZip`,
server 1.23.0+ raspakuje). Pregled: `Show-ORepPdfPreview` (PDF) ili `Show-OXlsxPreview`.

Kartice analitike (server 1.30.0): `Get-AnaKpiCard` / `Get-AnaCorner` / `$AnaCss`; osnova su tabele i inline stil, `<style>` (hover,
`@keyframes`, telefon) `Get-MailDocument` premjesti u `<head>`. Pokazatelj može imati `SubPct` / `SubText` (značka). Logo:
`_Izvjestaji_PotpisSlike` red `cerit-logo@cerovo` (image/png, `Get-BrandLogo`, šalje se kao cid i bez potpisa - `Get-MailImages`).

Baneri (`29-Potpis-u-mejlovima.ps1`, prozor `xaml\baneri.xaml`): redovi `__baneri__` (JSON: prikaz, sekundi, prelaz, širina,
nazivi, linkovi, izvor), `__baner_izvor_N__` (`application/x-cerit-baner` - izvorna slika, server je ne učitava) i slike za mejl
(`cerit-baneri.*@cerovo` GIF ili `cerit-banerN.*@cerovo` JPEG) koje `Build-SigBanners` pravi na Sačuvaj; HTML banera je na kraju
`acPotpisHtml`, pa ih server šalje kao ostale slike potpisa. GIF: `resursi\CerGif.cs` (paleta po kadru - median cut, blagi
dithering, LZW). U logu slanja (`Get-PreviewHtml -Light`) slike veće od 64 KB se ne čuvaju.

## Nova šifra kupca (3.59.0)

`sql\KSubjSifra.sql` (`@old`, `@newN` nvarchar - provjera znakova kodne strane, `@dry`). Veze na `tHE_SetSubj.acSubject`:
strani ključevi iz `sys.foreign_keys` (KASKADA = ON UPDATE CASCADE, BLOK = bez kaskade, SAM = subjekat na subjekat, NULA =
SET NULL / DEFAULT, RUCNO = isključen ključ, ISTORIJA = isključen ključ na `_Undo`) i Pantheonova mapa `tPA_SysRef`
(`acRefCascadeUpdate` = T -> PANTHEON, inače NE; uslov `acDetailWhere` se primjenjuje, a ako se ne može - veza smeta samo ako
ima zapisa). Prepreke: BLOK / SAM sa zapisima (osim uz INSTEAD OF triger na `tHE_SetSubj`), NE / NULA sa zapisima, zapisi koji
već imaju novu šifru, neprovjerena veza. Promjena: jedan `UPDATE tHE_SetSubj` (šifra + kolone istog reda koje pokazuju na njega
samog; kaskade i trigeri u istoj naredbi), provjera po stanju u bazi, pa PANTHEON / RUCNO veze svaka svojim UPDATE-om; greška ->
vraćanje obrnutim redom i stare šifre. Rezultati: sažetak, veze, informacije, koraci. Prozor `xaml\subjSifra.xaml`
(`Show-KSubjRename`), dugme `Act` na polju Šifra (kao Korisničko ime), poslije `Update-KSubjRenamed`.

## Pretraga po spisku ID-eva (3.59.0)

`Get-CerGsIdList`: bar 2 ispravna ID-a (`Get-CerIdentList`), odvojena zarezom / tačkom-zarezom / novim redom / tabom, bez drugog
teksta, bez `%`, ne samo brojevi dokumenata; samo uz vrstu pretrage Sve / Artikli. Lijepljenje (`Invoke-CerGsIdPaste`): spisak
(odvojen ili, kad su svi brojevi, razmacima; ID-eva bar duplo više od ostalog) ili još ID-eva uz spisak (ne usred ID-a) ->
`Format-CerIdentText` (zarez), poništivo sa Ctrl+Z. `Update-CerGsMulti`: polje aktivno + spisak -> prelamanje, najviše 5 redova,
polje gore poravnato sa negativnom donjom marginom (bez odsijecanja) i traka prozora iznad sadržaja (`Panel.ZIndex`) dok je
polje veliko. U bazi: `GsTrazi.sql` `@ids` (`<r><i n="1">..</i></r>`) - po identu, pa po šifri, redom kao u spisku.

## Izvještaj Prati artikal (3.58.0)

Tip `PRATI`: pravilo prati izabrane artikle (`acParametri.identi`) i artikle iz klasifikacija (`acKlasifikacije`; Samo aktivni /
Samo webshop važe za artikle iz klasifikacija). U prozoru pravila: polje za pretragu (Enter / lupa) otvara `xaml\repArtPick.xaml`
(`sql\RepArtPick.sql` - ident, šifra, barkod, riječi naziva kao Ctrl+K, opciono klasifikacija; zalijepljen spisak identa se
traži odjednom), izabrani se upisuju u tabelu sa slikom, zalihom i cijenom. Šta se prati (`dogadjaji`): PRODAJA, ULAZ, NARUDZBA,
ZALIHA (`zalihaPo`, `zalihaGranica`), CIJENA (`cijenaPrag`), AKCIJA, ARTIKAL; prilog `format` PDF / XLSX / OBA, `orijentacija`,
`izgled` (DOGADJAJ / ARTIKAL / OBICNA), `slikaPx`, `bezPromjena`; `acKolone` = kolone priloga (isti ključevi kao `$WatchCols` u
skripti). Provjeri praćenje: `sql\RepWatchCheck.sql`.

Server (`Posalji-Izvjestaje.ps1` 1.26.0, `Invoke-WatchReport`): dokumenti i narudžbenice od oznake `anQId` (prvi put od danas),
zaliha / cijena / akcija / osobine artikla poređenjem sa snimkom u `dbo._Izvjestaji_Pracenje` (oznake u
`dbo._Izvjestaji_PracenjeOznake`; `server\SETUP_-_Cer_IT_pracenje_artikala.sql`, jednom). Snimak se upisuje tek poslije
uspješnog slanja (raspored ili Pošalji odmah primaocima pravila) - Pregled, `-DryRun` i slanje na drugu adresu ne pomjeraju
praćenje. PDF pravi sama skripta (`Write-CerPdf`: Helvetica sa naslovom, zaglavljem kolona na svakoj strani, grupama u bojama i
JPEG slikama), bez štampača i Office-a. Bez tabela praćenja ili sa starijom skriptom na serveru Cer IT čuva pravilo isključeno.

## Računari na mreži (4.18.0)

`36-Mreza.ps1`, `xaml/mreza.xaml`, `xaml/mrezaSpisak.xaml`, `sql/MrezaSesije.sql`. Mreže su samo u `config.ini`: `Mreza1 = Lokacija | opseg | segmenti`
(`ConvertFrom-NetText` provjerava unos, `Save-NetCfg` upisuje cijelu sekciju `[Mreze]`).
`$NetScanWorker` radi u posebnom runspace-u i šalje rezultate kroz `ConcurrentQueue` (`Receive-NetResults`, tajmer 200 ms): ping u grupama od 400 adresa,
drugi pokušaj za one koji nisu odgovorili, NetBIOS Node Status (UDP 137), obrnuti DNS, Active Directory i sesije baze u svojim runspace-ovima.
Redoslijed naziva je u `Update-NetRow`; *Računar* je TTL 65-128 (Windows), nalog u Active Directoryju ili sesija u Pantheonu.
Preko servera (4.19.0, `config.ini [MrezaServer]`): `$NetViaClient` pokreće `$NetViaRemote` na serveru (`Invoke-Command`), a on isti `$NetScanWorker`, pa worker mora raditi i u Windows PowerShellu 5.1.
Radnje (4.20.0): `Show-NetOp` → `$NetOpsClient` → `$NetOpsWork` (na serveru ili ovdje); gašenje kroz `resursi/CerNetOps.cs` (C# 5, prevodi se i na serveru), pa WMI. Ugašeni: `Save-NetKnown`, `Update-NetOff`.
Opseg veći od 1.024 adrese pamti segmente /24 (treće polje). U izvornom kodu i dokumentaciji ne smije biti stvarnih adresa (repozitorijum je javan).

## Ažuriranje (nove verzije za ostale korisnike)

Kanal je Pantheon baza (`server\SETUP_-_Cer_IT_azuriranje.sql`, jednom na serveru): tabela `dbo._CerIT_Verzije`. Ništa ne ide
na internet, a koristi se ista prijava kao u aplikaciji.

1. Podigni `$AppVersion` u `src\01-Osnova.ps1`, upiši odjeljak `## <verzija>` u `CHANGELOG.md` i pokreni `Build.bat`
   (izlaz: `dist\CerIT.exe` i `dist\CerIT.ps1`).
2. U Cer IT-u: Podešavanja - Verzija i ažuriranje - **Objavi novu verziju** (dugme se vidi samo uz `config.ini`
   `[Azuriranje] Objavljivanje = 1`; kad se Cer IT pokrene iz `dist\` projekta, to i `FolderIzdanja` upiše sam). Verzija se čita iz samih fajlova, a "šta je novo" se predlaže iz CHANGELOG.md.
   Oznaka **Obavezna verzija**: starije verzije ne rade dok se ne ažuriraju (npr. kad verzija traži novi SETUP).
3. Ostali korisnici pri prijavi (i svaka 3 sata) dobijaju prozor "Dostupna je nova verzija" - **Ažuriraj sada**:
   fajl se preuzme, provjeri SHA-256, Cer IT se zatvori, pomoćna skripta prethodnu verziju sačuva kao `.bak`, postavi
   novu i ponovo pokrene aplikaciju. `config.ini` se ne mijenja. Dnevnik: `%TEMP%\CerIT\azuriranje.log`.

Aplikacija mora biti u folderu u koji korisnik smije pisati (npr. `C:\CerIT` ili `D:\CerIT`). U bazi se fajlovi čuvaju za
zadnjih 10 verzija. Iz izvornog koda (`CerIT.ps1` + `src\`) se ne ažurira.

## Ikonica

`resursi\CerIT.ico` (znak Cer IT, 16-256 px) je podrazumijevana ikonica `.exe`-a. Ikonica izabrana u Podešavanja - Izgled
upisuje se u `%APPDATA%\CerIT\ikona.ico` i `Build.bat` je tada ugrađuje umjesto podrazumijevane.
