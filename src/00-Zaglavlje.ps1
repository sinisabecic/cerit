<#
    Cer IT - alati za Pantheon ERP (CEROVO): Pokreni SSMS, Sesije i odjava, Negativne zalihe, Operacije, Sifarnici,
    Podesavanja   -   WPF / macOS izgled   -   4.22.0

    - Sva podesavanja su u config.ini pored skripte (ili pored .exe-a): licenca, nalog, lozinka,
      server/baza, putanja SSMS-a, kolone i boje tabele Sesije, putanja audit loga.
      Ako config.ini ne postoji, aplikacija ga napravi (licenca: korisnik) i preuzme server/bazu/putanju
      iz starog %APPDATA%\SSMS-NetOnly\config.json (verzije prije Cer IT).
    - Licence (config.ini -> [Licenca] Tip):
        administrator  - sve: Pokreni SSMS, Sesije, Negativne zalihe
        moderator      - Sesije i Negativne zalihe (bez pokretanja SSMS-a)
        korisnik       - za sada bez funkcija
    - Lozinka se moze upisati u config.ini kao obican tekst; pri pokretanju se sifruje (Windows DPAPI,
      vezano za Windows korisnika i racunar) i obican tekst se brise. Moze se sacuvati i kvacicom
      "Zapamti lozinku" u glavnom prozoru.
    - Pri pokretanju se otvara prozor Prijava (nalog, lozinka). Lozinka se provjerava kratkom konekcijom na
      server / bazu iz config.ini. Poslije prijave se otvara Launcher sa plocicama za module (prema licenci);
      "Odjava" u Launcheru vraca na prijavu.
    - "Pokreni SSMS": pokrece SSMS sa mreznim kredencijalima naloga (isto kao runas /netonly).
    - "Sesije i odjava...": jedan prozor sa tri kartice (Ctrl+1 / 2 / 3):
        Sesije - aktivni korisnici u bazi (jedan red po korisniku), odjava (KILL) svih njihovih sesija.
          Serverska odjava: glavni prekidac, neaktivnost i period, ukljuci/iskljuci za sve korisnike ili
          pojedinacno (kolona Serverska odjava). Podesavanja su u bazi (tabele _AutoKill_*), a odjavu radi
          SQL Agent job na serveru (SETUP_-_Automatska_odjava_korisnika.sql), pa radi i kad aplikacija nije pokrenuta.
        Automatska odjava (Pantheon) - Pantheonova automatska odjava po racunarima (stavka Autologoff u
          tPA_UserSetting, nivo M = racunar). Pantheon sam odjavljuje korisnika poslije zadatog broja minuta bez
          misa i tastature; ovdje se vrijednost postavlja za jedan, vise ili sve racunare odjednom.
        Serverske odjave danas - sesije koje je job danas odjavio (_AutoKill_Log).
    - "Izvoz u Excel" (Ctrl+E): tabela sa trenutne kartice / prozora u .xlsx, kako je prikazana (filteri, sortiranje).
    - Tema: tamna ili svijetla (dugme sa suncem / mjesecom; pamti se u config.ini -> [Izgled] Tema).
    - Prozori Sesije i odjava i Negativne zalihe su samostalni: glavni prozor se moze pomjerati i minimizovati.
    - "Operacije": zamjena za svakodnevne SQL upite, bocni meni sa stavkama:
        Artikli (pretraga + izmjena webshopa, Atene, zakljucavanja
        cijene, klasifikacije, atributa Outlet), Dokumenti (tHE_Move: nosilac troska na stavkama, kupac), Izvjestaji
        komercijalistima (pravila za automatske mejlove sa zalihama; salje ih server - Posalji-Izvjestaje.ps1),
        Narudzbenice (tHE_Order: kupac, po zelji i primalac). Izmjene samo na oznacenim redovima, uz potvrdu i audit log.
    - "Negativne zalihe...": izmjena tHE_SetSubj.acStockInMinus (T / F) za oznacena skladista,
      jednom UPDATE naredbom, uz potvrdu.
    - Sve odjave i izmjene se upisuju u audit log (podrazumijevano %APPDATA%\CerIT\audit.log).

    Pokretanje (od 4.0.0) - PowerShell 7.6 ili noviji (pwsh.exe, .NET 10); najbolje preko CerIT.exe (bez konzole):
    pwsh.exe -NoProfile -ExecutionPolicy Bypass -STA -WindowStyle Hidden -File .\CerIT.ps1
    Pokrenut u Windows PowerShellu 5.1 sam se ponovo pokrene u pwsh.exe 7.6 (ako je instaliran), inace poruka sa uputstvom.

    Istorija:
    4.22.0 - Nacini dostave: promjena sifre (acDelivery) i u svim zapisima koji je koriste.
    4.21.0 - Sifarnici: Nacini dostave (tHE_SetDelMet) - unos, izmjena, brisanje.
    4.20.1 - Racunari na mrezi: poseban nalog za radnje nad racunarima.
    4.20.0 - Racunari na mrezi: radnje (ugasi, restartuj, upali, poruka, podaci, udaljena radna povrsina), prikaz Ugaseni, rezervni server.
    4.19.0 - Racunari na mrezi: lokacije do kojih racunar ne moze direktno (VPN) skenira server (PowerShell Remoting).
    4.18.0 - Racunari na mrezi: koji su racunari upaljeni po lokacijama, sa nazivima; mreze se unose u aplikaciji (config.ini [Mreze]).
    4.17.1 - Uvoz slika: ident je uvijek naziv fajla, i kad se jedna slika pusti na red tabele; slicica u prozoru Uvoz slika se vidi.
    4.17.0 - Izvjestaji: analitika u mejlu Po nacinu placanja - virman, kredit, kartice po bankama (server 1.49.0).
    4.16.1 - Izvjestaji: tabele u mejlu bez bijele linije u Outlooku za Windows (server 1.48.1).
    4.16.0 - Izvjestaji: izbor stavki analitike u tekstu mejla - top artikli, kupci, primarne klasifikacije... (server 1.48.0).
    4.15.1 - Izvjestaji: pune boje iza brojeva u mejlu i u tamnoj temi Outlooka (server 1.47.1).
    4.15.0 - Izvjestaji: Bez nedjelje (neradni dan) - period Juce je ponedjeljkom subota; dugme Pon - Sub (server 1.47.0).
    4.14.0 - Izvjestaji: mejl bez priloga (svi tipovi, tabela u tekstu mejla), stil tabele u mejlu (8 stilova sa pregledom), paleta za boju
             grada (server 1.46.0).
    4.13.0 - Izvjestaji, Obracun po gradovima: svaki grad u svojoj boji - u mejlu, PDF-u i Excelu, i u spisku racuna (grupe u bojama);
             boja se mijenja klikom ispred grada, moze se iskljuciti (server 1.45.0).
    4.12.0 - Izvjestaji, Obracun po gradovima: spisak racuna u istom dokumentu (Excel i PDF) ili kao poseban Excel; oblik spiska: kao ispis
             164, grupe u bojama, kartice, obicna tabela - sa pregledom u temi tabele (server 1.44.0).
    4.11.0 - Izvjestaji, Obracun izdatih racuna: dugme Racuni - svi racuni iz kojih je zbir (izbor grada / objekta, pretraga, zbir,
             izvoz, dvoklik otvara racun). Po gradovima: uz mejl i spisak racuna u Excelu (server 1.43.0).
    4.10.0 - Izvjestaji, Obracun izdatih racuna: raspored Po gradovima - svaki grad je kolona sa zbirom svojih objekata (sa ili bez
             PDV-a), na kraju Ukupno; samo red UKUPNO ili redovi po danu, vrsti, klasifikaciji, artiklu. Gradovi i objekti se mijenjaju
             u pravilu, racunaju se samo objekti iz spiska. Provjeri obracun pokazuje iznos po gradu (server 1.42.0).
    4.9.0  - Oblici ispisa: pravi uredjivac koda (brojevi redova, boje, sazimanje, prelom, formatiranje, sve pojave trazenog teksta,
             zamjena, korak nazad / naprijed, idi na red, red sa greskom), uvecanje pregleda i cijeli ekran (F11). Spisak: izbor kolona,
             dugmad po namjeni sa ikonicama. Uvoz prevlacenjem fajlova i foldera: sta se zamjenjuje, sta je novo, trenutni i novi
             oblik jedan pored drugog; novi oblik iz fajla na osnovu postojeceg.
    4.8.2  - Oblici ispisa: oblici koje Pantheon cuva komprimovano (PKZ#900Z - originalni, npr. 2IT) se citaju, pregledaju i cuvaju
             kao .xml (do sada .bin), a uvoz, Upisi i kopija ih sami zapakuju nazad u isti zapis; rezervna kopija je bajt za bajt
             (.bin) i vraca se istim dugmetom. Pretraga vise oblika odjednom po sifri (A5K, A6E, 2IT ili kolona iz Excela).
             Analiza za stampu: ocjena 0-100 i nalazi (papir, margine, polja van papira, tekst koji ne staje, preklapanja, citljivost,
             fontovi, slike, zaglavlje na sljedecim stranama) u uredjivacu, u spisku (Analiziraj) i u potvrdi uvoza. Oblik sacuvan
             sa zarezom kao decimalnim znakom se cita tacno (pregled, kolone, stil). Bocni meni: skupi na ikone (dugme, Ctrl+B) i
             sirina prevlacenjem ivice, pamti se.
    4.8.1  - Tekst se ne sijece: polje se mijenja samo ako novi font / velicina zaista prelazi donju ivicu polja (ili prelazi vise nego
             stari). Vece slovo u dovoljno visokom polju vise ne dobija veci razmak redova - natpis ostaje u ravni sa vrijednoscu.
    4.8.0  - Oblici ispisa, uredjivac: kartica Stil polja - font, velicina, debljina, kurziv, podvlacenje, boja slova, pozadina,
             poravnanje, okvir (vrsta, boja, debljina), format broja i datuma, nula, prikaz; za kolone tabele (natpis / stavka / zbir),
             redove i trake ispod stavke i sva ostala polja po trakama; klik na pregled bira polje (Ctrl + klik dodaje), Vrati prethodno.
             Tekst se ne sijece: zamjena fonta, nacrt i stil daju polju visinu ili razmak redova koje novi font / velicina traze
             (FastReport razmice redove za visinu slova, a slova crta punom celijom fonta - Segoe UI je visa od Tahome i Ariala).
    4.7.0  - Oblici ispisa: brisanje i zasticenih (anCanDelete = 0) uz posebnu kvacicu u potvrdi (podrazumijevani i oblici iz
             Pantheonovog menija i dalje ne); Preimenuj (naziv oblika, u spisku i u uredjivacu). Uredjivac: Sacuvaj kao nacrt
             (fontovi, boje, pozadine i linije po ulozi polja iz koda oblika -> svoj nacrt u nacrti-ispisa.xml pored config.ini,
             nudi se i kod drugih oblika i u prozoru za stampu; Obrisi nacrt), Font u kodu (zamjena fonta: jedan ili svi
             fontovi teksta, bez simbola i barkoda), pretraga u kodu se vidi (oznaka preko koda, pogodak i od n, F3, vodoravno
             pomjeranje do pogotka). Pregled: polje koje se ne moze nacrtati dobija crveni okvir umjesto da obori cijeli
             pregled, cijela greska u polju iz kojeg se kopira, dugacka strana (traka za kasu) bez pada.
    4.6.1  - Analiza oblika broji i sqlexp u skripti koju trake i polja po stavci pozivaju (OnBeforePrint...); ranije je takav
             upit bio nevidljiv (ispravljeni oblik sa jednim upitom u skripti je dobijao "Nema SQL upita po stavci").
    4.6.0  - Oblici ispisa: Obrisi (samo sto Pantheon dozvoljava: anCanDelete, nije podrazumijevani, nije u Pantheonovom meniju,
             bez drugih referenci; prije brisanja rezervna kopija reda, veza i prava - Ucitaj iz fajla u Pantheon je vraca cijelu;
             bez transakcije, red oblika zadnji, ako ne uspije veze i prava se vracaju). Uredjivac: kartica Analiza (sqlexp, slike,
             RTF i skripte po stavci, podtabele, dva prolaza, Excel kolone od ivica - Poravnaj u kodu) i font po izboru (Windows).
             Nacrti: 13 novih ozbiljnih (Korporativni, Poslovni, Bankarski, Formalni, Izvrsni, Teget traka, Figtree minimal,
             Antracit, Revizorski, Tehnicki, Klasicni serif, Petrolej, Administrativni), 7 novih boja, font po izboru u PDF i
             stampa (pamti se po vrsti); Figtree 2.001 (SIL OFL) ugradjen samo za PDF iz Cer IT-a, u Pantheonu Segoe UI.
    4.5.0  - Oblici ispisa - uredjivac: kartica Kolone i polja (kvacice za kolone tabele, redove ispod stavke i trake ispod
             stavke; redoslijed kolona strelicama; oslobodjeni prostor dobija izabrana kolona, npr. Naziv; Zatvori prazan prostor
             = niza stavka) sa pregledom odmah i Primijeni u kod (Visible / Left / Width / Top / Height, ostatak koda bajt po bajt).
             Klik na pregled oznaci polje, kaze ime, traku i podatak i oznaci njegov tag u kodu. Pregled: sqlexp('select acDescr
             ...') i izrazi sa vise polja kao <acDescr> / <x/y> (ranije <acIdent>), AutoWidth natpisi cijeli, RTF sa poljem.
             Upis i kopija traze da nacrt / izbor kolona prvo budu u kodu.
    4.4.1  - Oblici ispisa: Kopiraj kao novi oblik javljao "Failed to convert parameter value from a Object[] to a Byte[]" i nije
             pravio kopiju (niz bajtova je prolazio kroz $(...)); funkcije sa bajtovima vracaju byte[] (brze, i za slike u pregledu).
    4.4.0  - Kompanija - Oblici ispisa: pregled izabranog FastReport oblika (dizajn prve strane), prozor Pregled i uredjivanje sa
             XML kodom lijevo i pregledom uzivo desno (trazenje, greska sa redom), nacrti 2027 na oblik (fontovi, boje, linije i
             pozadine po ulogama: naslov, zaglavlje kolona, stavke, zbir, za placanje, okviri - polja i polozaji ostaju), upis u
             Pantheon sa rezervnom kopijom, kopija oblika kao original (tPA_Reports + vrste dokumenata + prava korisnika i grupa).
             Izvjestaji: Fiskalizovan DA (podrazumijevano) za Obracun, Prodaju po artiklu / korisniku i Prati artikal (server 1.41.0).
    4.3.0  - Nacrti izgleda dokumenata (PDF i stampa iz prozora dokumenta): Klasican (dosadasnji, bez promjena) i pet novih -
             Moderan, Minimalisticki, Elegantan, Snazan, Svjez 2027; u prozoru PDF i stampa pregled prve strane sa podacima
             dokumenta, slicice nacrta, 9 boja, "Uvijek ovaj izgled za vrstu" ([Ispis] Nacrti); opis nacrta u
             resursi\nacrti-ispisa.xml, svoji nacrti u nacrti-ispisa.xml pored config.ini. Pravila izvjestaja: "Tema vazi i za
             grupe" (izgledTabele.grupe, server 1.40.0). Zanimljivosti: najvise 1.500 preuzetih (najstarije se brisu), brze
             ucitavanje i redoslijed, zauzece fajlova u Podesavanjima. Zaglavlje bocnog menija (logo) po izboru u boji vrha
             prozora ([Izgled] VrhMeni). Pretraga: siri i udobniji redovi, ikonica u kvadratu, blaza oznaka izabranog reda,
             spinner u polju dok se trazi u bazi. Krugovi boja u izgledu tabele su pravi krugovi.
    4.2.0  - Da li ste znali?: kartica u redu sa prognozom (ili ispod / iznad nje, ili na dnu Pocetne), bez brojaca i trake,
             288 ugradjenih zanimljivosti, nasumicno i bez ponavljanja vidjenih (zanimljivosti-vidjene.txt), dopuna sa interneta
             u pozadini (Wikipedia bs - Na danasnji dan, Wikipedia sr - Da li ste znali latinicom, dodatna zbirka sa https adrese)
             na izabrani razmak (zanimljivosti-online.txt), sva podesavanja u novom odjeljku Podesavanja - Da li ste znali?
             ([Pocetna] Zanimljivosti<kljuc>). 12 novih osnova teme i 12 gotovih kombinacija, boje Smaragd i Okean. Zasebna boja
             vrha prozora (Podesavanja - Izgled - Vrh prozora: boja, nijansa, prelaz; tekst u traci citljiv; [Izgled] VrhBoja /
             VrhNijansa / VrhPrelaz). Novi prozor za potvrdu i obavjestenje: zatamnjen prozor ispod, kartica sa ikonicom vrste
             radnje, dugmad desno, animacija ulaska. Grupa Operacije iznad grupe Pantheon (bocni meni i kartice Pocetne).
    4.1.0  - Da li ste znali? na Pocetnoj: 134 zanimljivosti iz 15 tema (nauka, astronomija, priroda, tijelo, istorija, jezik,
             film, muzika, umjetnost, knjizevnost, strip, sport, automobilizam, tehnologija, Crna Gora i region), boja i ikonica
             teme, pitanja sa Otkrij odgovor, strelice, pauza (i pod misem), izbor tema, izvor i Procitaj vise; tekstovi u
             resursi\zanimljivosti.txt; [Pocetna] Zanimljivosti / ZanimljivostiInterval / ZanimljivostiBez. Polja bez dodatnog
             prstena (sjaj iz 3.72 uklonjen, samo ivica u boji teme). Fluent: ucita se prije prvog prozora, i AccentButton,
             BtnBase i MultiLineBox dobiju Fluent stil, napomena i audit.log kazu koliko stilova je aktivno ili zasto nije.
    4.0.0  - PowerShell 7.6 (pwsh.exe, .NET 10) umjesto Windows PowerShella 5.1. Pokrenut u 5.1 sam se prebaci u pwsh 7.6, a
             bez njega poruka sa uputstvom (winget install --id Microsoft.PowerShell). CerIT.exe je novi pokretac (C# 5, csc iz
             .NET Frameworka; skripta ugradjena, raspakuje se u %LOCALAPPDATA%\CerIT\app) - pokrece pwsh bez konzole; ps2exe vise
             ne treba. Impersonacija za SQL prijavu drugim nalogom preko ImpersonateLoggedOnUser (u .NET 10 nema
             WindowsIdentity.Impersonate). C# sa referencama dobija osnovne sklopove .NET-a; JSON datumi ostaju tekst; pomocni
             programi bez konzole. Stil kontrola u Podesavanjima: Cer IT ili Windows 11 Fluent (Microsoft, .NET 10) u boji akcenta.
             Test-CerIT: bez sintakse samo iz PowerShella 7. Server 1.39.0 radi i u 7.6.
    3.74.0 - Windows 11 ponasanje: sistemske animacije minimizovanja / uvecanja (vise nisu iskljucene), Snap Layouts na dugmetu
             Uvecaj (i na stranicama u Pocetnoj), prelaz izmedju stranica kao u WinUI (ulaz odozdo, klizanje, iz dubine,
             pretapanje, bez - Podesavanja, [Izgled] PrelazStranica), meniji sa pretapanjem. Tamni rezim: liste (Sektori, Tipovi)
             vise nemaju crni tekst - stil liste kao u Windowsu 11. Izgled tabele u pravilu izvjestaja vidljiv u kartici Dokument
             u prilogu (i Prati artikal): 8 gotovih stilova, 27 boja, zaglavlja Tamna boja i Okvir, gustina redova ([Izvoz]
             TabelaGustina). Zaglavlje firme (logo i tekst za ispis iz Pantheona) na prvoj ili svakoj strani PDF-a / Excela.
             12 novih tema kartica u mejlu (19). Server 1.38.0.
    3.73.0 - Vremenska prognoza: poznata mjesta u Crnoj Gori bez upita za koordinate, tri nacina veze (sistemski proxy, proxy iz
             config.ini [Pocetna] Proxy, bez proxyja - koji proradi se pamti), rezervni servis MET Norway (api.met.no) kad
             Open-Meteo nije dostupan, JSON i bez ConvertFrom-Json; kartica pokaze razlog greske (i u audit.log).
    3.72.0 - Izgled tabela u Excelu i PDF-u: tema boja (9), zaglavlje (puna / svijetla boja, linija, sivo), naizmjenicno osjenceni
             redovi, linije (izmedju redova / mreza) - Podesavanja, Izvoz u Excel / PDF, Posalji na e-mail i pravila izvjestaja
             (server 1.37.0, acParametri.izgledTabele). Animacije i efekti u Podesavanjima (ukljuceno, brzina, sjaj oko polja,
             podizanje kartica, oznake bedz / tacka); polja sa ivicom u boji teme i animiranim sjajem; stranica i Pocetna se
             pojave animirano; 6 novih boja teme; bedzevi (obojene kapsule) u tabelama.
    3.71.0 - Pravi jedan prozor: stranica modula je dio prozora Pocetne (child prozor desno od bocnog menija), bez
             prelaska sa prozora na prozor; [Izgled] JedanProzor = 0 vraca nacin iz 3.70. Vremenska prognoza na Pocetnoj
             (Open-Meteo, mjesto u Podesavanja - Pocetna). Server 1.36.0: Obracun bez prekoracenja (float u #b, zbirovi
             decimal(28)), zarada i marza se ne prikazu kad je nabavna suprotnog znaka, kartice u mejlu za Outlook kao
             celije tabele (tamni rezim). Upozorenje u Izvjestajima kad je skripta na serveru starija.
    3.70.1 - Izvjestaji: popravljena greska "Cannot index into a null array" (od 3.68.0, kad u bazi ima vise sektora):
             tabela sektora je isla kroz $( ) koji je razmota u niz redova. Test-CerIT 7e trazi takva mjesta. Stavke
             bocnog menija ne uzimaju fokus (bez prstena oko stavke).
    3.70.0 - Jedan prozor: Pocetna i svi moduli su stranice istog prozora (isto mjesto, velicina i uvecanje; X zatvara
             aplikaciju), sa zajednickim bocnim menijem - grupe Pantheon, Operacije (stranice Operacija su stavke menija),
             Tim i alati; sekcije Sifarnika i Kompanije kao podstavke; dolje Podesavanja, korisnik i odjava. Pretrazi meni
             (polje u bocnom meniju) suzava stavke menija. Pocetna: kartice u istim grupama kao meni i kartica Stanje.
             Izvjestaji: popravljena greska "Cannot index into a null array" (ucitavanje pravila); polje pretrage na vrhu
             vise, bez "Ucitavam..." (pozadinsko ucitavanje se vise ne zaglavi); prsten fokusa samo za tastaturu.
    3.69.0 - Novi izgled (redizajn po nacrtu): teme Cer IT svijetla i Cer IT tamna (jednom se ukljuce same, ranije teme ostaju u
             Podesavanjima), font Inter, ravno tamno glavno dugme (u tamnoj temi narandzasto), zaobljenije kartice i polja, tiha
             strelica padajuceg spiska, izabrana stavka menija narandzasto. Launcher: bocna navigacija, pozdrav sa stanjem veze,
             kartice modula, brze akcije i kartica Stanje. Prozori modula: traka modula lijevo (ikone, trenutni modul oznacen).
             Izvjestaji (server Posalji-Izvjestaje.ps1 1.35.0): zarada (RUC) bez nevazecih nabavnih cijena - Obracun vise ne puca
             (Arithmetic overflow), nema milijarderskih gubitaka; READ_-_Neispravne_nabavne_cijene.sql.
    3.68.0 - Izvjestaji (server Posalji-Izvjestaje.ps1 1.34.0): Obracun izdatih racuna - nosilac troska se bira sa padajuceg
             spiska svih nosilaca iz Pantheona (ili se upise sifra / dio naziva); filter radi i po nazivu nosioca. Sektori
             u bazi (dbo._Izvjestaji_Sektori, SETUP_-_Cer_IT_sektori.sql): dugme Sektori... i Uredi sektore... - nazivi, boje,
             ikonice iz biblioteke (Lucide, ISC licenca) ili uvoz SVG-a, rijeci za predlog, redoslijed, novi sektori. Potpis:
             Preuzmi potpis... (Potpis.htm sa slikama, jedan HTML fajl, tekst i uputstvo, u zip-u). Brze: C# se prevodi jednom i
             cuva u %LOCALAPPDATA%\CerIT\kes (i na serveru), CerIT.ps1 bez komentara i sa sabijenim resursima (oko trecine
             manji), tabele sa recikliranjem redova i kolona, detaljniji pokretanje.log.
    3.67.1 - Izvorni kod na GitHub-u (javni repozitorij): bez internih adresa, naloga i imena u kodu i dokumentaciji (primjeri
             su opsti). Server Posalji-Izvjestaje.ps1 1.33.1: adresa SQL servera i baza u Posalji-Izvjestaje.ini pored skripte.
    3.67.0 - Izvjestaji (server Posalji-Izvjestaje.ps1 1.33.0): sektor kao obiljezje izvjestaja (Vodovod, Struja, Masine i alat,
             Drvni sektor, Keramika i sanitarije, Home & Decor, Rasvjeta) - svoja ikonica i boja u karticama mejla (znak u krugu,
             vodeni zig, mali znak uz naziv ili samo u naslovu Analitike), u PDF-u (pored naslova, vodeni zig) i Excelu; predlog
             sektora po nazivu pravila. Raspored slanja: kalendar sa tacnim datumima i vremenima (uz dane u sedmici ili umjesto
             njih). Kartice iste visine; bez linkova ispod slajdera banera u potpisu; futer PDF-a "IT sektor Podgorica".
    3.66.0 - Izvjestaji (server Posalji-Izvjestaje.ps1 1.32.0): ukupna zarada (RUC) i marza u prodaji i obracunu - kartica u boji
             zarade, istaknut iznos u mejlu, traka na prvoj strani PDF-a, redovi ispod tabele u Excelu, kolone Nabavna vrijednost /
             Zarada (RUC) / Marza %; izgled kartica i analitike po pravilu (7 tema, 4 stila, animacija pri otvaranju, efekat pod
             misem, pulsiranje, sjenka, uglovi, logo) sa pregledom uzivo; kartice zaobljene i u boji i u Outlooku za Windows (VML).
             Artikli i Slike: slike se prevlace na tabelu (bez dugmeta Uvoz slika); jedna slika na red artikla ide tom artiklu.
    3.65.0 - Artikli - Izmjena: svi atributi artikala iz baze (ispod naslova Atributi), vrijednost po izboru - postojeca iz liste
             (pretraga dok se kuca) ili nova; artiklima bez atributa se dodaje (acType kao kod postojecih redova tog atributa).
    3.64.0 - Izvjestaji (server Posalji-Izvjestaje.ps1 1.31.0): Analitika i u PDF-u (prva strana: kartice i grafikoni; i Posalji na
             e-mail); kartice u mejlu po izboru i bez Analitike u prilogu, animacije kartica da / ne. Brze citanje artikala za Artikli
             i zalihe (prvo artikli pravila, pa zalihe / cijene / atributi samo za njih); dok se ceka vidi se sta server radi i u kojoj
             je fazi (citanje, Excel, PDF, slanje), trajanje faza u izvjestaji.log. Artikli - Kolone: Atributi (svaki atribut artikla
             iz baze moze biti kolona tabele).
    3.63.0 - Ispravka: Artikli - pretraga javljala "The correlation name 'ak' is specified multiple times" (kolona Akcija iz 3.62.0
             koristila isti alias kao akcijski popust; sada atk). Posalji na e-mail (tabele): prilog PDF, Excel ili PDF i Excel
             (kao izvjestaji; PDF pravi Cer IT istim C# motorom kao server - resursi\CerPdf.cs), strana PDF-a, pregled PDF strane.
             Potpis u mejlovima: logo na karticama analitike i baneri (promocije) na kraju potpisa - slajder (animirani GIF,
             resursi\CerGif.cs) sa linkovima ili jedan ispod drugog. Server Posalji-Izvjestaje.ps1 1.30.0: nove kartice
             analitike u Cerovo bojama (hover i blago pojavljivanje gdje mejl program podrzava), logo u uglu kartica.
    3.62.0 - Izvjestaji (server Posalji-Izvjestaje.ps1 1.29.0): kartica Dokument u prilogu kao kod Prati artikal u svim tipovima
             (PDF / Excel / oba, Raspored redova i Strana PDF-a jedno pored drugog, napomena i pregled). Kolone u dokumentu po
             izboru i u Obracunu (nove: Vrijednost sa PDV, PDV, Cijena sa PDV, Objekat, Klasifikacija, Brend, Dobavljac, Nosilac
             troska, Slika artikla; podrazumijevano i Vrijednost sa PDV), u Prodaji bez prodaje i u Vlastitom upitu (kolone
             rezultata); Artikli i zalihe - kolone u dvije kolone kao Prati artikal. Artikli - Izmjena: Akcija (atribut) DA / NE
             (artiklima bez atributa se dodaje) i kolona Akcija (atr.).
    3.61.0 - Izvjestaji (server Posalji-Izvjestaje.ps1 1.28.0): PDF na serveru u C# - 12.000 redova za par sekundi (sporo pravljenje
             PDF-a je drzalo job zauzetim pa su Pregled i Posalji odmah cekali); dok se ceka, vidi se sta server radi (RADI / CEKA);
             zahtjev ostao iz prekinutog kruga -> greska; trajanje u izvjestaji.log; dugme Ponovo mi posalji samo dok IMAP radi
             (uz objasnjenje greske prijema). Obracun izdatih racuna: artikli kao u Prati artikal (pretraga, izbor, spisak).
             Dokument u prilogu (PDF / Excel / oba) je u kartici Izgled tabele svakog tipa: naslov, opcije, dodaci i pregled
             prema formatu - pregled PDF strane (trake grupa, zaglavlje, zbirovi), uz oba prekidac PDF / Excel.
    3.60.0 - Izvjestaji (server Posalji-Izvjestaje.ps1 1.27.0): svi tipovi osim Prati artikal - prilog PDF, Excel ili oba
             (strana PDF-a). Prodaja po artiklu / objektu / nosiocu troska / kupcu: artikli kao u Prati artikal (pretraga,
             prozor za izbor sa slikom, tabela) + ident po obrascu; Kolone u dokumentu po izboru (slika artikla, brend,
             dobavljac, kupaca, prosjecna cijena, zaliha sada, zadnja prodaja...). Dugme "Ponovo mi posalji izvjestaj" u
             mejlu: primalac salje unaprijed popunjen mejl, server ga cita (IMAP) i salje mu osvjezen izvjestaj;
             Podesavanja slanja: ukljuci, IMAP, razmak, Provjeri prijem (SETUP_-_Cer_IT_ponovno_slanje.sql).
             Analitika u mejlu: nove kartice i grafikoni; Artikli i zalihe bez kartica vrijednosti zalihe u mejlu.
             Pretraga (Ctrl+K): ident(i) uz vrstu Dokumenti / Narudzbenice - svi dokumenti sa tim artiklom (bilo kad);
             naziv artikla - prvi izbor Pretrazi artikle po nazivu.
    3.59.0 - Nova sifra kupca: Sifarnici - Kupci (desni klik Promijeni sifru kupca, u prozoru kupca dugme Promijeni pored
             Sifre). Kao u Pantheonu: sifra se mijenja u sifarniku i u svim zapisima koji na nju pokazuju - veze iz baze
             (strani kljucevi, Pantheonova mapa veza tPA_SysRef); Provjeri (bez izmjena) pa Promijeni sifru; jedna naredba za
             sifarnik i kaskadne veze, ostale veze odmah poslije, a ako nesto ne uspije - vraca se stara sifra. Bez transakcija.
             Pretraga (Ctrl+K): zalijepljen spisak ID-eva se formatira kao Samo ovi ID-evi (zarez), polje raste i prelama
             tekst, oznaka "N ID-eva"; rezultati: Prikazi u Operacije - Artikli i artikli iz baze redom kao u spisku.
    3.58.0 - Izvjestaji: novi tip Prati artikal (PRATI) - izabrani artikli (pretraga Enter / lupa -> prozor za izbor vise
             artikala sa slikom, zalihom i cijenom; zalijepljen spisak identa) i / ili artikli iz klasifikacija. Po izboru:
             prodaja, ulaz na zalihu, narudzbe, promjena zalihe (po objektu / zbir, granica), cijene (prag %), akcije, izmjene
             artikla. Prilog PDF (server ga pravi sam), Excel ili oba; kolone po izboru (i Slika artikla), raspored (grupe po
             dogadjaju / artiklu, obicna tabela), strana PDF-a, velicina slike; Provjeri pracenje. Server Posalji-Izvjestaje.ps1
             1.26.0 + SETUP_-_Cer_IT_pracenje_artikala.sql (snimak stanja); bez njih se pravilo cuva iskljuceno.
    3.57.0 - Novo korisnicko ime korisnika Pantheona: Sifarnici - Korisnici (desni klik Promijeni korisnicko ime, u prozoru
             korisnika dugme Promijeni pored Korisnickog imena) i SQL prijave (polje Prijava / Promijeni naziv prijave).
             Uz ALTER LOGIN / ALTER USER ... WITH NAME mijenja se ime i u Pantheonu - u svakoj bazi gdje je korisnik, sve
             tabele sa acUserId / acUserIdRLS (tHE_SetSubjContact, tPA_UserSetting, *UserSecurity...), samo redovi tog
             korisnika; _Undo i tabele Cer IT-a se ne diraju. Lozinka se ne dira. Uslovi: korisnik nije prijavljen, novi
             naziv nigdje ne postoji, samo A-Z, 0-9 i . _ - @. Bez transakcije: neuspjeli korak vraca sve na staro
             obrnutim redom (KSqlLoginRename.sql). Moze i SVOJA prijava (sa kojom radi Cer IT): Cer IT odmah nastavlja novim
             nazivom i upisuje ga u config.ini (SqlNalog). Korisnik prijave se preimenuje i u master i msdb; prazna sema
             istog naziva (sp_adduser) -> nova sema novog naziva, podrazumijevana sema prelazi na nju, stara se brise.
    3.56.0 - Pretraga (Ctrl+K): vrste pretrage (Sve, Dokumenti, Narudzbenice, Artikli, Kupci, Kontakti, Korisnici, SQL prijave,
             Objekti, Izvjestaji, Problemi, Moduli; Tab / Shift+Tab), nedavne pretrage pri kliku na prazno polje (6, istorija u
             %APPDATA%\CerIT\pretraga-istorija.json), pretraga u bazi dok se kuca (artikli po identu / nazivu / sifri / barkodu,
             dokumenti i narudzbenice po broju - GsTrazi.sql, u pozadini, ponisti se novim slovom), kontakt osobe i SQL prijave;
             klik van polja (i bez zatamnjenja) i prelazak u drugi program gase pretragu. Prekidac SQL: rucni SQL upit (samo
             administrator) - samo citanje (Test-CerSqlManual: SELECT / WITH, bez izmjena, procedura, transakcija i GO),
             prozor Rucni SQL upit sa editorom, rezultatima po karticama, porukama, izvozom i kopiranjem (READ UNCOMMITTED,
             najvise 50.000 redova po rezultatu, Ponisti). Desni klik na artikal: Dokumenti sa ovim artiklom uvijek Bilo kad;
             nove stavke Narudzbenice sa ovim artiklom i Akcije i popusti nad ovim artiklom (Bilo kad). Narudzbenice: Period kao
             u Dokumentima i Identi artikala (kolone Trazeni artikal / Kol.). Cijene i akcije: period Bilo kad. SQL prijave:
             izmjena naziva prijave (ALTER LOGIN ... WITH NAME, lozinka se ne dira; korisnik u bazama istog naziva i veza sa
             korisnikom Pantheona prelaze na novi naziv; korisnik Pantheona, svoja prijava, sa i Windows prijava se ne
             preimenuju - KSqlLoginRename.sql). Zapamceni period Logova / Akcija i prikaz Akcija se cita pri pokretanju.
    3.55.0 - Operacije - Logovi (Ctrl+7): ko je (ime i prezime) sta uradio u Pantheonu - prijave / odjave (tPA_SysLog),
             otvaranja formi, dokumenata, artikala i pregleda ispisa (tPA_sysLogEvents), ispisi (tPA_ReportLog), novi
             dokumenti, narudzbenice, artikli, subjekti, blagajna, nalozi (adTimeIns), izmjene i brisanja iz _Undo istorije
             (zaglavlje i stavke dokumenta, placanje, subjekti, kontakti / korisnici, prava, parametri), obrisani zapisi
             (tPA_PrimaryKeyStringDeletes). Uzastopne izmjene istog korisnika na istom zapisu (do 2 min) = jedna radnja sa
             recenicom (npr. Izmijenjen dokument ...: zaglavlje, 2 stavke izmijenjene, 1 obrisana). Filteri: period (danas ...
             bilo kad, opciono), korisnik, dokument, ident; vrste radnji sa brojem; pretraga u ucitanim zapisima. Upit se
             sastavlja prema tabelama i indeksima baze (LogMeta.sql), velike _Undo tabele samo po vremenu / kljucu, svaki
             izvor u TRY / CATCH, NOLOCK, bez transakcija. Dvoklik: detalji - staro -> novo po poljima, istorija zapisa.
    3.54.0 - Izvjestaji - Zadnja slanja: dvoklik (Enter, desni klik) otvara Detalje slanja - status, vrijeme i trajanje, nacin
             (raspored / rucno / e-mail / test, ko je trazio), primaoci, CC, BCC, naslov, prilog (otvori / sacuvaj), za gresku gdje
             je stalo (izvjestaj ili mail server), puna greska i sta provjeriti; izvjestaj u trenutku slanja (snimak pravila);
             zadnja slanja istog izvjestaja; prikaz Mejl (tekst sa potpisom) i Podaci iz priloga (listovi Excela u tabeli, .zip
             sa vise fajlova); Novije / Starije. Detalje upisuje Posalji-Izvjestaje.ps1 1.25.0 u dbo._Izvjestaji_LogDetalji
             (SETUP_-_Cer_IT_log_slanja.sql; prilog i tekst mejla anDanaPriloga dana, prazno = 60). READ_-_Logovi_Pantheona_(provjera).sql.
    3.53.0 - Izvoz slika: bijela pozadina samo dopunjuje razliku u proporciji (slika uvijek ide do ivica, nikad bijeli
             okvir oko cijele slike); Ne povecavaj manje slike kod tacne dimenzije: platno dobija proporciju S : V oko
             slike (bijela pozadina) ili unutar slike (izrezi). Moji sabloni u Brzom izboru: Sacuvaj kao sablon (naziv,
             zamjena istog naziva, po izboru i izlazni folder), tri tacke - preimenuj, gore / dolje, obrisi; sablon
             pamti dimenzije, popunjavanje, format, kvalitet, ostrinu, WEBP bez gubitaka i nazive fajlova; config.ini
             [SlikeIzvozSabloni] (Set-IniSection). Gotova podesavanja JPG 600 / 1200 uvijek daju tacnu dimenziju.
    3.52.0 - Slike: Sacuvaj oznacene u folder -> prozor Izvoz slika: brzi izbor, original iz baze ili obrada (tacna
             dimenzija sa bijelom pozadinom / crop / razvuci, maksimalna sirina / visina / dimenzija, ne povecavaj manje),
             format (originalni, JPG, PNG, WEBP preko cwebp.exe, BMP), kvalitet, blago izostravanje (C#), WEBP bez
             gubitaka, nazivi fajlova, zamjena postojecih, pregled prije / poslije sa velicinom; podesavanja u config.ini
             [SlikeIzvoz]. Get-OImageExt prepoznaje i WEBP, TIFF, ICO, HEIC, AVIF, SVG.
    3.51.0 - SQL prijave: Opcije (tri tacke) i desni klik za oznacene prijave - uloge u bazi, uloge na serveru (kvacice sa
             tri stanja), brisanje vise prijava. KSqlBulkSet.sql mijenja samo clanstvo u ulogama (bez ALTER LOGIN - lozinka
             se ne dira); korisnik Pantheona ostaje u PAUserRole ili PAAdminRole (i u formi jedne prijave). Nazivi uloga sa
             "_" (db_owner) se vide ispravno.
    3.50.0 - SQL prijave - Obrisi (KSqlLoginDel.sql): DROP LOGIN, pa po izboru DROP USER u svim bazama (po SID-u) i veza
             sa korisnikom Pantheona; ne brise svoju prijavu, sa, korisnika Pantheona, prijavljenu prijavu, vlasnika baze /
             SQL Agent posla; rezultat po koraku.
    3.49.0 - SQL prijave: veza prijave sa korisnikom Pantheona (dbo._CerIT_Prijave, SETUP_-_Cer_IT_prijave.sql) - npr.
             administratorska SQL prijava ADMIN -> korisnik MARKO: izmjene iz Cer IT-a dobijaju tog korisnika u
             anUserChg / anUserIns (SESSION_CONTEXT CerIT.Korisnik, $CerUidSql); kolona "Izmjene se upisuju kao"; izmjene
             artikala upisuju i adTimeChg / anUserChg. Artikli - izmjena: Proizvodjac (acFieldSA) i Primarni dobavljac
             (acSupplier); desni padajuci meni sa pretragom dok se kuca (Enable-CerComboSearch) i ispravkom prikaza izabrane
             vrijednosti (EditCombo). Kolona Marza % (anRTPriceP) u Artiklima i izvjestajima (Posalji-Izvjestaje.ps1 1.24.0).
    3.48.2 - Lozinka korisnika Pantheona se vise ne postavlja iz Cer IT-a: Pantheon je na SQL Serveru cuva sifrovanu svojim
             algoritmom, pa lozinka postavljena mimo Pantheona radi u Cer IT-u / SSMS-u, a ne u Pantheonu (i obrnuto).
             SQL prijave: polje lozinke iskljuceno za korisnika Pantheona (+ provjera u SQL-u); Novi korisnik: bez polja
             za lozinku (login bez lozinke, lozinku postavlja Pantheon); prijava u Cer IT: objasnjenje kad SQL prijava ne prodje.
    3.48.1 - Novi korisnik: greska "column acTitle cannot be modified" (acTitle je u bazi izracunata kolona - sastavlja je
             Pantheon). acTitle se upisuje samo ako nije izracunata (dinamicki); polje Naziv (titula) se tada ne prikazuje u
             Novi korisnik / Nova kontakt osoba, a u prozoru korisnika / kontakt osobe je samo za citanje.
    3.48.0 - SQL prijave: uloge u bazi i na serveru kao lista kvacica (oznacene = trenutno clanstvo); vise uloga odjednom,
             skidanje kvacice = ALTER ROLE [uloga] DROP MEMBER [korisnik]; serverske uloge (sysadmin...: ALTER SERVER ROLE
             ADD / DROP MEMBER, samo za sysadmin); svaki korak posebno, rezultat po koraku (OK / djelimicno). Sifarnici -
             Kupci: Novi kupac (tHE_SetSubj; obavezna polja od uzora - postojeceg kupca), Obrisi (samo subjekat bez ikakvih
             veza u bazi, inace ponuda deaktivacije); Novi... subjekat i iz prozora Nova kontakt osoba / Novi korisnik.
             Kontakt osobe: Obrisi (bez prijave i bez veza). Novi upisi: anQId / jedinstvene brojcane kolone = najveca + 1.
    3.47.0 - Prijava: padajuci meni Windows / SQL Server autentifikacija (SQL: korisnicko ime + lozinka SQL logina; sve
             konekcije, SSMS sa -U; zapamcena lozinka odvojeno; config.ini [Prijava] Autentifikacija, SqlNalog,
             SqlLozinkaSifrovana). Sifarnici - Kontakt osobe (tHE_SetSubjContact): spisak, nova kontakt osoba, uredjivanje,
             izmjena oznacenih, Napravi korisnika (kontakt osoba 1). Sifarnici - SQL prijave: tabela svih prijava na serveru
             (SQL / Windows, ukljucena, bez lozinke, zakljucana, korisnik u bazi, uloge, korisnik Pantheona) i forma Nova /
             izmjena (lozinka, podrazumijevana baza, pravila lozinke, korisnik u bazi, uloga) po upitu korisnika, bez transakcije.
    3.46.1 - Novi korisnik: korisnik je uvijek kontakt osoba 1 svog subjekta (anNo = 1, nije Id korisnika); postoji bez
             prijave -> dobija prijavu, postoji sa prijavom -> greska (subjekat vec ima korisnika). Bez izbora kontakt osobe.
    3.46.0 - Izvoz u vise fajlova: pravilo za nazive fajlova sa oznakama ({Naslov} - {Vrijednost}, {Kolona}, {Datum},
             {Vrijeme}, {Baza}, {Redova}, {Rb}; config.ini [Izvoz] NazivFajlova), bira se samo folder; podjela po Slici
             artikla (Sa slikom / Bez slike); isto i u Posalji na e-mail - vise Excel priloga u jednom mejlu (zip koji
             Posalji-Izvjestaje.ps1 1.23.0 raspakuje). Dugmad prozora cijelom visinom trake. Pretraga telefona u bilo kom
             zapisu (067123456 nalazi 067/123-456, +382 67 123 456, 38267123456...) u Sifarnicima, Kontaktima i pretrazi
             cijele aplikacije. Sifarnici - Korisnici: Novi korisnik (SQL login bez lozinke po difoltu, korisnik baze,
             uloga, kontakt osoba; provjere prije upisa, bez transakcije, ponistavanje ako korak ne uspije), Uredi (i
             Naziv / titula), Aktiviraj / Deaktiviraj (po izboru i SQL login), Obrisi (samo korisnik bez istorije).
    3.45.0 - Filter u zaglavlju se otvara na pustanje tastera misa (otvoren na pritisak se odmah zatvarao); klik na levak
             otvorenog filtera ga zatvara. Brend (atribut): acType = 1 i kod izmjene i kod dodavanja (Primijeni i prozor
             artikla). Izvoz u Excel / PDF u vise fajlova - poseban fajl za svaku vrijednost kolone (npr. Primarna
             klasifikacija). Ocisti filtere / Resetuj filtere (Artikli, Dokumenti, Narudzbenice, Slike, Cijene) brisu i
             filtere u zaglavlju kolona.
    3.44.0 - Filter u zaglavlju kolone u svim tabelama (kao AutoFilter u Excelu: sortiranje, vrijednosti sa kvacicama,
             pretraga; Set-CerRowFilter spaja filter modula i kolona, ostaje i poslije nove pretrage; CerColVals u C#).
             Red ispod misa istaknut u svim tabelama. Ponisti na kartici "Ucitavam..." (upit za citanje - SqlCommand.Cancel,
             Test-OSqlReadOnly). Artikli: "Prethodni upit jos traje" poslije izmjene objekata - ista pretraga se ne
             pokrece dvaput (Get-OArtSig, Request-OArtRefresh), izmijenjena se pokrene poslije tekuceg upita (Add-OSqlAfter).
             Slike: uslovi Klasifikacija, Aktivan, Zaliha, Webshop (oba nacina; kolone Aktivan i Zaliha). Uvoz slika
             prevlacenjem (Artikli, Slike): naziv fajla = ident, prilagodjavanje odmah, spisak prije potvrde, rezervne
             kopije starih slika (Podaci\Rezervne slike), audit log.
    3.43.0 - Artikli, desni klik: Deaktiviraj i Ukloni sa Webshopa (oznaceni, potvrda i audit kao Primijeni), od kopiranja samo
             Kopiraj ident, Kopiraj naziv i Kopiraj cijelu tabelu (Register-CerGridCtx Copy = 'Tabela'); Sortiraj uklonjen iz
             menija svih tabela (klik na zaglavlje). Spisak ID-eva (Artikli, Webshop, Slike): zalijepljeni tekst se ocisti -
             samo ispravni ID-evi, bez duplikata (Get-CerIdentList); pretraga zanemaruje rijeci i klasifikacije; dugme Prosiri
             u polju - prozor sa velikim poljem, Formatiraj, Sortiraj, Provjeri u bazi, Ukloni nepostojece.
    3.42.0 - Cijena sa akcijskim popustom u Excelu i PDF-u (cijela aplikacija, kolone Cijena sa / bez PDV u Artiklima): stara
             precrtana i nova crvena u istoj celiji (CerAkcPrice - zbirovi i grupe racunaju novu cijenu). Izvjestaji: kolone
             Cijena sa / bez PDV sa akcijskim popustom, Akcija %, Akcija do (skripta 1.22.0, isti prikaz u Excelu).
    3.41.1 - "Prethodni upit jos traje": pozadinsko ucitavanje podataka za pretragu (i provjera nove verzije) vise ne blokira
             upit koji korisnik pokrene - izvrsi se odmah; zastavica upita se ne moze zaglaviti ako pravljenje upita pukne.
    3.41.0 - Artikli: Zaliha iz objekata - izbor objekata cije se zalihe sabiraju u koloni i filteru Zaliha (Podrazumijevani iz
             Podesavanja, Svi, ili izabrani; pretraga objekata; pamti se u [Operacije] ArtikliObjekti; pronadjeni artikli se
             odmah preracunaju). Isti izbor u prozoru artikla (U zbiru, zbir zaliha). Cijene u objektima i dalje iz Podesavanja.
    3.40.2 - Desni klik: ispravljeno dupliranje zajednickih stavki u menijima Izvjestaja, Problema i Kontakata i prazan dio
             menija (tipografski navodnici u stringu, DataTable u $( )); Izvjestaji: Posalji odmah u meniju pravila.
             Test-CerIT provjerava tipografske navodnike kao granicu stringa.
    3.40.1 - Desni klik: meni se otvara na PreviewMouseRightButtonUp prozora (MouseRightButtonUp nije stizao do prozora);
             greske menija se upisuju u audit log ("DESNI KLIK ...").
    3.40.0 - Desni klik kroz cijelu aplikaciju: tabele (radnje modula - otvori, dokumenti sa artiklom / kupca, odjavi, izmjene
             nad oznacenim - i zajednicke: kopiranje celije / redova / kolone / tabele, oznake, sortiranje, kolone, izvoz u
             Excel / PDF, e-mail, osvjezi) i polja za tekst (iseci, kopiraj, zalijepi...). Novi modul 39-Kontekst-meni, Start
             je 40. Manja dugmad prozora (36 x 28) u gornjem desnom uglu. Izvjestaji: razdvojeni filteri tipova (broj u oznaci).
    3.39.0 - Dugmad prozora uz gornju i desnu ivicu kao u Windowsu (46 px, visine trake; zuta / zelena / crvena na prelaz misem;
             dijalozi samo zatvori). Podesavanja - Pretraga: sirenje polja, animacije, zatamnjenje i jacina, prsten, sjenka,
             Ctrl+K, kasnjenje, broj rezultata, lista rezultata ([Pretraga] u config.ini, vazi odmah). Launcher: polje pretrage
             na sredini slobodnog mjesta trake. Uklonjeni opisi stranica, napomene u bocnom meniju i podnaslov sa nalogom;
             kraca obavjestenja.
    3.38.0 - Brzo otvaranje Izvoza / Posalji na e-mail i sa 13.000 artikala sa slikama (nazivi slika bez regex zamjene, jedno
             citanje foldera, nedostajuce slike se broje jednom). Klik na sliku = originalna slika preko cijelog ekrana (bez
             pregleda na prelaz misem). Kolona "Slika artikla" nije medju osnovnim i podrazumijevano je sakrivena. Izvjestaji
             Artikli i zalihe: kolona Slika artikla i velicina slike (Posalji-Izvjestaje.ps1 1.21.0, kes slika na serveru).
    3.37.0 - Launcher: polje pretrage u traci prozora (kao u modulima). Artikli: kolona Slika (slicica, ucitava se u pozadini samo
             za redove na ekranu, uvecana kad se mis zadrzi; slike se pamte u privremenom folderu); Izvoz u Excel, PDF i
             Posalji na e-mail sa slikama, uz izbor velicine slike u px (ili Bez slika) u izgledu Excela / obliku ispisa PDF-a.
    3.36.5 - Dokumenti: novi period "Bilo kad" (svi datumi); kad se upisu brojevi dokumenata (rucno ili iz pretrage Ctrl+K),
             period se sam prebaci na Bilo kad, a kad se obrisu - vrati se prethodni; Narudzbenice: uz brojeve su polja datuma
             zasivljena (datum se ne gleda); datumi se uz brojeve vise ni ne provjeravaju.
    3.36.4 - Pretraga dokumenata bez kucanja cijelog broja: 26-991C-8 (broj se dopuni nulama), 26-991C ili 26-991C% (sve iz
             godine 26 te vrste), 26-99%, 26991C%; obrazac sa % nudi i dokumente i artikle (ident po obrascu).
    3.36.3 - Ctrl+K u modulima: precica se hvata u petlji poruka (CerKeys, prije WPF-a), pa radi gdje god je fokus; prsten
             fokusa i nezatamnjeni dio idu zajedno sa poljem dok se siri; pretraga dokumenata i narudzbenica po broju
             (acKeyView, npr. 26-3000-000123) ili kljucu (acKey), i vise brojeva odjednom - upit na bazu tek na klik.
    3.36.2 - Pretraga: naslov modula ostaje lijevo (pri uvecanju / umanjenju prikaza vise ne ide ispod polja); izrazitije polje
             (bijela / svijetla ispuna, ivica, blaga sjenka, lupa u boji akcenta) koje se dok je aktivno malo prosiri;
             Launcher: veliko polje pretrage ispod pozdrava; Ctrl+K pouzdano (i kad je taster vec obradjen, i bez fokusa).
    3.36.1 - Polje pretrage kao na macOS-u (blaga ispuna, prsten fokusa oko polja, Ctrl K, X za brisanje) i zatamnjenje
             prozora dok je pretraga aktivna; traka modula: Nazad (kad je modul otvoren iz drugog), Pocetna, Moduli (tekst + meni).
    3.36.0 - Pretraga cijele aplikacije (polje na sredini trake, Ctrl+K; rezultati po modulima, otvaranje stavke u modulu,
             ident -> ponuda pretrage artikla u bazi); dugme Moduli pored Pocetne (iz modula u modul, X vraca u prethodni);
             Podesavanja - Privremeni fajlovi (brisanje pregleda, i pri zatvaranju). Novi modul 38-Navigacija, Start je 39.
    3.35.2 - Primarna klasifikacija u Izvozu u Excel samo grupise (kolona se ne dodaje u tabelu, kao u izvjestajima); radi i kad
             kolona Klasifikacija nije prikazana u tabeli.
    3.35.1 - Izvoz u Excel / Posalji na e-mail: Kolona "Primarna klasifikacija (P01, P02...)" - grupe, kartice, analitika i sumarna
             tabela po krovnom nivou klasifikacije (kolona se dodaje ispred Klasifikacije).
    3.35.0 - Izvjestaji Artikli i zalihe: izgled Excel tabele kao Izvoz u Excel - Tabela (obicna / grupe / kartice) i Grupisi po
             (klasifikacije iz pravila, klasifikacija artikla, grupa i podgrupa klasifikacije, brend, proizvodjac, primarni
             dobavljac, objekti - zaliha po objektu sa kolonama Objekat i Zaliha u objektu). Posalji-Izvjestaje.ps1 1.20.0.
    3.34.4 - Semafor dugmad 22 px, zaobljeni kvadrat; obavjestenja bez naslova i opisa, sa ikonicom stanja (zeleni stik,
             zuti uzvicnik, crveni X, plavo i) i vrstom 'warn' (upisano uz upozorenje); tabele kao na macOS-u (zaobljen
             red, izabrani red tamnijom nijansom akcenta, bez isticanja ispod misa, oznake kao u Finderu); stavka Webshop
             (ID-evi) uklonjena iz menija Operacije.
    3.34.3 - Brze pokretanje (stilovi jednom u resursima aplikacije, Prijava se prikaze odmah, kartica Izgled tek pri
             otvaranju Podesavanja, dnevnik pokretanja); azuriranje sa napretkom uzivo (preuzimanje u dijelovima, brzina,
             koraci) i prozorcicem dok se fajl zamjenjuje; ikona nove verzije sa crvenom tackom u trakama; obavjestenja
             kao na macOS-u (gore desno na ekranu, uklizavanje, X na hover, akcija); semafor dugmad 32 px; bez spiska
             modula na prijavi.
    3.34.2 - Prsten fokusa crta sam okvir polja (vise ne moze da se pomjeri u odnosu na polje); semafor dugmad 16 px.
    3.34.1 - macOS izgled, dorade: prsten fokusa prati ivicu polja; semafor dugmad desno (umanji, uvecaj, zatvori) i veca;
             bez animacija (stranice, prozori, meniji, plocice; obavjestenja samo kratko); segmenti tipova izvjestaja na
             sredini; polja Server / Baza uklonjena iz modula (Podesavanja - Veza sa serverom), dugmad u traci alata;
             meniji kao na macOS-u (samo naziv i precica, jedna oznacena stavka), Izvoz: Excel / PDF.
    3.34.0 - macOS izgled: prozori bez naslovne trake Windowsa sa semafor dugmadima (zatvori / umanji / uvecaj, pomjeranje i
             dvoklik na traku), font SF Pro / ugradjeni Inter (SIL OFL), teme macOS svijetla i tamna, boja macOS plava;
             dugmad, polja sa prstenom fokusa, padajuce liste (plavi kvadrat sa strelicama, meni sa kvacicom), prekidaci,
             segmentirane kontrole, tanak skrolbar, izabran red tabele u boji akcenta, plavo isticanje u menijima, bocni meni
             uz ivicu prozora. Stil prozora macOS / Windows u Podesavanja - Izgled ([Izgled] Stil). Server bez izmjena.
    3.33.0 - Artikli: cijena u objektima umanjena za aktivni akcijski popust (stara precrtana, nova istaknuta, oblacic do
             kad traje popust; kolone Redovna sa PDV, Akcija %, Akcija do). Izvjestaji: desni klik na red (Izmijeni, Kopiraj
             izvjestaj, Pregled mejla, Ukljuci / Iskljuci, Obrisi), Ctrl+D = kopija. Izgled: polja za unos bez popune na
             hover (jaci okvir), izabrana stavka bocnog menija u boji teme; 7 novih tema, 7 boja, 12 gotovih kombinacija.
    3.32.0 - Izvjestaji: tip izvjestaja u svim pravilima (prodaja: i drugi tip prodaje; vlastiti naziv tipa za sve tipove),
             ugradjeni tipovi u bazi; izgled Excela za prodaju (grupe / kartice po kriterijumu, sa zbirom grupe) i Obracun
             (ispis 164, boje, kartice, obicna tabela) sa pregledom. Posalji na e-mail: dvije kolone, mali pregled tabele,
             kolona Primarni dobavljac, izbor objekata. Izvoz u Excel sa izborom izgleda; PDF sa grupama i zbirovima.
             Ispravka: upozorenje pri otvaranju pravila Vlastiti upit. Posalji-Izvjestaje.ps1 1.19.0; SETUP tipova ponovo.
    3.31.0 - Izvjestaji: izbor objekata sa spiska (Podrazumijevani / Svi) za Artikle i zalihe, prodaju i Obracun; izgled Excela
             sa karticama (svaka grupa na svom listu) za Zalihe, Vlastiti upit i Posalji na e-mail; Tipovi izvjestaja: Novi tip
             i Obrisi (tip bez pravila), tip vlastitog upita se bira sa spiska. Posalji-Izvjestaje.ps1 1.18.0; SETUP tipova ponovo.
    3.30.1 - Pregled izvjestaja: ako server javlja stariju Posalji-Izvjestaje.ps1, Cer IT pokrene job i saceka da skripta
             upise svoju verziju (poslije zamjene skripte nije potrebno cekati krug od 15 min); jasnija poruka.
    3.30.0 - Posalji na e-mail: brzo (izvoz tabele ~10x, Excel ~2x, prilog se pravi u pozadini - prozor ne koci), prozor
             stalne velicine, Pregled priloga; poslije upisa zahtjeva prozor se zatvara, a rezultat slanja stize kao
             obavjestenje. Kolona i za Brend (atribut) i Objekte (zaliha po objektu); Vrijednost iskljuciva (Bez vrijednosti)
             i vazi samo za analitiku i sumarnu tabelu - i u Vlastitom upitu. Izvjestaji: Pregled (mejl i prilog kako bi
             se poslali, nista se ne salje) iz tabele i iz prozora pravila; Tipovi izvjestaja (naziv, ikonica, boja bedza;
             SETUP_-_Cer_IT_tipovi_izvjestaja.sql). Server: Posalji-Izvjestaje.ps1 1.17.0.
    3.29.0 - Izvjestaji: tip Vlastiti upit (SQL) - SELECT u pravilu, Pokreni upit (rezultat u tabeli), period za @od / @do,
             grupe, UKUPNO, Analitika i Sumarno po koloni; vlastiti tipovi se nude za nova pravila. Zalihe: kolona Zaliha u
             objektima. Posalji na e-mail iz tabele: izgled priloga (grupe po koloni, Analitika, Sumarno, UKUPNO). Excel izvoz:
             isti generator kao na serveru (tekst u vise redova ostaje). Server: Posalji-Izvjestaje.ps1 1.16.0.
    3.28.0 - Prozor pravila izvjestaja: veci i promjenljive velicine, kartice (izvjestaj, kome se salje, raspored, artikli) i
             parametri tipa u dvije kolone. E-mail adrese svuda kao cipovi sa predlozima iz Kontakata (pravilo: primaoci i CC;
             Podesavanja: podrazumijevani primaoci; test i probni mejl). Jedan spisak podrazumijevanih vrsta dokumenata (76) za
             sve izvjestaje prodaje i nov Obracun (dugme Podrazumijevane i u Obracunu). Server: Posalji-Izvjestaje.ps1 1.15.0.
    3.27.0 - Izvjestaji: Analitika i Sumarna tabela za sve tipove (Zalihe, Prodaja po objektu / korisniku / kupcu / artiklu, Obracun);
             novi kriterijumi sumarne tabele (artikal, kupac, korisnik, mjesec). Prodaja po artiklu: dopunjene podrazumijevane vrste
             dokumenata (i 32xx), objekti se ne gledaju. Server: Posalji-Izvjestaje.ps1 1.14.0.
    3.26.0 - Izvjestaji prodaje: periodi kao u Pantheonu i Opciono (datum od - do, kalendar; i za Obracun), vrste dokumenata
             po izboru (podrazumijevano veleprodaja i maloprodaja), identi; Prodaja po artiklu i za artikle BEZ prodaje u periodu;
             Analitika (pokazatelji i grafikoni u Excelu i mejlu); Sumarna tabela za Prodaju po artiklu i Zalihe.
             Server: Posalji-Izvjestaje.ps1 1.13.0.
    3.25.0 - Cijene i akcije: prikaz Dokumenti (nivelacije iz Pantheona + uvozi / uklanjanja / vracanja iz Cer IT-a, dbo._CerIT_Akcije)
             sa stavkama i popustom sada; uklanjanje akcijskih popusta (dokumenti, stavke, identi, klasifikacije, istekli);
             vracanje po dokumentu; Cijena 3 (anWSPrice2) se nikad ne mijenja. SETUP_-_Cer_IT_akcije.sql.
    3.24.0 - Izvjestaji Zalihe: izgled Excel tabele (grupe po klasifikacijama u bojama, naslovni red, razmak) sa pregledom;
             izvjestaj bez artikala se ne salje (PRESKOCENO). Server: Posalji-Izvjestaje.ps1 1.12.0.
    3.23.0 - Dvoklik na stavku dokumenta = prozor artikla; izbor kolona (desni klik na zaglavlje, dugme Kolone) koji se pamti;
             dugme Izvoz (Excel / PDF) u cijeloj aplikaciji, PDF sa oblicima ispisa.
    3.22.0 - Operacije - Cijene i akcije (tHE_SetItemPriceForWrh): filteri (ident, naziv, objekti, rabat, korisnik, popust, period)
             i uvoz akcijskih popusta iz Excela (A ident, B popust, C od, D do) sa pregledom i vracanjem.
    3.21.0 - Standardni prozor Posalji na e-mail: primaoci / CC / BCC kao cipovi, predlozi iz Kontakata, podrazumijevani CC i BCC
             (Podesavanja - E-mail); Kontakti i Problemi salju spisak istim prozorom. Server: Posalji-Izvjestaje.ps1 1.11.0 + SETUP.
    3.20.1 - config.ini u dist\ projekta (i izvornom kodu): FolderIzdanja i Objavljivanje = 1 se upisuju sami; kopija u dist\
             se ne azurira sama (pravi je Build.bat).
    3.20.0 - Operacije / Dokumenti: Period (Danas ... Ova godina, Opciono = datum od / do), filteri Tip (Nivelacija, Popis,
             Prenos) i Odgovorna osoba; tip Prenos = vrste ciji naziv sadrzi 'Prenos'.
    3.19.0 - Azuriranje iz aplikacije: verzije u bazi (dbo._CerIT_Verzije), provjera pri prijavi i svaka 3 sata, objava iz
             Podesavanja; izdanje bez verzije u nazivu (dist\CerIT.exe / CerIT.ps1); interni podaci samo u config.ini.
    3.18.0 - Bedzevi statusa (Kontakti, Problemi); Sektor: lista sa upisom novog; filteri Sektor i Funkcija (Paket uklonjen);
             ispravljen e-mail iz desnog klika; Opcije: posalji na e-mail (adrese, Excel / PDF u prilogu); velicina prozora modula.
    3.17.1 - Kontakti: Fiksni / lokal -> Sektor, Odjeljenje / lokacija -> Lokacija (prozor, dijalog, filter, izvoz, sablon).
    3.17.0 - Kontakti i Problemi: uvoz sa kljucem (mobilni broj / broj problema) - novi se dodaju, postojeci dopunjuju, bez
             duplikata (i jedinstveni indeks u bazi); Opcije: sablon, uvoz, izvoz Excel / PDF; desni klik: Otvori, Izmijeni,
             Kopiraj, Posalji e-mail.
    3.16.1 - Kontakti: dugme Opcije (tri tacke) sa padajucim menijem - Preuzmi sablon za uvoz (Excel A-H, lista statusa) i
             Uvezi iz Excela; uvoz cita kolone A-H (fajl sa drugacijim zaglavljem: samo A i B).
    3.16.0 - Problemi i rjesenja i Kontakti su u bazi (dbo._CerIT_Problemi, dbo._CerIT_Kontakti; SETUP_-_Cer_IT_problemi_i_kontakti.sql):
             bez JSON fajlova i rezervnih kopija, ko je i kada mijenjao, zastita od istovremene izmjene (rowversion), prenos starih podataka.
    3.15.0 - Sifarnici / Korisnici / Aktivnost: dokumenti po nosiocu troska na stavkama (dokument se broji jednom), ikonice:
             spisak dokumenata korisnika (modalni prozor, godina, filter, Excel) i otvaranje zadnjeg dokumenta.
    3.14.1 - Ispravljeno pokretanje (Get-CerDataDir se koristila prije nego sto je ucitana); uvoz kontakata cita samo
             kolone A i B, uvoz problema samo A-D; Test-CerIT: nova provjera redoslijeda ucitavanja (7d).
    3.14.0 - Moduli Problemi i rjesenja i Kontakti (lokalni JSON, uvoz iz Excela, pretraga bez kvacica, filteri, zastavice /
             statusi, dodaj / izmijeni / obrisi, Excel i PDF); ikonica aplikacije (.exe, prozori, precica) u Podesavanjima;
             folder lokalnih podataka u Podesavanjima.
    3.13.0 - Napomena u mejlovima se mijenja u prozoru Potpis i napomena (tekst, ukljuceno, vrati podrazumijevanu; {adresa} =
             adresa posiljaoca); cuva se u bazi (SETUP: acNapomena, anNapomena); Posalji-Izvjestaje.ps1 1.10.0.
    3.12.0 - Potpis: obican Windows editor teksta (kao WordPad) - lijepljenje iz Worda (RTF) sa fontovima, bojama, linkovima i
             razmacima; bez preglednika i bez HTML-a (TinyMCE uklonjen); dokument potpisa se cuva u bazi i ponovo otvara;
             napomena o adresi bez odgovora u svakom mejlu (Posalji-Izvjestaje.ps1 1.9.0).
    3.11.2 - Efekat stakla: verzija Windowsa se cita iz registra (CurrentBuildNumber) - .NET je programu bez Windows 10/11
             oznake u manifestu javljao Windows 8, pa je staklo bilo "nedostupno" i na Windowsu 11.
    3.11.1 - Potpis: samo Word editor (meniji Uredi, Umetni, Format, Tabela); bez prikaza HTML-a i HTML koda; Word tekst
             se lijepi sa zadrzanim izgledom (font, velicina, boje, poravnanje); uklonjeni uvoz iz medjuspremnika i .htm fajla.
    3.11.0 - Novi znak Cer IT (C i kursor) i prilagodjeni logotip (Podesavanja - Izgled); efekat stakla Windows 11
             (Mica / Akril) na svim prozorima; Artikli: filter Cijena (zakljucane / otkljucane / ogranicen rabat);
             potpis u mejlovima: editor TinyMCE 5 (ugradjen, LGPL-2.1).
    3.10.0 - Potpis u mejlovima: napredni editor (uredjivanje direktno u potpisu: podebljano, kurziv, podvuceno, font,
             velicina, boja, poravnanje, link, slika, sirina slike, linija, ponisti), sablon iz Kompanije (logo iz Pantheona);
             ispravljeno otvaranje iz Podesavanja (nedostajalo dugme Prekini u indikatoru ucitavanja).
    3.9.1 - Potpis: lijepljenje cita HTML direktno iz medjuspremnika (Win32, UTF-8) - nema vise CLIPBRD_E_BAD_DATA,
            greske se prikazuju u prozoru potpisa; Podesavanja: posebna kartica Potpis u mejlovima (stanje + Uredi potpis).
    3.9.0 - Kompanija - Oblici ispisa: Ucitaj iz fajla u Pantheon (ispravljeni oblici ili vracanje iz rezervne kopije):
            sifra iz naziva fajla, provjera FastReport XML-a, rezervna kopija trenutnog, potvrda, upis i provjera duzine.
    3.8.2 - Oblici ispisa: Analiziraj i Sacuvaj u fajl ponovo rade sa oznacenim oblicima (lista oznacenih se prenosila
            kao jedan objekat, pa se trazio oblik sa praznom sifrom).
    3.8.1 - Kompanija: logo i prilagodjeni logo se ponovo vide (slika se vise ne "razmotava" pri vracanju iz funkcije);
            Oblici ispisa: kvacice (vise oblika), Sacuvaj u fajl - XML (FastReport) kao .xml, vise oznacenih u folder
            (svaki u svoj fajl + _spisak.csv), komprimovani oblici i u izvornom obliku (_izvorno.bin).
    3.8.0 - Kompanija: slike (logo, prilagodjeni logo) se ispravno prikazuju i cuvaju (.png / .jpg umjesto .bin);
            potpis u mejlovima (Izvjestaji - Podesavanja slanja - Potpis): lijepljenje iz Outlooka / Worda / weba ili
            Outlook .htm fajla, slike ugradjene u mejl (cid), pregled, probni mejl; server ga dodaje na sve mejlove.
    3.7.0 - Kod podijeljen na module (src\, xaml\, sql\; build u jedan fajl); teme: osnova (Tamna, Svijetla, Ponoc, Pijesak)
            x boja (7) + font i velicina prikaza; nova sekcija Kompanija: pregled zaglavlja, osnovni podaci, zaglavlje
            ispisa (tekstovi, logo, prilagodjeni logo, rezervne kopije), oblici ispisa (analiza zaglavlja), sva polja
            subjekta sa provjerom tipa i stranih kljuceva; PDF iz Cer IT-a koristi zaglavlje iz Pantheona.
    3.6.0 - Prozor artikla: sekcija Kalkulacija (kao u Pantheonu) - kupovina i prodaja iz sifarnika identa, cijene i marze,
            i cijene po skladistima (tHE_SetItemPriceForWrh) sa grupama kolona, akcijskim popustom i oznakom aktivne akcije.
    3.5.0 - Dokumenti: pretraga po identima artikala (jedan ili vise; tacno ili obrazac sa %) - dokumenti na kojima je
            artikal, sa kolonama za taj artikal (kolicina, cijena, rabat, vrijednost; kod nivelacija stara / nova cijena
            i %); u prozoru dokumenta se odmah oznaci red trazenog artikla.
    3.4.0 - Dokumenti: popis (vrste sa rijecju Inventar) - oznaka Popis, siri prozor sa kolonama kao u Pantheonu (inventar,
            stanje, razlika, cijena za vrijednost, prodajna i MP cijena, vrijednost skladista, rezervisano, slobodne zalihe),
            zapisnik, popis, referent, zbirovi (ukupna MPC / PC, ukupno, inventar vrijednost), napomena; PDF popisa (pejzaz,
            potpisi, opcija samo razlike); Izvoz u Excel stavki iz prozora dokumenta.
    3.3.1 - Sacuvaj u Pantheon radi i bez prethodnog Ucitaj (trenutne podatke procita sam, ne dira upisane tekstove),
            poslije upisa provjerava da je Pantheon zaista sacuvao izmjene; Ucitaj iz Pantheona pita prije nego sto zamijeni
            neupisane izmjene; obavjestenja o greskama gore desno.
    3.3.0 - Izvjestaji: novi tip Obracun izdatih racuna - detaljno (kao Pantheonov 164) sa kriterijumima kao u Pantheonu
            (vrste dokumenata, vrste idenata, ident, naziv, klasifikacije, kupac, dobavljac, skladiste, odjeljenje, nosilac
            troska, odgovorna osoba, nacin placanja, prefiks); Podesavanja: upis podataka o vlastitoj firmi u Pantheon.
    3.2.1 - Sifarnici / Objekti: zbirovi zaliha (kolicina, vrijednost) ostaju float, bez pretvaranja u numeric koje je
            padalo na ogromnim vrijednostima u tHE_Stock; greska ucitavanja se prikazuje u tabeli umjesto "Ucitavam...".
    3.2.0 - Vrijednosti u prozorima dokumenta, artikla i stavke sifarnika se mogu oznaciti i kopirati; Podesavanja:
            Podaci o kompaniji (zaglavlje, logo; ucitavanje iz Pantheona); dokumenti i narudzbenice: PDF i stampa
            (pregled, stampac, PDF) u obliku Pantheonovog predracuna.
    3.1.1 - Sifarnici: posta, drzava, valuta, nacin placanja i odjeljenje se biraju iz Pantheonovih sifarnika (sa nazivom
            ispod polja) i provjeravaju prije upisa; jasna poruka ako vrijednost ne postoji u povezanom sifarniku.
    3.1.0 - Sifarnici: prozor stavke (dvoklik / Enter) sa pregledom i izmjenom svih polja po grupama, oznakom izmijenjenih
            polja, potvrdom (staro -> novo), pregledom prometa / zaliha / aktivnosti i prelaskom na prethodnu / sljedecu;
            izmjena oznacenih redova (aktivnost, webshop, uslovi prodaje, komercijalista, nosilac troska, odjeljenje...).
    3.0.1 - Sve preimenovano u Cer IT: naziv aplikacije u SQL sesijama (Application Name = CerIT), fascikla
            %APPDATA%\CerIT (audit log se prenosi iz stare), sablon config.ini; sacuvana lozinka se automatski
            presifruje za Cer IT.
    3.0.0 - Cer IT: novi naziv, znak i izgled (paleta, traka aplikacije sa dugmetom Pocetna, animirane plocice, prelazi);
            Launcher je pocetna tacka (moduli ga skrivaju, Pocetna i X vracaju na njega); nove sekcije Podesavanja i
            Sifarnici (Korisnici, Objekti, Kupci: pretraga, izbor kolona, izvoz, e-mail); Artikli: izmjena Brend.
    2.8.1 - Izvjestaji: CC primaoci; Artikli i zalihe: uslov za zalihu (Vise od / Manje od / Jednako, 4 decimale).
    2.8.0 - Dugme "Pošalji na e-mail" pored "Izvoz u Excel" (Operacije, Sesije i odjava, Negativne zalihe): tabela kao
            Excel prilog; salje server (nalog za izvjestaje), zapis u logu izvjestaja.
    2.7.5 - Cijene artikala iz objekata (tHE_SetItemPriceForWrh, 16 objekata) - vazi i poslije nivelacija; cijena iz
            sifarnika kao dodatna kolona; Izvjestaji isto.
    2.7.4 - Ispravka cijena: tHE_SetItem.anSalePrice = cijena sa PDV, anRTPrice = cijena bez PDV (Artikli, Izvjestaji);
            Artikli: nova kolona Cijena bez PDV.
    2.7.3 - Izvjestaji: naslov mejla po pravilu (sablon sa {prefiks} {naziv} {datum} {vrijeme} {period});
            Artikli i zalihe: opcija Zakljucani artikli i kolona Zakljucana cijena (DA / NE).
    2.7.2 - Izvjestaji: novi izgled izbora tipa (kartice); Artikli i zalihe: opcija Bez zalihe (0 ili manje).
    2.7.1 - Izvjestaji: Prodaja po korisniku = po nosiocu troska na stavkama dokumenta.
    2.7.0 - Izvjestaji: tipovi izvjestaja (Artikli i zalihe; Prodaja po objektu, korisniku, kupcu, artiklu), filter po
            tipu, izbor tipa za novi izvjestaj, parametri prodaje (period, objekti, prvih N, klasifikacije).
    2.6.2 - Ispravka 2.6.1: redni brojevi brojeva se grupisu preko pomocne tabele (SQL Server ne dozvoljava XML metode u GROUP BY).
    2.6.1 - Dokumenti / Narudzbenice: pretraga po brojevima vraca dokumente redom kojim su brojevi upisani.
    2.6.0 - Dokumenti: izbor kolona (dugme Kolone, pamti se) i nova kolona Proizvodi (artikli dokumenta:
            ident | naziv | kolicina JM); u Excelu svaki artikal u svom redu iste celije.
    2.5.4 - Izvjestaji: prefiks naziva Excel fajla po pravilu (umjesto fiksnog "Zalihe"), sa primjerom naziva.
    2.5.3 - Izvjestaji: izbor kolona u Excelu i opcija Samo webshop po pravilu; dugme X uz polja fiksne sirine.
    2.5.2 - Izvjestaji: sve na serveru baze (SQL Agent job); Posalji odmah / Test pokrecu job odmah.
    2.5.1 - Izvjestaji: slanje radi zadatak na administratorskom serveru (Task Scheduler, svakih 5 min);
            Posalji odmah / Test cekaju sljedeci krug servera, uz dugme Prekini.
    2.5.0 - Operacije: Izvjestaji komercijalistima - pravila (klasifikacije -> primaoci, dani, vrijeme), podesavanja
            slanja, Posalji odmah, test mejl i log. Slanje radi server (Posalji-Izvjestaje.ps1 + SQL Agent job).
    2.4.4 - Nivelacija: cijene iz vHE_MoveItemChgPrice (kao u Pantheonu), grupe kolona Pozicija / Prodajna sa PDV /
            Prodajna bez PDV, status (acVerifyStatus); prozor dokumenta ostaje na ekranu na kome je aplikacija.
    2.4.3 - Dokumenti: nivelacije (vrsta Promjena cijene) sa oznakom "Nivelacija" u spisku i u prozoru dokumenta;
            prozor nivelacije prikazuje stare / nove cijene sa i bez PDV-a, razliku, %, maržu i razliku vrijednosti.
    2.4.2 - Operacije: sekcija Racuni preimenovana u Dokumenti (tHE_Move sadrzi i druge vrste dokumenata).
    2.4.1 - Obavjestenja gore desno, u boji sa ikonom; Operacije: jedno dugme Trazi u svakoj sekciji (bez dugmeta gore),
            prazne tabele sa uputstvom.
    2.4.0 - Operacije: nova sekcija Slike (pretraga slika po velicini / spisku identa, filteri formata i dimenzija,
            prilagodjavanje oznacenih slika i snimanje u folder); prozor artikla: ko je unio i zadnji izmijenio;
            obavjestenja u boji (toast) za izmjene u cijeloj aplikaciji.
    2.3.1 - Artikal: opis i tehnoloski postupak kao obican tekst (kao TXT u Pantheonu; liste sa • i tabom), RTF se
            uklanja; citljiva lista vrijednosti polja po zelji; X u poljima prozora; slika 600 x 600 JPG sa bijelom
            pozadinom (kao EksportSlika).
    2.3.0 - Operacije: prozor artikla (dvoklik / Enter u Artiklima i Webshopu) sa menijem: osnovni podaci, opis i
            tehnoloski postupak (uredjivac sa formatiranjem, RTF + tekst), polja po zelji, atributi, slika, zaliha;
            upiti se izvrsavaju u pozadini uz indikator ucitavanja (prozor ostaje ziv).
    2.2.7 - Artikli: vise klasifikacija odvojenih zarezom (bez % = tacna klasifikacija, sa % = obrazac);
            Operacije: dugme X za brisanje u poljima pretrage.
    2.2.6 - Racuni / Narudzbenice: umjesto donje tabele stavki, dvoklik (ili Enter) na dokument otvara prozor sa
            zaglavljem i stavkama: nosilac troska po stavkama, kupac za cijeli dokument.
    2.2.5 - Racuni: brze listanje (tHE_Move se cita jednom, stavke jednim prolazom) i prikaz trajanja po koracima;
            znak % u poljima pretrage (npr. broj 26-1001-% = svi koji pocinju sa 26-1001-), u svim sekcijama.
    2.2.4 - Operacije: bez ogranicenja od 2000 redova; Artikli: filter Brend, izbor kolona (dodatna polja tHE_SetItem,
            barkod), zaliha samo iz 16 objekata (config.ini -> [Operacije] SkladistaZaliha); brze oznacavanje velikih tabela.
    2.2.3 - Artikli: izmjena Aktivan (acActive); Narudzbe -> Narudzbenice (bez Web ID i Zavrsena, datum od = 1.1. tekuce
            godine); sira polja datuma; tabela stavki (Racuni, Narudzbenice) se povecava / smanjuje misem.
    2.2.2 - Operacije: kalendar za polja datuma; brza pretraga racuna i narudzbi (brojevi preko acKey indeksa,
            stavke se racunaju samo za pronadjene dokumente).
    2.2.1 - Operacije / Racuni: vrste dokumenta iz padajuce liste sa vise izbora (sifra + naziv), prema grupi vrsta.
    2.2.0 - modul Operacije (Webshop po spisku ID-eva, Artikli, Racuni, Narudzbe) sa pretragom, izmjenama,
            izborom kupca / nosioca troska i izvozom u Excel; plocica Operacije u Launcheru.
    2.1.0 - prozor Prijava pri pokretanju (sa provjerom lozinke na serveru) i Launcher sa plocicama
            (Pokreni SSMS, Sesije i odjava, Negativne zalihe), odjava nazad na prijavu.
    2.0.1 - ispravka: boje teme su se u resurse prozora upisivale kao PowerShell omotac (greska
            "'#FF262527' is not a valid value for property 'Background'").
    2.0.0 - Sesije, Automatska odjava (Pantheon) i Serverske odjave danas u jednom prozoru (kartice); izvoz svake
            tabele u Excel (.xlsx); tamna / svijetla tema; prozori vise ne blokiraju glavni prozor.
    1.9.0 - serverska odjava (SQL Agent job) ponovo u prozoru Sesije, kao u 1.7.0, uz Automatsku odjavu (Pantheon).
            Na serveru je potrebna SETUP_-_Automatska_odjava_korisnika.sql.
    1.8.0 - samo rucna odjava u prozoru Sesije + Automatska odjava (Pantheon); serverska odjava uklonjena.
    1.7.0 - prozor "Automatska odjava (Pantheon)": Autologoff po racunarima iz baze; odjava iz prozora Sesije
            (job) preimenovana u "Serverska odjava".
    1.6.0 - automatska odjava neaktivnih korisnika: panel i kolona Auto-odjava u prozoru Sesije
            (podesavanja u bazi, odjavu radi SQL Agent job na serveru).
    v3 - config.ini, licence, sacuvana (sifrovana) lozinka, jedna pokrenuta instanca, licenca u audit logu,
         izmjena skladista jednom UPDATE naredbom (bez eksplicitne transakcije).
    v2 - sys.dm_exec_sessions, kolona "Kod operatera" (tPA_User.acCerPub), server u potvrdama,
         audit log, Encrypt, sitne ispravke.
#>
