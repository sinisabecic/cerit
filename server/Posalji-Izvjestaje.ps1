<#
    Posalji-Izvjestaje.ps1  -  CEROVO / Pantheon: automatski izvjestaji o zalihama komercijalistima
    ----------------------------------------------------------------------------------------------
    Pravila (klasifikacije, primaoci, dani, vrijeme) se uredjuju u Cer IT -> Operacije -> Izvjestaji.
    Tipovi izvjestaja: ZALIHE (artikli i zalihe po klasifikacijama), OBRACUN (obracun izdatih racuna - detaljno) i prodaja: PROD_OBJEKAT, PROD_KORISNIK,
    PROD_KUPAC, PROD_ARTIKAL (period, objekti, klasifikacije, prvih N - u acParametri kao JSON).
    Skripta je na SQL serveru (C:\CEROVO\Izvjestaji, uz Posalji-Izvjestaje.ini); pokrece je SQL Agent job
    "Pantheon - Izvjestaji komercijalistima" svakih 15 minuta, a aplikacija odmah za Posalji odmah / Test mejl.
    U svakom krugu:
      1. obradi zahtjeve iz aplikacije (Posalji odmah, Test mejl),
      2. posalje izvjestaje cije je vrijeme stiglo (danas, u zadato vrijeme; propusteno vrijeme se nadoknadi isti dan),
      3. upise rezultat u dbo._Izvjestaji_Log i vrijeme kruga u dbo._Izvjestaji_Postavke.
    Izvjestaj bez nijednog reda (nijedan artikal / bez prodaje / bez stavki) se ne salje: u logu je status PRESKOCENO (1.12.0).
    Izgled Excela za ZALIHE (acParametri.izgled): obicna tabela ili grupe po klasifikacijama (iz pravila ili klasifikaciji
    artikla) - svaka grupa svojom bojom, naslovni red grupe i 1 - 2 prazna reda izmedju grupa (1.12.0).
    1.13.0: periodi kao u Pantheonu (i opcioni od - do), prodaja po izabranim vrstama dokumenata (podrazumijevano veleprodaja i
    maloprodaja) i identima, Prodaja po artiklu i za artikle BEZ prodaje u periodu, list Analitika (pokazatelji i grafikoni) za
    prodaju i list Sumarno (zbir po klasifikaciji, grupi, brendu, proizvodjacu, dobavljacu, objektu, vrsti) za artikle i zalihe.
    1.14.0: Analitika i Sumarno za sve tipove (Zalihe, sve vrste prodaje, Obracun); Prodaja po artiklu: dopunjene podrazumijevane
    vrste dokumenata (i 32xx), objekti se ne gledaju (prodato / neprodato = artikal na dokumentu izabranih vrsta).
    1.15.0: jedan spisak podrazumijevanih vrsta dokumenata za sve izvjestaje (prodaja i obracun); mejl Zaliha bez spiska
    klasifikacija sa brojem artikala (to je u tabeli).
    1.16.0: kolona Zaliha u objektima (po jedna kolona za svaki objekat zalihe); tip Vlastiti upit (SQL): SELECT iz pravila,
    period za @od / @do, izgled sa grupama, red UKUPNO, Analitika i Sumarno po izabranoj koloni; Excel: tekst u vise redova.
    1.17.0: Excel oko 2x brze; zahtjevi upisani dok se salju pravila po rasporedu obradjuju se u istom krugu (ne cekaju sljedeci);
    zahtjev PREGLED (Cer IT 3.30.0): izvjestaj se napravi kao za slanje, ali se NE salje - naslov, primaoci, tekst mejla (sa
    potpisom i napomenom) i prilog idu nazad u zahtjev, za prikaz u aplikaciji; nazivi tipova izvjestaja iz dbo._Izvjestaji_Tipovi.
    1.18.0: ZALIHE - objekti po pravilu (acParametri.objekti; bez izbora = objekti iz podesavanja); izgled sa karticama
    (svaka grupa na svom listu Excela): ZALIHE KARTICE_PRAVILO / KARTICE_KLASIF, Vlastiti upit KARTICE (Cer IT 3.31.0).
    1.19.0: prodaja - izgled GRUPE / KARTICE po kriterijumu (acParametri.izgled, grupa: klasifikacija, brend, dobavljac, objekat,
    mjesec...), red zbira grupe, list Ukupno kod kartica, Prvih N po grupi; artikli bez prodaje isto (osobine artikla);
    Obracun - izgled BOJE / KARTICE / OBICNA (bez izbora kao ispis 164); vlastiti naziv tipa (tipNaziv) u tekstu mejla za
    sve tipove (Cer IT 3.32.0).
    1.20.0: ZALIHE - grupe / kartice po izabranom kriterijumu (acParametri.izgled = GRUPE / KARTICE, acParametri.grupa): klasifikacija
    iz pravila, klasifikacija artikla, grupa i podgrupa klasifikacije, brend, proizvodjac, primarni dobavljac i objekat (zaliha po
    objektu: artikal se ponavlja za svaki objekat pravila u kome ima zalihu, uz kolone Objekat i Zaliha u objektu). Stari kodovi
    (GRUPE_PRAVILO, GRUPE_KLASIF, KARTICE_PRAVILO, KARTICE_KLASIF) vaze i dalje (Cer IT 3.35.0).
    1.21.0: ZALIHE - kolona Slika artikla (acKolone: Slika): slika u celiji Excela, velicina acParametri.slikaPx (24 - 400 px,
    podrazumijevano 64), slika se sortira i filtrira sa redom. Slike se pamte u folderu slike-kes pored skripte (JPG najvise
    400 px, naziv = ident~bajtova.jpg), iz baze se citaju samo nove ili promijenjene. Prilog sa slikama veci od 18 MB se salje
    bez slika (napomena u mejlu). Isti generator Excela kao Cer IT 3.38.0.
    1.22.0: ZALIHE - akcijske kolone kao u Cer IT Artiklima (acKolone: AkcCijenaSa, AkcCijenaBez, AkcPopust, AkcDo): cijena u
    objektima pravila umanjena za aktivni akcijski popust (popust > 0, kraj danas ili kasnije, pocetak prosao), procenat i datum
    kraja. U Excelu je u istoj celiji stara cijena precrtana i nova crvenom bojom (zbirovi i grupe racunaju novu cijenu).
    Isti generator Excela kao Cer IT 3.42.0.
    1.23.0: "Posalji na e-mail" iz Cer IT-a sa vise priloga (Cer IT 3.46.0 - poseban Excel za svaku vrijednost kolone): prilog
    zahtjeva je .zip sa Excel / PDF fajlovima - skripta ga raspakuje i svaki fajl salje kao poseban prilog istog mejla.
    1.24.0: ZALIHE - kolona Marza % (acKolone: Marza): marza prodajne cijene bez PDV (anRTPriceP), u objektima pravila kao i
    cijena, bez cijene objekta iz sifarnika artikla (Cer IT 3.49.0, kao kolona Marza % u Artiklima).
    1.25.0: detalji svakog slanja za Cer IT (Zadnja slanja - dvoklik, Cer IT 3.54.0): naslov, primaoci (i CC / BCC), tekst mejla
    sa potpisom, prilog (vise priloga = .zip), snimak pravila u trenutku slanja, gdje je stalo i puna greska, trajanje, racunar,
    verzija skripte i ko je trazio rucno slanje - u dbo._Izvjestaji_LogDetalji (pravi je SETUP - Cer IT log slanja; bez tabele
    radi kao do sad). Prilog i tekst mejla se cuvaju _Izvjestaji_Postavke.anDanaPriloga dana (prazno = 60; 0 = prilozi se ne
    cuvaju), pa se brisu; ostali detalji ostaju.
    1.26.0: tip Prati artikal (PRATI, Cer IT 3.58.0): izabrani artikli i / ili klasifikacije; svaki izvjestaj donosi promjene od
    prethodnog poslatog - prodaja, ulaz na zalihu, narudzbe (stavke poslije oznake anQId), promjena zalihe (po objektu ili zbir,
    opciono samo prelaz granice), cijene (opciono najmanja promjena %), akcije i izmjene artikla (poredjenje sa snimkom u
    dbo._Izvjestaji_Pracenje; prvi izvjestaj = pocetno stanje). Snimak i oznake se upisuju tek poslije slanja (ne za Pregled,
    -DryRun ni slanje na drugu adresu). Prilog PDF (sopstveni generator, bez stampaca - radi i kao servis), Excel ili oba;
    kolone po izboru i slika artikla. Tabele pravi SETUP - Cer IT pracenje artikala.
    1.27.0 (Cer IT 3.60.0): svi tipovi - prilog PDF, Excel ili oba (acParametri.format / orijentacija; bez = Excel); PDF je glavna
    tabela (grupe kao trake, zbirovi podebljani, slika artikla). Prodaja - kolone po izboru (acParametri.kolone): i slika artikla,
    brend, dobavljac, kupaca, artikala, prosjecna cijena, prosjek po dokumentu, zaliha sada, zadnja prodaja. Analitika u mejlu -
    nov izgled kartica i grafikona (boja tipa izvjestaja); Artikli i zalihe: bez kartica vrijednosti zalihe u mejlu (ostaju u
    Excelu). Dugme "Ponovo mi posalji izvjestaj" u mejlu (mailto: sa potpisanom oznakom pravila): skripta cita zahtjeve iz
    sanduceta posiljaoca (IMAP) i salje osvjezen izvjestaj samo tom primaocu (SETUP - Cer IT ponovno slanje; -SetPassword lozinka).
    1.28.0 (Cer IT 3.61.0): PDF se racuna i crta u C# (isti izgled; 12.000 redova za par sekundi umjesto vise minuta - dok je PDF
    trajao, job je bio zauzet pa su Pregled i Posalji odmah cekali). Zahtjev u obradi: acStatus RADI (aplikacija pokazuje sta server
    radi), ostali CEKA sa nazivom izvjestaja koji je u toku; zahtjev ostao u obradi iz prekinutog kruga -> GRESKA (ne ponavlja se
    beskonacno). Trajanje svakog izvjestaja u izvjestaji.log. Dugme Ponovo mi posalji je u mejlovima samo dok prijem (IMAP) radi.
    Obracun izdatih racuna: spisak artikala (acParametri.identi) uz ident po obrascu.
    1.29.0 (Cer IT 3.62.0): kolone po izboru i u Obracunu (acParametri.kolone; Broj je uvijek prvi; nove: Vrijednost sa PDV, PDV,
    Cijena sa PDV, Objekat, Klasifikacija, Brend, Primarni dobavljac, Nosilac troska, Slika artikla; bez izbora = kao do sada +
    Vrijednost sa PDV), u izvjestaju Bez prodaje (acParametri.koloneNeprodati) i u Vlastitom upitu (acParametri.bezKolona = kolone
    koje se ne prikazuju; kolona za grupe i vrijednost ostaju).
    1.30.0 (Cer IT 3.63.0): kartice analitike u mejlu u Cerovo bojama (prva istaknuta narandzastim prelazom, ostale bijele, znacka sa
    udjelom - npr. % artikala sa zalihom), hover i blago pojavljivanje kao dodatak (<style> u <head> mejla; Apple Mail / iOS /
    Outlook za Mac; ostali prikazu iste kartice bez animacije); u uglu kartica logo iz Cer IT-a (_Izvjestaji_PotpisSlike,
    cerit-logo@cerovo; i bez potpisa) ili diskretan natpis CEROVO. PDF motor (CerPdf) ima ugradjene sirine fonta - isti C# fajl
    je i u Cer IT-u (Posalji na e-mail - PDF). U logu slanja se velike slike (baneri u potpisu) ne cuvaju.
    1.31.0 (Cer IT 3.64.0): Analitika i u PDF-u (prva strana: kartice pokazatelja i grafikoni; tabela ispod ili na sljedecoj strani);
    kartice u mejlu po izboru i bez Analitike u prilogu (acParametri.kartice; bez kljuca = kao analitika), animacije kartica po izboru
    (acParametri.animacije = false). Artikli i zalihe: prvo artikli pravila (@it), pa se zalihe, cijene, akcije, atributi i barkodovi
    racunaju samo za njih (ranije za cijeli sifarnik). Faze izvjestaja (citanje iz baze, zaliha po objektima, slike, Excel, PDF,
    slanje) u statusu zahtjeva - Cer IT ih prikazuje dok ceka; zahtjevi stigli u medjuvremenu odmah dobiju "Na redu poslije";
    trajanje svake faze u izvjestaji.log.
    1.32.0 (Cer IT 3.66.0): ukupna zarada (RUC) i marza u prodaji i obracunu (acParametri.zarada; bez kljuca = da): nabavna vrijednost
    = kolicina x nabavna cijena sa stavke (tHE_MoveItem.anStockPrice, kao Pantheonovi pregledi RVC), RUC = prodaja bez PDV - nabavna;
    kartica Zarada (RUC) svojom bojom, istaknut iznos u mejlu, traka na prvoj strani PDF-a, redovi ispod tabele u Excelu, kolone
    Nabavna / RUC / Marza, grafikon Top 10 po zaradi, zarada i marza u sumarnoj tabeli. Izgled kartica i analitike po pravilu
    (acParametri.izgledKartica: tema, stil, animacija, efekat pod misem, pulsiranje, sjenka, uglovi, logo, Outlook). Outlook za
    Windows (Word) dobija kartice kao VML oblike (zaobljene, prelaz, sjenka); animacije Word ne prikazuje.
    1.33.0 (Cer IT 3.67.0): obiljezje sektora (acParametri.sektor: Vodovod, Struja, Masine i alat, Drvni sektor, Keramika i sanitarije,
    Home & Decor, Rasvjeta) - ikonica sektora (CerIcon u CerPdf.cs, bez System.Drawing) u karticama mejla (izgledKartica.ikona: znak
    u krugu, vodeni zig, uz naziv, samo naslov, bez; ikonaBoja: sektor / tema), u naslovu Analitike, pored naslova svake strane PDF-a
    (uz vodeni zig i na svakoj strani) i u Excelu (znak desno od zaglavlja, boja lista). Kartice iste visine (naziv u dva reda).
    Tacni datumi i vremena slanja iz kalendara (acParametri.datumi 'yyyy-MM-dd HH:mm', i bez izabranih dana u sedmici). Linkovi ispod
    slajdera banera u potpisu se ne salju (i iz ranije sacuvanih potpisa). U futeru PDF-a "IT sektor Podgorica" umjesto skripte.
    1.33.1 (Cer IT 3.67.1): adresa SQL servera i baza nisu vise u skripti nego u Posalji-Izvjestaje.ini pored nje (javni repozitorij);
    bez ini fajla i parametara skripta upise gresku u izvjestaji.log i stane. Bez naziva mail naloga u porukama.
    1.34.0 (Cer IT 3.68.0): sektori (naziv, boja, ikonica) iz tabele dbo._Izvjestaji_Sektori ako postoji (inace ugradjeni);
    Obracun izdatih racuna - nosilac troska po sifri ili dijelu naziva; C# (PDF, IMAP, akcijske cijene) se prevodi jednom
    i cuva u folderu kes pored skripte.
    1.35.0 (Cer IT 3.69.0): nabavna vrijednost (zarada / RUC) samo uz ispravnu nabavnu cijenu stavke ($sqlNabApply) - Pantheonova
    prosjecna cijena zaliha zna "eksplodirati", pa je Obracun pucao (Arithmetic overflow ... float to numeric), a prodaja imala
    gubitke u milijardama. Neispravna stavka = zarada 0, broj takvih stavki u napomeni mejla.
    1.37.0 (Cer IT 3.72.0): izgled tabele u prilogu iz pravila (acParametri.izgledTabele: tema, zaglavlje, zebra, linije) - Excel:
    stil zaglavlja kolona i uslovno formatiranje (naizmjenicni redovi, linije), PDF: boje zaglavlja, redova, traka grupa i linije.
    Bez kljuca izgled je kao ranije.
    1.36.0 (Cer IT 3.71.0): Obracun / prodaja bez pretvaranja u decimal u #b (SQL Server racuna izraze i za stavke izvan perioda -
    jedna pokvarena stavka bilo gdje rusila je "Ova godina"); kolicina >= 1e9 i iznosi >= 1e11 = 0 (ValLosih, napomena); zbirovi
    decimal(28). Nabavna suprotnog znaka od prodaje = zarada i marza nisu pouzdane (bez besmislenih procenata). Kartice u mejlu za
    Outlook za Windows: celije tabele sa bgcolor umjesto VML oblika (tamni rezim: brojevi se vise ne gube), znacke kao celije.
    1.38.0 (Cer IT 3.74.0): izgled tabele - 27 boja, zaglavlja TAMNO i OKVIR, gustina redova (izgledTabele.gustina = ZBIJENO /
    PROZRACNO); zaglavlje firme kao na fakturama (acParametri.zaglavljeFirme = PRVA / SVAKA): logo i tekst za ispis iz
    tPA_SysParam na vrhu PDF-a (prva / svaka strana) i Excela (prvi list / svi listovi sa tabelom); 12 novih tema kartica.
    1.39.0 (Cer IT 4.0.0): radi i u PowerShellu 7.6 (pwsh.exe, .NET 10), ne samo u Windows PowerShellu 5.1 - C# sa referencama
    dobija i osnovne sklopove .NET-a, JSON datumi ostaju tekst (ConvertFrom-Json -DateKind String). Prelazak servera na 7.6 je
    opcion: u koraku posla SQL Server Agenta umjesto powershell.exe staviti
        "C:\Program Files\PowerShell\7\pwsh.exe" -NoProfile -ExecutionPolicy Bypass -File "C:\CEROVO\Izvjestaji\Posalji-Izvjestaje.ps1"
    1.40.0 (Cer IT 4.3.0): izgledTabele.grupe = true - tema tabele vazi i za grupe: u Excelu redovi i naslovi grupa u dvije nijanse
    teme (umjesto narandzasta / plava / zelena...), jezicci listova (kartice) u boji teme; u PDF-u trake grupa u boji teme.
    1.41.0 (Cer IT 4.4.0): Fiskalizovan DA (acParametri.fiskalizovano; bez kljuca = DA) za Obracun izdatih racuna, Prodaju po artiklu
    (i bez prodaje), Prodaju po korisniku i Prati artikal (dogadjaj Prodaja): broje se samo racuni sa fiskalnim brojem
    (tHE_Move.acFiskPrintNo). Prati artikal: racun fiskalizovan poslije zadnjeg izvjestaja dolazi u sljedecem.
    1.49.0 (Cer IT 4.17.0): mejlAnalitika.stavke 'placanje' - po nacinu placanja (virman, kredit, kartice po bankama, gotovina); racun placen na vise
           nacina se dijeli srazmjerno (tHE_MoveCash, inace nacin iz zaglavlja).
    1.48.1 (Cer IT 4.16.1): tabele u mejlu bez bijele linije ispod brojeva i bez viska prostora iznad teksta u Outlooku za Windows.
    1.48.0 (Cer IT 4.16.0): acParametri.mejlAnalitika = { stavke, prvih } - izabrane stavke analitike u tekstu mejla (top artikli, kupci, brendovi...,
           po primarnim klasifikacijama, objektima, danima), sa udjelom, RUC-om i marzom; nazivi klasifikacija iz tHE_SetItemCateg.
    1.47.1 (Cer IT 4.15.1): jace nijanse iza brojeva u tabelama mejla - u tamnoj temi Outlooka izgledale su providno.
    1.47.0 (Cer IT 4.15.0): acParametri.bezNedjelje = true (prodaja, obracun, vlastiti upit): period Juce poslat ponedjeljkom je subota, a u
           ostalim periodima se dokumenti sa datumom u nedjelju ne racunaju (prodaja i obracun). U mejlu pise prethodni radni dan / bez nedjelje.
    1.46.0 (Cer IT 4.14.0): mejl bez priloga - acParametri.prilog = false (svi tipovi): tabela je u tekstu mejla, prvih mejlTabela.redova redova
           (100, najvise 500) i UKUPNO, ne pravi se fajl. Stil tabele u mejlu: mejlTabela.stil (KLASICNA, LINIJE, ZEBRA, MREZA, TAMNO, ZBIJENA; po
           gradovima i REDOVI, KARTICE). Bez tih kljuceva mejl je isti kao do sada. Brisanje fajla poslije slanja ne javlja gresku kad fajla nema.
    1.45.0 (Cer IT 4.13.0): po gradovima - svaki grad u svojoj boji (mejl, PDF, Excel, i grupe u spisku racuna); acParametri.gradBoje = false
    iskljucuje, gradovi[].boja = izabrana boja. Period od jednog dana je jedan datum.
    1.44.0 (Cer IT 4.12.0): racuni i u istom dokumentu - acParametri.racuni = DOK (Excel: poseban list / listovi, PDF: poseban dio sa svojim
    kolonama), true = poseban Excel kao u 1.43.0; oblik spiska racuniOblik = 164 / BOJE (bez kljuca) / KARTICE / OBICNA. Write-Xlsx: $extra.More;
    Write-CerPdf: $o.Next. Tema tabele i zaglavlje firme vaze i za spisak.
    1.43.0 (Cer IT 4.11.0): po gradovima - acParametri.racuni: drugi prilog, Excel sa svim racunima iz zbira (grupa = grad, zbir grada).
    1.42.0 (Cer IT 4.10.0): Obracun izdatih racuna - izgled GRADOVI: zbir prodaje po gradovima (grad = kolona = zbir svojih
    objekata, acParametri.gradovi), iznos sa ili bez PDV-a, jedan red UKUPNO ili redovi po danu / vrsti / klasifikaciji / artiklu.

    Adresa SQL servera i baza su u fajlu Posalji-Izvjestaje.ini pored skripte (1.33.1 - nisu u kodu):
        Server = <server,port>     (kao u SSMS-u)
        Baza   = <naziv baze>
      ili kao parametri -Server / -Database.

    Jednokratno na SQL serveru, lozinka mail naloga sa koga se salju izvjestaji:
        powershell -ExecutionPolicy Bypass -File Posalji-Izvjestaje.ps1 -SetPassword
      (ili pwsh umjesto powershell - DPAPI lozinka je ista za oba)
      Lozinka se cuva sifrovana za ovaj racunar (DPAPI) u fajlu smtp.lozinka pored skripte, ne u bazi.
    Proba bez slanja mejla (Excel fajlovi u podfolder Proba):
        powershell -ExecutionPolicy Bypass -File Posalji-Izvjestaje.ps1 -DryRun -Sve

    Bez BEGIN / COMMIT TRANSACTION - svaka naredba se upisuje za sebe.
#>
param(
    [string]$Server   = '',      # SQL Server sa Pantheon bazom (kao u SSMS-u); prazno = Server iz Posalji-Izvjestaje.ini
    [string]$Database = '',      # prazno = Baza iz Posalji-Izvjestaje.ini
    [switch]$SetPassword,      # upisi lozinku SMTP naloga (sifrovano za ovaj racunar)
    [switch]$DryRun,           # napravi Excel fajlove, ne salji mejl i ne mijenjaj stanje pravila
    [switch]$Sve               # uz -DryRun: sva ukljucena pravila, bez obzira na raspored
)

$ErrorActionPreference = 'Stop'
$Here    = Split-Path -Parent $MyInvocation.MyCommand.Path
$PwdFile = Join-Path $Here 'smtp.lozinka'
$LogFile = Join-Path $Here 'izvjestaji.log'
$Version = '1.49.0'
$DocOrg = 'IT sektor Podgorica'                         # 1.33.0: potpis u futeru PDF-a (umjesto naziva i verzije skripte)

function Write-FileLog([string]$text) {
    try {
        $line = "$((Get-Date).ToString('yyyy-MM-dd HH:mm:ss'))  $text"
        Add-Content -Path $LogFile -Value $line -Encoding UTF8
        # log fajl ne raste bez kraja: preko 2 MB ostaje zadnja polovina
        $fi = Get-Item $LogFile -ErrorAction SilentlyContinue
        if ($fi -and $fi.Length -gt 2MB) {
            $all = Get-Content $LogFile -Encoding UTF8
            $all | Select-Object -Last ([int]($all.Count / 2)) | Set-Content $LogFile -Encoding UTF8
        }
    } catch { }
}

# ---------- 1.33.1: server i baza iz Posalji-Izvjestaje.ini (pored skripte; adrese nisu u kodu) ----------
$IniFile = Join-Path $Here 'Posalji-Izvjestaje.ini'
if (-not $Server -or -not $Database) {
    $ini = @{}
    if (Test-Path -LiteralPath $IniFile) {
        foreach ($ln in [IO.File]::ReadAllLines($IniFile)) {
            if ($ln -match '^\s*[;#]') { continue }
            if ($ln -match '^\s*([A-Za-z]+)\s*=\s*(.*?)\s*$') { $ini[$Matches[1].ToLowerInvariant()] = $Matches[2].Trim('"') }
        }
    }
    if (-not $Server) { $Server = [string]$ini['server'] }
    if (-not $Database) { $Database = [string]$(if ($ini['baza']) { $ini['baza'] } else { $ini['database'] }) }
}
if (-not $SetPassword -and (-not $Server -or -not $Database)) {
    $m = "Nema adrese SQL servera ili baze: u $IniFile upisi 'Server = <server,port>' i 'Baza = <naziv baze>' (ili pokreni sa -Server i -Database)."
    Write-FileLog "GRESKA: $m"
    Write-Host $m
    exit 1
}

# ---------- 3.68.0: C# se prevodi jednom (brze pokretanje) ----------
# Add-Type u Windows PowerShellu 5.1 svaki put pokrece prevodilac (csc) - oko pola sekunde do nekoliko sekundi po bloku. Prevedeni
# DLL se cuva u folderu kes pored skripte (naziv tipa + hash koda, verzije PowerShella i .NET-a); sljedeci put se samo ucita. Promjena koda = novi
# hash = novi prevod; stari DLL istog tipa se brise (ako ga drugi pokrenuti proces ne drzi). Greska kesa = prevod u memoriji kao ranije.
$CerTypeStats = @{ Kes = 0; Prevod = 0; Ms = 0 }
function Add-CerType([string]$Name, [string]$Code, [string[]]$Refs = @()) {
    if ($Name -and ($Name -as [type])) { return }
    # 4.0.0: PowerShell 7 - kad se navedu reference (npr. WPF), Add-Type ne dodaje svoje osnovne (System.Runtime, System.Collections ...):
    # dodaju se referentni sklopovi iz $PSHOME\ref (osim istoimenih)
    if ($Refs.Count -and $PSVersionTable.PSEdition -eq 'Core') {
        $have = @($Refs | ForEach-Object { [IO.Path]::GetFileName([string]$_) })
        $Refs = @($Refs) + @(Get-ChildItem -LiteralPath (Join-Path $PSHOME 'ref') -Filter '*.dll' -ErrorAction SilentlyContinue | Where-Object { $have -notcontains $_.Name } | ForEach-Object { $_.FullName })
    }
    $sw = [Diagnostics.Stopwatch]::StartNew()
    try {
        $dir = $CerTypeDir
        if ($dir) {
            try {
                $sha = [System.Security.Cryptography.SHA256]::Create()
                $key = $Code + "`n" + ($Refs -join ';') + "`n" + [string]$PSVersionTable.PSVersion + "`n" + [string][Environment]::Version
                $h = ([BitConverter]::ToString($sha.ComputeHash([Text.Encoding]::UTF8.GetBytes($key))) -replace '-', '').Substring(0, 20)
                $safe = ($Name -replace '[^\w]', '_')
                $dll = Join-Path $dir ($safe + '-' + $h + '.dll')
                if (-not (Test-Path -LiteralPath $dll)) {
                    if (-not (Test-Path -LiteralPath $dir)) { [void](New-Item -ItemType Directory -Path $dir -Force) }
                    $a = @{ TypeDefinition = $Code; OutputAssembly = $dll; OutputType = 'Library'; ErrorAction = 'Stop' }
                    if ($Refs.Count) { $a.ReferencedAssemblies = $Refs }
                    Add-Type @a
                    $CerTypeStats.Prevod++
                } else { $CerTypeStats.Kes++ }
                if (-not ($Name -as [type])) { Add-Type -Path $dll -ErrorAction Stop }
                if ($Name -as [type]) {
                    foreach ($old in @(Get-ChildItem -LiteralPath $dir -Filter ($safe + '-*.dll') -ErrorAction SilentlyContinue)) {
                        if ($old.FullName -ne $dll) { try { Remove-Item -LiteralPath $old.FullName -Force -ErrorAction Stop } catch { } }
                    }
                    return
                }
            } catch { }
        }
        if ($Name -as [type]) { return }
        $a = @{ TypeDefinition = $Code; ErrorAction = 'Stop' }
        if ($Refs.Count) { $a.ReferencedAssemblies = $Refs }
        Add-Type @a
        $CerTypeStats.Prevod++
    } finally { $CerTypeStats.Ms += $sw.ElapsedMilliseconds }
}
$CerTypeDir = Join-Path $Here 'kes'
# 1.39.0: u PowerShellu 7.5+ ConvertFrom-Json bi ISO datume pretvarao u DateTime - ostaju tekst, kao u Windows PowerShellu 5.1
if ($PSVersionTable.PSEdition -eq 'Core' -and $PSVersionTable.PSVersion -ge [version]'7.5.0') { $PSDefaultParameterValues['ConvertFrom-Json:DateKind'] = 'String' }

# ---------- lozinka SMTP naloga ----------
Add-Type -AssemblyName System.Security
if ($SetPassword) {
    $sec = Read-Host 'Lozinka mail naloga sa koga se salju izvjestaji' -AsSecureString
    $bstr = [Runtime.InteropServices.Marshal]::SecureStringToBSTR($sec)
    try { $plain = [Runtime.InteropServices.Marshal]::PtrToStringBSTR($bstr) } finally { [Runtime.InteropServices.Marshal]::ZeroFreeBSTR($bstr) }
    $enc = [System.Security.Cryptography.ProtectedData]::Protect([Text.Encoding]::UTF8.GetBytes($plain), $null,
            [System.Security.Cryptography.DataProtectionScope]::LocalMachine)
    [IO.File]::WriteAllBytes($PwdFile, $enc)
    Write-Host "Lozinka je sacuvana (sifrovana, moze je procitati samo ovaj racunar): $PwdFile"
    Write-FileLog 'Lozinka SMTP naloga je promijenjena (-SetPassword).'
    exit 0
}
function Get-SmtpPassword {
    if (-not (Test-Path $PwdFile)) { return $null }
    $b = [IO.File]::ReadAllBytes($PwdFile)
    return [Text.Encoding]::UTF8.GetString([System.Security.Cryptography.ProtectedData]::Unprotect($b, $null,
            [System.Security.Cryptography.DataProtectionScope]::LocalMachine))
}

# ---------- baza ----------
function New-Conn {
    $b = New-Object System.Data.SqlClient.SqlConnectionStringBuilder
    $b['Data Source'] = $Server; $b['Initial Catalog'] = $Database; $b['Integrated Security'] = $true
    $b['Application Name'] = 'CEROVO Izvjestaji'; $b['Connect Timeout'] = 20
    $c = New-Object System.Data.SqlClient.SqlConnection($b.ConnectionString)
    $c.Open()
    return $c
}
# $p: @{ '@ime' = vrijednost } ili @{ '@ime' = @{ Type = [SqlDbType]; Value = v } }
function New-Cmd($conn, [string]$sql, $p) {
    $cmd = $conn.CreateCommand()
    $cmd.CommandText = $sql
    $cmd.CommandTimeout = 300
    if ($p) {
        foreach ($k in $p.Keys) {
            $v = $p[$k]
            if ($v -is [hashtable]) {
                $prm = $cmd.Parameters.Add($k, $v.Type)
                $prm.Value = [DBNull]::Value
                if ($null -ne $v.Value) { $prm.Value = $v.Value }
            } else {
                $val = [DBNull]::Value
                if ($null -ne $v) { $val = $v }
                [void]$cmd.Parameters.AddWithValue($k, $val)
            }
        }
    }
    return $cmd
}
function Get-Table($conn, [string]$sql, $p = $null) {
    $dt = New-Object System.Data.DataTable
    $da = New-Object System.Data.SqlClient.SqlDataAdapter((New-Cmd $conn $sql $p))
    [void]$da.Fill($dt)
    return , $dt
}
# vise rezultata jednog upita (1.26.0, Prati artikal)
function Get-DataSet($conn, [string]$sql, $p = $null) {
    $ds = New-Object System.Data.DataSet
    $da = New-Object System.Data.SqlClient.SqlDataAdapter((New-Cmd $conn $sql $p))
    [void]$da.Fill($ds)
    return $ds
}
function Invoke-Exec($conn, [string]$sql, $p = $null) { return (New-Cmd $conn $sql $p).ExecuteNonQuery() }
function ConvertTo-XmlList($list) {
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append('<r>')
    foreach ($x in $list) { [void]$sb.Append('<i>').Append([System.Security.SecurityElement]::Escape([string]$x)).Append('</i>') }
    [void]$sb.Append('</r>')
    return @{ Type = [System.Data.SqlDbType]::Xml; Value = $sb.ToString() }
}
function Get-Str($v) { if ($v -is [DBNull] -or $null -eq $v) { return '' } return ([string]$v).Trim() }

# ---------- Excel (.xlsx) - isti generator kao "Izvoz u Excel" u Cer IT ----------
# Cijena sa akcijskim popustom u Excelu / PDF-u (Cer IT 3.42.0 / skripta 1.22.0): u celiji je nova cijena (zbirovi, grupe i
# analitika je racunaju kao broj), a prikaze se kao precrtana stara cijena i nova cijena crvenom bojom u istoj celiji.
if (-not ('CerAkcPrice' -as [type])) {
    Add-CerType 'CerAkcPrice' @'
using System;
using System.Globalization;
// Cijena sa akcijskim popustom za izvoz (Cer IT 3.42.0): racuna se kao nova cijena (zbirovi, grupe), a Excel / PDF je prikazu
// kao precrtanu staru i novu cijenu crvenom bojom u istoj celiji.
public sealed class CerAkcPrice : IConvertible, IFormattable, IComparable {
    public readonly decimal New;
    public readonly decimal Old;
    public CerAkcPrice(decimal nw, decimal old) { New = nw; Old = old; }
    public static implicit operator decimal(CerAkcPrice p) { return p.New; }
    public static explicit operator double(CerAkcPrice p) { return (double)p.New; }
    public override string ToString() { return New.ToString(CultureInfo.InvariantCulture); }
    public string ToString(string format, IFormatProvider provider) { return New.ToString(format, provider); }
    public int CompareTo(object o) {
        if (o == null || o is DBNull) return 1;
        CerAkcPrice p = o as CerAkcPrice;
        decimal v = (p != null) ? p.New : Convert.ToDecimal(o, CultureInfo.InvariantCulture);
        return New.CompareTo(v);
    }
    public TypeCode GetTypeCode() { return TypeCode.Object; }
    public bool ToBoolean(IFormatProvider p) { return New != 0m; }
    public byte ToByte(IFormatProvider p) { return Convert.ToByte(New); }
    public char ToChar(IFormatProvider p) { throw new InvalidCastException(); }
    public DateTime ToDateTime(IFormatProvider p) { throw new InvalidCastException(); }
    public decimal ToDecimal(IFormatProvider p) { return New; }
    public double ToDouble(IFormatProvider p) { return (double)New; }
    public short ToInt16(IFormatProvider p) { return Convert.ToInt16(New); }
    public int ToInt32(IFormatProvider p) { return Convert.ToInt32(New); }
    public long ToInt64(IFormatProvider p) { return Convert.ToInt64(New); }
    public sbyte ToSByte(IFormatProvider p) { return Convert.ToSByte(New); }
    public float ToSingle(IFormatProvider p) { return (float)New; }
    public string ToString(IFormatProvider p) { return New.ToString(p); }
    public object ToType(Type t, IFormatProvider p) { return Convert.ChangeType(New, t, p); }
    public ushort ToUInt16(IFormatProvider p) { return Convert.ToUInt16(New); }
    public uint ToUInt32(IFormatProvider p) { return Convert.ToUInt32(New); }
    public ulong ToUInt64(IFormatProvider p) { return Convert.ToUInt64(New); }
}
'@
}
function Get-XlsxColName([int]$i) {          # 0 -> A, 25 -> Z, 26 -> AA
    $s = ''
    $n = $i + 1
    while ($n -gt 0) {
        $m = [int](($n - 1) % 26)
        $s = [string][char](65 + $m) + $s
        $n = [int][math]::Floor(($n - 1) / 26)
    }
    return $s
}

function ConvertTo-XmlText([string]$s) {
    if (-not $s) { return '' }
    if ($s -match '[\x00-\x08\x0B\x0C\x0E-\x1F]') { $s = [regex]::Replace($s, '[\x00-\x08\x0B\x0C\x0E-\x1F]', '') }
    return [System.Security.SecurityElement]::Escape($s)
}

# $headers = nazivi kolona, $rows = lista nizova vrijednosti (po redu kolona)
# Izgled tabele ($layout, opciono): @{ Groups = lista @{ Title; Rows }; Gap = 1 / 2 (prazni redovi izmedju grupa); TitleRow = $true / $false }
# Bez $layout: obicna tabela iz $rows. Sa $layout: svaka grupa svojom bojom (paleta se ponavlja), naslovni red grupe (naziv i
# broj artikala) i prazni redovi izmedju grupa; $rows se tada ne koristi. Sheets = $true (kartice, 3.31.0 / 1.18.0): svaka grupa na
# svom listu (naziv lista = Key grupe, boja jezicka iz palete), najvise 100 listova - vise grupa ide u boje na jednom listu.
# Dodatni listovi ($extra, opciono, 1.13.0): @{ Summary = blokovi za list Sumarno; Analytics = list Analitika sa grafikonima }
$XlsxPalette = @(
    @('FFFDEBD3', 'FFF7C08A'),      # narandzasta   (svijetla za stavke, jaca za naslov grupe)
    @('FFDCEBFB', 'FF9CC4EE'),      # plava
    @('FFDFF3E4', 'FF97D3A6'),      # zelena
    @('FFEDE3FA', 'FFC3A8EC'),      # ljubicasta
    @('FFFFF4CC', 'FFF2D46B'),      # zuta
    @('FFD8F2F2', 'FF8CCFCF'),      # tirkizna
    @('FFFBE1EA', 'FFEBA1BA'),      # roza
    @('FFEAEAEA', 'FFBDBDBD'))      # siva
# 3.72.0 / 1.37.0: izgled tabele u Excelu i PDF-u - tema boja, zaglavlje, naizmjenicno osjenceni redovi, linije. Isti kod je u
# Cer IT-u (06) i u Posalji-Izvjestaje.ps1. $TblLook ($null = kao ranije) citaju Write-Xlsx i Write-CerPdf.
# 3.74.0 / 1.38.0: 27 boja (nove imaju samo Base - Deep, Light i Zebra se izracunaju), zaglavlja Tamna boja teme i Okvir u boji,
# gustina redova (zbijeno / normalno / prozracno).
$TblThemes = [ordered]@{
    CEROVO     = @{ Name = 'Narandžasta (CEROVO)'; Base = '#E8830C'; Deep = '#8A4B06'; Light = '#FDEBD3'; Zebra = '#FFF4E6' }
    TERAKOTA   = @{ Name = 'Terakota';             Base = '#C2410C' }
    JANTAR     = @{ Name = 'Jantar';               Base = '#D97706' }
    ZLATNA     = @{ Name = 'Zlatna';               Base = '#B7791F' }
    LIMETA     = @{ Name = 'Limeta';               Base = '#65A30D' }
    MASLINASTA = @{ Name = 'Maslinasta';           Base = '#6B7F2A' }
    ZELENA     = @{ Name = 'Zelena';               Base = '#059669'; Deep = '#065F46'; Light = '#D1FAE5'; Zebra = '#EBF8F2' }
    SMARAGD    = @{ Name = 'Smaragd';              Base = '#047857' }
    TIRKIZNA   = @{ Name = 'Tirkizna';             Base = '#0F7B8A'; Deep = '#0B4F59'; Light = '#CCEFF2'; Zebra = '#E9F6F7' }
    CIJAN      = @{ Name = 'Cijan';                Base = '#0891B2' }
    NEBO       = @{ Name = 'Nebo';                 Base = '#0284C7' }
    PLAVA      = @{ Name = 'Plava';                Base = '#2563EB'; Deep = '#1E3A8A'; Light = '#DBEAFE'; Zebra = '#EEF4FF' }
    PONOCNA    = @{ Name = 'Ponoćna plava';        Base = '#1E3A8A' }
    INDIGO     = @{ Name = 'Indigo';               Base = '#4F46E5' }
    LJUBICASTA = @{ Name = 'Ljubičasta';           Base = '#7C3AED'; Deep = '#4C1D95'; Light = '#EDE9FE'; Zebra = '#F4F0FF' }
    AMETIST    = @{ Name = 'Ametist';              Base = '#9333EA' }
    FUKSIJA    = @{ Name = 'Fuksija';              Base = '#C026D3' }
    ROZA       = @{ Name = 'Roza';                 Base = '#DB2777'; Deep = '#831843'; Light = '#FCE7F3'; Zebra = '#FDF0F6' }
    MALINA     = @{ Name = 'Malina';               Base = '#E11D48' }
    CRVENA     = @{ Name = 'Crvena';               Base = '#DC2626'; Deep = '#7F1D1D'; Light = '#FEE2E2'; Zebra = '#FEF1F1' }
    BORDO      = @{ Name = 'Bordo';                Base = '#9F1239' }
    COKOLADA   = @{ Name = 'Čokolada';             Base = '#7C4A2D' }
    PIJESAK    = @{ Name = 'Pijesak';              Base = '#9C7F55' }
    SKRILJAC   = @{ Name = 'Škriljac';             Base = '#475569' }
    GRAFIT     = @{ Name = 'Grafit';               Base = '#334155'; Deep = '#0F172A'; Light = '#E2E8F0'; Zebra = '#F1F4F8' }
    SIVA       = @{ Name = 'Siva (za štampu)';     Base = '#4B5563'; Deep = '#111827'; Light = '#E5E7EB'; Zebra = '#F2F2F3' }
    CRNA       = @{ Name = 'Crna';                 Base = '#111827' }
}
$TblHeads = [ordered]@{ PUNO = 'Puna boja'; TAMNO = 'Tamna boja teme'; SVIJETLO = 'Svijetla boja'; OKVIR = 'Okvir u boji'; LINIJA = 'Samo linija'; SIVO = 'Sivo (klasično)' }
$TblGrids = [ordered]@{ BEZ = 'Bez linija'; REDOVI = 'Linije između redova'; MREZA = 'Mreža (uokvirene ćelije)' }
$TblDens = [ordered]@{ NORMALNO = 'Normalni redovi'; ZBIJENO = 'Zbijeni (više redova na strani)'; PROZRACNO = 'Prozračni (veći razmak)' }
$TblLook = $null
$FirmHead = $null                                                             # 1.38.0: zaglavlje firme za tekuce pravilo (Get-RuleFirmHead)
# mjesavina boja: $t = udio druge boje (0..1), npr. svijetla nijansa = mjesavina sa bijelom
function Get-TblMix([string]$a, [string]$b, [double]$t) {
    $c = foreach ($i in 1, 3, 5) { [int][Math]::Round([Convert]::ToInt32($a.Substring($i, 2), 16) * (1 - $t) + [Convert]::ToInt32($b.Substring($i, 2), 16) * $t) }
    return ('#{0:X2}{1:X2}{2:X2}' -f $c[0], $c[1], $c[2])
}
# tema (kljuc iz $TblThemes), zaglavlje, naizmjenicni redovi, linije, gustina -> boje; nepoznata tema = $null (izgled kao ranije)
function Get-TblLook($tema, $zag, $zebra, $lin, $gust = $null, $grupe = $null) {
    $t = ([string]$tema).Trim().ToUpperInvariant()
    if (-not $t -or -not $TblThemes.Contains($t)) { return $null }
    $th = $TblThemes[$t]
    $base = [string]$th.Base
    $deep = $(if ($th.Deep) { [string]$th.Deep } else { Get-TblMix $base '#000000' 0.45 })
    $light = $(if ($th.Light) { [string]$th.Light } else { Get-TblMix $base '#FFFFFF' 0.82 })
    $zeb = $(if ($th.Zebra) { [string]$th.Zebra } else { Get-TblMix $base '#FFFFFF' 0.93 })
    $z = ([string]$zag).Trim().ToUpperInvariant(); if (-not $TblHeads.Contains($z)) { $z = 'PUNO' }
    $l = ([string]$lin).Trim().ToUpperInvariant(); if (-not $TblGrids.Contains($l)) { $l = 'BEZ' }
    $g = ([string]$gust).Trim().ToUpperInvariant(); if (-not $TblDens.Contains($g)) { $g = 'NORMALNO' }
    $zb = $true
    if ($null -ne $zebra) { $zb = @('0', 'false', 'ne', 'no', 'off') -notcontains ([string]$zebra).Trim().ToLowerInvariant() }
    $r = @{ Tema = $t; Zaglavlje = $z; Zebra = $zb; Linije = $l; Gustina = $g; Base = $base; Deep = $deep; Light = $light; ZebraBg = $zeb; Grid = '#D3D8DE'; HeadBox = $false }
    $r.Grupe = ($null -ne $grupe -and @('1', 'true', 'da', 'yes', 'on') -contains ([string]$grupe).Trim().ToLowerInvariant())     # 4.3.0 / 1.40.0: tema i za grupe
    switch ($z) {
        'PUNO'     { $r.HeadBg = $base;     $r.HeadFg = '#FFFFFF'; $r.HeadLine = $deep;     $r.HeadLineW = 0.8 }
        'TAMNO'    { $r.HeadBg = $deep;     $r.HeadFg = '#FFFFFF'; $r.HeadLine = $base;     $r.HeadLineW = 1.8 }
        'SVIJETLO' { $r.HeadBg = $light;    $r.HeadFg = $deep;     $r.HeadLine = $base;     $r.HeadLineW = 1.0 }
        'OKVIR'    { $r.HeadBg = $zeb;      $r.HeadFg = $deep;     $r.HeadLine = $base;     $r.HeadLineW = 1.0; $r.HeadBox = $true }
        'LINIJA'   { $r.HeadBg = '';        $r.HeadFg = $deep;     $r.HeadLine = $base;     $r.HeadLineW = 1.6 }
        default    { $r.HeadBg = '#EEF1F4'; $r.HeadFg = '#2B3138'; $r.HeadLine = '#C9D0D6'; $r.HeadLineW = 0.6 }
    }
    switch ($g) { 'ZBIJENO' { $r.PdfFont = 6.8; $r.PdfPad = 2.2 } 'PROZRACNO' { $r.PdfFont = 8.2; $r.PdfPad = 4.6 } default { $r.PdfFont = 0; $r.PdfPad = 0 } }
    return $r
}
# 4.3.0 / 1.40.0: boje grupa u Excelu (@(stavka, naslov grupe) kao $XlsxPalette, isti broj boja jer od njega zavise indeksi stilova).
# Bez izgleda ili bez opcije Grupe = dosadasnje boje; sa opcijom: grupe naizmjenicno u dvije nijanse teme. -Hex: '#RRGGBB' umjesto 'FFRRGGBB'.
function Get-TblGroupPal($look, [switch]$Hex) {
    $out = New-Object System.Collections.ArrayList
    $on = ($null -ne $look -and [bool]$look.Grupe)
    $a = $null; $b = $null
    if ($on) { $a = @([string]$look.ZebraBg, [string]$look.Light); $b = @('#FFFFFF', (Get-TblMix ([string]$look.Light) ([string]$look.Base) 0.2)) }
    for ($k = 0; $k -lt $XlsxPalette.Count; $k++) {
        $pr = $(if (-not $on) { @(('#' + ([string]$XlsxPalette[$k][0]).Substring(2)), ('#' + ([string]$XlsxPalette[$k][1]).Substring(2))) } elseif ($k % 2) { $b } else { $a })
        if ($Hex) { [void]$out.Add(@($pr[0].ToUpperInvariant(), $pr[1].ToUpperInvariant())) }
        else { [void]$out.Add(@(('FF' + $pr[0].TrimStart('#').ToUpperInvariant()), ('FF' + $pr[1].TrimStart('#').ToUpperInvariant()))) }
    }
    return , $out.ToArray()
}
# izgled tabele u gotov Excel (dijelovi paketa prije zapisa): stil zaglavlja kolona (drugi stil u cellXfs) dobija svoj font, podlogu i
# liniju (OKVIR: okvir oko svake celije zaglavlja); listovi sa tabelom (autoFilter) uslovno formatiranje - naizmjenicni redovi (ne u
# tabeli sa bojama grupa) i linije; PROZRACNO: visi redovi
# 3.74.0 / 1.38.0: zaglavlje firme u Excelu (kao na fakturama) - logo lijevo, tekst A (podebljano) i B desno, tanka linija ispod.
# $fh = @{ Mode = 1 (prvi list) | 2 (svi listovi sa tabelom); TextA; TextB; Png = @{ Bytes; W; H } }. Listovi se pomjere za 2 reda
# (zaglavlje + razmak): celije, dimenzija, zamrznuti dio, filter, spojene celije, sidra slika i _FilterDatabase. Poziva se prije
# Set-XlsxTblLook (on cita pomjereno zaglavlje tabele).
function Set-XlsxLetterhead($parts, $fh) {
    if ($null -eq $fh -or [int]$fh.Mode -le 0) { return }
    $ta = ([string]$fh.TextA).Trim(); $tb = ([string]$fh.TextB).Trim()
    $png = $fh.Png
    if (-not $ta -and -not $tb -and $null -eq $png) { return }
    $N = 2
    $esc = { param($s) [System.Security.SecurityElement]::Escape([string]$s) }
    $st = [string]$parts['xl/styles.xml']
    $nBord = [int]([regex]::Match($st, '<borders count="(\d+)"').Groups[1].Value)
    $nXf = [int]([regex]::Match($st, '<cellXfs count="(\d+)"').Groups[1].Value)
    $st = $st.Replace('</borders>', '<border><left/><right/><top/><bottom style="thin"><color rgb="FFD9DEE3"/></bottom><diagonal/></border></borders>')
    $st = [regex]::Replace($st, '<borders count="\d+"', '<borders count="' + ($nBord + 1) + '"')
    $st = $st.Replace('</cellXfs>', '<xf numFmtId="0" fontId="0" fillId="0" borderId="' + $nBord + '" xfId="0" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center" wrapText="1"/></xf></cellXfs>')
    $st = [regex]::Replace($st, '<cellXfs count="\d+"', '<cellXfs count="' + ($nXf + 1) + '"')
    $parts['xl/styles.xml'] = $st
    # tekst: redovi A (13 pt, podebljano) i B (9 pt, sivo); visina reda po broju redova i logu
    $la = @(if ($ta) { $ta -split "`r?`n" | Where-Object { $_.Trim() } })
    $lb = @(if ($tb) { $tb -split "`r?`n" | Where-Object { $_.Trim() } })
    $runs = ''
    if ($la.Count -gt 0) { $runs += '<r><rPr><b/><sz val="13"/><color rgb="FF1F2328"/><rFont val="Calibri"/><family val="2"/></rPr><t xml:space="preserve">' + (& $esc ($la -join "`n")) + '</t></r>' }
    if ($lb.Count -gt 0) { $runs += '<r><rPr><sz val="9"/><color rgb="FF5F6B76"/><rFont val="Calibri"/><family val="2"/></rPr><t xml:space="preserve">' + $(if ($la.Count -gt 0) { "`n" } else { '' }) + (& $esc ($lb -join "`n")) + '</t></r>' }
    $lw = 0; $lh = 0
    if ($null -ne $png -and [int]$png.W -gt 0 -and [int]$png.H -gt 0) { $sc = [Math]::Min(220.0 / [int]$png.W, 60.0 / [int]$png.H); $lw = [Math]::Max(1, [int][Math]::Round([int]$png.W * $sc)); $lh = [Math]::Max(1, [int][Math]::Round([int]$png.H * $sc)) }
    $ht = [Math]::Max(($lh * 0.75) + 10, $la.Count * 17.5 + $lb.Count * 12.5 + 10)
    $ht = [Math]::Round([Math]::Max(30, [Math]::Min(160, $ht)), 1)
    $sheetIdx = 0; $nF = 0
    $keys = @($parts.Keys | Where-Object { $_ -match '^xl/worksheets/sheet(\d+)\.xml$' } | Sort-Object { [int]([regex]::Match($_, '(\d+)\.xml$').Groups[1].Value) })
    foreach ($k in $keys) {
        $sheetIdx++
        $x = [string]$parts[$k]
        if ([int]$fh.Mode -eq 1 -and $sheetIdx -gt 1) { break }
        if ($sheetIdx -gt 1 -and $x -notmatch '<autoFilter ') { continue }
        $md = [regex]::Match($x, '<dimension ref="A1:([A-Z]+)(\d+)"/>')
        if (-not $md.Success) { continue }
        $lastCol = $md.Groups[1].Value
        $sh = { param($m) $m.Groups[1].Value + ([int]$m.Groups[2].Value + $N) }
        $x = [regex]::Replace($x, '(<row r=")(\d+)', $sh)
        $x = [regex]::Replace($x, '(<c r="[A-Z]+)(\d+)', $sh)
        $x = [regex]::Replace($x, '(<dimension ref="A1:[A-Z]+)(\d+)', $sh)
        $x = [regex]::Replace($x, '(<pane [^>]*ySplit=")(\d+)', $sh)
        $x = [regex]::Replace($x, '(<pane [^>]*topLeftCell="[A-Z]+)(\d+)', $sh)
        $x = [regex]::Replace($x, '(<selection [^>]*(?:activeCell|sqref)="[A-Z]+)(\d+)', $sh)
        $x = [regex]::Replace($x, '<(autoFilter|mergeCell) ref="([A-Z]+)(\d+):([A-Z]+)(\d+)"', { param($m) '<' + $m.Groups[1].Value + ' ref="' + $m.Groups[2].Value + ([int]$m.Groups[3].Value + $N) + ':' + $m.Groups[4].Value + ([int]$m.Groups[5].Value + $N) + '"' })
        # red zaglavlja: tekst desno u spojenim celijama A1:<zadnja>1 (logo lezi preko lijevog dijela), pa prazan red
        $cells = '<c r="A1" s="' + $nXf + '" t="inlineStr"><is>' + $(if ($runs) { $runs } else { '<t></t>' }) + '</is></c>'
        $ci = 0; foreach ($ch in $lastCol.ToCharArray()) { $ci = $ci * 26 + ([int]$ch - 64) }
        for ($c = 2; $c -le $ci; $c++) {
            $nm = ''; $v = $c; while ($v -gt 0) { $r0 = ($v - 1) % 26; $nm = [char](65 + $r0) + $nm; $v = [int][Math]::Floor(($v - 1) / 26) }
            $cells += '<c r="' + $nm + '1" s="' + $nXf + '"/>'
        }
        $head = '<row r="1" ht="' + $ht.ToString([System.Globalization.CultureInfo]::InvariantCulture) + '" customHeight="1">' + $cells + '</row><row r="2" ht="6" customHeight="1"/>'
        $isd = $x.IndexOf('<sheetData>')
        if ($isd -ge 0) { $x = $x.Substring(0, $isd + 11) + $head + $x.Substring($isd + 11) } else { $x = $x.Replace('<sheetData/>', '<sheetData>' + $head + '</sheetData>') }
        if ($ci -gt 1) {
            $mc = '<mergeCell ref="A1:' + $lastCol + '1"/>'
            $mm = [regex]::Match($x, '<mergeCells count="(\d+)">')
            if ($mm.Success) { $x = $x.Replace($mm.Value, '<mergeCells count="' + ([int]$mm.Groups[1].Value + 1) + '">' + $mc) }
            else {
                $ia = $x.IndexOf('<autoFilter '); $at = $(if ($ia -ge 0) { $x.IndexOf('/>', $ia) + 2 } else { $x.IndexOf('</sheetData>') + 12 })
                $x = $x.Substring(0, $at) + '<mergeCells count="1">' + $mc + '</mergeCells>' + $x.Substring($at)
            }
        }
        # _FilterDatabase ovog lista
        if ($parts.Contains('xl/workbook.xml')) {
            $li = $sheetIdx - 1
            $parts['xl/workbook.xml'] = [regex]::Replace([string]$parts['xl/workbook.xml'], '(<definedName name="_xlnm\._FilterDatabase" localSheetId="' + $li + '"[^>]*>[^<]*?\$[A-Z]+\$)(\d+)(:\$[A-Z]+\$)(\d+)',
                { param($m) $m.Groups[1].Value + ([int]$m.Groups[2].Value + $N) + $m.Groups[3].Value + ([int]$m.Groups[4].Value + $N) })
        }
        # crtez lista (slike artikala): pomjeri sidra; logo dodaj u isti ili novi crtez
        $relK = 'xl/worksheets/_rels/' + [System.IO.Path]::GetFileName($k) + '.rels'
        $drK = $null
        if ($parts.Contains($relK)) {
            $mr = [regex]::Match([string]$parts[$relK], 'Type="[^"]*/drawing" Target="\.\./drawings/([^"]+)"')
            if ($mr.Success) { $drK = 'xl/drawings/' + $mr.Groups[1].Value }
        }
        if ($null -ne $drK -and $parts.Contains($drK)) {
            $parts[$drK] = [regex]::Replace([string]$parts[$drK], '(<xdr:row>)(\d+)', $sh)
        }
        if ($lw -gt 0) {
            if (-not $parts.Contains('xl/media/cer_firma.png')) { $parts['xl/media/cer_firma.png'] = [byte[]]$png.Bytes }
            $nsR = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
            $hd = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + "`r`n"
            if ($null -eq $drK -or -not $parts.Contains($drK)) {
                $nF++
                $drK = 'xl/drawings/drawing_firma' + $nF + '.xml'
                $parts[$drK] = $hd + '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="' + $nsR + '"></xdr:wsDr>'
                $rel = '<Relationship Id="rIdCerFirma" Type="' + $nsR + '/drawing" Target="../drawings/drawing_firma' + $nF + '.xml"/>'
                if ($parts.Contains($relK)) { $parts[$relK] = ([string]$parts[$relK]).Replace('</Relationships>', $rel + '</Relationships>') }
                else { $parts[$relK] = $hd + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + $rel + '</Relationships>' }
                $x = $x.Replace('</worksheet>', '<drawing r:id="rIdCerFirma"/></worksheet>')
                $parts['[Content_Types].xml'] = ([string]$parts['[Content_Types].xml']).Replace('</Types>', '<Override PartName="/' + $drK + '" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/></Types>')
            }
            $drRel = 'xl/drawings/_rels/' + [System.IO.Path]::GetFileName($drK) + '.rels'
            $rl = '<Relationship Id="rIdCerLogo" Type="' + $nsR + '/image" Target="../media/cer_firma.png"/>'
            if ($parts.Contains($drRel)) { $parts[$drRel] = ([string]$parts[$drRel]).Replace('</Relationships>', $rl + '</Relationships>') }
            else { $parts[$drRel] = $hd + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + $rl + '</Relationships>' }
            $oy = [Math]::Max(2, [int](($ht / 0.75 - $lh) / 2))
            $lgId = 1; foreach ($mi in [regex]::Matches([string]$parts[$drK], 'cNvPr id="(\d+)"')) { $lgId = [Math]::Max($lgId, [int]$mi.Groups[1].Value) }; $lgId++
            $an = '<xdr:oneCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:colOff>' + (4 * 9525) + '</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>' + ($oy * 9525) + '</xdr:rowOff></xdr:from>' +
                  '<xdr:ext cx="' + ($lw * 9525) + '" cy="' + ($lh * 9525) + '"/><xdr:pic><xdr:nvPicPr><xdr:cNvPr id="' + $lgId + '" name="Logo firme"/><xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr>' +
                  '<xdr:blipFill><a:blip r:embed="rIdCerLogo"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>' +
                  '<xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="' + ($lw * 9525) + '" cy="' + ($lh * 9525) + '"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic><xdr:clientData/></xdr:oneCellAnchor>'
            $parts[$drK] = ([string]$parts[$drK]).Replace('</xdr:wsDr>', $an + '</xdr:wsDr>')
        }
        $parts[$k] = $x
    }
    if ($parts.Contains('xl/media/cer_firma.png') -and ([string]$parts['[Content_Types].xml']) -notmatch 'Extension="png"') {
        $parts['[Content_Types].xml'] = ([string]$parts['[Content_Types].xml']).Replace('</Types>', '<Default Extension="png" ContentType="image/png"/></Types>')
    }
}
# 1.45.0: kolone u boji (gradovi) na listu $sheet: zaglavlje puna boja sa bijelim tekstom, iznosi svijetla nijansa, zadnji red (UKUPNO) jaca i
# podebljano; svi brojevi u tabeli kao #,##0.00. $hex: boja po koloni ('' = bez boje). Poslije Set-XlsxTblLook (zebra bi prekrila boje).
function Set-XlsxColHex($parts, [string]$sheet, [string[]]$hex) {
    $x = [string]$parts[$sheet]; $st = [string]$parts['xl/styles.xml']
    $m = [regex]::Match($x, '<autoFilter ref="A(\d+):([A-Z]+)(\d+)"/>'); if (-not $m.Success) { return }
    $h0 = [int]$m.Groups[1].Value; $hN = [int]$m.Groups[3].Value
    $nm = @{}; for ($c = 0; $c -lt $hex.Count; $c++) { $nm[(Get-XlsxColName $c)] = $c }
    $nFont = [int]([regex]::Match($st, '<fonts count="(\d+)"').Groups[1].Value); $nFill = [int]([regex]::Match($st, '<fills count="(\d+)"').Groups[1].Value)
    $cx = [regex]::Match($st, '<cellXfs count="(\d+)">(.*?)</cellXfs>', 'Singleline'); $nXf = [int]$cx.Groups[1].Value
    $xf = @([regex]::Matches($cx.Groups[2].Value, '<xf [^>]*?/>|<xf [^>]*?[^/]>.*?</xf>', 'Singleline') | ForEach-Object { $_.Value })
    $fills = New-Object System.Text.StringBuilder; $new = New-Object System.Text.StringBuilder; $ids = @{}; $fid = @{}
    $fillOf = { param([string]$h) if (-not $fid.ContainsKey($h)) { $fid[$h] = $nFill + $fid.Count; [void]$fills.Append('<fill><patternFill patternType="solid"><fgColor rgb="FF' + $h.TrimStart('#').ToUpperInvariant() + '"/><bgColor indexed="64"/></patternFill></fill>') }; return $fid[$h] }
    $x = [regex]::Replace($x, '<c r="([A-Z]+)(\d+)"([^>]*)>', { param($q)
        $r = [int]$q.Groups[2].Value; $cn = $q.Groups[1].Value
        if ($r -lt $h0 -or $r -gt $hN -or -not $nm.ContainsKey($cn)) { return $q.Value }
        $c = $nm[$cn]; $h = $hex[$c]; $rest = $q.Groups[3].Value
        $kind = $(if ($r -eq $h0) { 'H' } elseif ($r -eq $hN) { 'U' } else { 'R' })
        if ($h.StartsWith('H')) { $h = $(if ($kind -eq 'H') { $h.Substring(1) } else { '' }) }
        $ms = [regex]::Match($rest, ' s="(\d+)"'); $s = $(if ($ms.Success) { [int]$ms.Groups[1].Value } else { 0 })
        if ($kind -eq 'H' -and -not $h) { return $q.Value }
        $key = "$s|$kind|$h"
        if (-not $ids.ContainsKey($key)) {
            $t = $xf[$s]
            if ($h) {
                $f = & $fillOf $(if ($kind -eq 'H') { $h } elseif ($kind -eq 'U') { Get-TblMix $h '#FFFFFF' 0.82 } else { Get-TblMix $h '#FFFFFF' 0.92 })
                $t = $t -replace 'fillId="\d+"', ('fillId="' + $f + '"'); if ($t -notmatch 'applyFill') { $t = $t.Replace(' xfId="0"', ' xfId="0" applyFill="1"') }
            }
            $fo = $(if ($kind -eq 'H') { $nFont } elseif ($kind -eq 'U') { 1 } else { -1 })
            if ($fo -ge 0) { $t = $t -replace 'fontId="\d+"', ('fontId="' + $fo + '"'); if ($t -notmatch 'applyFont') { $t = $t.Replace(' xfId="0"', ' xfId="0" applyFont="1"') } }
            if ($kind -ne 'H') { $t = $t -replace 'numFmtId="\d+"', 'numFmtId="4"'; if ($t -notmatch 'applyNumberFormat') { $t = $t.Replace(' xfId="0"', ' xfId="0" applyNumberFormat="1"') } }
            $ids[$key] = $nXf + $ids.Count; [void]$new.Append($t)
        }
        if ($ms.Success) { $rest = $rest.Replace($ms.Value, ' s="' + $ids[$key] + '"') } elseif ($rest.EndsWith('/')) { $rest = $rest.TrimEnd('/') + ' s="' + $ids[$key] + '"/' } else { $rest += ' s="' + $ids[$key] + '"' }
        return '<c r="' + $cn + $r + '"' + $rest + '>'
    })
    # naizmjenicno sjencenje (dxfId 0) bi prekrilo boje kolona; linije (dxfId 1) ostaju
    $x = [regex]::Replace($x, '<cfRule type="expression" dxfId="0"[^>]*>.*?</cfRule>', '')
    $x = [regex]::Replace($x, '<conditionalFormatting sqref="[^"]*"></conditionalFormatting>', '')
    # sirina: iznosi sa separatorom i dvije decimale moraju stati
    $x = [regex]::Replace($x, '(<col min="\d+" max="\d+" width=")(\d+)(")', { param($q) $q.Groups[1].Value + [Math]::Max(14, [int]$q.Groups[2].Value) + $q.Groups[3].Value })
    $st = $st.Replace('</fonts>', '<font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/><family val="2"/></font></fonts>').Replace('</fills>', $fills.ToString() + '</fills>').Replace('</cellXfs>', $new.ToString() + '</cellXfs>')
    $st = [regex]::Replace($st, '<fonts count="\d+"', '<fonts count="' + ($nFont + 1) + '"'); $st = [regex]::Replace($st, '<fills count="\d+"', '<fills count="' + ($nFill + $fid.Count) + '"')
    $st = [regex]::Replace($st, '<cellXfs count="\d+"', '<cellXfs count="' + ($nXf + $ids.Count) + '"')
    $parts['xl/styles.xml'] = $st; $parts[$sheet] = $x
}
function Set-XlsxTblLook($parts, $look, [int]$nPal) {
    $hx = { param($c) 'FF' + ([string]$c).TrimStart('#').ToUpperInvariant() }
    $st = [string]$parts['xl/styles.xml']
    $cnt = { param($tag) [int]([regex]::Match($st, '<' + $tag + ' count="(\d+)"').Groups[1].Value) }
    $nFont = & $cnt 'fonts'; $nFill = & $cnt 'fills'; $nBord = & $cnt 'borders'
    $st = $st.Replace('</fonts>', '<font><b/><sz val="11"/><color rgb="' + (& $hx $look.HeadFg) + '"/><name val="Calibri"/><family val="2"/></font></fonts>')
    $fill = $(if ($look.HeadBg) { '<fill><patternFill patternType="solid"><fgColor rgb="' + (& $hx $look.HeadBg) + '"/><bgColor indexed="64"/></patternFill></fill>' } else { '<fill><patternFill patternType="none"/></fill>' })
    $st = $st.Replace('</fills>', $fill + '</fills>')
    $g = '<color rgb="' + (& $hx $look.Grid) + '"/>'
    $hl = '<color rgb="' + (& $hx $look.HeadLine) + '"/>'
    $side = $(if ($look.HeadBox) { '<left style="thin">' + $hl + '</left><right style="thin">' + $hl + '</right><top style="thin">' + $hl + '</top>' }
              elseif ($look.Linije -eq 'MREZA') { '<left style="thin">' + $g + '</left><right style="thin">' + $g + '</right><top style="thin">' + $g + '</top>' } else { '<left/><right/><top/>' })
    $st = $st.Replace('</borders>', '<border>' + $side + '<bottom style="' + $(if ($look.HeadLineW -ge 1.5) { 'medium' } else { 'thin' }) + '">' + $hl + '</bottom><diagonal/></border></borders>')
    $st = [regex]::Replace($st, '<fonts count="\d+"', '<fonts count="' + ($nFont + 1) + '"')
    $st = [regex]::Replace($st, '<fills count="\d+"', '<fills count="' + ($nFill + 1) + '"')
    $st = [regex]::Replace($st, '<borders count="\d+"', '<borders count="' + ($nBord + 1) + '"')
    $ci = $st.IndexOf('<cellXfs'); $x1 = $st.IndexOf('<xf ', $ci); $x2 = $st.IndexOf('<xf ', $x1 + 4); $x2e = $st.IndexOf('>', $x2)
    if ($ci -ge 0 -and $x1 -gt $ci -and $x2 -gt $x1 -and $x2e -gt $x2) {
        $tag = $st.Substring($x2, $x2e - $x2 + 1)
        $new = $tag -replace 'fontId="\d+"', ('fontId="' + $nFont + '"') -replace 'fillId="\d+"', ('fillId="' + $nFill + '"') -replace 'borderId="\d+"', ('borderId="' + $nBord + '"')
        if ($new -notmatch 'applyBorder') { $new = $new.Replace(' xfId="0"', ' xfId="0" applyBorder="1"') }
        $st = $st.Substring(0, $x2) + $new + $st.Substring($x2e + 1)
    }
    # 0 = naizmjenicni red (i linije, jer neki programi primijene samo prvo ispunjeno pravilo), 1 = samo linije
    $bx = $(if ($look.Linije -eq 'MREZA') { '<border><left style="thin">' + $g + '</left><right style="thin">' + $g + '</right><top style="thin">' + $g + '</top><bottom style="thin">' + $g + '</bottom></border>' }
            elseif ($look.Linije -eq 'REDOVI') { '<border><bottom style="thin">' + $g + '</bottom></border>' } else { '' })
    $dZebra = '<dxf><fill><patternFill patternType="solid"><bgColor rgb="' + (& $hx $look.ZebraBg) + '"/></patternFill></fill>' + $bx + '</dxf>'
    $dLine = '<dxf>' + $(if ($bx) { $bx } else { '<border/>' }) + '</dxf>'
    $st = $st.Replace('</cellStyles>', '</cellStyles><dxfs count="2">' + $dZebra + $dLine + '</dxfs>')
    $parts['xl/styles.xml'] = $st
    $grpRx = New-Object System.Text.RegularExpressions.Regex((' s="(' + ((3..(2 + 3 * [Math]::Max(1, $nPal))) -join '|') + ')"'))
    foreach ($k in @($parts.Keys)) {
        if ($k -notlike 'xl/worksheets/sheet*.xml') { continue }
        $x = [string]$parts[$k]
        $m = [regex]::Match($x, '<autoFilter ref="A(\d+):([A-Z]+)(\d+)"/>')
        if (-not $m.Success) { continue }
        $h0 = [int]$m.Groups[1].Value; $hN = [int]$m.Groups[3].Value
        if ($look.Gustina -eq 'PROZRACNO') { $x = $x.Replace('<sheetFormatPr defaultRowHeight="15"/>', '<sheetFormatPr defaultRowHeight="20" customHeight="1"/>') }
        if ($hN -le $h0) { $parts[$k] = $x; continue }
        $cf = ''; $pri = 1
        if ($look.Zebra -and -not $grpRx.IsMatch($x)) { $cf += '<cfRule type="expression" dxfId="0" priority="' + $pri + '"><formula>MOD(ROW()-' + $h0 + ',2)=0</formula></cfRule>'; $pri++ }
        if ($look.Linije -ne 'BEZ') { $cf += '<cfRule type="expression" dxfId="1" priority="' + $pri + '"><formula>TRUE</formula></cfRule>' }
        if ($cf) {
            $cfx = '<conditionalFormatting sqref="A' + ($h0 + 1) + ':' + $m.Groups[2].Value + $hN + '">' + $cf + '</conditionalFormatting>'
            $i = $x.IndexOf('<drawing '); if ($i -lt 0) { $i = $x.LastIndexOf('</worksheet>') }
            if ($i -gt 0) { $x = $x.Substring(0, $i) + $cfx + $x.Substring($i) }
        }
        $parts[$k] = $x
    }
}
# Naziv lista u Excelu: bez [ ] : * ? / \, najvise 31 znak, jedinstven ($used: vec upotrijebljeni nazivi malim slovima; 3.31.0 / 1.18.0)
function Get-XlsxSheetName([string]$name, $used) {
    $n = ($name -replace '[\[\]:\*\?/\\]', ' ' -replace '\s+', ' ').Trim().Trim("'").Trim()
    if (-not $n) { $n = 'Grupa' }
    if ($n.Length -gt 31) { $n = $n.Substring(0, 31).Trim() }
    $base = $n; $i = 2
    while ($used.ContainsKey($n.ToLower())) {
        $suf = " ($i)"
        $n = $base.Substring(0, [Math]::Min($base.Length, 31 - $suf.Length)).Trim() + $suf
        $i++
    }
    $used[$n.ToLower()] = 1
    return $n
}
# Slika za Excel (3.37.0): JPG iz kesa smanjen na najvise $maxPx px (bez povecavanja) -> @{ Bytes; W; H }; $null = nema / ne moze
function Get-XlsxPicBytes([string]$file, [int]$maxPx) {
    if (-not [System.IO.File]::Exists($file)) { return $null }
    Add-Type -AssemblyName System.Drawing
    try {
        $raw = [System.IO.File]::ReadAllBytes($file)
        $ms = New-Object System.IO.MemoryStream(, $raw)
        try {
            $src = [System.Drawing.Image]::FromStream($ms, $false, $false)
            try {
                $sc = [Math]::Min(1.0, [Math]::Min($maxPx / [double]$src.Width, $maxPx / [double]$src.Height))
                if ($sc -ge 0.999) { return @{ Bytes = $raw; W = $src.Width; H = $src.Height } }          # vec je dovoljno mala
                $w = [Math]::Max(1, [int][Math]::Round($src.Width * $sc)); $h = [Math]::Max(1, [int][Math]::Round($src.Height * $sc))
                $bmp = New-Object System.Drawing.Bitmap($w, $h)
                try {
                    $g = [System.Drawing.Graphics]::FromImage($bmp)
                    $ia = New-Object System.Drawing.Imaging.ImageAttributes
                    try {
                        $g.Clear([System.Drawing.Color]::White)
                        $g.InterpolationMode = [System.Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic
                        $g.PixelOffsetMode = [System.Drawing.Drawing2D.PixelOffsetMode]::HighQuality
                        $ia.SetWrapMode([System.Drawing.Drawing2D.WrapMode]::TileFlipXY)
                        $g.DrawImage($src, (New-Object System.Drawing.Rectangle(0, 0, $w, $h)), 0, 0, $src.Width, $src.Height, [System.Drawing.GraphicsUnit]::Pixel, $ia)
                    } finally { $ia.Dispose(); $g.Dispose() }
                    $codec = @([System.Drawing.Imaging.ImageCodecInfo]::GetImageEncoders() | Where-Object { $_.MimeType -eq 'image/jpeg' })[0]
                    $ep = New-Object System.Drawing.Imaging.EncoderParameters(1)
                    $ep.Param[0] = New-Object System.Drawing.Imaging.EncoderParameter([System.Drawing.Imaging.Encoder]::Quality, [long]85)
                    $out = New-Object System.IO.MemoryStream
                    try { $bmp.Save($out, $codec, $ep); return @{ Bytes = $out.ToArray(); W = $w; H = $h } } finally { $out.Dispose() }
                } finally { $bmp.Dispose() }
            } finally { $src.Dispose() }
        } finally { $ms.Dispose() }
    } catch { return $null }
}
# $pics (3.37.0, opciono): slike artikala - celija sa oznakom [char]1 + 'IMG:' + kljuc dobija sliku iz $pics.Files[kljuc]
# (JPG iz kesa) ili $pics.Data[kljuc] (@{ Bytes; W; H }, skripta 1.21.0), u kvadratu $pics.Px px (visina reda i sirina kolone
# prema tome); slika se pomjera i sortira sa celijom. Isti kod je u Posalji-Izvjestaje.ps1 (1.21.0).
function Write-Xlsx([string]$path, [string]$sheetName, [string[]]$headers, $rows, $layout = $null, $extra = $null, $pics = $null) {
    Add-Type -AssemblyName System.IO.Compression
    $picMark = [string][char]1 + 'IMG:'
    $picPx = 0
    if ($null -ne $pics -and [int]$pics.Px -gt 0) { $picPx = [int]$pics.Px }
    $picColW = [int][Math]::Ceiling(($picPx + 14) / 7.0)                  # sirina kolone sa slikom (znakova; ~7 px po znaku)
    $picRowPt = ($picPx + 10) * 0.75                                      # visina reda sa slikom (pt)
    $inv  = [System.Globalization.CultureInfo]::InvariantCulture
    $akcCul = [System.Globalization.CultureInfo]::CurrentCulture         # cijena sa akcijom (tekst u celiji): format kao Excel na racunaru
    $utf8 = New-Object System.Text.UTF8Encoding($false)

    $sheetName = ($sheetName -replace '[\[\]:\*\?/\\]', ' ').Trim()
    if (-not $sheetName) { $sheetName = 'Podaci' }
    if ($sheetName.Length -gt 31) { $sheetName = $sheetName.Substring(0, 31) }

    $nCol = $headers.Count
    $lastCol = Get-XlsxColName ($nCol - 1)
    $colNames = New-Object 'string[]' $nCol
    for ($c = 0; $c -lt $nCol; $c++) { $colNames[$c] = Get-XlsxColName $c }
    $nsMain = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
    $nsRel  = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    $head   = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'

    # listovi sa podacima: jedan (obicna tabela, grupe u bojama) ili po jedan za svaku grupu - kartice (Cer IT 3.31.0 / skripta 1.18.0);
    # vise od 100 grupa na posebnim listovima nije pregledno - tada su grupe u bojama na jednom listu
    $groupsOk = ($null -ne $layout -and @($layout.Groups).Count -gt 0)
    $XlsxPalette = Get-TblGroupPal $TblLook                                     # 4.3.0 / 1.40.0: boje grupa (lokalno; tema ako je izabrano Grupe)
    if ($null -ne $extra -and $null -ne $extra.Pal -and @($extra.Pal).Count -gt 0) {
        # 1.45.0: svoja paleta (gradovi) - indeksi stilova u $XS zavise od broja boja: 3 stila po boji, a poslije AkcR jos jedan
        $pd0 = @($extra.Pal).Count - $XlsxPalette.Count; $xs0 = $XS; $XS = @{}
        foreach ($k in $xs0.Keys) { $XS[$k] = $xs0[$k] + $(if ($xs0[$k] -gt $xs0.AkcR) { 4 * $pd0 } else { 3 * $pd0 }) }
        $XlsxPalette = @($extra.Pal)
    }
    $tabTheme = $(if ($null -ne $TblLook -and $TblLook.Grupe) { 'FF' + ([string]$TblLook.Base).TrimStart('#').ToUpperInvariant() } else { '' })
    $specs = New-Object System.Collections.ArrayList
    if ($groupsOk -and $layout.Sheets -and @($layout.Groups).Count -le 100) {
        $used = @{ 'sumarno' = 1; 'analitika' = 1; 'history' = 1 }
        $gi = 0
        foreach ($grp in $layout.Groups) {
            $lines = New-Object System.Collections.ArrayList
            foreach ($vals in $grp.Rows) { [void]$lines.Add(@{ Kind = 'data'; Vals = $vals; Pal = -1 }) }
            $nm = [string]$grp.Key
            if (-not $nm) { $nm = [string]$grp.Title }
            [void]$specs.Add(@{ Name = (Get-XlsxSheetName $nm $used); Lines = $lines; Tab = $(if ($tabTheme) { $tabTheme } else { $XlsxPalette[$gi % $XlsxPalette.Count][1] }) })
            $gi++
        }
    } else {
        # redovi: data (Pal -1 = bez boje), title (naslov grupe), gap (prazan red)
        $lines = New-Object System.Collections.ArrayList
        if ($groupsOk) {
            $gap = [Math]::Max(1, [Math]::Min(2, [int]$layout.Gap))
            $gi = 0
            foreach ($grp in $layout.Groups) {
                $k = $gi % $XlsxPalette.Count
                if ($gi -gt 0) { for ($i = 0; $i -lt $gap; $i++) { [void]$lines.Add(@{ Kind = 'gap' }) } }
                if ($layout.TitleRow) { [void]$lines.Add(@{ Kind = 'title'; Text = [string]$grp.Title; Pal = $k }) }
                foreach ($vals in $grp.Rows) { [void]$lines.Add(@{ Kind = 'data'; Vals = $vals; Pal = $k }) }
                $gi++
            }
        } else {
            foreach ($vals in $rows) { [void]$lines.Add(@{ Kind = 'data'; Vals = $vals; Pal = -1 }) }
        }
        [void]$specs.Add(@{ Name = $sheetName; Lines = $lines; Tab = $null })
    }
    $mainLast = $specs[$specs.Count - 1]
    # 1.44.0: dodatne tabele ($extra.More = @{ Sheet; Heads; Rows; Layout }) - svaka na svom listu (kartice: po jedan list za grupu)
    if ($null -ne $extra -and $null -ne $extra.More) {
        $usedM = @{ 'sumarno' = 1; 'analitika' = 1; 'history' = 1 }; foreach ($s0 in $specs) { $usedM[([string]$s0.Name).ToLower()] = 1 }
        foreach ($mt in @($extra.More)) {
            $mg = ($null -ne $mt.Layout -and @($mt.Layout.Groups).Count -gt 0)
            if ($mg -and $mt.Layout.Sheets -and @($mt.Layout.Groups).Count -le 100) {
                $gi = 0
                foreach ($grp in $mt.Layout.Groups) {
                    $lines = New-Object System.Collections.ArrayList
                    foreach ($vals in $grp.Rows) { [void]$lines.Add(@{ Kind = 'data'; Vals = $vals; Pal = -1 }) }
                    [void]$specs.Add(@{ Name = (Get-XlsxSheetName "$($mt.Sheet) $($grp.Key)" $usedM); Lines = $lines; Heads = $mt.Heads; Tab = $(if ($tabTheme) { $tabTheme } else { $XlsxPalette[$gi % $XlsxPalette.Count][1] }) })
                    $gi++
                }
                continue
            }
            $lines = New-Object System.Collections.ArrayList
            if ($mg) {
                $gi = 0
                foreach ($grp in $mt.Layout.Groups) {
                    $k = $gi % $XlsxPalette.Count
                    if ($gi -gt 0) { [void]$lines.Add(@{ Kind = 'gap' }) }
                    [void]$lines.Add(@{ Kind = 'title'; Text = [string]$grp.Title; Pal = $k })
                    foreach ($vals in $grp.Rows) { [void]$lines.Add(@{ Kind = 'data'; Vals = $vals; Pal = $k }) }
                    $gi++
                }
            } else { foreach ($vals in $mt.Rows) { [void]$lines.Add(@{ Kind = 'data'; Vals = $vals; Pal = -1 }) } }
            [void]$specs.Add(@{ Name = (Get-XlsxSheetName ([string]$mt.Sheet) $usedM); Lines = $lines; Heads = $mt.Heads; Tab = $null })
        }
    }

    $sheets = New-Object System.Collections.ArrayList
    $filters = New-Object System.Collections.ArrayList
    foreach ($spec in $specs) {
        if ($null -ne $spec.Heads) {                                          # 1.44.0: dodatna tabela ima svoje kolone
            $headers = [string[]]$spec.Heads; $nCol = $headers.Count; $lastCol = Get-XlsxColName ($nCol - 1)
            $colNames = New-Object 'string[]' $nCol; for ($c = 0; $c -lt $nCol; $c++) { $colNames[$c] = Get-XlsxColName $c }
        }
        $lines = $spec.Lines
        $widths = New-Object 'int[]' $nCol
        $sd = New-Object System.Text.StringBuilder
        [void]$sd.Append('<row r="1">')
        for ($c = 0; $c -lt $nCol; $c++) {
            $widths[$c] = [Math]::Min(60, [Math]::Max(8, $headers[$c].Length + 5))     # +5: dugme filtera
            [void]$sd.Append(('<c r="{0}1" t="inlineStr" s="1"><is><t xml:space="preserve">{1}</t></is></c>' -f $colNames[$c], (ConvertTo-XmlText $headers[$c])))
        }
        [void]$sd.Append('</row>')

        # kolone sa vise redova u celiji (npr. Opis, Proizvodi): sirina po najduzem redu (najvise 100), prelom teksta
        $multiW = New-Object 'int[]' $nCol
        foreach ($ln in $lines) {
            if ($ln.Kind -ne 'data') { continue }
            $vals = $ln.Vals
            for ($c = 0; $c -lt $nCol; $c++) {
                $v = $vals[$c]
                if ($v -is [string] -and $v.IndexOf("`n") -ge 0) {
                    foreach ($l2 in ($v -split "\r?\n")) { if ($l2.Length + 2 -gt $multiW[$c]) { $multiW[$c] = [Math]::Min(100, $l2.Length + 2) } }
                }
            }
        }
        # brzina (Cer IT 3.30.0 / skripta 1.17.0): celije bez -f i bez pomocnih poziva - oko 2x brze
        $rb = New-Object System.Text.StringBuilder
        $anch = New-Object System.Collections.ArrayList                    # slike na listu: @{ R; C; Key }
        $picCols = @{}
        $r = 1
        foreach ($ln in $lines) {
            $r++
            if ($ln.Kind -eq 'gap') { continue }
            if ($ln.Kind -eq 'title') {
                $st = 5 + 3 * $ln.Pal
                [void]$sd.Append('<row r="' + $r + '" ht="20" customHeight="1">')
                [void]$sd.Append(('<c r="{0}" t="inlineStr" s="{1}"><is><t xml:space="preserve">{2}</t></is></c>' -f ($colNames[0] + $r), $st, (ConvertTo-XmlText $ln.Text)))
                for ($c = 1; $c -lt $nCol; $c++) { [void]$sd.Append(('<c r="{0}" s="{1}"/>' -f ($colNames[$c] + $r), $st)) }      # boja preko cijelog reda
                [void]$sd.Append('</row>')
                continue
            }
            $pal = $ln.Pal
            $sBase = 0; $sDate = 2; $sAttr = ''
            if ($pal -ge 0) { $sBase = 3 + 3 * $pal; $sDate = 4 + 3 * $pal; $sAttr = ' s="' + $sBase + '"' }
            elseif ($picPx -gt 0) { $sAttr = ' s="0"' }                     # sa slikama: stil 0 izricito (i LibreOffice centrira tekst)
            $vals = $ln.Vals
            [void]$rb.Clear()
            $nl = 1
            $hasPic = $false
            for ($c = 0; $c -lt $nCol; $c++) {
                $v = $vals[$c]
                if ($v -is [string] -and $v.Length -gt 5 -and $v[0] -eq [char]1 -and $v.StartsWith($picMark)) {
                    # slika artikla: celija ostaje prazna (u grupi obojena), slika se postavi preko nje
                    $picCols[$c] = $true
                    if ($picPx -gt 0) { [void]$anch.Add(@{ R = $r; C = $c; Key = $v.Substring($picMark.Length) }); $hasPic = $true }
                    if ($sBase) { [void]$rb.Append('<c r="' + [string]$colNames[$c] + [string]$r + '" s="' + [string]$sBase + '"/>') }
                    continue
                }
                if ($null -eq $v -or $v -is [System.DBNull]) {
                    if ($sBase) { [void]$rb.Append('<c r="' + [string]$colNames[$c] + [string]$r + '" s="' + [string]$sBase + '"/>') }      # u grupi: i prazna celija je obojena
                    continue
                }
                $isText = $true
                if ($v -is [string]) { $t = $v.Trim(); if ($t -match '[\x00-\x08\x0B\x0C\x0E-\x1F]') { $t = [regex]::Replace($t, '[\x00-\x08\x0B\x0C\x0E-\x1F]', '') } }
                elseif ($v -is [datetime]) {
                    $isText = $false
                    $dStyle = $sDate
                    if ($pal -lt 0 -and $v.TimeOfDay.Ticks -eq 0) { $dStyle = $XS.DateOnly }      # datum bez vremena (1.13.0)
                    [void]$rb.Append('<c r="' + [string]$colNames[$c] + [string]$r + '" s="' + [string]$dStyle + '"><v>' + [string]$v.ToOADate().ToString($inv) + '</v></c>')
                    $len = 16; if ($dStyle -eq $XS.DateOnly) { $len = 11 }
                }
                elseif ($v -is [bool]) { if ($v) { $t = 'DA' } else { $t = 'NE' } }
                elseif ($v -is [CerAkcPrice]) {
                    # cijena sa akcijskim popustom (Cer IT 3.42.0 / skripta 1.22.0): stara precrtana (siva, sitnije) i nova crvena, desno
                    $isText = $false
                    $to = $v.Old.ToString('N2', $akcCul); $tn = $v.New.ToString('N2', $akcCul)
                    $sAkc = $XS.AkcR; if ($pal -ge 0) { $sAkc = $XS.AkcR + 1 + $pal }
                    [void]$rb.Append('<c r="' + [string]$colNames[$c] + [string]$r + '" t="inlineStr" s="' + [string]$sAkc + '"><is>' +
                        '<r><rPr><strike/><sz val="9"/><color rgb="FF8C8C8C"/><rFont val="Calibri"/><family val="2"/></rPr><t xml:space="preserve">' + $to + '</t></r>' +
                        '<r><rPr><b/><sz val="11"/><color rgb="FFD32F2F"/><rFont val="Calibri"/><family val="2"/></rPr><t xml:space="preserve">  ' + $tn + '</t></r></is></c>')
                    $len = $to.Length + $tn.Length + 2
                }
                elseif ($v -is [decimal] -or $v -is [int] -or $v -is [double] -or $v -is [long] -or $v -is [int16] -or $v -is [byte] -or $v -is [single]) {
                    $isText = $false
                    $t = ([System.IConvertible]$v).ToString($inv)
                    [void]$rb.Append('<c r="' + [string]$colNames[$c] + [string]$r + '"' + [string]$sAttr + '><v>' + [string]$t + '</v></c>')
                    $len = $t.Length
                }
                else { $t = ([string]$v).Trim(); if ($t -match '[\x00-\x08\x0B\x0C\x0E-\x1F]') { $t = [regex]::Replace($t, '[\x00-\x08\x0B\x0C\x0E-\x1F]', '') } }
                if ($isText) {
                    if ($t.Length -eq 0) {
                        if ($sBase) { [void]$rb.Append('<c r="' + [string]$colNames[$c] + [string]$r + '" s="' + [string]$sBase + '"/>') }
                        continue
                    }
                    if ($t.IndexOf("`n") -ge 0) {
                        # vise redova u celiji: prelom teksta, visina reda po broju redova (i dugih redova koji se prelome)
                        $t = $t -replace "\r\n", "`n"
                        [void]$rb.Append('<c r="' + [string]$colNames[$c] + [string]$r + '" s="' + [string]$XS.Wrap + '" t="inlineStr"><is><t xml:space="preserve">' + [System.Security.SecurityElement]::Escape($t) + '</t></is></c>')
                        $cw = [Math]::Max(10, $multiW[$c])
                        $n = 0
                        foreach ($l2 in ($t -split "`n")) { $n += [Math]::Max(1, [int][Math]::Ceiling($l2.Length / [double]($cw - 1))) }
                        if ($n -gt $nl) { $nl = $n }
                        $len = $cw - 2
                    } else {
                        [void]$rb.Append('<c r="' + [string]$colNames[$c] + [string]$r + '" t="inlineStr"' + [string]$sAttr + '><is><t xml:space="preserve">' + [System.Security.SecurityElement]::Escape($t) + '</t></is></c>')
                        $len = $t.Length
                    }
                }
                if ($len + 2 -gt $widths[$c]) { $cap = 60; if ($multiW[$c] -gt 0) { $cap = 100 }; $widths[$c] = [Math]::Min($cap, $len + 2) }
            }
            if ($hasPic) { [void]$sd.Append('<row r="').Append($r).Append('" ht="').Append(([Math]::Max(15 * $nl + 2, $picRowPt)).ToString($inv)).Append('" customHeight="1">') }
            elseif ($nl -gt 1) { [void]$sd.Append('<row r="').Append($r).Append('" ht="').Append(15 * $nl + 2).Append('" customHeight="1">') }
            else { [void]$sd.Append('<row r="').Append($r).Append('">') }
            [void]$sd.Append($rb.ToString()).Append('</row>')
        }
        $nRow = [Math]::Max(1, $r)
        # 1.32.0: zarada (RUC) ispod tabele zadnjeg lista sa podacima - prazan red, pa natpis (spojene prve kolone) i iznos u boji zarade
        $endRow = $nRow; $merges = New-Object System.Collections.ArrayList
        if ($null -ne $extra -and $null -ne $extra.Foot -and $nCol -ge 2 -and [object]::ReferenceEquals($spec, $mainLast)) {
            $lc = [Math]::Max(1, [Math]::Min(3, $nCol - 1))                    # natpis preko prvih $lc kolona, iznos u sljedecoj
            $fr = $nRow + 1
            foreach ($ft in @($extra.Foot)) {
                $fr++
                $ls = $(if ($ft.Big) { $XS.FootBigLbl } else { $XS.FootLbl })
                $vs = $(if ($ft.Kind -eq 'pct') { $XS.FootPct } elseif ($ft.Big) { $XS.FootBigNum } else { $XS.FootNum })
                [void]$sd.Append('<row r="' + $fr + '" ht="' + $(if ($ft.Big) { '22' } else { '18' }) + '" customHeight="1">' + (New-XlsxCell ($colNames[0] + $fr) ([string]$ft.Label) $ls))
                for ($c = 1; $c -lt $lc; $c++) { [void]$sd.Append('<c r="' + $colNames[$c] + $fr + '" s="' + $ls + '"/>') }
                [void]$sd.Append((New-XlsxCell ($colNames[$lc] + $fr) $ft.Value $vs) + '</row>')
                if ($lc -gt 1) { [void]$merges.Add($colNames[0] + $fr + ':' + $colNames[$lc - 1] + $fr) }
            }
            if ($widths[$lc] -lt 17) { $widths[$lc] = 17 }
            if ($lc -eq 1 -and $widths[0] -lt 30) { $widths[0] = 30 }
            $endRow = $fr
        }

        $cols = New-Object System.Text.StringBuilder
        for ($c = 0; $c -lt $nCol; $c++) {
            if ($picCols.ContainsKey($c)) { $widths[$c] = $(if ($picPx -gt 0) { [Math]::Max($picColW, $headers[$c].Length + 3) } else { $headers[$c].Length + 5 }) }
            [void]$cols.Append(('<col min="{0}" max="{0}" width="{1}" customWidth="1"/>' -f ($c + 1), $widths[$c]))
        }
        $range = 'A1:' + $lastCol + $nRow
        $sel = ''
        if ($sheets.Count -eq 0) { $sel = ' tabSelected="1"' }
        $pr = ''
        if ($spec.Tab) { $pr = '<sheetPr><tabColor rgb="' + $spec.Tab + '"/></sheetPr>' }
        elseif ($null -ne $extra -and $null -ne $extra.Mark) { $pr = '<sheetPr><tabColor rgb="' + $extra.Mark.Color + '"/></sheetPr>' }      # 1.33.0: boja sektora
        if ($null -ne $extra -and $null -ne $extra.Mark) { [void]$anch.Add(@{ R = 1; C = $nCol; Key = '__sektor__'; Mark = $true }) }     # znak desno od zaglavlja
        [void]$filters.Add(@{ Idx = $sheets.Count; Ref = ("'" + $spec.Name.Replace("'", "''") + "'!" + '$A$1:$' + $lastCol + '$' + $nRow) })
        [void]$sheets.Add(@{ Name = $spec.Name; Xml = ($head +
            '<worksheet xmlns="' + $nsMain + '" xmlns:r="' + $nsRel + '">' + $pr +
            '<dimension ref="' + $(if ($endRow -gt $nRow) { 'A1:' + $lastCol + $endRow } else { $range }) + '"/>' +
            '<sheetViews><sheetView' + $sel + ' workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>' +
            '<sheetFormatPr defaultRowHeight="15"/>' +
            '<cols>' + $cols.ToString() + '</cols>' +
            '<sheetData>' + $sd.ToString() + '</sheetData>' +
            '<autoFilter ref="' + $range + '"/>' +
            $(if ($merges.Count -gt 0) { '<mergeCells count="' + $merges.Count + '">' + (-join ($merges | ForEach-Object { '<mergeCell ref="' + $_ + '"/>' })) + '</mergeCells>' } else { '' }) +
            $(if ($anch.Count -gt 0) { '<drawing r:id="rId1"/>' } else { '' }) +
            '</worksheet>'); An = $null; Pics = $anch; PicW = $widths })
    }
    # stilovi: 0 obicno, 1 zaglavlje, 2 datum; za svaku boju palete k: 3+3k stavka, 4+3k stavka-datum, 5+3k naslov grupe
    $fills = New-Object System.Text.StringBuilder
    $xfs = New-Object System.Text.StringBuilder
    for ($k = 0; $k -lt $XlsxPalette.Count; $k++) {
        [void]$fills.Append('<fill><patternFill patternType="solid"><fgColor rgb="' + $XlsxPalette[$k][0] + '"/><bgColor indexed="64"/></patternFill></fill>')
        [void]$fills.Append('<fill><patternFill patternType="solid"><fgColor rgb="' + $XlsxPalette[$k][1] + '"/><bgColor indexed="64"/></patternFill></fill>')
        $fl = 3 + 2 * $k; $fs = 4 + 2 * $k
        [void]$xfs.Append('<xf numFmtId="0" fontId="0" fillId="' + $fl + '" borderId="0" xfId="0" applyFill="1"/>')
        [void]$xfs.Append('<xf numFmtId="164" fontId="0" fillId="' + $fl + '" borderId="0" xfId="0" applyNumberFormat="1" applyFill="1"/>')
        [void]$xfs.Append('<xf numFmtId="0" fontId="1" fillId="' + $fs + '" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment vertical="center"/></xf>')
    }
    # listovi Sumarno i Analitika po izboru (1.13.0)
    if ($null -ne $extra -and $null -ne $extra.Summary -and @($extra.Summary).Count -gt 0) {
        [void]$sheets.Add(@{ Name = 'Sumarno'; Xml = ($head + (New-XlsxBlocksXml $extra.Summary)); An = $null })
    }
    if ($null -ne $extra -and $null -ne $extra.Analytics -and @($extra.Analytics.Charts).Count + @($extra.Analytics.Kpis).Count -gt 0) {
        $an = New-XlsxAnalytics $extra.Analytics 'Analitika'
        [void]$sheets.Add(@{ Name = 'Analitika'; Xml = ($head + $an.Xml); An = $an })
    }

    $parts = [ordered]@{}
    $ct = New-Object System.Text.StringBuilder
    [void]$ct.Append($head + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
        '<Default Extension="xml" ContentType="application/xml"/>' +
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
        '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>')
    $wbSheets = New-Object System.Text.StringBuilder
    $wbRels = New-Object System.Text.StringBuilder
    $nChart = 0; $nDraw = 0
    $media = @{}; $nMedia = 0
    for ($si = 0; $si -lt $sheets.Count; $si++) {
        $sh = $sheets[$si]; $n = $si + 1
        [void]$ct.Append('<Override PartName="/xl/worksheets/sheet' + $n + '.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>')
        [void]$wbSheets.Append('<sheet name="' + (ConvertTo-XmlText $sh.Name) + '" sheetId="' + $n + '" r:id="rId' + $n + '"/>')
        [void]$wbRels.Append('<Relationship Id="rId' + $n + '" Type="' + $nsRel + '/worksheet" Target="worksheets/sheet' + $n + '.xml"/>')
        $parts['xl/worksheets/sheet' + $n + '.xml'] = $sh.Xml
        if ($null -ne $sh.Pics -and $sh.Pics.Count -gt 0) {
            # slike artikala (3.37.0): crtez lista + slike (svaka slika jednom u fajlu, i kad se ponavlja)
            $nDraw++
            [void]$ct.Append('<Override PartName="/xl/drawings/drawing' + $nDraw + '.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>')
            $parts['xl/worksheets/_rels/sheet' + $n + '.xml.rels'] = $head +
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
                '<Relationship Id="rId1" Type="' + $nsRel + '/drawing" Target="../drawings/drawing' + $nDraw + '.xml"/></Relationships>'
            $dx = New-Object System.Text.StringBuilder
            $dr = New-Object System.Text.StringBuilder
            $rid = @{}
            $picId = 1
            [void]$dx.Append('<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="' + $nsRel + '">')
            foreach ($an in $sh.Pics) {
                $key = [string]$an.Key
                if ($an.Mark) {
                    # 1.33.0: znak sektora (PNG) u prvoj koloni iza tabele, u redu zaglavlja; ne pomjera se sa celijama
                    if (-not $media.ContainsKey($key)) { $nMedia++; $media[$key] = @{ Name = 'image' + $nMedia + '.png'; Png = $true }; $parts['xl/media/' + $media[$key].Name] = [byte[]]$extra.Mark.Png }
                    if (-not $rid.ContainsKey($key)) { $rid[$key] = 'rId' + ($rid.Count + 1); [void]$dr.Append('<Relationship Id="' + $rid[$key] + '" Type="' + $nsRel + '/image" Target="../media/' + $media[$key].Name + '"/>') }
                    $picId++
                    [void]$dx.Append('<xdr:oneCellAnchor><xdr:from><xdr:col>' + [int]$an.C + '</xdr:col><xdr:colOff>' + (6 * 9525) + '</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>' + (2 * 9525) + '</xdr:rowOff></xdr:from>' +
                        '<xdr:ext cx="' + (22 * 9525) + '" cy="' + (22 * 9525) + '"/>' +
                        '<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="' + $picId + '" name="' + (ConvertTo-XmlText ('Sektor ' + $extra.Mark.Name)) + '" descr="' + (ConvertTo-XmlText $extra.Mark.Name) + '"/><xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr>' +
                        '<xdr:blipFill><a:blip r:embed="' + $rid[$key] + '"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>' +
                        '<xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="' + (22 * 9525) + '" cy="' + (22 * 9525) + '"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic>' +
                        '<xdr:clientData/></xdr:oneCellAnchor>')
                    continue
                }
                if (-not $media.ContainsKey($key)) {
                    $f = $null; if ($null -ne $pics.Files) { $f = $pics.Files[$key] }
                    $pd = $null; if ($null -ne $pics.Data) { $pd = $pics.Data[$key] }                 # vec pripremljena slika (server)
                    $media[$key] = $(if ($null -ne $pd) { @{ Bytes = $pd.Bytes; W = $pd.W; H = $pd.H } } elseif ($f) { Get-XlsxPicBytes ([string]$f) ([Math]::Min(400, 2 * $picPx)) } else { $null })
                    if ($null -ne $media[$key]) { $nMedia++; $media[$key].Name = 'image' + $nMedia + '.jpeg'; $parts['xl/media/' + $media[$key].Name] = $media[$key].Bytes }
                }
                $mi = $media[$key]
                if ($null -eq $mi) { continue }
                if (-not $rid.ContainsKey($key)) {
                    $rid[$key] = 'rId' + ($rid.Count + 1)
                    [void]$dr.Append('<Relationship Id="' + $rid[$key] + '" Type="' + $nsRel + '/image" Target="../media/' + $mi.Name + '"/>')
                }
                # slika u kvadratu $picPx (proporcije), na sredini celije; sidro preko dvije tacke iste celije = pomjera se i
                # mijenja velicinu sa celijom (sortiranje i filter u Excelu nose sliku sa redom)
                $sc = [Math]::Min($picPx / [double]$mi.W, $picPx / [double]$mi.H)
                $w = [Math]::Max(1, [int][Math]::Round($mi.W * $sc)); $h = [Math]::Max(1, [int][Math]::Round($mi.H * $sc))
                $cellW = [int]($sh.PicW[$an.C] * 7); $cellH = [int]($picPx + 10)
                $x1 = [Math]::Max(0, [int](($cellW - $w) / 2)); $y1 = [Math]::Max(0, [int](($cellH - $h) / 2))
                $picId++
                $rr = [int]$an.R - 1; $cc = [int]$an.C
                [void]$dx.Append('<xdr:twoCellAnchor editAs="twoCell"><xdr:from><xdr:col>' + $cc + '</xdr:col><xdr:colOff>' + ($x1 * 9525) + '</xdr:colOff><xdr:row>' + $rr + '</xdr:row><xdr:rowOff>' + ($y1 * 9525) + '</xdr:rowOff></xdr:from>' +
                    '<xdr:to><xdr:col>' + $cc + '</xdr:col><xdr:colOff>' + (($x1 + $w) * 9525) + '</xdr:colOff><xdr:row>' + $rr + '</xdr:row><xdr:rowOff>' + (($y1 + $h) * 9525) + '</xdr:rowOff></xdr:to>' +
                    '<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="' + $picId + '" name="Slika ' + $picId + '"/><xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr>' +
                    '<xdr:blipFill><a:blip r:embed="' + $rid[$key] + '"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>' +
                    '<xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="' + ($w * 9525) + '" cy="' + ($h * 9525) + '"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic>' +
                    '<xdr:clientData/></xdr:twoCellAnchor>')
            }
            [void]$dx.Append('</xdr:wsDr>')
            $parts['xl/drawings/drawing' + $nDraw + '.xml'] = $head + $dx.ToString()
            $parts['xl/drawings/_rels/drawing' + $nDraw + '.xml.rels'] = $head +
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + $dr.ToString() + '</Relationships>'
        }
        if ($null -ne $sh.An -and $sh.An.Charts.Count -gt 0) {
            $nDraw++
            [void]$ct.Append('<Override PartName="/xl/drawings/drawing' + $nDraw + '.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>')
            $parts['xl/worksheets/_rels/sheet' + $n + '.xml.rels'] = $head +
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
                '<Relationship Id="rId1" Type="' + $nsRel + '/drawing" Target="../drawings/drawing' + $nDraw + '.xml"/></Relationships>'
            $dr = New-Object System.Text.StringBuilder
            for ($k = 0; $k -lt $sh.An.Charts.Count; $k++) {
                $nChart++
                [void]$ct.Append('<Override PartName="/xl/charts/chart' + $nChart + '.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>')
                $parts['xl/charts/chart' + $nChart + '.xml'] = $head + $sh.An.Charts[$k]
                [void]$dr.Append('<Relationship Id="rId' + ($k + 1) + '" Type="' + $nsRel + '/chart" Target="../charts/chart' + $nChart + '.xml"/>')
            }
            $parts['xl/drawings/drawing' + $nDraw + '.xml'] = $head + $sh.An.Drawing
            $parts['xl/drawings/_rels/drawing' + $nDraw + '.xml.rels'] = $head +
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + $dr.ToString() + '</Relationships>'
        }
    }
    if ($nMedia -gt 0) { [void]$ct.Append('<Default Extension="jpeg" ContentType="image/jpeg"/>') }
    if ($null -ne $extra -and $null -ne $extra.Mark -and $nMedia -gt 0) { [void]$ct.Append('<Default Extension="png" ContentType="image/png"/>') }
    [void]$ct.Append('</Types>')
    [void]$wbRels.Append('<Relationship Id="rId' + ($sheets.Count + 1) + '" Type="' + $nsRel + '/styles" Target="styles.xml"/>')
    $parts['[Content_Types].xml'] = $ct.ToString()
    $parts['_rels/.rels'] = $head +
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="' + $nsRel + '/officeDocument" Target="xl/workbook.xml"/>' +
        '</Relationships>'
    $dn = New-Object System.Text.StringBuilder
    foreach ($fl in $filters) { [void]$dn.Append('<definedName name="_xlnm._FilterDatabase" localSheetId="' + $fl.Idx + '" hidden="1">' + (ConvertTo-XmlText $fl.Ref) + '</definedName>') }
    $parts['xl/workbook.xml'] = $head +
        '<workbook xmlns="' + $nsMain + '" xmlns:r="' + $nsRel + '">' +
        '<sheets>' + $wbSheets.ToString() + '</sheets>' +
        '<definedNames>' + $dn.ToString() + '</definedNames>' +
        '</workbook>'
    $parts['xl/_rels/workbook.xml.rels'] = $head +
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + $wbRels.ToString() + '</Relationships>'
    # stilovi: 0 obicno, 1 zaglavlje, 2 datum i vrijeme; paleta (3+3k stavka, 4+3k stavka-datum, 5+3k naslov grupe);
    # od 3+3*paleta: stilovi dodatnih listova i datum bez vremena ($XS, 1.13.0)
    $cellXfs = '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>' +
        '<xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/>' +
        '<xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>' + $xfs.ToString() + (Get-XlsxExtraXfs)
    if ($picPx -gt 0) {
        # sa slikama (3.37.0): tekst na sredini visine reda (pored slike), ne na dnu; postojeca poravnanja ostaju
        $cellXfs = [regex]::Replace($cellXfs, '<xf ([^>]*?)/>', '<xf $1 applyAlignment="1"><alignment vertical="center"/></xf>')
        $cellXfs = [regex]::Replace($cellXfs, '<alignment (?![^>]*vertical=)', '<alignment vertical="center" ')
    }
    $parts['xl/styles.xml'] = $head +
        '<styleSheet xmlns="' + $nsMain + '">' +
        '<numFmts count="2"><numFmt numFmtId="164" formatCode="dd.mm.yyyy hh:mm"/><numFmt numFmtId="165" formatCode="dd.mm.yyyy"/></numFmts>' +
        '<fonts count="9"><font><sz val="11"/><name val="Calibri"/><family val="2"/></font>' +
        '<font><b/><sz val="11"/><color rgb="FF201F21"/><name val="Calibri"/><family val="2"/></font>' +
        '<font><b/><sz val="14"/><color rgb="FF201F21"/><name val="Calibri"/><family val="2"/></font>' +
        '<font><sz val="9"/><color rgb="FF6B6B6B"/><name val="Calibri"/><family val="2"/></font>' +
        '<font><b/><sz val="16"/><color rgb="FF201F21"/><name val="Calibri"/><family val="2"/></font>' +
        '<font><b/><sz val="11"/><color rgb="FF0A6447"/><name val="Calibri"/><family val="2"/></font>' +
        '<font><b/><sz val="13"/><color rgb="FF0B7A54"/><name val="Calibri"/><family val="2"/></font>' +
        '<font><sz val="9"/><color rgb="FF0A6447"/><name val="Calibri"/><family val="2"/></font>' +
        '<font><b/><sz val="16"/><color rgb="FF0B7A54"/><name val="Calibri"/><family val="2"/></font></fonts>' +
        '<fills count="' + (6 + 2 * $XlsxPalette.Count) + '"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>' +
        '<fill><patternFill patternType="solid"><fgColor rgb="FFF7931D"/><bgColor indexed="64"/></patternFill></fill>' + $fills.ToString() +
        '<fill><patternFill patternType="solid"><fgColor rgb="FFF2F2F2"/><bgColor indexed="64"/></patternFill></fill>' +
        '<fill><patternFill patternType="solid"><fgColor rgb="FFFFF4E5"/><bgColor indexed="64"/></patternFill></fill>' +
        '<fill><patternFill patternType="solid"><fgColor rgb="FFE8F8F0"/><bgColor indexed="64"/></patternFill></fill></fills>' +
        '<borders count="4"><border><left/><right/><top/><bottom/><diagonal/></border>' +
        '<border><left/><right/><top style="thin"><color rgb="FFBFBFBF"/></top><bottom/><diagonal/></border>' +
        '<border><left style="thin"><color rgb="FFF2D1A8"/></left><right style="thin"><color rgb="FFF2D1A8"/></right><top style="thin"><color rgb="FFF2D1A8"/></top><bottom style="thin"><color rgb="FFF2D1A8"/></bottom><diagonal/></border>' +
        '<border><left style="thin"><color rgb="FFBFE8D4"/></left><right style="thin"><color rgb="FFBFE8D4"/></right><top style="thin"><color rgb="FFBFE8D4"/></top><bottom style="thin"><color rgb="FFBFE8D4"/></bottom><diagonal/></border></borders>' +
        '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"' + $(if ($picPx -gt 0) { ' applyAlignment="1"><alignment vertical="center"/></xf>' } else { '/>' }) + '</cellStyleXfs>' +
        '<cellXfs count="' + (3 + 3 * $XlsxPalette.Count + 15 + $XlsxPalette.Count + 7) + '">' + $cellXfs + '</cellXfs>' +
        '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>' +
        '</styleSheet>'

    if ($null -ne $FirmHead) { Set-XlsxLetterhead $parts $FirmHead }                     # 3.74.0 / 1.38.0: zaglavlje firme
    if ($null -ne $TblLook) { Set-XlsxTblLook $parts $TblLook $XlsxPalette.Count }          # 3.72.0 / 1.37.0: izgled tabele
    if ($null -ne $extra -and $null -ne $extra.ColHex) { Set-XlsxColHex $parts 'xl/worksheets/sheet1.xml' $extra.ColHex }      # 1.45.0
    $fs = [System.IO.File]::Open($path, [System.IO.FileMode]::Create, [System.IO.FileAccess]::Write)
    try {
        $zip = New-Object System.IO.Compression.ZipArchive($fs, [System.IO.Compression.ZipArchiveMode]::Create)
        try {
            foreach ($p in $parts.GetEnumerator()) {
                $entry = $zip.CreateEntry($p.Key, [System.IO.Compression.CompressionLevel]::Optimal)
                $st = $entry.Open()
                try {
                    if ($p.Value -is [byte[]]) { $bytes = $p.Value } else { $bytes = $utf8.GetBytes([string]$p.Value) }      # slika: bajtovi kakvi jesu
                    $st.Write($bytes, 0, $bytes.Length)
                } finally { $st.Dispose() }
            }
        } finally { $zip.Dispose() }
    } finally { $fs.Dispose() }
}

# ---------- dodatni listovi Excela (1.13.0): Sumarno (tabele po kriterijumima) i Analitika (pokazatelji i grafikoni) ----------
# Indeksi stilova (cellXfs) poslije 3 + 3 * paleta (27): brojevi, red UKUPNO, naslov, pokazatelji, procenat, datum bez vremena,
# tekst u vise redova (prelom)
# AkcR (3.42.0 / 1.22.0): cijena sa akcijom - tekst desno; AkcR + 1 + k = isto u boji palete k (grupe)
$XS = @{ Num = 27; Int = 28; TotTxt = 29; TotNum = 30; TotInt = 31; Title = 32; KpiLbl = 33; KpiVal = 34; KpiInt = 35; Pct = 36; TotPct = 37; Sub = 38; DateOnly = 39; Wrap = 40; AkcR = 41
         FootLbl = 50; FootNum = 51; FootPct = 52; FootBigLbl = 53; FootBigNum = 54; ProfLbl = 55; ProfVal = 56 }   # 1.32.0: zarada (poslije AkcR + paleta)
function Get-XlsxExtraXfs {
    # fontovi: 1 podebljano, 2 naslov 14, 3 sivo 9, 4 podebljano 16; fill 19 sivi (UKUPNO), 20 svijetlo narandzasti (pokazatelj);
    # border 1 linija iznad (UKUPNO), 2 okvir (pokazatelj); numFmt 4 = #,##0.00, 3 = #,##0, 2 = 0.00, 165 = dd.mm.yyyy
    $f1 = 3 + 2 * $XlsxPalette.Count; $f2 = $f1 + 1
    return '<xf numFmtId="4" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>' +
           '<xf numFmtId="3" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>' +
           '<xf numFmtId="0" fontId="1" fillId="' + $f1 + '" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1"/>' +
           '<xf numFmtId="4" fontId="1" fillId="' + $f1 + '" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1"/>' +
           '<xf numFmtId="3" fontId="1" fillId="' + $f1 + '" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1"/>' +
           '<xf numFmtId="0" fontId="2" fillId="0" borderId="0" xfId="0" applyFont="1"/>' +
           '<xf numFmtId="0" fontId="3" fillId="' + $f2 + '" borderId="2" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="bottom" wrapText="1"/></xf>' +
           '<xf numFmtId="4" fontId="4" fillId="' + $f2 + '" borderId="2" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>' +
           '<xf numFmtId="3" fontId="4" fillId="' + $f2 + '" borderId="2" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>' +
           '<xf numFmtId="2" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>' +
           '<xf numFmtId="2" fontId="1" fillId="' + $f1 + '" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1"/>' +
           '<xf numFmtId="0" fontId="3" fillId="0" borderId="0" xfId="0" applyFont="1"/>' +
           '<xf numFmtId="165" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>' +
           '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf>' +
           '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment horizontal="right"/></xf>' +
           (-join (0..($XlsxPalette.Count - 1) | ForEach-Object { '<xf numFmtId="0" fontId="0" fillId="' + (3 + 2 * $_) + '" borderId="0" xfId="0" applyFill="1" applyAlignment="1"><alignment horizontal="right"/></xf>' })) +
           (Get-XlsxProfitXfs)
}
# 1.32.0: zarada - fontovi 5 (podebljano zeleno), 6 (podebljano 13 zeleno), 7 (sitno zeleno), 8 (podebljano 16 zeleno); fill $f3 svijetlo zelena,
# border 3 zeleni okvir. Redom: FootLbl, FootNum, FootPct, FootBigLbl, FootBigNum, ProfLbl, ProfVal ($XS)
function Get-XlsxProfitXfs {
    $f3 = 5 + 2 * $XlsxPalette.Count
    return '<xf numFmtId="0" fontId="5" fillId="' + $f3 + '" borderId="3" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center"/></xf>' +
           '<xf numFmtId="4" fontId="5" fillId="' + $f3 + '" borderId="3" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>' +
           '<xf numFmtId="2" fontId="5" fillId="' + $f3 + '" borderId="3" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>' +
           '<xf numFmtId="0" fontId="6" fillId="' + $f3 + '" borderId="3" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center"/></xf>' +
           '<xf numFmtId="4" fontId="6" fillId="' + $f3 + '" borderId="3" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>' +
           '<xf numFmtId="0" fontId="7" fillId="' + $f3 + '" borderId="3" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="bottom" wrapText="1"/></xf>' +
           '<xf numFmtId="4" fontId="8" fillId="' + $f3 + '" borderId="3" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>'
}
function Test-XlsxNum($v) { return ($v -is [byte] -or $v -is [int16] -or $v -is [int] -or $v -is [long] -or $v -is [decimal] -or $v -is [double] -or $v -is [single] -or $v -is [CerAkcPrice]) }
# Celija dodatnog lista: prazno / datum / broj / tekst, sa stilom ($s = 0: bez stila)
function New-XlsxCell([string]$ref, $v, [int]$s) {
    $sa = $(if ($s) { ' s="' + $s + '"' } else { '' })
    if ($null -eq $v -or $v -is [DBNull] -or ($v -is [string] -and -not $v)) { if ($s) { return '<c r="' + $ref + '"' + $sa + '/>' } else { return '' } }
    if ($v -is [datetime]) { return '<c r="' + $ref + '"' + $sa + '><v>' + $v.ToOADate().ToString([Globalization.CultureInfo]::InvariantCulture) + '</v></c>' }
    if (Test-XlsxNum $v) { return '<c r="' + $ref + '"' + $sa + '><v>' + ([IConvertible]$v).ToString([Globalization.CultureInfo]::InvariantCulture) + '</v></c>' }
    return '<c r="' + $ref + '" t="inlineStr"' + $sa + '><is><t xml:space="preserve">' + (ConvertTo-XmlText ([string]$v)) + '</t></is></c>'
}
function Get-XlsxShownLen($v, [string]$kind) {
    if ($null -eq $v -or $v -is [DBNull]) { return 0 }
    if (Test-XlsxNum $v) { return ([decimal]$v).ToString($(if ($kind -eq 'int') { 'N0' } else { 'N2' }), [Globalization.CultureInfo]::GetCultureInfo('en-US')).Length }
    return ([string]$v).Length
}
# List Sumarno: blokovi @{ Title; Headers; Kinds (text / num / int / pct po koloni); Rows; Total (niz ili $null) }, jedan ispod drugog
function New-XlsxBlocksXml($blocks) {
    $sd = New-Object System.Text.StringBuilder
    $w = New-Object 'int[]' 30
    $r = 0; $maxC = 1
    foreach ($b in $blocks) {
        $n = [Math]::Min(30, @($b.Headers).Count); if ($n -gt $maxC) { $maxC = $n }
        $r++; [void]$sd.Append('<row r="' + $r + '" ht="22" customHeight="1">' + (New-XlsxCell "A$r" ([string]$b.Title) $XS.Title) + '</row>')
        $r++; [void]$sd.Append('<row r="' + $r + '">')
        for ($c = 0; $c -lt $n; $c++) {
            [void]$sd.Append((New-XlsxCell ((Get-XlsxColName $c) + $r) ([string]$b.Headers[$c]) 1))
            $w[$c] = [Math]::Max($w[$c], ([string]$b.Headers[$c]).Length + 2)
        }
        [void]$sd.Append('</row>')
        $lines = New-Object System.Collections.ArrayList
        foreach ($vals in $b.Rows) { [void]$lines.Add(@{ V = $vals; T = $false }) }
        if ($null -ne $b.Total) { [void]$lines.Add(@{ V = $b.Total; T = $true }) }
        foreach ($ln in $lines) {
            $r++; [void]$sd.Append('<row r="' + $r + '">')
            for ($c = 0; $c -lt $n; $c++) {
                $k = [string]$b.Kinds[$c]; $v = $ln.V[$c]
                $s = $(if ($ln.T) { switch ($k) { 'num' { $XS.TotNum } 'int' { $XS.TotInt } 'pct' { $XS.TotPct } default { $XS.TotTxt } } }
                       else { switch ($k) { 'num' { $XS.Num } 'int' { $XS.Int } 'pct' { $XS.Pct } default { 0 } } })
                [void]$sd.Append((New-XlsxCell ((Get-XlsxColName $c) + $r) $v $s))
                $w[$c] = [Math]::Min(60, [Math]::Max($w[$c], (Get-XlsxShownLen $v $k) + 2))
            }
            [void]$sd.Append('</row>')
        }
        $r++                                                              # prazan red izmedju tabela
    }
    $cols = New-Object System.Text.StringBuilder
    for ($c = 0; $c -lt $maxC; $c++) { [void]$cols.Append('<col min="' + ($c + 1) + '" max="' + ($c + 1) + '" width="' + [Math]::Max(10, $w[$c]) + '" customWidth="1"/>') }
    return '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
           '<dimension ref="A1:' + (Get-XlsxColName ($maxC - 1)) + [Math]::Max(1, $r) + '"/><sheetViews><sheetView workbookViewId="0"/></sheetViews>' +
           '<sheetFormatPr defaultRowHeight="15"/><cols>' + $cols.ToString() + '</cols><sheetData>' + $sd.ToString() + '</sheetData></worksheet>'
}
# Boje grafikona (bez teme Excela): narandzasta Cer IT, plava, zelena, ljubicasta, crvena, roza, siva, zuta, tirkizna, lila
$ChartColors = @('F7931D', '378ADD', '1D9E75', '7F77DD', 'D85A30', 'C2185B', '8C8C8C', 'E8B400', '2BB3C0', 'B57EDC')
function Get-XlsxChartTx([int]$sz, [bool]$bold) {
    return '<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="' + $sz + '"' + $(if ($bold) { ' b="1"' } else { ' b="0"' }) +
           '><a:solidFill><a:srgbClr val="404040"/></a:solidFill></a:defRPr></a:pPr><a:endParaRPr lang="en-US"/></a:p></c:txPr>'
}
# Jedan grafikon (DrawingML): $ch = @{ Type = bar (vodoravne trake) / col (stubci) / line / pie / doughnut; Title; Name; Cats; Vals }
# $catRef / $valRef / $nameRef = opsezi celija na listu Analitika (Excel crta iz celija, bez kesa)
function New-XlsxChartXml($ch, [string]$catRef, [string]$valRef, [string]$nameRef) {
    $nsC = 'http://schemas.openxmlformats.org/drawingml/2006/chart'; $nsA = 'http://schemas.openxmlformats.org/drawingml/2006/main'
    $nsR = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    $title = '<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="1200" b="1"/></a:pPr><a:r><a:rPr lang="en-US" sz="1200" b="1">' +
             '<a:solidFill><a:srgbClr val="303030"/></a:solidFill></a:rPr><a:t>' + (ConvertTo-XmlText ([string]$ch.Title)) + '</a:t></a:r></a:p></c:rich></c:tx>' +
             '<c:overlay val="0"/></c:title><c:autoTitleDeleted val="0"/>'
    $ser0 = '<c:idx val="0"/><c:order val="0"/><c:tx><c:strRef><c:f>' + (ConvertTo-XmlText $nameRef) + '</c:f></c:strRef></c:tx>'
    $cat = '<c:cat><c:strRef><c:f>' + (ConvertTo-XmlText $catRef) + '</c:f></c:strRef></c:cat>'
    $val = '<c:val><c:numRef><c:f>' + (ConvertTo-XmlText $valRef) + '</c:f></c:numRef></c:val>'
    $noFill = '<c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>'
    $legend = ''
    $type = [string]$ch.Type
    if ($type -eq 'pie' -or $type -eq 'doughnut') {
        $dpt = New-Object System.Text.StringBuilder
        for ($i = 0; $i -lt @($ch.Vals).Count; $i++) {
            [void]$dpt.Append('<c:dPt><c:idx val="' + $i + '"/><c:bubble3D val="0"/><c:spPr><a:solidFill><a:srgbClr val="' + $ChartColors[$i % $ChartColors.Count] +
                              '"/></a:solidFill><a:ln w="12700"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:ln></c:spPr></c:dPt>')
        }
        $lbl = '<c:dLbls><c:numFmt formatCode="0%" sourceLinked="0"/>' + $noFill + (Get-XlsxChartTx 900 $true) +
               '<c:showLegendKey val="0"/><c:showVal val="0"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="1"/><c:showBubbleSize val="0"/><c:showLeaderLines val="1"/></c:dLbls>'
        $ser = '<c:ser>' + $ser0 + $dpt.ToString() + $lbl + $cat + $val + '</c:ser>'
        $plot = $(if ($type -eq 'pie') { '<c:pieChart><c:varyColors val="1"/>' + $ser + '<c:firstSliceAng val="0"/></c:pieChart>' }
                  else { '<c:doughnutChart><c:varyColors val="1"/>' + $ser + '<c:firstSliceAng val="0"/><c:holeSize val="55"/></c:doughnutChart>' })
        $legend = '<c:legend><c:legendPos val="r"/><c:overlay val="0"/>' + (Get-XlsxChartTx 900 $false) + '</c:legend>'
    } else {
        $col = $ChartColors[0]
        $horiz = ($type -eq 'bar')
        $catPos = $(if ($horiz) { 'l' } else { 'b' }); $valPos = $(if ($horiz) { 'b' } else { 'l' })
        if ($type -eq 'line') {
            $ser = '<c:ser>' + $ser0 + '<c:spPr><a:ln w="28575" cap="rnd"><a:solidFill><a:srgbClr val="' + $col + '"/></a:solidFill><a:round/></a:ln></c:spPr>' +
                   '<c:marker><c:symbol val="circle"/><c:size val="5"/><c:spPr><a:solidFill><a:srgbClr val="' + $col + '"/></a:solidFill><a:ln><a:noFill/></a:ln></c:spPr></c:marker>' +
                   $cat + $val + '<c:smooth val="0"/></c:ser>'
            $plot = '<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>' + $ser + '<c:marker val="1"/><c:axId val="5101"/><c:axId val="5102"/></c:lineChart>'
        } else {
            $lbl = '<c:dLbls><c:numFmt formatCode="#,##0" sourceLinked="0"/>' + $noFill + (Get-XlsxChartTx 800 $false) +
                   '<c:dLblPos val="outEnd"/><c:showLegendKey val="0"/><c:showVal val="1"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/></c:dLbls>'
            $ser = '<c:ser>' + $ser0 + '<c:spPr><a:solidFill><a:srgbClr val="' + $col + '"/></a:solidFill></c:spPr><c:invertIfNegative val="0"/>' + $lbl + $cat + $val + '</c:ser>'
            $plot = '<c:barChart><c:barDir val="' + $type + '"/><c:grouping val="clustered"/><c:varyColors val="0"/>' + $ser +
                    '<c:gapWidth val="60"/><c:axId val="5101"/><c:axId val="5102"/></c:barChart>'
        }
        # trake i stubici bez negativnih vrijednosti: osa vrijednosti od 0 (1.14.0)
        $valMin = $(if ($type -ne 'line' -and @($ch.Vals | Where-Object { [decimal]$_ -lt 0 }).Count -eq 0) { '<c:min val="0"/>' } else { '' })
        $plot += '<c:catAx><c:axId val="5101"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="' + $catPos + '"/>' +
                 '<c:numFmt formatCode="General" sourceLinked="1"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/>' +
                 '<c:spPr><a:ln w="9525"><a:solidFill><a:srgbClr val="BFBFBF"/></a:solidFill></a:ln></c:spPr>' + (Get-XlsxChartTx 900 $false) +
                 '<c:crossAx val="5102"/><c:crosses val="autoZero"/><c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/></c:catAx>' +
                 '<c:valAx><c:axId val="5102"/><c:scaling><c:orientation val="minMax"/>' + $valMin + '</c:scaling><c:delete val="0"/><c:axPos val="' + $valPos + '"/>' +
                 '<c:majorGridlines><c:spPr><a:ln w="6350"><a:solidFill><a:srgbClr val="E6E6E6"/></a:solidFill></a:ln></c:spPr></c:majorGridlines>' +
                 '<c:numFmt formatCode="#,##0" sourceLinked="0"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/>' +
                 '<c:spPr><a:ln><a:noFill/></a:ln></c:spPr>' + (Get-XlsxChartTx 900 $false) +
                 '<c:crossAx val="5101"/><c:crosses val="autoZero"/><c:crossBetween val="between"/></c:valAx>'
    }
    return '<c:chartSpace xmlns:c="' + $nsC + '" xmlns:a="' + $nsA + '" xmlns:r="' + $nsR + '"><c:date1904 val="0"/><c:roundedCorners val="0"/>' +
           '<c:chart>' + $title + '<c:plotArea><c:layout/>' + $plot + '</c:plotArea>' + $legend + '<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart>' +
           '<c:spPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:ln w="9525"><a:solidFill><a:srgbClr val="D9D9D9"/></a:solidFill></a:ln></c:spPr></c:chartSpace>'
}
# List Analitika: naslov, pokazatelji (po 7 u redu), grafikoni po 2 u redu, ispod njih podaci za grafikone (Excel crta iz tih celija)
# $a = @{ Title; Subtitle; Kpis = @(@{ Label; Value; Int }); Charts = @(@{ Type; Title; Name; Cats; Vals }) }
function New-XlsxAnalytics($a, [string]$sheet) {
    $sd = New-Object System.Text.StringBuilder
    $q = "'" + $sheet.Replace("'", "''") + "'!"
    [void]$sd.Append('<row r="1" ht="22" customHeight="1">' + (New-XlsxCell 'A1' ([string]$a.Title) $XS.Title) + '</row>')
    [void]$sd.Append('<row r="2">' + (New-XlsxCell 'A2' ([string]$a.Subtitle) $XS.Sub) + '</row>')
    $kpis = @($a.Kpis); $r = 3
    for ($i = 0; $i -lt $kpis.Count; $i += 7) {
        $r++; [void]$sd.Append('<row r="' + $r + '" ht="30" customHeight="1">')
        for ($j = $i; $j -lt [Math]::Min($i + 7, $kpis.Count); $j++) {
            $kl = [string]$kpis[$j].Label
            if ($kpis[$j].Profit -and $null -ne $kpis[$j].SubPct) { $kl += '  ·  marža ' + ([decimal]$kpis[$j].SubPct).ToString('0.0', [Globalization.CultureInfo]::InvariantCulture) + ' %' }
            [void]$sd.Append((New-XlsxCell ((Get-XlsxColName ($j - $i)) + $r) $kl $(if ($kpis[$j].Profit) { $XS.ProfLbl } else { $XS.KpiLbl })))
        }
        [void]$sd.Append('</row>')
        $r++; [void]$sd.Append('<row r="' + $r + '" ht="30" customHeight="1">')
        for ($j = $i; $j -lt [Math]::Min($i + 7, $kpis.Count); $j++) {
            [void]$sd.Append((New-XlsxCell ((Get-XlsxColName ($j - $i)) + $r) $kpis[$j].Value $(if ($kpis[$j].Profit) { $XS.ProfVal } elseif ($kpis[$j].Int) { $XS.KpiInt } else { $XS.KpiVal })))
        }
        [void]$sd.Append('</row>')
    }
    $charts = @($a.Charts | Where-Object { $null -ne $_ -and @($_.Vals).Count -gt 0 })
    $top = $r + 1                                                         # 0-based red za prvi grafikon (jedan prazan red)
    $rowsCh = [int][Math]::Ceiling($charts.Count / 2.0)
    $r = $top + 20 * $rowsCh + 1
    $chartXml = New-Object System.Collections.ArrayList
    $dr = New-Object System.Text.StringBuilder
    if ($charts.Count -gt 0) {
        $r++; [void]$sd.Append('<row r="' + $r + '" ht="22" customHeight="1">' + (New-XlsxCell "A$r" 'Podaci za grafikone' $XS.Title) + '</row>')
    }
    for ($k = 0; $k -lt $charts.Count; $k++) {
        $ch = $charts[$k]
        $r += 2; [void]$sd.Append('<row r="' + $r + '">' + (New-XlsxCell "A$r" ([string]$ch.Title) $XS.TotTxt) + (New-XlsxCell "B$r" ([string]$ch.Name) $XS.TotTxt) + '</row>')
        $nameRef = $q + '$B$' + $r
        $r1 = $r + 1
        for ($i = 0; $i -lt @($ch.Vals).Count; $i++) {
            $r++; [void]$sd.Append('<row r="' + $r + '">' + (New-XlsxCell "A$r" ([string]$ch.Cats[$i]) 0) + (New-XlsxCell "B$r" $ch.Vals[$i] $XS.Num) + '</row>')
        }
        [void]$chartXml.Add((New-XlsxChartXml $ch ($q + '$A$' + $r1 + ':$A$' + $r) ($q + '$B$' + $r1 + ':$B$' + $r) $nameRef))
        $c0 = ($k % 2) * 7; $r0 = $top + 20 * [Math]::Floor($k / 2)
        [void]$dr.Append('<xdr:twoCellAnchor editAs="oneCell"><xdr:from><xdr:col>' + $c0 + '</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>' + $r0 + '</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>' +
                         '<xdr:to><xdr:col>' + ($c0 + 7) + '</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>' + ($r0 + 19) + '</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>' +
                         '<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="' + ($k + 2) + '" name="Grafikon ' + ($k + 1) + '"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>' +
                         '<xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">' +
                         '<c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="rId' + ($k + 1) + '"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>')
    }
    $cols = '<col min="1" max="1" width="34" customWidth="1"/><col min="2" max="14" width="17" customWidth="1"/>'
    $xml = '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
           '<dimension ref="A1:N' + [Math]::Max(1, $r) + '"/><sheetViews><sheetView showGridLines="0" workbookViewId="0"/></sheetViews>' +
           '<sheetFormatPr defaultRowHeight="15"/><cols>' + $cols + '</cols><sheetData>' + $sd.ToString() + '</sheetData>' +
           $(if ($charts.Count -gt 0) { '<drawing r:id="rId1"/>' } else { '' }) + '</worksheet>'
    $drawing = '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
               'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' + $dr.ToString() + '</xdr:wsDr>'
    return @{ Xml = $xml; Drawing = $drawing; Charts = $chartXml }
}

# ---------- izgled, sumarna tabela i analitika za bilo koju tabelu (Posalji na e-mail iz tabele, Vlastiti upit) ----------
# Isti kod je u Cer IT-u (06-Excel-i-email.ps1, 3.30) i u Posalji-Izvjestaje.ps1 (1.17.0). $heads = nazivi kolona,
# $rows = lista nizova vrijednosti; $gi = kolona po kojoj se grupise; $vi = brojcana kolona vrijednosti (-1 = broj redova).
function Test-GenNum($v) { return ($v -is [byte] -or $v -is [int16] -or $v -is [int] -or $v -is [long] -or $v -is [decimal] -or $v -is [double] -or $v -is [single] -or $v -is [CerAkcPrice]) }
function Get-GenKey($v) {
    if ($null -eq $v -or $v -is [System.DBNull]) { return '(prazno)' }
    if ($v -is [datetime]) { return $v.ToString('dd.MM.yyyy') }
    $s = ([string]$v).Trim()
    if (-not $s) { return '(prazno)' }
    return $s
}
function Format-GenLabel([string]$s, [int]$max = 40) { $s = $s.Trim(); if ($s.Length -gt $max) { return $s.Substring(0, $max - 1) + '…' }; return $s }
# Vrsta kolone: num (sve popunjene vrijednosti su brojevi), date (sve su datumi) ili text
function Get-GenColKinds([string[]]$heads, $rows) {
    $kinds = New-Object 'string[]' $heads.Count
    for ($c = 0; $c -lt $heads.Count; $c++) {
        $num = 0; $dat = 0; $txt = 0
        foreach ($vals in $rows) {
            $v = $vals[$c]
            if ($null -eq $v -or $v -is [System.DBNull] -or ($v -is [string] -and -not $v.Trim())) { continue }
            if (Test-GenNum $v) { $num++ } elseif ($v -is [datetime]) { $dat++ } else { $txt++ }
        }
        $kinds[$c] = $(if ($num -gt 0 -and $dat + $txt -eq 0) { 'num' } elseif ($dat -gt 0 -and $num + $txt -eq 0) { 'date' } else { 'text' })
    }
    return , $kinds
}
function Format-GenRows([int]$n) {
    if ($n % 10 -eq 1 -and $n % 100 -ne 11) { return "$n red" }
    if (($n % 10) -in 2..4 -and ($n % 100) -notin 12..14) { return "$n reda" }
    return "$n redova"
}
# Zbir po koloni $gi: kljuc -> @{ N = broj redova; S = zbirovi brojcanih kolona; V = vrijednost (kolona $vi ili broj redova) }
function Get-GenAgg($rows, [int]$gi, [int]$vi, $numIdx) {
    $agg = @{}
    foreach ($vals in $rows) {
        $k = Get-GenKey $vals[$gi]
        if (-not $agg.ContainsKey($k)) { $agg[$k] = @{ N = 0; S = @{}; V = [decimal]0 } }
        $a = $agg[$k]; $a.N++
        foreach ($c in $numIdx) { $v = $vals[$c]; if (Test-GenNum $v) { if (-not $a.S.ContainsKey($c)) { $a.S[$c] = [decimal]0 }; $a.S[$c] += [decimal]$v } }
        if ($vi -ge 0) { $v = $vals[$vi]; if (Test-GenNum $v) { $a.V += [decimal]$v } } else { $a.V += 1 }
    }
    return $agg
}
# Izgled tabele: grupe po koloni $gi (po nazivu; prazno na kraju), svaka svojom bojom
function Get-GenGroups([string[]]$heads, $rows, [int]$gi) {
    $groups = @{}
    foreach ($vals in $rows) {
        $k = Get-GenKey $vals[$gi]
        if (-not $groups.ContainsKey($k)) { $groups[$k] = New-Object System.Collections.ArrayList }
        [void]$groups[$k].Add($vals)
    }
    $list = New-Object System.Collections.ArrayList
    foreach ($k in @($groups.Keys | Sort-Object @{ Expression = { $_.StartsWith('(') } }, @{ Expression = { $_ } })) {      # (prazno), (bez ...) na kraju
        [void]$list.Add(@{ Key = $k; Title = "$($heads[$gi]): $k  ·  $(Format-GenRows $groups[$k].Count)"; Rows = $groups[$k] })
    }
    return , $list
}
# Sumarna tabela po koloni $gi: Redova, zbir brojcanih kolona (najvise 6), vrijednost (predzadnja) i Udio %
function Get-GenSummaryBlocks([string[]]$heads, $rows, [string[]]$kinds, [int]$gi, [int]$vi) {
    $numIdx = @(for ($c = 0; $c -lt $heads.Count; $c++) { if ($kinds[$c] -eq 'num' -and $c -ne $gi -and $c -ne $vi) { $c } }) | Select-Object -First 6
    $numIdx = @($numIdx)
    $agg = Get-GenAgg $rows $gi $vi $numIdx
    $tot = [decimal]0; $tN = 0; $tS = @{}
    foreach ($k in $agg.Keys) { $tot += $agg[$k].V; $tN += $agg[$k].N; foreach ($c in $numIdx) { if ($agg[$k].S.ContainsKey($c)) { $tS[$c] = [decimal]$tS[$c] + $agg[$k].S[$c] } } }
    $hdr = New-Object System.Collections.ArrayList; $knd = New-Object System.Collections.ArrayList
    [void]$hdr.Add($heads[$gi]); [void]$knd.Add('text')
    if ($vi -ge 0) { [void]$hdr.Add('Redova'); [void]$knd.Add('int') }
    foreach ($c in $numIdx) { [void]$hdr.Add($heads[$c]); [void]$knd.Add('num') }
    if ($vi -ge 0) { [void]$hdr.Add($heads[$vi]); [void]$knd.Add('num') } else { [void]$hdr.Add('Redova'); [void]$knd.Add('int') }
    [void]$hdr.Add('Udio %'); [void]$knd.Add('pct')
    $out = New-Object System.Collections.ArrayList
    foreach ($k in @($agg.Keys | Sort-Object { $agg[$_].V } -Descending)) {
        $a = $agg[$k]
        $row = New-Object System.Collections.ArrayList
        [void]$row.Add($k)
        if ($vi -ge 0) { [void]$row.Add([int]$a.N) }
        foreach ($c in $numIdx) { [void]$row.Add([decimal]$a.S[$c]) }
        if ($vi -ge 0) { [void]$row.Add([decimal]$a.V) } else { [void]$row.Add([int]$a.N) }
        [void]$row.Add($(if ($tot -ne 0) { [decimal][Math]::Round($a.V / $tot * 100, 2) } else { [decimal]0 }))
        [void]$out.Add($row.ToArray())
    }
    $trow = New-Object System.Collections.ArrayList
    [void]$trow.Add('UKUPNO')
    if ($vi -ge 0) { [void]$trow.Add([int]$tN) }
    foreach ($c in $numIdx) { [void]$trow.Add([decimal]$tS[$c]) }
    if ($vi -ge 0) { [void]$trow.Add($tot) } else { [void]$trow.Add([int]$tN) }
    [void]$trow.Add([decimal]100)
    $blocks = New-Object System.Collections.ArrayList
    [void]$blocks.Add(@{ Title = "Po koloni: $($heads[$gi])"; Headers = $hdr.ToArray(); Kinds = $knd.ToArray(); Rows = $out; Total = $trow.ToArray() })
    return , $blocks
}
# Prvih $n po vrijednosti + Ostalo (samo pozitivne); ulaz: lista @{ L; V }
function Get-GenTopShare($list, [int]$n = 7) {
    $pos = @($list | Where-Object { [decimal]$_.V -gt 0 } | Sort-Object { [decimal]$_.V } -Descending)
    $cats = New-Object System.Collections.ArrayList; $vals = New-Object System.Collections.ArrayList
    $rest = [decimal]0
    for ($i = 0; $i -lt $pos.Count; $i++) {
        if ($i -lt $n) { [void]$cats.Add((Format-GenLabel ([string]$pos[$i].L) 34)); [void]$vals.Add([decimal]$pos[$i].V) } else { $rest += [decimal]$pos[$i].V }
    }
    if ($rest -gt 0) { [void]$cats.Add('Ostalo'); [void]$vals.Add($rest) }
    return @{ Cats = $cats.ToArray(); Vals = $vals.ToArray() }
}
# Analitika: pokazatelji (redova, razlicitih, zbirovi brojcanih kolona) i grafikoni (top 10, udio, broj redova po grupi,
# po datumu iz prve kolone datuma, udio po koloni sa 2 - 12 razlicitih vrijednosti)
function New-GenAnalytics([string]$title, [string]$sub, [string[]]$heads, $rows, [string[]]$kinds, [int]$gi, [int]$vi) {
    $n = @($rows).Count
    $vname = $(if ($vi -ge 0) { $heads[$vi] } else { 'Broj redova' })
    $gname = $heads[$gi]
    $agg = Get-GenAgg $rows $gi $vi @()
    $kpis = New-Object System.Collections.ArrayList
    [void]$kpis.Add(@{ Label = 'Redova'; Value = $n; Int = $true })
    [void]$kpis.Add(@{ Label = "Različitih: $gname"; Value = $agg.Count; Int = $true })
    $shown = 0
    $sums = @{}
    for ($c = 0; $c -lt $heads.Count; $c++) {
        if ($kinds[$c] -ne 'num') { continue }
        $s = [decimal]0; foreach ($vals in $rows) { if (Test-GenNum $vals[$c]) { $s += [decimal]$vals[$c] } }
        $sums[$c] = $s
        if ($shown -lt 5 -or $c -eq $vi) { [void]$kpis.Add(@{ Label = "Zbir: $($heads[$c])"; Value = $s }); $shown++ }
    }
    if ($vi -ge 0 -and $n -gt 0) { [void]$kpis.Add(@{ Label = "Prosjek po redu: $vname"; Value = [decimal][Math]::Round([decimal]$sums[$vi] / $n, 2) }) }
    $charts = New-Object System.Collections.ArrayList
    $list = @($agg.Keys | ForEach-Object { @{ L = $_; V = $agg[$_].V } })
    $top = @($list | Where-Object { [decimal]$_.V -gt 0 } | Sort-Object { [decimal]$_.V } -Descending | Select-Object -First 10)
    if ($top.Count -gt 0) {
        [array]::Reverse($top)
        [void]$charts.Add(@{ Type = 'bar'; Title = "Top $($top.Count) - $gname ($vname)"; Name = $vname
                             Cats = @($top | ForEach-Object { Format-GenLabel ([string]$_.L) }); Vals = @($top | ForEach-Object { [decimal]$_.V }) })
    }
    $ts = Get-GenTopShare $list 7
    if ($ts.Vals.Count -gt 1) { [void]$charts.Add(@{ Type = 'pie'; Title = "Udio po koloni $gname ($vname)"; Name = $vname; Cats = $ts.Cats; Vals = $ts.Vals }) }
    if ($vi -ge 0) {
        $cnt = @($agg.Keys | Sort-Object { $agg[$_].N } -Descending | Select-Object -First 10)
        if ($cnt.Count -gt 0) {
            [void]$charts.Add(@{ Type = 'col'; Title = "Broj redova po koloni $gname"; Name = 'Redova'
                                 Cats = @($cnt | ForEach-Object { Format-GenLabel ([string]$_) 24 }); Vals = @($cnt | ForEach-Object { [decimal]$agg[$_].N }) })
        }
    }
    # po datumu (prva kolona datuma): po danima, preko 62 dana po mjesecima
    $di = -1; for ($c = 0; $c -lt $heads.Count; $c++) { if ($kinds[$c] -eq 'date') { $di = $c; break } }
    if ($di -ge 0) {
        $byDay = @{}
        foreach ($vals in $rows) {
            $d = $vals[$di]; if ($d -isnot [datetime]) { continue }
            $k = $d.Date
            if (-not $byDay.ContainsKey($k)) { $byDay[$k] = [decimal]0 }
            if ($vi -ge 0) { if (Test-GenNum $vals[$vi]) { $byDay[$k] += [decimal]$vals[$vi] } } else { $byDay[$k] += 1 }
        }
        $days = @($byDay.Keys | Sort-Object)
        if ($days.Count -gt 62) {
            $mo = [ordered]@{}
            foreach ($d in $days) { $k = $d.ToString('MM.yyyy'); if (-not $mo.Contains($k)) { $mo[$k] = [decimal]0 }; $mo[$k] += $byDay[$d] }
            [void]$charts.Add(@{ Type = 'col'; Title = "$vname po mjesecima ($($heads[$di]))"; Name = $vname; Cats = @($mo.Keys); Vals = @($mo.Values) })
        } elseif ($days.Count -gt 1) {
            [void]$charts.Add(@{ Type = 'line'; Title = "$vname po danima ($($heads[$di]))"; Name = $vname
                                 Cats = @($days | ForEach-Object { $_.ToString('dd.MM.') }); Vals = @($days | ForEach-Object { $byDay[$_] }) })
        }
    }
    # udio po prvoj drugoj tekstualnoj koloni sa 2 - 12 razlicitih vrijednosti (npr. DA / NE, status)
    for ($c = 0; $c -lt $heads.Count; $c++) {
        if ($c -eq $gi -or $kinds[$c] -ne 'text') { continue }
        $a2 = Get-GenAgg $rows $c $vi @()
        if ($a2.Count -lt 2 -or $a2.Count -gt 12) { continue }
        $ts2 = Get-GenTopShare @($a2.Keys | ForEach-Object { @{ L = $_; V = $a2[$_].V } }) 7
        if ($ts2.Vals.Count -gt 1) { [void]$charts.Add(@{ Type = 'doughnut'; Title = "Po koloni $($heads[$c]) ($vname)"; Name = $vname; Cats = $ts2.Cats; Vals = $ts2.Vals }) }
        break
    }
    return @{ Title = $title; Subtitle = $sub; Kpis = $kpis.ToArray(); Charts = $charts.ToArray() }
}
# Red UKUPNO: zbir brojcanih kolona, u prvoj koloni UKUPNO
function New-GenTotalRow([string[]]$heads, $rows, [string[]]$kinds) {
    $t = New-Object 'object[]' $heads.Count
    for ($c = 0; $c -lt $heads.Count; $c++) {
        if ($kinds[$c] -eq 'num' -and $c -gt 0) { $s = [decimal]0; foreach ($vals in $rows) { if (Test-GenNum $vals[$c]) { $s += [decimal]$vals[$c] } }; $t[$c] = $s }
        else { $t[$c] = '' }
    }
    $t[0] = 'UKUPNO'
    return , $t
}
# Prilog po izboru ($o: Layout = 'GRUPE', 'KARTICE' ili '', Gi, Vi, Analitika, Sumarno, Ukupno, Kinds - opciono): @{ Layout; Extra; Rows } za Write-Xlsx
function Get-GenXlsxParts([string]$title, [string]$sub, [string[]]$heads, $rows, $o) {
    $kinds = $o.Kinds                                                    # vrste kolona iz tipova (brze, 3.30.0 / 1.17.0)
    if ($null -eq $kinds -or @($kinds).Count -ne $heads.Count) { $kinds = Get-GenColKinds $heads $rows }
    $kinds = [string[]]$kinds
    $gi = [int]$o.Gi; $vi = [int]$o.Vi
    if ($gi -lt 0 -or $gi -ge $heads.Count) { $gi = 0 }
    if ($vi -ge $heads.Count -or ($vi -ge 0 -and $kinds[$vi] -ne 'num')) { $vi = -1 }
    $res = @{ Layout = $null; Extra = @{ Summary = $null; Analytics = $null }; Rows = $rows }
    if ($o.Layout -eq 'GRUPE') { $res.Layout = @{ Groups = (Get-GenGroups $heads $rows $gi); Gap = 1; TitleRow = $true } }
    elseif ($o.Layout -eq 'KARTICE') { $res.Layout = @{ Groups = (Get-GenGroups $heads $rows $gi); Gap = 1; TitleRow = $true; Sheets = $true } }      # svaka grupa na svom listu
    if ($o.Sumarno) { $res.Extra.Summary = Get-GenSummaryBlocks $heads $rows $kinds $gi $vi }
    if ($o.Analitika) { $res.Extra.Analytics = New-GenAnalytics "Analitika - $title" $sub $heads $rows $kinds $gi $vi }
    if ($o.Ukupno -and $null -eq $res.Layout) {
        $all = New-Object System.Collections.ArrayList
        foreach ($vals in $rows) { [void]$all.Add($vals) }
        [void]$all.Add((New-GenTotalRow $heads $rows $kinds))
        $res.Rows = $all
    }
    return $res
}

# Vlastiti upit: dozvoljen je samo JEDAN upit za citanje (SELECT ili WITH ... SELECT). Komentari, tekst pod navodnicima i
# [imena] se ne gledaju; zabranjene su naredbe koje mijenjaju podatke, bazu ili server. Vraca prazno (u redu) ili opis greske.
function Test-ReadOnlySql([string]$sql) {
    if (-not $sql -or -not $sql.Trim()) { return 'Upit je prazan.' }
    $s = [regex]::Replace($sql, '(?s)/\*.*?\*/', ' ')
    $s = [regex]::Replace($s, '--[^\r\n]*', ' ')
    $s = [regex]::Replace($s, "N?'(?:[^']|'')*'", ' 0 ')
    $s = [regex]::Replace($s, '\[[^\]]*\]', ' x ')
    $s = [regex]::Replace($s, '"[^"]*"', ' x ')
    if ($s -match "/\*|'|\[|""") { return 'Upit ima nezatvoren komentar, navodnik ili zagradu [ ].' }
    $s = $s.Trim().TrimEnd(';').Trim()
    if ($s.Contains(';')) { return 'Dozvoljen je samo jedan upit (bez ; između naredbi).' }
    if ($s -notmatch '^(?i)(SELECT|WITH)\b') { return 'Upit mora počinjati sa SELECT ili WITH (dozvoljeno je samo čitanje podataka).' }
    $rx = '(?i)\b(INSERT|UPDATE|DELETE|MERGE|DROP|ALTER|CREATE|TRUNCATE|EXEC|EXECUTE|GRANT|REVOKE|DENY|BACKUP|RESTORE|SHUTDOWN|KILL|DBCC|' +
          'OPENROWSET|OPENDATASOURCE|OPENQUERY|OPENXML|BULK|RECONFIGURE|USE|WAITFOR|INTO|DECLARE|SET|BEGIN|COMMIT|ROLLBACK|SAVE|GOTO|' +
          'RETURN|DISABLE|ENABLE|CURSOR|FETCH|DEALLOCATE|PRINT|RAISERROR|THROW|GO)\b|\b(xp|sp)_\w+'
    $bad = @([regex]::Matches($s, $rx) | ForEach-Object { $_.Value.ToUpper() } | Select-Object -Unique)
    if ($bad.Count -gt 0) { return "Nije dozvoljeno u vlastitom upitu: $($bad -join ', ') (dozvoljeno je samo čitanje: SELECT / WITH)." }
    return ''
}

# ---------- artikli za pravilo ----------
# Kolone koje se mogu izabrati u pravilu (Cer IT -> Operacije -> Izvjestaji -> pravilo). Kljuc = naziv u dbo._Izvjestaji_Pravila.acKolone.
# Izrazi su fiksni (nikad tekst iz baze ili od korisnika). Isti kljucevi i redoslijed su i u aplikaciji.
$ColCatalog = [ordered]@{
    'Ident'           = @('Ident',              'si.acIdent')
    'Naziv'           = @('Naziv',              'si.acName')
    'Klasifikacija'   = @('Klasifikacija',      'si.acClassif')
    'JM'              = @('JM',                 'si.acUM')
    'Zaliha'          = @('Zaliha',             'CAST(ISNULL(z.Zaliha, 0) AS decimal(19, 3))')
    # po jedna kolona za svaki objekat zalihe iz podesavanja slanja (1.16.0) - izraz pravi Get-ColSpecs
    'ZalihaObj'       = @('Zaliha u objektima', '')
    'Proizvodjac'     = @('Proizvođač',         'si.acFieldSA')
    'Brend'           = @('Brend',              'br.acValue')
    'Webshop'         = @('Webshop',            "CASE WHEN si.acWebShopItem = 'T' THEN 'DA' ELSE 'NE' END")
    'Aktivan'         = @('Aktivan',            "CASE WHEN si.acActive = 'T' THEN 'DA' ELSE 'NE' END")
    'ZakljucanaCijena' = @('Zaključana cijena', "CASE WHEN si.anMaxRebate = 0 THEN 'DA' ELSE 'NE' END")
    'Outlet'          = @('Outlet',             'ot.acValue')
    # cijena u objektima (tHE_SetItemPriceForWrh, poslije nivelacija); bez cijene objekta - sifarnik (anSalePrice = sa PDV, anRTPrice = bez PDV)
    'OsnovnaCijena'   = @('Cijena bez PDV',     'CAST(ISNULL(pw.CijenaBez, si.anRTPrice) AS decimal(19, 4))')
    'MPCijena'        = @('Cijena sa PDV',      'CAST(ISNULL(pw.CijenaSa, si.anSalePrice) AS decimal(19, 4))')
    # cijena sa aktivnim akcijskim popustom (1.22.0, kao u Cer IT Artiklima - OpArtFind.sql); izrazi traze spoj __AKJOIN__ (ac)
    'AkcCijenaSa'     = @('Cijena sa PDV (sa akcijom)', 'CAST(CASE WHEN ac.Popust IS NULL THEN ac.RedSa ELSE ROUND(ac.RedSa * (1 - ac.Popust / 100), 2) END AS decimal(19, 4))')
    'AkcCijenaBez'    = @('Cijena bez PDV (sa akcijom)', 'CAST(CASE WHEN ac.Popust IS NULL THEN ac.RedBez ELSE ROUND(ac.RedBez * (1 - ac.Popust / 100), 4) END AS decimal(19, 4))')
    'AkcPopust'       = @('Akcija %',           'CAST(ac.Popust AS decimal(9, 2))')
    'AkcDo'           = @('Akcija do',          'ac.Do')
    # 1.24.0 (Cer IT 3.49.0): marza % prodajne cijene bez PDV (anRTPriceP), u objektima pravila kao i cijena; bez cijene objekta - sifarnik
    'Marza'           = @('Marža %',            'CAST(ISNULL(pw.Marza, si.anRTPriceP) AS decimal(19, 2))')
    'Dobavljac'       = @('Primarni dobavljač', 'si.acSupplier')
    'SifraDob'        = @('Dobavljačeva šifra', 'si.acCode')
    'Barkod'          = @('Barkod',             'bc.acCode')
    'Uvoznik'         = @('Uvoznik',            'si.acFieldSB')
    'ZemljaPorijekla' = @('Zemlja porijekla',   'si.acFieldSC')
    'Sastav'          = @('Sastav',             'si.acFieldSD')
    'Unesen'          = @('Datum unosa',        'si.adTimeIns')
    # slika artikla (1.21.0): u upitu velicina slike u bajtovima, u Excelu slika (Get-ReportPics)
    'Slika'           = @('Slika artikla',      'CAST(ISNULL(DATALENGTH(si.acPicture), 0) AS int)')
}
$DefaultCols = @('Ident', 'Naziv', 'Klasifikacija', 'JM', 'Zaliha')

# Klasifikacije kao u Cer IT (Artikli): bez % = tacna klasifikacija, sa % = obrazac (P03% = sve sto pocinje sa P03).
$sqlItems = @'
SET NOCOUNT ON;
DECLARE @w TABLE (w varchar(30) COLLATE DATABASE_DEFAULT PRIMARY KEY);
INSERT INTO @w (w) SELECT DISTINCT LTRIM(RTRIM(x.i.value('.', 'varchar(30)'))) FROM @skl.nodes('/r/i') x(i);
-- 1.31.0: prvo artikli pravila (klasifikacije i oznake), pa se zalihe, cijene, atributi i barkodovi racunaju samo za njih
-- (ranije za sve artikle sifarnika - sporo za velike sifarnike)
DECLARE @it TABLE (i varchar(30) COLLATE DATABASE_DEFAULT PRIMARY KEY);
INSERT INTO @it (i)
SELECT si.acIdent FROM dbo.tHE_SetItem si
WHERE (si.acClassif IN (SELECT LTRIM(RTRIM(x.i.value('.', 'varchar(60)'))) FROM @cle.nodes('/r/i') x(i))
       OR EXISTS (SELECT 1 FROM @clp.nodes('/r/i') y(i) WHERE si.acClassif LIKE LTRIM(RTRIM(y.i.value('.', 'varchar(60)')))))
  AND (@aktivni = 0 OR si.acActive = 'T')
  AND (@webshop = 0 OR si.acWebShopItem = 'T')
  AND (@zakljucani = 0 OR si.anMaxRebate = 0)
OPTION (RECOMPILE);
SELECT __COLS__,
       CAST(ISNULL(z.Zaliha, 0) AS decimal(19, 3)) AS ZalihaStat,
       LTRIM(RTRIM(ISNULL(si.acClassif, ''))) AS KlasStat,
       -- za sumarnu tabelu i analitiku (1.13.0 / 1.14.0)
       si.acIdent AS IdentStat, ISNULL(si.acName, '') AS NazivStat,
       CAST(ISNULL(pw.CijenaSa, si.anSalePrice) AS decimal(19, 4)) AS CijenaStat,
       CAST(ISNULL(NULLIF(LTRIM(RTRIM(br.acValue)), N''), N'(bez brenda)') AS nvarchar(200)) AS BrendStat,
       CAST(ISNULL(NULLIF(LTRIM(RTRIM(si.acFieldSA)), ''), N'(bez proizvođača)') AS nvarchar(255)) AS ProizvStat,
       CAST(CASE WHEN LTRIM(RTRIM(ISNULL(si.acSupplier, ''))) = '' THEN N'(bez dobavljača)'
                 ELSE LTRIM(RTRIM(si.acSupplier)) + ISNULL(N' - ' + NULLIF(LTRIM(RTRIM(sd.acName2)), ''), N'') END AS nvarchar(300)) AS DobStat
FROM dbo.tHE_SetItem si
    INNER JOIN @it f ON f.i = si.acIdent
    LEFT JOIN (SELECT s.acIdent, SUM(s.anStock) AS Zaliha
               FROM dbo.tHE_Stock s
               WHERE s.acWarehouse IN (SELECT w FROM @w) AND s.acIdent IN (SELECT i FROM @it)
               GROUP BY s.acIdent) z ON z.acIdent = si.acIdent
    LEFT JOIN (SELECT ai.acIdent, MAX(CAST(ai.acValue AS nvarchar(200))) AS acValue
               FROM dbo._atributi_identi ai JOIN dbo._atributi_sifarnik a ON a.anQid = ai.anQidAtributa
               WHERE a.acName = 'Brend' AND ai.acIdent IN (SELECT i FROM @it) GROUP BY ai.acIdent) br ON br.acIdent = si.acIdent
    LEFT JOIN (SELECT ai.acIdent, MAX(CAST(ai.acValue AS nvarchar(100))) AS acValue
               FROM dbo._atributi_identi ai JOIN dbo._atributi_sifarnik a ON a.anQid = ai.anQidAtributa
               WHERE a.acName = 'Outlet' AND ai.acIdent IN (SELECT i FROM @it) GROUP BY ai.acIdent) ot ON ot.acIdent = si.acIdent
    LEFT JOIN (SELECT b.acIdent, MIN(b.acCode) AS acCode FROM dbo.tHE_SetItemExtItemSubj b WHERE b.acIdent IN (SELECT i FROM @it) GROUP BY b.acIdent) bc ON bc.acIdent = si.acIdent
    LEFT JOIN (SELECT x.acIdent, x.anSalePrice AS CijenaSa, x.anRTPrice AS CijenaBez, x.Razlicitih, x.Marza
               FROM (SELECT p.acIdent, p.anSalePrice, p.anRTPrice, MAX(p.anRTPriceP) AS Marza,
                            ROW_NUMBER() OVER (PARTITION BY p.acIdent ORDER BY COUNT(*) DESC, p.anSalePrice DESC) AS rn,
                            COUNT(*) OVER (PARTITION BY p.acIdent) AS Razlicitih
                     FROM dbo.tHE_SetItemPriceForWrh p
                     WHERE p.acWarehouse IN (SELECT w FROM @w) AND p.anSalePrice <> 0 AND p.acIdent IN (SELECT i FROM @it)
                     GROUP BY p.acIdent, p.anSalePrice, p.anRTPrice) x
               WHERE x.rn = 1) pw ON pw.acIdent = si.acIdent
    LEFT JOIN dbo.tHE_SetSubj sd ON sd.acSubject = si.acSupplier
    __ZOJOIN__
    __AKJOIN__
WHERE (si.acClassif IN (SELECT LTRIM(RTRIM(x.i.value('.', 'varchar(60)'))) FROM @cle.nodes('/r/i') x(i))
       OR EXISTS (SELECT 1 FROM @clp.nodes('/r/i') y(i) WHERE si.acClassif LIKE LTRIM(RTRIM(y.i.value('.', 'varchar(60)')))))
  AND (@aktivni = 0 OR si.acActive = 'T')
  AND (@webshop = 0 OR si.acWebShopItem = 'T')
  AND (@saZalihom = 0 OR ISNULL(z.Zaliha, 0) > 0)
  AND (@bezZalihe = 0 OR ISNULL(z.Zaliha, 0) <= 0)
  AND (@zakljucani = 0 OR si.anMaxRebate = 0)
  AND (@uslov = 0
       OR (@uslov = 1 AND ISNULL(z.Zaliha, 0) >= @vr)                 -- Vise od: vrijednost ili vise
       OR (@uslov = 2 AND ISNULL(z.Zaliha, 0) <= @vr)                 -- Manje od: vrijednost ili manje
       OR (@uslov = 3 AND ROUND(ISNULL(z.Zaliha, 0), 4) = @vr))       -- Jednako (4 decimale)
ORDER BY si.acClassif, si.acIdent
OPTION (RECOMPILE);
'@

# Aktivni akcijski popust u objektima pravila (1.22.0, kao Cer IT OpArtFind.sql): popust > 0 i < 100, kraj danas ili kasnije, pocetak
# prosao (ili prazan); vise razlicitih - onaj koji je u najvise objekata. Bez cijene u objektima: popust i cijena iz sifarnika artikla.
$AkcCols = @('AkcCijenaSa', 'AkcCijenaBez', 'AkcPopust', 'AkcDo')
$sqlAkJoin = @'
LEFT JOIN (SELECT y.acIdent, y.Popust, y.Do
               FROM (SELECT p.acIdent, CAST(p.anDiscount AS decimal(9, 4)) AS Popust, CAST(p.adDiscountEnd AS date) AS Do,
                            ROW_NUMBER() OVER (PARTITION BY p.acIdent
                                               ORDER BY COUNT(*) DESC, CAST(p.anDiscount AS decimal(9, 4)) DESC, CAST(p.adDiscountEnd AS date) DESC) AS rn
                     FROM dbo.tHE_SetItemPriceForWrh p
                     WHERE p.acWarehouse IN (SELECT w FROM @w) AND p.anSalePrice <> 0 AND p.acIdent IN (SELECT i FROM @it)
                       AND p.anDiscount > 0 AND p.anDiscount < 100
                       AND p.adDiscountEnd IS NOT NULL AND CAST(p.adDiscountEnd AS date) >= CAST(GETDATE() AS date)
                       AND (p.adDiscountBegin IS NULL OR CAST(p.adDiscountBegin AS date) <= CAST(GETDATE() AS date))
                     GROUP BY p.acIdent, CAST(p.anDiscount AS decimal(9, 4)), CAST(p.adDiscountEnd AS date)) y
               WHERE y.rn = 1) ak ON ak.acIdent = si.acIdent
    OUTER APPLY (SELECT ISNULL(pw.CijenaSa, si.anSalePrice) AS RedSa, ISNULL(pw.CijenaBez, si.anRTPrice) AS RedBez,
                        CASE WHEN pw.acIdent IS NOT NULL THEN ak.Popust
                             WHEN si.anDiscount > 0 AND si.anDiscount < 100 AND si.adDiscountEnd IS NOT NULL
                                  AND CAST(si.adDiscountEnd AS date) >= CAST(GETDATE() AS date)
                                  AND (si.adDiscountBegin IS NULL OR CAST(si.adDiscountBegin AS date) <= CAST(GETDATE() AS date))
                             THEN CAST(si.anDiscount AS decimal(9, 4)) END AS Popust,
                        CASE WHEN pw.acIdent IS NOT NULL THEN ak.Do
                             WHEN si.anDiscount > 0 AND si.anDiscount < 100 AND si.adDiscountEnd IS NOT NULL
                                  AND CAST(si.adDiscountEnd AS date) >= CAST(GETDATE() AS date)
                                  AND (si.adDiscountBegin IS NULL OR CAST(si.adDiscountBegin AS date) <= CAST(GETDATE() AS date))
                             THEN CAST(si.adDiscountEnd AS date) END AS Do) ac
'@

# Izabrane kolone pravila (nepoznati kljucevi se preskacu; Ident je uvijek prvi)
function Get-RuleCols($rule) {
    $keys = @()
    if ($rule.Table.Columns.Contains('acKolone')) { $keys = @((Get-Str $rule['acKolone']) -split '[,;\s]+' | Where-Object { $ColCatalog.Contains($_) }) }
    if ($keys.Count -eq 0) { $keys = $DefaultCols }
    return @('Ident') + @($keys | Where-Object { $_ -ne 'Ident' } | Select-Object -Unique)
}
function Get-RuleFlag($rule, [string]$col) {
    if (-not $rule.Table.Columns.Contains($col)) { return $false }
    return [bool]$rule[$col]
}

# Kolone za Excel: @{ Key = kolona u rezultatu; Head = zaglavlje; Expr = SQL izraz }. ZalihaObj = po jedna kolona za svaki objekat.
function Get-ColSpecs([string[]]$cols, $objekti) {
    $list = New-Object System.Collections.ArrayList
    foreach ($k in $cols) {
        if ($k -eq 'ZalihaObj') {
            for ($i = 0; $i -lt @($objekti).Count; $i++) {
                [void]$list.Add(@{ Key = "ZalihaObj_$($i + 1)"; Head = "Zaliha $(@($objekti)[$i])"; Expr = "CAST(ISNULL(zo.W$($i + 1), 0) AS decimal(19, 3))" })
            }
        } else { [void]$list.Add(@{ Key = $k; Head = $ColCatalog[$k][0]; Expr = $ColCatalog[$k][1] }) }
    }
    return , $list
}
function Get-Items($conn, [string]$klas, [string[]]$cols, [bool]$aktivni, [bool]$webshop, [bool]$saZalihom, [bool]$bezZalihe, [bool]$zakljucani, $objekti, [int]$uslov = 0, [decimal]$vr = 0) {
    $exact = New-Object System.Collections.ArrayList
    $pats  = New-Object System.Collections.ArrayList
    foreach ($v in ($klas -split '[,;\r\n]+')) {
        $v = $v.Trim()
        if (-not $v) { continue }
        if ($v.Contains('%')) { [void]$pats.Add(($v -replace '\[', '[[]' -replace '_', '[_]')) } else { [void]$exact.Add($v) }
    }
    if ($exact.Count + $pats.Count -eq 0) { throw 'Pravilo nema nijednu klasifikaciju.' }
    $specs = Get-ColSpecs $cols $objekti
    $sel = ($specs | ForEach-Object { "$($_.Expr) AS [$($_.Key)]" }) -join ",`n       "
    $prm = @{
        '@cle' = (ConvertTo-XmlList $exact); '@clp' = (ConvertTo-XmlList $pats); '@skl' = (ConvertTo-XmlList $objekti)
        '@aktivni' = [int]$aktivni; '@webshop' = [int]$webshop; '@saZalihom' = [int]$saZalihom; '@bezZalihe' = [int]$bezZalihe; '@zakljucani' = [int]$zakljucani
        '@uslov' = $uslov; '@vr' = @{ Type = [System.Data.SqlDbType]::Decimal; Value = [decimal][Math]::Round($vr, 4) }
    }
    # zaliha po objektima: jedan prolaz kroz tHE_Stock, objekti su parametri (@zo1, @zo2...)
    $zoJoin = ''
    if ($cols -contains 'ZalihaObj' -and @($objekti).Count -gt 0) {
        $parts = for ($i = 0; $i -lt @($objekti).Count; $i++) {
            $prm["@zo$($i + 1)"] = @{ Type = [System.Data.SqlDbType]::VarChar; Size = 30; Value = [string]@($objekti)[$i] }
            "SUM(CASE WHEN s.acWarehouse = @zo$($i + 1) THEN s.anStock END) AS W$($i + 1)"
        }
        $zoJoin = "LEFT JOIN (SELECT s.acIdent, $(@($parts) -join ', ') FROM dbo.tHE_Stock s WHERE s.acWarehouse IN (SELECT w FROM @w) AND s.acIdent IN (SELECT i FROM @it) GROUP BY s.acIdent) zo ON zo.acIdent = si.acIdent"
    }
    # akcijske kolone (1.22.0): spoj sa aktivnim popustom u objektima pravila (samo kad je neka izabrana) i redovne cijene
    # (AkcStaraSaStat / AkcStaraBezStat - za precrtanu staru cijenu u Excelu)
    $akJoin = ''
    if (@($cols | Where-Object { $AkcCols -contains $_ }).Count -gt 0) {
        $akJoin = $sqlAkJoin
        $sel += ",`n       CAST(CASE WHEN ac.Popust IS NULL THEN NULL ELSE ac.RedSa END AS decimal(19, 4)) AS [AkcStaraSaStat]" +
                ",`n       CAST(CASE WHEN ac.Popust IS NULL THEN NULL ELSE ac.RedBez END AS decimal(19, 4)) AS [AkcStaraBezStat]"
    }
    return Get-Table $conn ($sqlItems.Replace('__COLS__', $sel).Replace('__ZOJOIN__', $zoJoin).Replace('__AKJOIN__', $akJoin)) $prm
}

function Get-Recipients([string]$text) {
    $list = New-Object System.Collections.ArrayList
    foreach ($a in ($text -split '[,;\s]+')) {
        $a = $a.Trim()
        if ($a -match '^[^@\s]+@[^@\s]+\.[^@\s]+$' -and -not $list.Contains($a)) { [void]$list.Add($a) }
    }
    return , $list
}

# ---------- mejl ----------
# Potpis u mejlovima (Cer IT 3.8): HTML iz _Izvjestaji_Postavke.acPotpisHtml (anPotpis = 1) i slike iz _Izvjestaji_PotpisSlike.
# Slike idu uz mejl kao ugradjene (LinkedResource, cid:), pa ih vidi svaki primalac. Bez SETUP-a za potpis: mejl bez potpisa.
function Get-Signature($conn, $set) {
    $s = @{ On = $false; Html = ''; Images = @() }
    if (-not $set.Table.Columns.Contains('acPotpisHtml') -or -not $set.Table.Columns.Contains('anPotpis')) { return $s }
    $s.Html = Remove-SigBannerLinks (Get-Str $set['acPotpisHtml'])
    if (-not [bool]$set['anPotpis'] -or -not $s.Html) { return $s }
    $s.On = $true
    try {
        $ex = Get-Table $conn "SELECT CASE WHEN OBJECT_ID('dbo._Izvjestaji_PotpisSlike', 'U') IS NULL THEN 0 ELSE 1 END AS Postoji;"
        if ([int]$ex.Rows[0]['Postoji'] -eq 1) {
            $imgs = New-Object System.Collections.ArrayList
            foreach ($r in (Get-Table $conn "SELECT acCid, acTip, acSlika FROM dbo._Izvjestaji_PotpisSlike WHERE acTip LIKE 'image/%';").Rows) {
                if ($r['acSlika'] -is [byte[]]) { [void]$imgs.Add(@{ Cid = (Get-Str $r['acCid']); Type = (Get-Str $r['acTip']); Bytes = [byte[]]$r['acSlika'] }) }
            }
            $s.Images = $imgs.ToArray()
        }
    } catch { Write-FileLog "Potpis: slike se ne mogu ucitati ($($_.Exception.Message)) - salje se bez slika." }
    return $s
}
# 1.33.0 (Cer IT 3.67.0): bez reda sa linkovima ispod slajdera banera - i u potpisu sacuvanom sa Cer IT 3.63-3.66 (Cer IT 3.67 ga vise ne pravi)
function Remove-SigBannerLinks([string]$html) {
    if (-not $html -or $html.IndexOf('&rsaquo;</a>', [StringComparison]::Ordinal) -lt 0) { return $html }
    return [regex]::Replace($html, '(?is)<tr><td style="padding-top:8px;[^"]*color:#B35C00">(?:(?!</td>).)*?&rsaquo;</a>(?:(?!</td>).)*?</td></tr>', '')
}
# HTML -> obican tekst (tekstualna verzija mejla za programe bez HTML-a)
function ConvertTo-PlainText([string]$html) {
    $x = [regex]::Replace($html, '(?is)<(script|style)\b.*?</\1>', '')
    $x = [regex]::Replace($x, '(?is)<!--\[if mso\]>.*?<!\[endif\]-->', '')          # 1.32.0: VML kartice (Outlook) - tekst je i u HTML kartici
    $x = [regex]::Replace($x, '(?i)<br\s*/?>|</p>|</div>|</tr>|</h\d>|</li>', "`r`n")
    $x = [regex]::Replace($x, '(?i)</td>', "`t")
    $x = [regex]::Replace($x, '(?s)<[^>]+>', '')
    $x = [System.Net.WebUtility]::HtmlDecode($x)
    $x = [regex]::Replace($x, '[ \t]+(\r?\n)', '$1')
    return ([regex]::Replace($x, '(\r?\n){3,}', "`r`n`r`n")).Trim()
}
# Napomena na kraju svakog mejla: tekst iz _Izvjestaji_Postavke.acNapomena (NULL / bez kolone = podrazumijevani, isti kao u Cer IT),
# anNapomena = 0 iskljucuje. {adresa} = adresa posiljaoca; rijec sa dvotackom na pocetku i adresa podebljano; novi red ostaje.
$DefaultNote = 'Napomena: Ovaj izvještaj je automatski generisan i poslat sa adrese {adresa} koja služi isključivo za slanje obavještenja i ne prima odgovore. Ukoliko imate pitanja u vezi sa podacima u izvještaju ili vam je potrebna tehnička podrška, molimo vas da se obratite našem IT timu.'
$script:NoteOn = $true
$script:NoteText = ''
function Get-ReportNote([string]$from) {
    if (-not $script:NoteOn) { return '' }
    $t = $(if ($script:NoteText -and $script:NoteText.Trim()) { $script:NoteText.Trim() } else { $DefaultNote })
    $a = $(if ($from) { $from } else { '(adresa pošiljaoca iz Podešavanja slanja)' })
    $h = Format-Html $t
    $h = [regex]::Replace($h, '^([^:\r\n<>]{1,30}:)', '<b>$1</b>')
    $h = $h.Replace('{adresa}', '<b>' + (Format-Html $a) + '</b>')
    $h = $h -replace "\r?\n", '<br>'
    return '<div style="margin-top:20px;padding-top:10px;border-top:1px solid #E3E3E3;font-family:''Segoe UI'',Arial,sans-serif;font-size:9pt;line-height:1.45;color:#8A8A8A">' + $h + '</div>'
}
# Slike koje idu uz mejl (cid): slike potpisa (kad je potpis ukljucen) i logo kartica (1.30.0, i bez potpisa)
function Get-MailImages {
    $list = New-Object System.Collections.ArrayList
    $sig = $script:Signature
    if ($null -ne $sig -and $sig.On) { foreach ($im in @($sig.Images)) { [void]$list.Add($im) } }
    $lg = $script:BrandLogo
    if ($null -ne $lg -and @($list | Where-Object { $_.Cid -eq $lg.Cid }).Count -eq 0) { [void]$list.Add($lg) }
    if ($null -ne $script:MarkImages) { foreach ($im in @($script:MarkImages.Values)) { [void]$list.Add($im) } }   # 1.33.0: ikonice sektora (uz mejl idu samo one iz mejla)
    return , $list
}
# 1.30.0: <style> blokovi (kartice analitike) idu u <head> cijelog HTML dokumenta - tako ih citaju i programi koji stil
# u tijelu mejla odbacuju; bez stila tijelo ostaje kao do sada (bez <html>).
# 1.32.0: sa VML karticama (Outlook za Windows) dokument dobija VML / Office prostore imena i 96 tacaka po inchu (bez toga Outlook
# na ekranima sa uvecanjem pogresno racuna velicinu oblika).
function Get-MailDocument([string]$full) {
    $vml = ($full.IndexOf('<v:roundrect', [StringComparison]::OrdinalIgnoreCase) -ge 0)
    $isMso = ($vml -or $full.IndexOf('<!--[if mso]>', [StringComparison]::OrdinalIgnoreCase) -ge 0)   # 1.36.0: i kartice kao celije tabele
    if ($full.IndexOf('<style', [StringComparison]::OrdinalIgnoreCase) -lt 0 -and -not $isMso) { return $full }
    $css = New-Object System.Text.StringBuilder
    $seen = @{}
    $body = [regex]::Replace($full, '(?is)<style\b[^>]*>(.*?)</style>', {
        param($mm)
        $c = $mm.Groups[1].Value
        if (-not $seen.ContainsKey($c)) { $seen[$c] = $true; [void]$css.Append($c) }
        return ''
    })
    $ns = $(if ($vml) { ' xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office"' } elseif ($isMso) { ' xmlns:o="urn:schemas-microsoft-com:office:office"' } else { '' })
    $mso = $(if ($isMso) { '<!--[if mso]><xml><o:OfficeDocumentSettings><o:AllowPNG/><o:PixelsPerInch>96</o:PixelsPerInch></o:OfficeDocumentSettings></xml><![endif]-->' } else { '' })
    $st = $(if ($css.Length -gt 0) { '<style type="text/css">' + $css.ToString() + '</style>' } else { '' })
    return '<!DOCTYPE html><html' + $ns + '><head><meta http-equiv="Content-Type" content="text/html; charset=utf-8">' +
           '<meta name="viewport" content="width=device-width, initial-scale=1">' + $mso + $st + '</head><body>' + $body + '</body></html>'
}
# Tijelo mejla: tekst + potpis (sa ugradjenim slikama) + napomena; uz HTML i tekstualna verzija
function Set-ReportBody($msg, [string]$html, [string]$from) {
    $sig = $script:Signature
    $on = ($null -ne $sig -and $sig.On)
    $full = (Get-ReqNoteHtml) + $html + (Get-ResendHtml $from)                  # 1.27.0: zahtjev iz mejla, dugme Ponovo mi posalji
    if ($on) { $full += '<div style="margin-top:22px;font-family:''Segoe UI'',Arial,sans-serif;font-size:11pt;color:#222222">' + $sig.Html + '</div>' }
    $full += (Get-ReportNote $from)
    $all = Get-MailImages
    $imgs = @($all | Where-Object { $full.IndexOf('cid:' + $_.Cid, [StringComparison]::OrdinalIgnoreCase) -ge 0 })
    $doc = Get-MailDocument $full
    if ($imgs.Count -eq 0) {
        $msg.Body = $doc; $msg.BodyEncoding = [Text.Encoding]::UTF8; $msg.IsBodyHtml = $true
        return
    }
    $msg.Body = ConvertTo-PlainText $full
    $msg.BodyEncoding = [Text.Encoding]::UTF8
    $msg.IsBodyHtml = $false
    $av = [System.Net.Mail.AlternateView]::CreateAlternateViewFromString($doc, [Text.Encoding]::UTF8, 'text/html')
    foreach ($im in $imgs) {
        $lr = [System.Net.Mail.LinkedResource]::new([IO.MemoryStream]::new([byte[]]$im.Bytes), $im.Type)
        $lr.ContentId = $im.Cid
        $lr.TransferEncoding = [System.Net.Mime.TransferEncoding]::Base64
        $av.LinkedResources.Add($lr)
    }
    $msg.AlternateViews.Add($av)
}

# Tekst mejla za pregled (1.17.0): kao Set-ReportBody, a slike (potpis, logo kartica) su u samom HTML-u (data:), da se vide i bez
# mejla. -Light (log, 1.30.0): slike vece od 64 KB (baneri) se ne ugradjuju - umjesto njih kratka napomena (log ostaje mali).
function Get-PreviewHtml([string]$html, [string]$from, [switch]$Light) {
    $sig = $script:Signature
    $full = (Get-ReqNoteHtml) + $html + (Get-ResendHtml $from)
    if ($null -ne $sig -and $sig.On) { $full += '<div style="margin-top:22px;font-family:''Segoe UI'',Arial,sans-serif;font-size:11pt;color:#222222">' + $sig.Html + '</div>' }
    $full += (Get-ReportNote $from)
    foreach ($im in (Get-MailImages)) {
        $rx = 'cid:' + [regex]::Escape($im.Cid)
        if ($Light -and ([byte[]]$im.Bytes).Length -gt 64KB) {
            $full = [regex]::Replace($full, '(?i)<img\b[^>]*' + $rx + '[^>]*>', '<span style="display:inline-block;padding:6px 10px;border:1px dashed #C9D0D6;border-radius:6px;color:#8A949E;font-size:11px;font-family:Arial,sans-serif">[slika ' + [Math]::Round(([byte[]]$im.Bytes).Length / 1KB) + ' KB - nije sačuvana u logu]</span>')
            continue
        }
        $data = 'data:' + $im.Type + ';base64,' + [Convert]::ToBase64String([byte[]]$im.Bytes)
        $full = [regex]::Replace($full, $rx, $data, [System.Text.RegularExpressions.RegexOptions]::IgnoreCase)
    }
    return $full
}
# Pregled (1.17.0): dok je $script:Capture postavljen, mejl se NE salje - pamti se sta bi bilo poslato
$script:Capture = $null

# 1.25.0: detalji slanja (Cer IT - Zadnja slanja, dvoklik). Dok je $script:LogCap postavljen, Send-Report (stvarno slanje)
# zapamti naslov, primaoce, tekst mejla i prilog; Write-DbLog to upise u dbo._Izvjestaji_LogDetalji (ako tabela postoji).
$script:LogCap = $null
$script:LogDet = $null           # $true / $false: postoji li dbo._Izvjestaji_LogDetalji (provjera jednom po krugu)
$script:LogDays = 60             # koliko dana se cuvaju prilozi u logu (_Izvjestaji_Postavke.anDanaPriloga; 0 = ne cuvaju se)
$LogAttachMax = 25MB             # veci prilog se ne cuva (samo naziv i velicina)
function Get-RuleSnapshot($rule) {
    try {
        $h = [ordered]@{}
        foreach ($col in $rule.Table.Columns) {
            if ($col.DataType -eq [byte[]]) { continue }
            $v = $rule[$col.ColumnName]
            $h[$col.ColumnName] = $(if ($v -is [DBNull]) { $null } elseif ($v -is [datetime]) { $v.ToString('yyyy-MM-dd HH:mm:ss') } else { $v })
        }
        return ($h | ConvertTo-Json -Compress -Depth 3)
    } catch { return '' }
}
# $kind: RASPORED (po rasporedu), RUCNO (Posalji odmah), EMAIL (Posalji na e-mail iz Cer IT-a), TEST (test mejl)
function New-LogCap([string]$kind, $rule = $null, [string]$user = '') {
    $c = @{ Kind = $kind; To = @(); Cc = @(); Bcc = @(); Subject = ''; Html = ''; FileName = ''; Bytes = $null; Size = $null
            Stage = 'IZVJESTAJ'; Sw = [Diagnostics.Stopwatch]::StartNew(); User = $user; Tip = ''; Params = ''; Error = ''; Note = '' }
    if ($null -ne $rule) {
        $c.Tip = $(if ($rule.Table.Columns.Contains('acTip')) { Get-Str $rule['acTip'] } else { '' })
        if (-not $c.Tip) { $c.Tip = 'ZALIHE' }
        $c.Params = Get-RuleSnapshot $rule
    }
    return $c
}
# vise priloga -> jedan .zip u memoriji
function New-ZipBytes([string[]]$files) {
    Add-Type -AssemblyName System.IO.Compression
    $ms = New-Object System.IO.MemoryStream
    $zip = New-Object System.IO.Compression.ZipArchive($ms, [System.IO.Compression.ZipArchiveMode]::Create, $true)
    try {
        foreach ($f in $files) {
            $e = $zip.CreateEntry([IO.Path]::GetFileName($f), [System.IO.Compression.CompressionLevel]::Optimal)
            $dst = $e.Open()
            try { $b = [IO.File]::ReadAllBytes($f); $dst.Write($b, 0, $b.Length) } finally { $dst.Dispose() }
        }
    } finally { $zip.Dispose() }
    return , $ms.ToArray()
}
# sta se salje (poziva Send-Report prije slanja): primaoci, naslov, tekst sa potpisom (slike u HTML-u), prilog
function Set-LogCapMail($set, [string[]]$to, [string]$subject, [string]$html, [string]$attachment, [string[]]$cc, [string[]]$bcc, [string[]]$more) {
    $c = $script:LogCap
    try {
        $c.To = @($to | Where-Object { $_ })
        $c.Cc = @($cc | Where-Object { $_ -and $to -notcontains $_ })
        $c.Bcc = @($bcc | Where-Object { $_ -and $to -notcontains $_ -and $cc -notcontains $_ })
        $c.Subject = $subject
        $c.Html = Get-PreviewHtml $html (Get-Str $set['acPosiljalac']) -Light          # 1.30.0: bez velikih slika (baneri) u logu
        $files = @(@($attachment) + @($more) | Where-Object { $_ -and (Test-Path -LiteralPath $_) })
        if ($files.Count -eq 1) {
            $c.FileName = [IO.Path]::GetFileName($files[0]); $c.Size = [long](Get-Item -LiteralPath $files[0]).Length
            if ($script:LogDays -le 0) { $c.Note = 'prilozi se ne čuvaju u logu (Postavke: anDanaPriloga = 0)' }
            elseif ($c.Size -le $LogAttachMax) { $c.Bytes = [IO.File]::ReadAllBytes($files[0]) }
            else { $c.Note = 'prilog veći od 25 MB nije sačuvan u logu' }
        } elseif ($files.Count -gt 1) {
            $c.FileName = "Prilozi ($($files.Count)).zip"
            if ($script:LogDays -le 0) { $c.Note = 'prilozi se ne čuvaju u logu (Postavke: anDanaPriloga = 0)' }
            else {
                $c.Bytes = New-ZipBytes ([string[]]$files); $c.Size = [long]$c.Bytes.Length
                if ($c.Size -gt $LogAttachMax) { $c.Bytes = $null; $c.Note = 'prilozi veći od 25 MB nisu sačuvani u logu' }
            }
        }
    } catch { $c.Note = 'detalji mejla nisu sačuvani: ' + $_.Exception.Message }
}
# puna greska: poruke (i unutrasnje) + gdje je u skripti stalo
function Get-ErrText($er) {
    $parts = New-Object System.Collections.ArrayList
    $ex = $er.Exception
    while ($null -ne $ex) { if ($parts -notcontains $ex.Message) { [void]$parts.Add($ex.Message) }; $ex = $ex.InnerException }
    $t = ($parts -join "`r`n -> ")
    if ($er.ScriptStackTrace) { $t += "`r`n`r`nMjesto u skripti:`r`n" + ((@($er.ScriptStackTrace -split "`r?`n") | Select-Object -First 6) -join "`r`n") }
    return $t
}
function Test-LogDet($conn) {
    if ($null -eq $script:LogDet) {
        try { $script:LogDet = [bool]((Get-Table $conn "SELECT CAST(CASE WHEN OBJECT_ID('dbo._Izvjestaji_LogDetalji', 'U') IS NULL THEN 0 ELSE 1 END AS bit);").Rows[0][0]) }
        catch { $script:LogDet = $false }
    }
    return [bool]$script:LogDet
}
function Write-DbLogDetail($conn, [int]$logId, $cap) {
    if (-not (Test-LogDet $conn)) { return }
    try {
        $cut = { param($t, $n) $t = [string]$t; if ($t.Length -gt $n) { $t.Substring(0, $n) } else { $t } }
        $ms = $null
        if ($null -ne $cap.Sw) { $ms = [int][Math]::Min([long][int]::MaxValue, $cap.Sw.ElapsedMilliseconds) }
        $p = @{
            '@id' = $logId; '@v' = (& $cut $cap.Kind 20); '@tip' = (& $cut $cap.Tip 60); '@par' = [string]$cap.Params
            '@s' = (& $cut $cap.Subject 500); '@to' = (& $cut (@($cap.To) -join '; ') 2000); '@cc' = (& $cut (@($cap.Cc) -join '; ') 2000)
            '@bcc' = (& $cut (@($cap.Bcc) -join '; ') 2000); '@txt' = [string]$cap.Html; '@fn' = (& $cut $cap.FileName 260); '@sz' = $cap.Size
            '@pr' = @{ Type = [System.Data.SqlDbType]::VarBinary; Value = $cap.Bytes }
            '@faza' = (& $cut $cap.Stage 30); '@err' = [string]$cap.Error; '@ms' = $ms; '@pc' = (& $cut $env:COMPUTERNAME 128)
            '@ver' = $Version; '@u' = (& $cut $cap.User 128); '@nap' = (& $cut $cap.Note 500)
        }
        [void](Invoke-Exec $conn ('INSERT INTO dbo._Izvjestaji_LogDetalji (anLogId, acVrsta, acTip, acParametri, acNaslov, acPrimaoci, acCc, acBcc, acTekst, ' +
                                  'acPrilogNaziv, anPrilogBajtova, acPrilog, acFaza, acGreska, anTrajanjeMs, acRacunar, acVerzija, acKorisnik, acNapomena) ' +
                                  "VALUES (@id, @v, NULLIF(@tip, N''), NULLIF(@par, N''), NULLIF(@s, N''), NULLIF(@to, N''), NULLIF(@cc, N''), NULLIF(@bcc, N''), NULLIF(@txt, N''), " +
                                  "NULLIF(@fn, N''), @sz, @pr, @faza, NULLIF(@err, N''), @ms, @pc, @ver, NULLIF(@u, N''), NULLIF(@nap, N''));") $p)
    } catch { Write-FileLog "Detalji slanja nisu upisani (log $logId): $($_.Exception.Message)" }
}

# 1.23.0: zip iz Cer IT-a (vise priloga) -> fajlovi u posebnom podfolderu; samo .xlsx i .pdf, nazivi bez putanje i zabranjenih znakova
function Expand-MailParts([byte[]]$bytes, [string]$folder) {
    Add-Type -AssemblyName System.IO.Compression
    $dir = Join-Path $folder ('prilozi_' + [guid]::NewGuid().ToString('N'))
    [void](New-Item -ItemType Directory -Path $dir -Force)
    $out = New-Object System.Collections.ArrayList
    $used = @{}
    $ms = New-Object System.IO.MemoryStream(, $bytes)
    try {
        $zip = New-Object System.IO.Compression.ZipArchive($ms, [System.IO.Compression.ZipArchiveMode]::Read)
        try {
            foreach ($e in $zip.Entries) {
                $nm = ([IO.Path]::GetFileName(($e.FullName -replace '/', '\')) -replace '[\\/:\*\?"<>\|\x00-\x1f]', '_').Trim()
                if (-not $nm -or $nm -notmatch '(?i)\.(xlsx|pdf)$' -or $e.Length -le 0) { continue }
                if ($out.Count -ge 100) { break }
                $f = $nm; $k = 2
                while ($used.ContainsKey($f.ToUpperInvariant())) { $f = [IO.Path]::GetFileNameWithoutExtension($nm) + " ($k)" + [IO.Path]::GetExtension($nm); $k++ }
                $used[$f.ToUpperInvariant()] = $true
                $path = Join-Path $dir $f
                $src = $e.Open()
                try {
                    $dst = [IO.File]::Create($path)
                    try { $src.CopyTo($dst) } finally { $dst.Dispose() }
                } finally { $src.Dispose() }
                [void]$out.Add($path)
            }
        } finally { $zip.Dispose() }
    } finally { $ms.Dispose() }
    return , [string[]]$out.ToArray()
}
function Send-Report($set, [string[]]$to, [string]$subject, [string]$html, [string]$attachment, [string[]]$cc = @(), [string[]]$bcc = @(), [string[]]$more = @()) {
    if ($null -ne $script:Capture) {
        $script:Capture.To = @($to | Where-Object { $_ })
        $script:Capture.Cc = @($cc | Where-Object { $_ -and $to -notcontains $_ })
        $script:Capture.Bcc = @($bcc | Where-Object { $_ -and $to -notcontains $_ -and $cc -notcontains $_ })
        $script:Capture.Subject = $subject
        $script:Capture.Html = Get-PreviewHtml $html (Get-Str $set['acPosiljalac'])
        $script:Capture.File = $attachment
        $b = $null
        if ($attachment -and (Test-Path -LiteralPath $attachment)) { $b = [IO.File]::ReadAllBytes($attachment) }
        $script:Capture.Bytes = $b
        return
    }
    if ($null -ne $script:LogCap) { Set-LogCapMail $set $to $subject $html $attachment $cc $bcc $more }      # 1.25.0: detalji za log
    $pwd = Get-SmtpPassword
    $user = Get-Str $set['acSmtpKorisnik']
    if ($user -and -not $pwd) { throw "Nema lozinke SMTP naloga. Na serveru pokreni: Posalji-Izvjestaje.ps1 -SetPassword" }
    [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12 -bor [Net.SecurityProtocolType]::Tls11 -bor [Net.SecurityProtocolType]::Tls
    if ([bool]$set['anBezProvjereCertifikata']) { [Net.ServicePointManager]::ServerCertificateValidationCallback = { $true } }
    $msg = New-Object System.Net.Mail.MailMessage
    try {
        $msg.From = New-Object System.Net.Mail.MailAddress((Get-Str $set['acPosiljalac']), (Get-Str $set['acPosiljalacNaziv']), [Text.Encoding]::UTF8)
        foreach ($a in $to) { $msg.To.Add($a) }
        foreach ($a in $cc) { if ($a -and $to -notcontains $a) { $msg.CC.Add($a) } }
        foreach ($a in $bcc) { if ($a -and $to -notcontains $a -and $cc -notcontains $a) { $msg.Bcc.Add($a) } }      # skrivena kopija (1.11.0)
        $msg.Subject = $subject
        $msg.SubjectEncoding = [Text.Encoding]::UTF8
        Set-ReportBody $msg $html (Get-Str $set['acPosiljalac'])
        foreach ($af in @(@($attachment) + @($more) | Where-Object { $_ })) {           # 1.23.0: i vise priloga ($more)
            $mime = switch ([IO.Path]::GetExtension($af).ToLower()) {        # 1.11.0: i PDF (spisak kontakata / problema)
                '.pdf'  { 'application/pdf' }
                '.csv'  { 'text/csv' }
                default { 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }
            }
            $att = New-Object System.Net.Mail.Attachment($af, $mime)
            $att.Name = [IO.Path]::GetFileName($af)
            $msg.Attachments.Add($att)
        }
        $smtp = New-Object System.Net.Mail.SmtpClient((Get-Str $set['acSmtpServer']), [int]$set['anSmtpPort'])
        $smtp.EnableSsl = [bool]$set['anSsl']
        $smtp.Timeout = 120000
        if ($user) { $smtp.Credentials = New-Object System.Net.NetworkCredential($user, $pwd) }
        else { $smtp.UseDefaultCredentials = $false }
        if ($null -ne $script:LogCap) { $script:LogCap.Stage = 'MEJL' }
        try { $smtp.Send($msg); if ($null -ne $script:LogCap) { $script:LogCap.Stage = 'POSLATO' } }
        catch {
            # greska mail servera -> poruka sa uputstvom sta provjeriti
            $ex = $_.Exception
            while ($ex -is [System.Management.Automation.MethodInvocationException] -and $null -ne $ex.InnerException) { $ex = $ex.InnerException }
            $all = $ex.Message
            $in = $ex.InnerException
            while ($null -ne $in) { $all += ' | ' + $in.Message; $in = $in.InnerException }
            $hint = ''
            if ($all -match '5\.7\.57|not authenticated|requires a secure connection') {
                $hint = $(if (-not $user) { 'Mail server traži prijavu: u Podešavanjima slanja upiši korisničko ime (puna adresa naloga sa koga se šalje), a na serveru lozinku (-SetPassword).' }
                          elseif (-not [bool]$set['anSsl']) { 'Prijava se šalje tek preko šifrovane veze: u Podešavanjima slanja uključi STARTTLS (port 587).' }
                          else { 'Mail server nije prihvatio prijavu: provjeri korisničko ime (puna adresa naloga ili DOMEN\nalog) i port (587).' })
            } elseif ($all -match '5\.7\.3|535|Authentication unsuccessful|5\.7\.8') {
                $hint = 'Pogrešno korisničko ime ili lozinka mail naloga (ponovo pokreni -SetPassword na serveru).'
            } elseif ($all -match '5\.7\.139|SmtpClientAuthentication is disabled') {
                $hint = 'Za nalog je isključeno slanje preko SMTP prijave (Authenticated SMTP) - uključiti ga na mail serveru za nalog sa koga se šalju izvještaji.'
            } elseif ($all -match 'certificate|RemoteCertificate') {
                $hint = 'Certifikat mail servera nije prihvaćen: upiši ime servera kao u certifikatu ili uključi "Prihvati samopotpisani certifikat".'
            } elseif ($all -match 'Unable to connect|timed out|actively refused|No such host|Failure sending mail') {
                $hint = 'Server ne može da dođe do mail servera: provjeri adresu i port (Test-NetConnection <mail server> -Port 587) i firewall.'
            }
            throw $(if ($hint) { "$hint   [$all]" } else { $all })
        }
        $smtp.Dispose()
    }
    finally { $msg.Dispose() }
}

function Format-Html([string]$s) { return [System.Net.WebUtility]::HtmlEncode($s) }

# =====================================================================
#  1.27.0: "PONOVO MI POSALJI IZVJESTAJ" - dugme u mejlu (Cer IT 3.60.0)
# =====================================================================
# U mejlu izvjestaja (pravilo, po rasporedu ili Posalji odmah) je dugme - mailto: na adresu posiljaoca izvjestaja, naslov sa
# oznakom pravila i potpisom (CERIT-R<id>-<10 hex>, HMAC-SHA256 kljucem iz ponovi.kljuc pored skripte, sifrovano DPAPI - kljuc
# zna samo ovaj racunar). Primalac samo posalje poruku; skripta u svakom krugu procita nove takve poruke iz sanduceta (IMAP),
# provjeri potpis i da je posiljalac primalac pravila (Primaoci ili CC), i upise zahtjev (kao Posalji odmah na njegovu adresu).
# Izvjestaj se pravi iznova - sa podacima u tom trenutku - i ide samo njemu. Isti primalac i pravilo: najvise jednom u
# _Izvjestaji_Postavke.anPonoviMin minuta (prazno = 10). Kolone podesavanja dodaje SETUP - Cer IT ponovno slanje; bez njih je
# sve iskljuceno. IMAP: server / port / veza iz podesavanja (prazno = SMTP server, 993, SSL), korisnik i lozinka = SMTP nalog.
if (-not ('CerImap' -as [type])) {
    Add-CerType 'CerImap' @'
using System;
using System.Collections.Generic;
using System.IO;
using System.Net.Security;
using System.Net.Sockets;
using System.Security.Cryptography.X509Certificates;
using System.Text;
// Minimalni IMAP klijent (RFC 3501): komanda -> neoznaceni redovi odgovora (literal {n} se umetne u red); NO / BAD = izuzetak
// sa nazivom komande (bez argumenata - lozinka nikad nije u poruci greske).
public sealed class CerImap : IDisposable {
    private TcpClient tcp;
    private Stream s;
    private int tag;
    private readonly string host;
    private readonly bool noCheck;
    public CerImap(string host, int port, int sslMode, bool noCertCheck, int timeoutMs) {
        this.host = host; noCheck = noCertCheck;
        tcp = new TcpClient();
        IAsyncResult ar = tcp.BeginConnect(host, port, null, null);
        if (!ar.AsyncWaitHandle.WaitOne(timeoutMs)) { tcp.Close(); throw new IOException("IMAP server " + host + ":" + port + " se ne javlja (" + (timeoutMs / 1000) + " s)."); }
        tcp.EndConnect(ar);
        tcp.ReceiveTimeout = timeoutMs; tcp.SendTimeout = timeoutMs;
        s = tcp.GetStream();
        if (sslMode == 1) StartSsl();
        string g = ReadLine();
        if (!g.StartsWith("* OK") && !g.StartsWith("* PREAUTH")) throw new IOException("IMAP server: " + g);
        if (sslMode == 2) { Command("STARTTLS", null); StartSsl(); }
    }
    private bool Check(object o, X509Certificate c, X509Chain ch, SslPolicyErrors e) { return noCheck || e == SslPolicyErrors.None; }
    private void StartSsl() { SslStream ss = new SslStream(s, false, Check); ss.AuthenticateAsClient(host); s = ss; }
    private string ReadLine() {
        MemoryStream ms = new MemoryStream();
        int b;
        while ((b = s.ReadByte()) != -1) { if (b == 10) break; ms.WriteByte((byte)b); if (ms.Length > 1048576) throw new IOException("IMAP: predugacak red."); }
        if (b == -1 && ms.Length == 0) throw new IOException("IMAP server je prekinuo vezu.");
        byte[] a = ms.ToArray(); int n = a.Length; if (n > 0 && a[n - 1] == 13) n--;
        return Encoding.UTF8.GetString(a, 0, n);
    }
    private byte[] ReadBytes(int n) {
        byte[] buf = new byte[n]; int off = 0;
        while (off < n) { int k = s.Read(buf, off, n - off); if (k <= 0) throw new IOException("IMAP: prekinuto citanje."); off += k; }
        return buf;
    }
    private void Write(string t) { byte[] b = Encoding.UTF8.GetBytes(t + "\r\n"); s.Write(b, 0, b.Length); s.Flush(); }
    public List<string> Command(string cmd, string cont) {
        tag++;
        string t = "C" + tag.ToString("000");
        Write(t + " " + cmd);
        List<string> res = new List<string>();
        while (true) {
            string line = ReadLine();
            while (line.EndsWith("}") && line.LastIndexOf('{') >= 0) {
                int i = line.LastIndexOf('{'); int n;
                if (!int.TryParse(line.Substring(i + 1, line.Length - i - 2), out n) || n < 0 || n > 10485760) break;
                byte[] lit = ReadBytes(n);
                line = line.Substring(0, i) + "\n" + Encoding.UTF8.GetString(lit) + "\n" + ReadLine();
            }
            if (line.StartsWith("+")) { Write(cont != null ? cont : ""); cont = null; continue; }
            if (line.StartsWith(t + " ")) {
                string st = line.Substring(t.Length + 1);
                if (st.StartsWith("OK", StringComparison.OrdinalIgnoreCase)) return res;
                int sp = cmd.IndexOf(' ');
                throw new IOException("IMAP " + (sp > 0 ? cmd.Substring(0, sp) : cmd) + ": " + st);
            }
            res.Add(line);
        }
    }
    public void Login(string user, string pass) {
        bool simple = true;
        foreach (char c in user + pass) { if (c < 32 || c > 126 || c == '"' || c == '\\') { simple = false; break; } }
        if (simple) { Command("LOGIN \"" + user + "\" \"" + pass + "\"", null); return; }
        string plain = Convert.ToBase64String(Encoding.UTF8.GetBytes("\0" + user + "\0" + pass));
        Command("AUTHENTICATE PLAIN", plain);
    }
    public void Dispose() {
        try { if (tcp != null && tcp.Connected && s != null) Write("Z999 LOGOUT"); } catch { }
        try { if (s != null) s.Dispose(); } catch { }
        try { if (tcp != null) tcp.Close(); } catch { }
    }
}
'@
}
$KeyFile = Join-Path $Here 'ponovi.kljuc'
$script:ResendOn = $false          # _Izvjestaji_Postavke.anPonovi = 1 (i postoje kolone)
$script:MailRule = $null           # pravilo izvjestaja koji se upravo salje (dugme u mejlu)
$script:MailAccent = '#C77C12'     # boja tipa izvjestaja (dugme, kartice analitike, PDF)
$script:ReqNote = ''               # "poslato na tvoj zahtjev" na vrhu mejla (zahtjev iz mejla)
function Get-ResendKey {
    if (Test-Path -LiteralPath $KeyFile) {
        return [System.Security.Cryptography.ProtectedData]::Unprotect([IO.File]::ReadAllBytes($KeyFile), $null, [System.Security.Cryptography.DataProtectionScope]::LocalMachine)
    }
    $k = New-Object 'byte[]' 32
    $rng = [System.Security.Cryptography.RandomNumberGenerator]::Create()
    try { $rng.GetBytes($k) } finally { $rng.Dispose() }
    [IO.File]::WriteAllBytes($KeyFile, [System.Security.Cryptography.ProtectedData]::Protect($k, $null, [System.Security.Cryptography.DataProtectionScope]::LocalMachine))
    Write-FileLog "Ponovno slanje: napravljen kljuc za potpis zahtjeva ($KeyFile)."
    return $k
}
function Get-ResendToken([int]$ruleId) {
    if ($null -eq $script:ResendKey) { $script:ResendKey = Get-ResendKey }
    $h = New-Object System.Security.Cryptography.HMACSHA256 (, [byte[]]$script:ResendKey)
    try { $b = $h.ComputeHash([Text.Encoding]::UTF8.GetBytes("CERIT-PONOVI|$ruleId")) } finally { $h.Dispose() }
    return (-join @($b[0..4] | ForEach-Object { $_.ToString('x2') }))
}
function Test-ResendToken([int]$ruleId, [string]$tok) {
    $ok = Get-ResendToken $ruleId
    $a = [Text.Encoding]::ASCII.GetBytes($ok); $b = [Text.Encoding]::ASCII.GetBytes(([string]$tok).ToLowerInvariant())
    if ($a.Length -ne $b.Length) { return $false }
    $d = 0; for ($i = 0; $i -lt $a.Length; $i++) { $d = $d -bor ($a[$i] -bxor $b[$i]) }       # isto vrijeme za svaku razliku
    return ($d -eq 0)
}
# Boja (#RRGGBB) pomijesana sa bijelom: $t = 0 bijela, 1 boja
function Get-HexTint([string]$hex, [double]$t) {
    $h = $hex.TrimStart('#'); if ($h.Length -ne 6) { $h = 'C77C12' }
    $c = @(0, 2, 4 | ForEach-Object { [Convert]::ToInt32($h.Substring($_, 2), 16) })
    return '#' + (-join @($c | ForEach-Object { ([int][Math]::Round(255 - (255 - $_) * $t)).ToString('X2') }))
}
# Dugme u mejlu: samo uz pravilo (ne za test i tabele iz Cer IT-a) i kad je ukljuceno u podesavanjima
function Get-ResendHtml([string]$from) {
    $rule = $script:MailRule
    if (-not $script:ResendOn -or $null -eq $rule -or -not $from) { return '' }
    try {
        $id = [int]$rule['anId']
        $naziv = Get-Str $rule['acNaziv']
        $subj = "Posalji ponovo izvjestaj CERIT-R$id-$(Get-ResendToken $id)"
        $body = "Ova poruka traži osvježen izvještaj ""$naziv"".`r`nPošalji je bez izmjena - izvještaj sa najnovijim podacima stiže na tvoju adresu za nekoliko minuta.`r`n"
        $href = 'mailto:' + $from + '?subject=' + [Uri]::EscapeDataString($subj) + '&body=' + [Uri]::EscapeDataString($body)
        $acc = $script:MailAccent
        $f = "font-family:'Segoe UI',Arial,sans-serif"
        return '<table role="presentation" cellpadding="0" cellspacing="0" border="0" style="margin:24px 0 0 0;border-collapse:separate"><tr>' +
               '<td bgcolor="' + $acc + '" style="background:' + $acc + ';border-radius:8px;mso-padding-alt:11px 20px">' +
               '<a href="' + (Format-Html $href) + '" style="display:inline-block;padding:11px 20px;' + $f + ';font-size:14px;font-weight:600;line-height:18px;color:#FFFFFF;text-decoration:none;border-radius:8px">' +
               '&#8635;&nbsp;&nbsp;Ponovo mi pošalji izvještaj</a></td></tr></table>' +
               '<div style="margin:7px 0 0 2px;' + $f + ';font-size:11.5px;line-height:16px;color:#7A848E">Sa najnovijim podacima, samo na tvoju adresu: otvara se nova poruka - samo je pošalji.' +
               ' Izvještaj stiže za nekoliko minuta.</div>'
    } catch { Write-FileLog "Dugme Ponovo mi posalji: $($_.Exception.Message)"; return '' }
}
# Napomena na vrhu mejla poslatog na zahtjev iz mejla
function Get-ReqNoteHtml {
    if (-not $script:ReqNote) { return '' }
    $acc = $script:MailAccent
    return '<div style="margin:0 0 14px 0;padding:9px 14px;border-left:3px solid ' + $acc + ';background:' + (Get-HexTint $acc 0.08) +
           ";font-family:'Segoe UI',Arial,sans-serif;font-size:12.5px;color:#33393F"">" + (Format-Html $script:ReqNote) + '</div>'
}
# MIME rijeci u zaglavlju (=?utf-8?B?...?= / =?utf-8?Q?...?=) -> tekst
function ConvertFrom-MimeWords([string]$s) {
    return [regex]::Replace($s, '=\?([^?\s]+)\?([BbQq])\?([^?]*)\?=', {
        param($m)
        try {
            $enc = [Text.Encoding]::GetEncoding($m.Groups[1].Value)
            if ($m.Groups[2].Value -eq 'B' -or $m.Groups[2].Value -eq 'b') { return $enc.GetString([Convert]::FromBase64String($m.Groups[3].Value)) }
            $q = $m.Groups[3].Value.Replace('_', ' ')
            $bytes = New-Object System.Collections.Generic.List[byte]
            for ($i = 0; $i -lt $q.Length; $i++) {
                if ($q[$i] -eq '=' -and $i + 2 -lt $q.Length) { $bytes.Add([Convert]::ToByte($q.Substring($i + 1, 2), 16)); $i += 2 }
                else { $bytes.Add([byte][char]$q[$i]) }
            }
            return $enc.GetString($bytes.ToArray())
        } catch { return $m.Value }
    })
}
# Zaglavlje poruke (FROM, SUBJECT) iz odgovora na UID FETCH: @{ From = adresa (mala slova); Subject }
function Get-ImapHeader($lines) {
    $txt = (@($lines) -join "`n") -replace "\r", ''
    $txt = [regex]::Replace($txt, "\n[ \t]+", ' ')                           # nastavak reda zaglavlja
    $from = ''; $subj = ''
    $m = [regex]::Match($txt, '(?im)^From:[ \t]*(.*)$'); if ($m.Success) { $from = ConvertFrom-MimeWords $m.Groups[1].Value }
    $m = [regex]::Match($txt, '(?im)^Subject:[ \t]*(.*)$'); if ($m.Success) { $subj = ConvertFrom-MimeWords $m.Groups[1].Value }
    $addr = ''
    $m = [regex]::Match($from, '<\s*([^<>\s@]+@[^<>\s]+)\s*>')
    if ($m.Success) { $addr = $m.Groups[1].Value } else { $m = [regex]::Match($from, '([^\s<>"'',;:]+@[^\s<>"'',;:]+)'); if ($m.Success) { $addr = $m.Groups[1].Value } }
    return @{ From = $addr.Trim().ToLowerInvariant(); Subject = $subj.Trim() }
}
function Get-ImapSettings($set) {
    $col = $set.Table.Columns
    $h = $(if ($col.Contains('acImapServer')) { Get-Str $set['acImapServer'] } else { '' })
    if (-not $h) { $h = Get-Str $set['acSmtpServer'] }
    $mode = 1
    if ($col.Contains('anImapSsl') -and $set['anImapSsl'] -isnot [DBNull]) { $mode = [Math]::Max(0, [Math]::Min(2, [int]$set['anImapSsl'])) }
    $port = $(if ($mode -eq 1) { 993 } else { 143 })
    if ($col.Contains('anImapPort') -and $set['anImapPort'] -isnot [DBNull] -and [int]$set['anImapPort'] -gt 0) { $port = [int]$set['anImapPort'] }
    $u = $(if ($col.Contains('acImapKorisnik')) { Get-Str $set['acImapKorisnik'] } else { '' })
    if (-not $u) { $u = Get-Str $set['acSmtpKorisnik'] }
    return @{ Host = $h; Port = $port; Mode = $mode; User = $u; NoCert = [bool]$set['anBezProvjereCertifikata'] }
}
# poruka greske bez omotaca PowerShell-a ("Exception calling ...")
function Get-InnerErr($er) {
    $e = $er.Exception
    while ($e -is [System.Management.Automation.MethodInvocationException] -and $null -ne $e.InnerException) { $e = $e.InnerException }
    return $e.Message
}
function Open-Imap($set) {
    $is = Get-ImapSettings $set
    if (-not $is.Host) { throw 'Nema IMAP servera (ni SMTP servera) u podešavanjima slanja.' }
    if (-not $is.User) { throw 'Nema korisničkog imena mail naloga (Podešavanja slanja).' }
    $pwd = Get-SmtpPassword
    if (-not $pwd) { throw 'Nema lozinke mail naloga. Na serveru pokreni: Posalji-Izvjestaje.ps1 -SetPassword' }
    try { $im = New-Object CerImap($is.Host, $is.Port, $is.Mode, $is.NoCert, 20000) }
    catch { throw "IMAP $($is.Host):$($is.Port) - $(Get-InnerErr $_)" }
    try { $im.Login($is.User, $pwd) } catch { $im.Dispose(); throw "IMAP $($is.Host):$($is.Port) - $(Get-InnerErr $_) (korisnik $($is.User); lozinka kao za slanje, -SetPassword)" }
    return $im
}
# 1.28.0: sta server radi - zahtjev u obradi (RADI) i ostali koji cekaju (CEKA); aplikacija to pokazuje dok ceka
function Set-ReqProgress($conn, $reqId, [string]$what) {
    Close-ReqPhase
    $script:CurReq = @{ Conn = $conn; Id = $reqId; What = $what; T = (Get-Date).ToString('HH:mm:ss'); Sw = [Diagnostics.Stopwatch]::StartNew(); Phase = ''; PhSw = $null; Log = (New-Object System.Collections.ArrayList) }
    if ($DryRun) { return }
    $t = $script:CurReq.T
    try {
        if ($null -ne $reqId) {
            [void](Invoke-Exec $conn "UPDATE dbo._Izvjestaji_Zahtjevi SET acStatus = N'RADI', acPoruka = @m WHERE anId = @id AND adObradjeno IS NULL;" @{ '@id' = [int]$reqId; '@m' = "Server pravi: $what (od $t)" })
            [void](Invoke-Exec $conn "UPDATE dbo._Izvjestaji_Zahtjevi SET acStatus = N'CEKA', acPoruka = @m WHERE anId <> @id AND adObradjeno IS NULL;" @{ '@id' = [int]$reqId; '@m' = "Na redu poslije: $what (server radi od $t)" })
        } else {
            [void](Invoke-Exec $conn "UPDATE dbo._Izvjestaji_Zahtjevi SET acStatus = N'CEKA', acPoruka = @m WHERE adObradjeno IS NULL;" @{ '@m' = "Na redu poslije zakazanog izvještaja: $what (server radi od $t)" })
        }
    } catch { Write-FileLog "Status zahtjeva se ne moze upisati ($($_.Exception.Message))." }
}
# 1.31.0: faza izvjestaja (citanje iz baze, Excel, PDF, slanje...): poruka zahtjeva u obradi (Cer IT je prikazuje dok ceka) i
# zahtjevi koji su stigli u medjuvremenu dobiju "Na redu poslije"; trajanje svake faze ide u izvjestaji.log (Close-ReqPhase).
$script:CurReq = $null
function Set-ReqPhase([string]$phase) {
    $c = $script:CurReq
    if ($null -eq $c) { return }
    if ($c.Phase) { [void]$c.Log.Add("$($c.Phase) $([Math]::Round($c.PhSw.Elapsed.TotalSeconds, 1)) s") }
    $c.Phase = $phase; $c.PhSw = [Diagnostics.Stopwatch]::StartNew()
    if ($DryRun) { return }
    $el = [int]$c.Sw.Elapsed.TotalSeconds
    try {
        if ($null -ne $c.Id) {
            [void](Invoke-Exec $c.Conn "UPDATE dbo._Izvjestaji_Zahtjevi SET acStatus = N'RADI', acPoruka = @m WHERE anId = @id AND adObradjeno IS NULL;" @{ '@id' = [int]$c.Id; '@m' = "Server pravi: $($c.What) - $phase (od $($c.T), $el s)" })
            [void](Invoke-Exec $c.Conn "UPDATE dbo._Izvjestaji_Zahtjevi SET acStatus = N'CEKA', acPoruka = @m WHERE anId <> @id AND adObradjeno IS NULL;" @{ '@id' = [int]$c.Id; '@m' = "Na redu poslije: $($c.What) - $phase (server radi od $($c.T))" })
        } else {
            [void](Invoke-Exec $c.Conn "UPDATE dbo._Izvjestaji_Zahtjevi SET acStatus = N'CEKA', acPoruka = @m WHERE adObradjeno IS NULL;" @{ '@m' = "Na redu poslije zakazanog izvještaja: $($c.What) - $phase (server radi od $($c.T))" })
        }
    } catch { }
}
# kraj zahtjeva / pravila: faze sa trajanjem u izvjestaji.log
function Close-ReqPhase {
    $c = $script:CurReq
    if ($null -eq $c) { return }
    if ($c.Phase) { [void]$c.Log.Add("$($c.Phase) $([Math]::Round($c.PhSw.Elapsed.TotalSeconds, 1)) s") }
    if ($c.Log.Count -gt 0) { Write-FileLog "  faze ($($c.What)): $($c.Log -join '; ')" }
    $script:CurReq = $null
}
function Set-ResendStatus($conn, [string]$msg) {
    try { [void](Invoke-Exec $conn 'UPDATE dbo._Izvjestaji_Postavke SET adPonoviKrug = GETDATE(), acPonoviKrug = @m;' @{ '@m' = $(if ($msg.Length -gt 400) { $msg.Substring(0, 400) } else { $msg }) }) }
    catch { Write-FileLog "Ponovno slanje: status se ne moze upisati ($($_.Exception.Message))." }
}
# Nove poruke "Posalji ponovo izvjestaj CERIT-R..." -> zahtjevi u _Izvjestaji_Zahtjevi (obradi ih $reqPass u istom krugu)
function Invoke-MailRequests($conn, $set) {
    $minMin = 10
    if ($set.Table.Columns.Contains('anPonoviMin') -and $set['anPonoviMin'] -isnot [DBNull]) { $minMin = [Math]::Max(0, [Math]::Min(1440, [int]$set['anPonoviMin'])) }
    $acc = 0; $rej = 0; $seen = 0
    $im = Open-Imap $set
    try {
        [void]$im.Command('SELECT INBOX', $null)
        $uids = New-Object System.Collections.ArrayList
        foreach ($l in $im.Command('UID SEARCH UNSEEN SUBJECT "CERIT-R"', $null)) {
            if ($l -match '^\*\s+SEARCH\b(.*)$') { foreach ($x in ($Matches[1].Trim() -split '\s+')) { $u = 0; if ([int]::TryParse($x, [ref]$u)) { [void]$uids.Add($u) } } }
        }
        foreach ($uid in @($uids | Select-Object -First 30)) {
            $seen++
            $why = ''
            try {
                $h = Get-ImapHeader ($im.Command("UID FETCH $uid (BODY.PEEK[HEADER.FIELDS (FROM SUBJECT)])", $null))
                $m = [regex]::Match($h.Subject, 'CERIT-R(\d{1,9})-([0-9A-Fa-f]{10})')
                if (-not $m.Success) { $why = 'naslov bez oznake pravila' }
                elseif (-not $h.From) { $why = 'nema adrese pošiljaoca' }
                else {
                    $rid = [int]$m.Groups[1].Value
                    if (-not (Test-ResendToken $rid $m.Groups[2].Value)) { $why = "pogrešan potpis (pravilo $rid)" }
                    else {
                        $rt = Get-Table $conn 'SELECT * FROM dbo._Izvjestaji_Pravila WHERE anId = @id;' @{ '@id' = $rid }
                        if ($rt.Rows.Count -eq 0) { $why = "pravilo $rid ne postoji" }
                        else {
                            $rule = $rt.Rows[0]
                            $prm = Get-RuleParams $rule
                            $list = @(@(Get-Recipients (Get-Str $rule['acPrimaoci'])) + @($prm.Cc) | ForEach-Object { ([string]$_).Trim().ToLowerInvariant() })
                            if ($list -notcontains $h.From) { $why = "$($h.From) nije primalac pravila $rid" }
                            else {
                                $recent = Get-Table $conn ("SELECT COUNT(*) AS N FROM dbo._Izvjestaji_Zahtjevi WHERE acTip = 'PRAVILO' AND anPravilo = @id AND acPrimaoci = @to " +
                                                           "AND acUserIns LIKE N'Mejl:%' AND (adObradjeno IS NULL OR adObradjeno >= DATEADD(MINUTE, -@min, GETDATE()));") @{
                                    '@id' = $rid; '@to' = $h.From; '@min' = $minMin }
                                if ([int]$recent.Rows[0]['N'] -gt 0) { $why = "ponovljen zahtjev ($($h.From), pravilo $rid) u $minMin min - preskočeno" }
                                else {
                                    [void](Invoke-Exec $conn "INSERT INTO dbo._Izvjestaji_Zahtjevi (acTip, anPravilo, acPrimaoci, acUserIns) VALUES ('PRAVILO', @id, @to, @who);" @{
                                        '@id' = $rid; '@to' = $h.From; '@who' = $(if ($h.From.Length -gt 44) { 'Mejl: ' + $h.From.Substring(0, 44) } else { "Mejl: $($h.From)" }) })
                                    $acc++
                                    Write-FileLog "Ponovno slanje: zahtjev iz mejla - pravilo $rid ($(Get-Str $rule['acNaziv'])) za $($h.From)."
                                }
                            }
                        }
                    }
                }
            } catch { $why = "greška: $(Get-InnerErr $_)" }
            if ($why) { $rej++; Write-FileLog "Ponovno slanje: poruka $uid odbijena - $why." }
            try { [void]$im.Command("UID STORE $uid +FLAGS.SILENT (\Seen)", $null) } catch { Write-FileLog "Ponovno slanje: poruka $uid se ne moze oznaciti procitanom ($($_.Exception.Message))." }
        }
    } finally { $im.Dispose() }
    return @{ Seen = $seen; Accepted = $acc; Rejected = $rej }
}

# Jedan izvjestaj: artikli -> Excel -> mejl. Vraca @{ Count; WithStock; File }
# Grupe za Excel (izgled GRUPE_PRAVILO / GRUPE_KLASIF): redovi idu u grupe redom kojim su stigli iz upita (klasifikacija, ident).
# GRUPE_PRAVILO: grupa = stavka iz klasifikacija pravila (redom kako su upisane); artikal ide u prvu koja mu odgovara
# (bez % = tacna klasifikacija, sa % = obrazac; _ je obican znak, kao u upitu). GRUPE_KLASIF: grupa = klasifikacija artikla.
function Get-ReportGroups($dt, $rows, [string]$klas, [string]$mode) {
    $groups = [ordered]@{}
    $entries = New-Object System.Collections.ArrayList
    if ($mode -eq 'GRUPE_PRAVILO') {
        foreach ($v in ($klas -split '[,;\r\n]+')) {
            $v = $v.Trim(); if (-not $v) { continue }
            $rx = '^' + ([regex]::Escape($v) -replace '%', '.*') + '$'
            [void]$entries.Add(@{ Key = $v; Rx = $rx })
            if (-not $groups.Contains($v)) { $groups[$v] = New-Object System.Collections.ArrayList }
        }
    }
    for ($i = 0; $i -lt $dt.Rows.Count; $i++) {
        $kl = ([string]$dt.Rows[$i]['KlasStat']).Trim()
        $key = $null
        if ($mode -eq 'GRUPE_PRAVILO') {
            foreach ($e in $entries) { if ($kl -imatch $e.Rx) { $key = $e.Key; break } }
            if ($null -eq $key) { $key = 'Ostalo' }
        } else { $key = $(if ($kl) { $kl } else { '(bez klasifikacije)' }) }
        if (-not $groups.Contains($key)) { $groups[$key] = New-Object System.Collections.ArrayList }
        [void]$groups[$key].Add($rows[$i])
    }
    $list = New-Object System.Collections.ArrayList
    foreach ($k in $groups.Keys) {
        $n = $groups[$k].Count
        if ($n -eq 0) { continue }                                      # klasifikacija pravila bez artikala: nema grupe
        [void]$list.Add(@{ Key = $k; Title = "Klasifikacija $k  ·  $n $(if ($n % 10 -eq 1 -and $n % 100 -ne 11) { 'artikal' } elseif (($n % 10) -in 2..4 -and ($n % 100) -notin 12..14) { 'artikla' } else { 'artikala' })"; Rows = $groups[$k] })
    }
    return , $list
}

# Izgled ZALIHA (1.20.0): @{ Mode = '' / GRUPE / KARTICE; Dim = kljuc iz $StockGroupDims }. Stari kodovi (1.12.0 / 1.18.0):
# GRUPE_PRAVILO / KARTICE_PRAVILO = po klasifikacijama iz pravila, GRUPE_KLASIF / KARTICE_KLASIF = po klasifikaciji artikla.
$StockGroupDims = [ordered]@{
    'pravilo' = 'Klasifikacija'; 'klas' = 'Klasifikacija'; 'grupa' = 'Grupa klasifikacije'; 'podgrupa' = 'Podgrupa klasifikacije'
    'brend' = 'Brend'; 'proizv' = 'Proizvođač'; 'dob' = 'Primarni dobavljač'; 'objekat' = 'Objekat'
}
function Get-StockLayout($rp) {
    $res = @{ Mode = ''; Dim = '' }
    if ($rp.Izgled) {
        $res.Mode = $(if ($rp.Izgled -like 'KARTICE_*') { 'KARTICE' } else { 'GRUPE' })
        $res.Dim = $(if ($rp.Izgled -like '*_PRAVILO') { 'pravilo' } else { 'klas' })
        return $res
    }
    $p = $rp.Raw
    if ($null -eq $p) { return $res }
    $lay = [string]$p.izgled; $d = [string]$p.grupa
    if (@('GRUPE', 'KARTICE') -contains $lay -and $d -and $StockGroupDims.Contains($d)) { $res.Mode = $lay; $res.Dim = $d }
    return $res
}
# Grupe po osobini artikla (grupa / podgrupa klasifikacije, brend, proizvodjac, dobavljac): abecedno, (bez ...) na kraju
function Get-StockDimGroups($dt, $rows, [string]$dim) {
    $groups = @{}
    for ($i = 0; $i -lt $dt.Rows.Count; $i++) {
        $r = $dt.Rows[$i]
        $kl = Get-Str $r['KlasStat']; if (-not $kl) { $kl = '(bez klasifikacije)' }
        $key = switch ($dim) {
            'grupa'    { $(if ($kl.StartsWith('(')) { $kl } else { Get-KlasLevel $kl 1 }) }
            'podgrupa' { $(if ($kl.StartsWith('(')) { $kl } else { Get-KlasLevel $kl 2 }) }
            'brend'    { Get-Str $r['BrendStat'] }
            'proizv'   { Get-Str $r['ProizvStat'] }
            'dob'      { Get-Str $r['DobStat'] }
            default    { $kl }
        }
        if (-not $key) { $key = '(bez vrijednosti)' }
        if (-not $groups.ContainsKey($key)) { $groups[$key] = New-Object System.Collections.ArrayList }
        [void]$groups[$key].Add($rows[$i])
    }
    $label = $StockGroupDims[$dim]
    $list = New-Object System.Collections.ArrayList
    foreach ($k in @($groups.Keys | Sort-Object @{ Expression = { ([string]$_).StartsWith('(') } }, @{ Expression = { [string]$_ } })) {
        $n = $groups[$k].Count
        [void]$list.Add(@{ Key = [string]$k; Title = "$($label): $k  ·  $(Format-RowCount $n 'artikal' 'artikla' 'artikala')"; Rows = $groups[$k] })
    }
    return , $list
}
# Zaliha po objektu (1.20.0): artikli iz izvjestaja x objekti pravila, samo gdje zaliha nije 0 (kao Kolona: Objekti u Cer IT-u)
$sqlObjStock = @'
SET NOCOUNT ON;
DECLARE @i TABLE (i varchar(30) COLLATE DATABASE_DEFAULT PRIMARY KEY);
INSERT INTO @i (i) SELECT DISTINCT LTRIM(RTRIM(x.i.value('.', 'varchar(30)'))) FROM @ids.nodes('/r/i') x(i);
DECLARE @w TABLE (w varchar(30) COLLATE DATABASE_DEFAULT PRIMARY KEY);
INSERT INTO @w (w) SELECT DISTINCT LTRIM(RTRIM(x.i.value('.', 'varchar(30)'))) FROM @skl.nodes('/r/i') x(i);
SELECT LTRIM(RTRIM(s.acIdent)) AS Ident, LTRIM(RTRIM(s.acWarehouse)) AS Sifra,
       CAST(LTRIM(RTRIM(s.acWarehouse)) + CASE WHEN LTRIM(RTRIM(ISNULL(MAX(ss.acName2), N''))) <> N''
                                               THEN N' - ' + LTRIM(RTRIM(MAX(ss.acName2))) ELSE N'' END AS nvarchar(200)) AS Objekat,
       CAST(SUM(s.anStock) AS decimal(19, 3)) AS Zaliha
FROM dbo.tHE_Stock s
    INNER JOIN @i t ON t.i = s.acIdent
    INNER JOIN @w w ON w.w = s.acWarehouse
    LEFT JOIN dbo.tHE_SetSubj ss ON ss.acSubject = s.acWarehouse
GROUP BY s.acIdent, s.acWarehouse
HAVING SUM(s.anStock) <> 0
OPTION (RECOMPILE);
'@
# Grupe po objektu: iza kolone Naziv (inace iza Identa) se dodaju Objekat i Zaliha u objektu; red artikla se ponavlja za svaki objekat
# sa zalihom. Redoslijed grupa = redoslijed objekata pravila; artikli bez zalihe u tim objektima su u posljednjoj grupi.
function Get-StockObjGroups($conn, $dt, $rows, [string[]]$heads, $objekti) {
    $n = $heads.Count
    $pos = $n
    for ($c = 0; $c -lt $n; $c++) { if ($heads[$c] -eq 'Naziv') { $pos = $c + 1; break } }
    if ($pos -eq $n) { for ($c = 0; $c -lt $n; $c++) { if ($heads[$c] -eq 'Ident') { $pos = $c + 1; break } } }
    $nh = New-Object 'string[]' ($n + 2)
    [Array]::Copy($heads, 0, $nh, 0, $pos); [Array]::Copy($heads, $pos, $nh, $pos + 2, $n - $pos)
    $nh[$pos] = 'Objekat'; $nh[$pos + 1] = 'Zaliha u objektu'
    $ids = New-Object System.Collections.ArrayList
    foreach ($r in $dt.Rows) { $id = Get-Str $r['IdentStat']; if ($id) { [void]$ids.Add($id) } }
    $map = @{}; $labels = @{}
    if ($ids.Count -gt 0 -and @($objekti).Count -gt 0) {
        $tab = Get-Table $conn $sqlObjStock @{ '@ids' = (ConvertTo-XmlList $ids); '@skl' = (ConvertTo-XmlList $objekti) }
        foreach ($r in $tab.Rows) {
            $id = Get-Str $r['Ident']; $sk = Get-Str $r['Sifra']
            $labels[$sk] = Get-Str $r['Objekat']
            if (-not $map.ContainsKey($id)) { $map[$id] = New-Object System.Collections.ArrayList }
            [void]$map[$id].Add(@{ Sifra = $sk; Zaliha = [decimal]$r['Zaliha'] })
        }
    }
    # 1.31.0: red se pravi u petlji (bez poziva bloka za svaki red - brze za hiljade artikala x objekti)
    $groups = [ordered]@{}
    foreach ($o in $objekti) { $k = ([string]$o).Trim(); if ($k -and -not $groups.Contains($k)) { $groups[$k] = New-Object System.Collections.ArrayList } }
    $none = New-Object System.Collections.ArrayList
    $zero = [decimal]0
    for ($i = 0; $i -lt $dt.Rows.Count; $i++) {
        $id = Get-Str $dt.Rows[$i]['IdentStat']
        $lst = $map[$id]
        $src = $rows[$i]
        if ($null -eq $lst -or $lst.Count -eq 0) {
            $dst = New-Object 'object[]' ($n + 2)
            [Array]::Copy($src, 0, $dst, 0, $pos); [Array]::Copy($src, $pos, $dst, $pos + 2, $n - $pos)
            $dst[$pos] = '(bez zalihe u objektima)'; $dst[$pos + 1] = $zero
            [void]$none.Add($dst)
            continue
        }
        foreach ($e in $lst) {
            if (-not $groups.Contains($e.Sifra)) { $groups[$e.Sifra] = New-Object System.Collections.ArrayList }
            $dst = New-Object 'object[]' ($n + 2)
            [Array]::Copy($src, 0, $dst, 0, $pos); [Array]::Copy($src, $pos, $dst, $pos + 2, $n - $pos)
            $dst[$pos] = $labels[$e.Sifra]; $dst[$pos + 1] = $e.Zaliha
            [void]$groups[$e.Sifra].Add($dst)
        }
    }
    $list = New-Object System.Collections.ArrayList
    foreach ($k in $groups.Keys) {
        $g = $groups[$k]
        if ($g.Count -eq 0) { continue }                                # objekat bez ijednog artikla sa zalihom: nema grupe
        $lbl = $(if ($labels[$k]) { $labels[$k] } else { $k })
        [void]$list.Add(@{ Key = $lbl; Title = "Objekat: $lbl  ·  $(Format-RowCount $g.Count 'artikal' 'artikla' 'artikala')"; Rows = $g })
    }
    if ($none.Count -gt 0) {
        [void]$list.Add(@{ Key = 'Bez zalihe'; Title = "Bez zalihe u izabranim objektima  ·  $(Format-RowCount $none.Count 'artikal' 'artikla' 'artikala')"; Rows = $none })
    }
    return @{ Heads = $nh; Groups = $list }
}

# ---------- slike artikala (1.21.0) ----------
# Kes na serveru: folder slike-kes pored skripte, JPG najvise 400 px; naziv = ident (A-Z 0-9 - . ; ostalo _xxxx) ~ bajtova originala
# (isti kao kes Cer IT-a), pa se promijenjena slika ucita ponovo. Kljuc slike = "IDENT|bajtova".
$PicCacheDir = Join-Path $Here 'slike-kes'
$PicMaster = 400
function Get-PicName([string]$key) {
    $i = $key.LastIndexOf('|'); $id = $key.Substring(0, $i).Trim().ToUpperInvariant()
    $ev = [System.Text.RegularExpressions.MatchEvaluator]{ param($m) '_' + ([int][char]$m.Value).ToString('x4') }
    return ([regex]::Replace($id, '[^A-Z0-9\-\.]', $ev) + '~' + $key.Substring($i + 1) + '.jpg')
}
# bajtovi slike -> JPG najvise $maxPx px (bijela pozadina, proporcije); $null = nije slika
function ConvertTo-PicJpeg([byte[]]$bytes, [int]$maxPx) {
    Add-Type -AssemblyName System.Drawing
    $ms = New-Object System.IO.MemoryStream(, $bytes)
    try {
        $src = [System.Drawing.Image]::FromStream($ms, $false, $false)
        try {
            $sc = [Math]::Min(1.0, [Math]::Min($maxPx / [double]$src.Width, $maxPx / [double]$src.Height))
            $w = [Math]::Max(1, [int][Math]::Round($src.Width * $sc)); $h = [Math]::Max(1, [int][Math]::Round($src.Height * $sc))
            $bmp = New-Object System.Drawing.Bitmap($w, $h)
            try {
                $g = [System.Drawing.Graphics]::FromImage($bmp)
                $ia = New-Object System.Drawing.Imaging.ImageAttributes
                try {
                    $g.Clear([System.Drawing.Color]::White)
                    $g.InterpolationMode = [System.Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic
                    $g.PixelOffsetMode = [System.Drawing.Drawing2D.PixelOffsetMode]::HighQuality
                    $ia.SetWrapMode([System.Drawing.Drawing2D.WrapMode]::TileFlipXY)
                    $g.DrawImage($src, (New-Object System.Drawing.Rectangle(0, 0, $w, $h)), 0, 0, $src.Width, $src.Height, [System.Drawing.GraphicsUnit]::Pixel, $ia)
                } finally { $ia.Dispose(); $g.Dispose() }
                $codec = @([System.Drawing.Imaging.ImageCodecInfo]::GetImageEncoders() | Where-Object { $_.MimeType -eq 'image/jpeg' })[0]
                $ep = New-Object System.Drawing.Imaging.EncoderParameters(1)
                $ep.Param[0] = New-Object System.Drawing.Imaging.EncoderParameter([System.Drawing.Imaging.Encoder]::Quality, [long]86)
                $out = New-Object System.IO.MemoryStream
                try { $bmp.Save($out, $codec, $ep); return , $out.ToArray() } finally { $out.Dispose() }
            } finally { $bmp.Dispose() }
        } finally { $src.Dispose() }
    } catch { return $null } finally { $ms.Dispose() }
}
# slike za Excel: kljuc -> @{ Bytes; W; H } (2 x $px, najvise 400); u bazu samo za slike kojih nema u kesu (po 16 artikala)
function Get-ReportPics($conn, [string[]]$keys, [int]$px) {
    $out = @{}
    if (@($keys).Count -eq 0) { return $out }
    if (-not (Test-Path -LiteralPath $PicCacheDir)) { [void](New-Item -ItemType Directory -Path $PicCacheDir) }
    $have = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($f in [System.IO.Directory]::EnumerateFiles($PicCacheDir, '*.jpg')) { [void]$have.Add([System.IO.Path]::GetFileName($f)) }
    $names = @{}
    $miss = New-Object System.Collections.ArrayList
    foreach ($k in $keys) { $n = Get-PicName $k; $names[$k] = $n; if (-not $have.Contains($n)) { [void]$miss.Add($k.Substring(0, $k.LastIndexOf('|'))) } }
    $loaded = 0
    for ($i = 0; $i -lt $miss.Count; $i += 16) {
        $chunk = @($miss[$i..([Math]::Min($i + 15, $miss.Count - 1))])
        $cmd = New-Cmd $conn "SELECT si.acIdent, si.acPicture FROM dbo.tHE_SetItem si WHERE si.acIdent IN (SELECT LTRIM(RTRIM(x.i.value('.', 'varchar(100)'))) FROM @ids.nodes('/r/i') x(i)) AND DATALENGTH(si.acPicture) > 0" @{ '@ids' = (ConvertTo-XmlList $chunk) }
        $rd = $cmd.ExecuteReader([System.Data.CommandBehavior]::SequentialAccess)
        try {
            while ($rd.Read()) {
                $id = ([string]$rd.GetValue(0)).Trim()
                $bytes = [byte[]]$rd.GetValue(1)
                $jpg = ConvertTo-PicJpeg $bytes $PicMaster
                if ($null -eq $jpg) { continue }
                $file = Join-Path $PicCacheDir (Get-PicName "$id|$($bytes.Length)")
                $tmp = "$file.$([guid]::NewGuid().ToString('N')).tmp"
                [System.IO.File]::WriteAllBytes($tmp, $jpg)
                if ([System.IO.File]::Exists($file)) { [System.IO.File]::Delete($file) }
                [System.IO.File]::Move($tmp, $file)
                $loaded++
            }
        } finally { $rd.Dispose() }
    }
    if ($loaded -gt 0) { Write-FileLog "Slike artikala: ucitano iz baze $loaded (kes: $PicCacheDir)." }
    $mx = [Math]::Min($PicMaster, 2 * $px)
    foreach ($k in $keys) {
        $pb = Get-XlsxPicBytes (Join-Path $PicCacheDir $names[$k]) $mx
        if ($null -ne $pb) { $out[$k] = $pb }
    }
    return $out
}

# 1.27.0: boja tipa izvjestaja (mejl, PDF) i pravilo za dugme Ponovo mi posalji ($resend = dugme u mejlu)
function Invoke-Report($conn, $set, $rule, [string[]]$to, [string]$folder, [bool]$resend = $true) {
    $tip = $(if ($rule.Table.Columns.Contains('acTip')) { Get-Str $rule['acTip'] } else { '' })
    $script:MailAccent = $(if ($script:TypeColors.ContainsKey($tip)) { $script:TypeColors[$tip] } elseif ($TypeAccent.ContainsKey($tip)) { $TypeAccent[$tip] } else { '#C77C12' })
    $script:MailRule = $(if ($resend) { $rule } else { $null })
    try { return Invoke-ReportCore $conn $set $rule $to $folder }
    finally { $script:MailRule = $null }
}
function Invoke-ReportCore($conn, $set, $rule, [string[]]$to, [string]$folder) {
    $tip = $(if ($rule.Table.Columns.Contains('acTip')) { Get-Str $rule['acTip'] } else { '' })
    Set-ReqPhase 'čitam podatke iz baze'                                    # 1.31.0: faze u statusu zahtjeva i u logu
    if ($SalesTypes.Contains($tip)) { return Invoke-SalesReport $conn $set $rule $to $folder }
    if ($tip -eq 'OBRACUN') { return Invoke-ObracunReport $conn $set $rule $to $folder }
    if ($tip -eq 'SQL') { return Invoke-SqlReport $conn $set $rule $to $folder }
    if ($tip -eq 'PRATI') { return Invoke-WatchReport $conn $set $rule $to $folder }          # 1.26.0
    $naziv = Get-Str $rule['acNaziv']
    $klas  = Get-Str $rule['acKlasifikacije']
    $cols = Get-RuleCols $rule
    $web = Get-RuleFlag $rule 'anSamoWebshop'
    $rp = Get-RuleParams $rule
    # objekti za zalihu: izabrani u pravilu (1.18.0), inace iz podesavanja slanja
    $objekti = @($rp.Objekti)
    if ($objekti.Count -eq 0) { $objekti = @((Get-Str $set['acObjekti']) -split '[,;\r\n]+' | ForEach-Object { $_.Trim() } | Where-Object { $_ }) }
    if ($objekti.Count -eq 0) { throw 'U podešavanjima nema objekata za zalihu (_Izvjestaji_Postavke.acObjekti).' }
    $bez = $rp.BezZalihe
    Set-ReqPhase 'čitam artikle i zalihe iz baze'
    $dt = Get-Items $conn $klas $cols ([bool]$rule['anSamoAktivni']) $web ([bool]$rule['anSamoSaZalihom']) $bez $rp.Zakljucani $objekti $rp.Uslov $rp.Vrijednost
    $specs = Get-ColSpecs $cols $objekti
    # nijedan artikal ne zadovoljava kriterijum: izvjestaj se ne pravi i ne salje (1.12.0)
    if ($dt.Rows.Count -eq 0) { return @{ Count = 0; Skipped = $true; File = $null; Msg = 'nema nijednog artikla koji zadovoljava kriterijum - izvještaj nije poslat' } }
    $rows = New-Object System.Collections.ArrayList
    $withStock = 0; $sum = [decimal]0
    # cijena sa akcijom (1.22.0): u celiji CerAkcPrice (nova cijena + redovna za precrtani prikaz u Excelu)
    $akc = New-Object System.Collections.ArrayList
    for ($i = 0; $i -lt $specs.Count; $i++) {
        $ok = $(if ($specs[$i].Key -eq 'AkcCijenaSa') { 'AkcStaraSaStat' } elseif ($specs[$i].Key -eq 'AkcCijenaBez') { 'AkcStaraBezStat' } else { '' })
        if ($ok -and $dt.Columns.Contains($ok)) { [void]$akc.Add(@{ I = $i; Old = $ok }) }
    }
    foreach ($r in $dt.Rows) {
        $z = [decimal]$r['ZalihaStat']
        if ($z -gt 0) { $withStock++ }
        $sum += $z
        $vals = New-Object 'object[]' $specs.Count
        for ($i = 0; $i -lt $specs.Count; $i++) {
            $v = $r[$specs[$i].Key]
            $vals[$i] = $(if ($v -is [string]) { $v.Trim() } else { $v })
        }
        foreach ($a in $akc) {
            $nv = $vals[$a.I]; $ov = $r[$a.Old]
            if ($null -ne $nv -and $nv -isnot [DBNull] -and $null -ne $ov -and $ov -isnot [DBNull] -and [decimal]$ov -ne [decimal]$nv) {
                $vals[$a.I] = New-Object CerAkcPrice([decimal]$nv, [decimal]$ov)
            }
        }
        [void]$rows.Add($vals)
    }
    # slika artikla (1.21.0): u celiji oznaka sa kljucem slike (IDENT|bajtova), Write-Xlsx stavi sliku izabrane velicine
    $pics = $null; $picNote = ''
    $pci = -1; for ($i = 0; $i -lt $specs.Count; $i++) { if ($specs[$i].Key -eq 'Slika') { $pci = $i } }
    if ($pci -ge 0) {
        $mk = [string][char]1 + 'IMG:'
        $keys = New-Object System.Collections.ArrayList
        $seen = @{}
        for ($ri = 0; $ri -lt $rows.Count; $ri++) {
            $len = $rows[$ri][$pci]
            $key = $null
            if ($null -ne $len -and $len -isnot [DBNull] -and [long]$len -gt 0) { $key = (Get-Str $dt.Rows[$ri]['IdentStat']).ToUpperInvariant() + '|' + [long]$len }
            if ($key) { $rows[$ri][$pci] = $mk + $key; if (-not $seen.ContainsKey($key)) { $seen[$key] = 1; [void]$keys.Add($key) } } else { $rows[$ri][$pci] = '' }
        }
        Set-ReqPhase "slike artikala ($($keys.Count))"
        try {
            $pd = Get-ReportPics $conn ([string[]]$keys) ([int]$rp.SlikaPx)
            $pics = @{ Px = [int]$rp.SlikaPx; Data = $pd }
        } catch {
            Write-FileLog "Slike artikala ($naziv): $($_.Exception.Message) - Excel bez slika."
            $picNote = ' Slike artikala nisu u prilogu (greška pri čitanju slika).'
        }
    }
    $now = Get-Date
    $safe = ($naziv -replace '[\\/:\*\?"<>\|]', '_' -replace '\s+', '_')
    if (-not $safe) { $safe = "Pravilo_$($rule['anId'])" }
    # prefiks naziva fajla iz pravila (prazno = Zalihe); ostatak: _<naziv pravila>_<datum>_<vrijeme>.xlsx
    $prefix = ''
    if ($rule.Table.Columns.Contains('acPrefiks')) { $prefix = Get-Str $rule['acPrefiks'] }
    $prefix = ($prefix -replace '[\\/:\*\?"<>\|]', '_' -replace '\s+', '_').Trim('_')
    if (-not $prefix) { $prefix = 'Zalihe' }
    $file = Join-Path $folder ("{0}_{1}_{2}.xlsx" -f $prefix, $safe, $now.ToString('yyyy-MM-dd_HHmm'))
    $layout = $null
    $heads = [string[]]@($specs | ForEach-Object { $_.Head })
    $sl = Get-StockLayout $rp                                           # grupe / kartice po kriterijumu (1.20.0)
    if ($sl.Mode) {
        if ($sl.Dim -eq 'objekat') {
            Set-ReqPhase "zaliha po objektima ($($dt.Rows.Count) artikala, $(@($objekti).Count) objekata)"
            $og = Get-StockObjGroups $conn $dt $rows $heads $objekti
            $heads = [string[]]$og.Heads; $groups = $og.Groups
        } elseif ($sl.Dim -eq 'pravilo') { $groups = Get-ReportGroups $dt $rows $klas 'GRUPE_PRAVILO' }
        elseif ($sl.Dim -eq 'klas') { $groups = Get-ReportGroups $dt $rows $klas 'GRUPE_KLASIF' }
        else { $groups = Get-StockDimGroups $dt $rows $sl.Dim }
        $layout = @{ Groups = $groups; Gap = $rp.Razmak; TitleRow = $rp.NaslovGrupe; Sheets = ($sl.Mode -eq 'KARTICE') }
    }
    # sumarna tabela (1.13.0): zbir spiska po klasifikaciji, grupi, podgrupi, brendu, proizvodjacu, dobavljacu (list Sumarno)
    # analitika (1.14.0): pokazatelji i grafikoni zaliha (list Analitika)
    $extra = $null; $sumHtml = ''; $anaHtml = ''
    $of = Get-OutFormat $rp                                              # 1.27.0: PDF, Excel ili oba
    $maHtml = ''; $maOn = ((Get-MailAna $rp).Keys.Count -gt 0)
    if (@($rp.Sumarno).Count -gt 0 -or $rp.Analitika -or $rp.Kartice -or $maOn) {
        $items = New-Object System.Collections.ArrayList
        foreach ($r in $dt.Rows) {
            $z = [decimal]$r['ZalihaStat']; $kl = Get-Str $r['KlasStat']
            [void]$items.Add(@{ Ident = (Get-Str $r['IdentStat']); Naziv = (Get-Str $r['NazivStat'])
                                Klas = $(if ($kl) { $kl } else { '(bez klasifikacije)' }); Brend = (Get-Str $r['BrendStat']); Proizv = (Get-Str $r['ProizvStat'])
                                Dob = (Get-Str $r['DobStat']); Zaliha = $z; Vrijednost = [decimal][Math]::Round($z * [decimal]$r['CijenaStat'], 2) })
        }
        $extra = @{ Summary = $null; Analytics = $null }
        if (@($rp.Sumarno).Count -gt 0) { $extra.Summary = Get-ItemSummaryBlocks $items $rp.Sumarno; $sumHtml = Get-SummaryHtml $extra.Summary ($of.Format -ne 'PDF') }
        if ($maOn) { Initialize-KlasNames $conn $rp; $maHtml = Get-MailAnaItemsHtml $rp $items }      # 1.48.0
        if ($rp.Analitika -or $rp.Kartice) { $extra.Analytics = New-StockAnalytics $naziv $items "na dan $((Get-Date).ToString('dd.MM.yyyy. HH:mm')), objekti: $($objekti -join ', ')" }
    }
    $out = Write-ReportOut $file 'Zalihe' $heads $rows $layout $extra $pics $rp @{ Title = "$(Get-RuleTypeLabel $rp 'ZALIHE' 'Artikli i zalihe') - $naziv"
                                                                                  Sub = "Na dan $($now.ToString('dd.MM.yyyy. HH:mm'))  ·  klasifikacije: $klas  ·  zaliha: $($objekti -join ', ')" }
    $picNote += $out.Note
    $anaHtml = $(if ($null -ne $extra) { Get-AnaMailHtml $extra.Analytics $rp $out } else { '' })     # 1.31.0: kartice po izboru
    $en = [Globalization.CultureInfo]::GetCultureInfo('en-US')
    $subject = Format-Subject $rp.Naslov '{prefiks} - {naziv} - {datum}' $prefix $naziv $now ''

    $html = @"
<div style="font-family:Segoe UI,Arial,sans-serif;font-size:14px;color:#222">
<p>Poštovani,</p>
<p>$($out.Gdje) spisak artikala na dan <b>$($now.ToString('dd.MM.yyyy.'))</b> u <b>$($now.ToString('HH:mm'))</b>.</p>
<table style="border-collapse:collapse;font-size:13px">
<tr><td style="padding:3px 14px 3px 0;color:#666">Izvještaj</td><td style="padding:3px 0"><b>$(Format-Html $naziv)</b></td></tr>
<tr><td style="padding:3px 14px 3px 0;color:#666">Klasifikacije</td><td style="padding:3px 0">$(Format-Html $klas)</td></tr>
<tr><td style="padding:3px 14px 3px 0;color:#666">Artikala</td><td style="padding:3px 0">$($dt.Rows.Count.ToString('N0', $en))</td></tr>
<tr><td style="padding:3px 14px 3px 0;color:#666">Sa zalihom</td><td style="padding:3px 0">$($withStock.ToString('N0', $en))</td></tr>
<tr><td style="padding:3px 14px 3px 0;color:#666">Ukupna zaliha</td><td style="padding:3px 0">$($sum.ToString('N3', $en))</td></tr>
</table>
$anaHtml
$maHtml
$sumHtml
$($out.Body)
<p style="color:#666;font-size:12px">Zaliha je zbir objekata: $(Format-Html ($objekti -join ', ')).$(if ([bool]$rule['anSamoSaZalihom']) { ' Samo artikli sa zalihom.' })$(if ([bool]$rule['anSamoAktivni']) { ' Samo aktivni artikli.' })$(if ($web) { ' Samo artikli na webshopu.' })$(if ($bez) { ' Samo artikli bez zalihe (0 ili manje).' })$(if ($rp.Zakljucani) { ' Samo zaključani artikli.' })$(if ($rp.Uslov -gt 0) { " Zaliha $(@('', '≥', '≤', '=')[$rp.Uslov]) $($rp.Vrijednost.ToString('N4', $en))." })$(if ($sl.Dim -eq 'objekat') { ' U Excelu: artikal se ponavlja za svaki objekat u kome ima zalihu (kolone Objekat i Zaliha u objektu).' })$(Format-Html $picNote)</p>
</div>
"@
    Send-ReportOut $set $to $subject $html $out $rp.Cc
    $ccTxt = $(if ($rp.Cc.Count -gt 0) { ", cc: $($rp.Cc -join ', ')" } else { '' })
    return @{ Count = $dt.Rows.Count; WithStock = $withStock; File = $out.Main; Msg = "$($dt.Rows.Count) artikala, sa zalihom $withStock, $($out.Kinds)$ccTxt" }
}

# =====================================================================
#  TIPOVI IZVJESTAJA PRODAJE (PROD_OBJEKAT, PROD_KORISNIK, PROD_KUPAC, PROD_ARTIKAL)
# =====================================================================
# Vrste dokumenata: podrazumijevane ($SalesDocTypes - veleprodaja, maloprodaja i 32xx), u pravilu se mogu izabrati druge (acParametri.vrste).
# Vrijednosti su sa stavki: bez PDV = anPVVATBase, PDV = anPVVAT, sa PDV = anPVForPay (storno / povrat ulazi sa minusom).
# Prodaja po korisniku = po nosiocu troska na stavci (tHE_MoveItem.acCostDrv, naziv iz tHE_CostDrv).
$SalesTypes = [ordered]@{
    'PROD_OBJEKAT'  = 'Prodaja po objektu'
    'PROD_KORISNIK' = 'Prodaja po korisniku'
    'PROD_KUPAC'    = 'Prodaja po kupcu'
    'PROD_ARTIKAL'  = 'Prodaja po artiklu'
}
# Nazivi tipova po izboru (Cer IT 3.30.0, dbo._Izvjestaji_Tipovi): kljuc = kod tipa; bez tabele / reda = podrazumijevani naziv
$script:TypeNames = @{}
function Get-TypeLabel([string]$key, [string]$default) {
    if ($script:TypeNames.ContainsKey($key) -and $script:TypeNames[$key]) { return $script:TypeNames[$key] }
    return $default
}
# Naziv tipa za tekst mejla: vlastiti naziv iz pravila (acParametri.tipNaziv, Cer IT 3.32.0 - za sve tipove), inace naziv tipa
function Get-RuleTypeLabel($prm, [string]$key, [string]$default) {
    if ($null -ne $prm -and $null -ne $prm.Raw -and $prm.Raw.tipNaziv) { $t = ([string]$prm.Raw.tipNaziv).Trim(); if ($t) { return $t } }
    return (Get-TypeLabel $key $default)
}
function Read-TypeNames($conn) {
    try {
        $tt = Get-Table $conn "IF OBJECT_ID('dbo._Izvjestaji_Tipovi', 'U') IS NOT NULL EXEC sp_executesql N'SELECT acKljuc, ISNULL(acNaziv, N'''') AS acNaziv, ISNULL(acBoja, '''') AS acBoja FROM dbo._Izvjestaji_Tipovi;';"
        foreach ($r in $tt.Rows) {
            $k = Get-Str $r['acKljuc']; $n = Get-Str $r['acNaziv']; if ($k -and $n -and $k -notlike 'SQL:*') { $script:TypeNames[$k] = $n }
            $b = Get-Str $r['acBoja']; if ($k -and $b -match '^#[0-9A-Fa-f]{6}$') { $script:TypeColors[$k] = $b }      # 1.27.0: boja u mejlu i PDF-u
        }
        foreach ($k in @($SalesTypes.Keys)) { $SalesTypes[$k] = Get-TypeLabel $k $SalesTypes[$k] }
    } catch { Write-FileLog "Nazivi tipova izvjestaja se ne mogu ucitati ($($_.Exception.Message)) - koriste se podrazumijevani." }
}
# Periodi (kao u Pantheonu): u odnosu na trenutak slanja; OPCIONO = datumi od - do iz pravila (acParametri.od / do, yyyy-MM-dd)
$PeriodNames = [ordered]@{
    'DANAS' = 'danas'; 'JUCE' = 'juče'; 'ZADNJIH_7' = 'prethodnih 7 dana'; 'SEDMICA' = 'ova sedmica'; 'PRET_SEDMICA' = 'prethodna sedmica'
    'MJESEC' = 'ovaj mjesec'; 'PRET_MJESEC' = 'prethodni mjesec'; 'ZADNJIH_30' = 'zadnjih 30 dana'; 'ZADNJIH_90' = 'zadnjih 90 dana'
    'ZADNJIH_180' = 'zadnjih 6 mjeseci'; 'ZADNJIH_365' = 'zadnjih 12 mjeseci'; 'GODINA' = 'ova godina'; 'PRET_GODINA' = 'prethodna godina'
    'OPCIONO' = 'period'
}
$PeriodNames0 = [ordered]@{}; foreach ($k in $PeriodNames.Keys) { $PeriodNames0[$k] = $PeriodNames[$k] }
# 1.47.0: nedjelja je neradni dan (bezNedjelje). Nazivi perioda se postave za svako pravilo (Get-RuleParams)
function Test-NoSunday($p) { return ($null -ne $p -and $null -ne $p.bezNedjelje -and @('1', 'true', 'da') -contains ([string]$p.bezNedjelje).ToLowerInvariant()) }
# dokumenti sa datumom u nedjelju se izostavljaju; ne vazi za artikle bez prodaje (prodat nedjeljom je prodat) ni za vlastiti upit
function Test-NoSundayDocs($p) { return ((Test-NoSunday $p) -and [string]$p.nacin -ne 'NEPRODATI' -and -not $p.sql) }
function Set-PeriodNames($p) {
    foreach ($k in $PeriodNames0.Keys) { $PeriodNames[$k] = $PeriodNames0[$k] }
    if (-not (Test-NoSunday $p)) { return }
    $PeriodNames['JUCE'] = 'prethodni radni dan'
    if (Test-NoSundayDocs $p) { foreach ($k in $PeriodNames0.Keys) { if ($k -eq 'OPCIONO') { $PeriodNames[$k] = 'bez nedjelje' } elseif (@('DANAS', 'JUCE') -notcontains $k) { $PeriodNames[$k] = $PeriodNames0[$k] + ' bez nedjelje' } } }
}
function Add-NoSundaySql([string]$sql, $p) {
    if (-not (Test-NoSundayDocs $p)) { return $sql }
    $w = 'm.adDate >= @od AND m.adDate < @do'
    if (-not $sql.Contains($w)) { throw 'Upit nema uslov perioda (bez nedjelje).' }
    return $sql.Replace($w, "$w AND DATEDIFF(day, 0, m.adDate) % 7 <> 6")        # 01.01.1900. je ponedjeljak; ne zavisi od DATEFIRST
}
function ConvertTo-ParamDate($v) {
    if ($null -eq $v) { return $null }
    if ($v -is [datetime]) { return $v.Date }
    $d = [datetime]::MinValue
    foreach ($f in @('yyyy-MM-dd', 'dd.MM.yyyy', 'dd.MM.yyyy.', 'yyyy-MM-ddTHH:mm:ss')) {
        if ([datetime]::TryParseExact(([string]$v).Trim(), $f, [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::None, [ref]$d)) { return $d.Date }
    }
    return $null
}
# Period: @(od, do (bez tog dana)); $p = acParametri (za OPCIONO)
function Get-Period([string]$key, [datetime]$now, $p = $null) {
    $d = $now.Date
    $mon = $d.AddDays(-(([int]$d.DayOfWeek + 6) % 7))
    $m1 = New-Object DateTime($d.Year, $d.Month, 1)
    $y1 = New-Object DateTime($d.Year, 1, 1)
    switch ($key) {
        'DANAS'        { return @($d, $d.AddDays(1)) }
        'ZADNJIH_7'    { return @($d.AddDays(-7), $d) }
        'SEDMICA'      { return @($mon, $d.AddDays(1)) }
        'PRET_SEDMICA' { return @($mon.AddDays(-7), $mon) }
        'MJESEC'       { return @($m1, $d.AddDays(1)) }
        'PRET_MJESEC'  { return @($m1.AddMonths(-1), $m1) }
        'ZADNJIH_30'   { return @($d.AddDays(-30), $d) }
        'ZADNJIH_90'   { return @($d.AddDays(-90), $d) }
        'ZADNJIH_180'  { return @($d.AddMonths(-6), $d) }
        'ZADNJIH_365'  { return @($d.AddYears(-1), $d) }
        'GODINA'       { return @($y1, $d.AddDays(1)) }
        'PRET_GODINA'  { return @($y1.AddYears(-1), $y1) }
        'OPCIONO' {
            $od = $null; $do = $null
            if ($null -ne $p) { $od = ConvertTo-ParamDate $p.od; $do = ConvertTo-ParamDate $p.do }
            if ($null -eq $od -or $null -eq $do) { throw 'Opcioni period: u pravilu nisu upisani datumi od i do.' }
            if ($do -lt $od) { throw "Opcioni period: datum do ($($do.ToString('dd.MM.yyyy'))) je prije datuma od ($($od.ToString('dd.MM.yyyy')))." }
            return @($od, $do.AddDays(1))
        }
        default {                                                            # JUCE; 1.47.0: bez nedjelje je ponedjeljkom subota
            $x = $d.AddDays(-1); if ((Test-NoSunday $p) -and $x.DayOfWeek -eq [DayOfWeek]::Sunday) { $x = $x.AddDays(-1) }
            return @($x, $x.AddDays(1))
        }
    }
}
# 1.38.0: zaglavlje firme (kao na fakturama) - tekstovi za ispis i logo iz Pantheona (tPA_SysParam), jednom po pokretanju.
# acParametri.zaglavljeFirme: PRVA (samo prva strana PDF-a / prvi list Excela), SVAKA (svaka strana / svi listovi sa tabelom).
$FirmHeadData = $null
function ConvertFrom-CerRtfText($v) {
    if ($null -eq $v -or $v -is [DBNull]) { return '' }
    $s = [string]$v
    if ($s.TrimStart().StartsWith('{\rtf')) {
        $txt = $null
        try {
            Add-Type -AssemblyName System.Windows.Forms
            $rtb = New-Object System.Windows.Forms.RichTextBox
            try { $rtb.Rtf = $s; $txt = $rtb.Text } finally { $rtb.Dispose() }
        } catch { $txt = $null }
        if ($null -eq $txt) {
            # bez Windows Forms (servis): grubo uklanjanje RTF oznaka
            $enc = [System.Text.Encoding]::GetEncoding(1250)
            $t = [regex]::Replace($s, '\{\\\*[^{}]*(\{[^{}]*\}[^{}]*)*\}', '')
            $t = [regex]::Replace($t, '\{\\(fonttbl|colortbl|stylesheet|info)[^{}]*(\{[^{}]*\}[^{}]*)*\}', '')
            $t = [regex]::Replace($t, '\\u(-?\d+)\??', { param($m) $n = [int]$m.Groups[1].Value; if ($n -lt 0) { $n += 65536 }; [string][char]$n })
            $t = [regex]::Replace($t, "\\'([0-9a-fA-F]{2})", { param($m) $enc.GetString([byte[]]@([Convert]::ToByte($m.Groups[1].Value, 16))) })
            $t = [regex]::Replace($t, '\\(par|line)\b ?', "`n")
            $t = [regex]::Replace($t, '\\tab\b ?', ' ')
            $t = [regex]::Replace($t, '\\[a-zA-Z]+-?\d* ?', '')
            $t = $t.Replace('\{', '{').Replace('\}', '}').Replace('\\', '\')
            $txt = $t.Replace('{', '').Replace('}', '')
        }
        $s = $txt
    }
    $s = ($s -replace "`r`n", "`n") -replace "`r", "`n"
    return ((($s -split "`n") | ForEach-Object { $_.TrimEnd() }) -join "`n").Trim()
}
# logo -> JPEG (PDF, bijela pozadina) i PNG (Excel), najvise 600 px
function ConvertTo-FirmLogo([byte[]]$raw) {
    if ($null -eq $raw -or $raw.Length -lt 8) { return $null }
    Add-Type -AssemblyName System.Drawing
    $ms = New-Object System.IO.MemoryStream(, $raw)
    try {
        $src = [System.Drawing.Image]::FromStream($ms, $false, $false)
        try {
            $sc = [Math]::Min(1.0, [Math]::Min(600.0 / $src.Width, 600.0 / $src.Height))
            $w = [Math]::Max(1, [int][Math]::Round($src.Width * $sc)); $h = [Math]::Max(1, [int][Math]::Round($src.Height * $sc))
            $res = @{}
            foreach ($kind in @('Jpg', 'Png')) {
                $bmp = New-Object System.Drawing.Bitmap($w, $h)
                try {
                    $g = [System.Drawing.Graphics]::FromImage($bmp)
                    try {
                        if ($kind -eq 'Jpg') { $g.Clear([System.Drawing.Color]::White) } else { $g.Clear([System.Drawing.Color]::Transparent) }
                        $g.InterpolationMode = [System.Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic
                        $g.PixelOffsetMode = [System.Drawing.Drawing2D.PixelOffsetMode]::HighQuality
                        $g.DrawImage($src, 0, 0, $w, $h)
                    } finally { $g.Dispose() }
                    $out = New-Object System.IO.MemoryStream
                    try {
                        if ($kind -eq 'Jpg') {
                            $codec = @([System.Drawing.Imaging.ImageCodecInfo]::GetImageEncoders() | Where-Object { $_.MimeType -eq 'image/jpeg' })[0]
                            $ep = New-Object System.Drawing.Imaging.EncoderParameters(1)
                            $ep.Param[0] = New-Object System.Drawing.Imaging.EncoderParameter([System.Drawing.Imaging.Encoder]::Quality, [long]92)
                            $bmp.Save($out, $codec, $ep)
                        } else { $bmp.Save($out, [System.Drawing.Imaging.ImageFormat]::Png) }
                        $res[$kind] = @{ Bytes = $out.ToArray(); W = $w; H = $h }
                    } finally { $out.Dispose() }
                } finally { $bmp.Dispose() }
            }
            return $res
        } finally { $src.Dispose() }
    } catch { return $null } finally { $ms.Dispose() }
}
function Get-FirmHeadData {
    if ($null -ne $script:FirmHeadData) { return $script:FirmHeadData }
    $d = @{ TextA = ''; TextB = ''; Jpg = $null; Png = $null }
    try {
        $dt = Get-Table $script:conn 'SELECT TOP 1 CAST(acCompanyPrtTextA AS varchar(max)) AS A, CAST(acCompanyPrtTextB AS varchar(max)) AS B, acCompanyImage AS Logo, acCustomLogoImage AS Logo2 FROM dbo.tPA_SysParam;'
        if ($dt.Rows.Count -gt 0) {
            $r = $dt.Rows[0]
            $d.TextA = ConvertFrom-CerRtfText $r['A']; $d.TextB = ConvertFrom-CerRtfText $r['B']
            $raw = $null
            if ($r['Logo'] -is [byte[]] -and $r['Logo'].Length -gt 0) { $raw = [byte[]]$r['Logo'] } elseif ($r['Logo2'] -is [byte[]] -and $r['Logo2'].Length -gt 0) { $raw = [byte[]]$r['Logo2'] }
            if ($null -ne $raw) { $lg = ConvertTo-FirmLogo $raw; if ($null -ne $lg) { $d.Jpg = $lg.Jpg; $d.Png = $lg.Png } }
        }
    } catch { Write-FileLog ('Zaglavlje firme nije učitano: ' + $_.Exception.Message) }
    $script:FirmHeadData = $d
    return $d
}
function Get-RuleFirmHead($raw) {
    if ($null -eq $raw) { return $null }
    $m = ''
    try { $m = ([string]$raw.zaglavljeFirme).ToUpperInvariant() } catch { $m = '' }
    $mode = $(switch ($m) { 'PRVA' { 1 } 'SVAKA' { 2 } default { 0 } })
    if ($mode -eq 0) { return $null }
    $d = Get-FirmHeadData
    if (-not $d.TextA -and -not $d.TextB -and $null -eq $d.Jpg) { return $null }
    return @{ Mode = $mode; TextA = $d.TextA; TextB = $d.TextB; Jpg = $d.Jpg; Png = $d.Png }
}
# 1.37.0: izgled tabele iz pravila (acParametri.izgledTabele = @{ tema; zaglavlje; zebra; linije; gustina (1.38.0) }); bez kljuca = kao ranije
function Get-RuleTblLook($raw) {
    if ($null -eq $raw) { return $null }
    $k = $null
    try { $k = $raw.izgledTabele } catch { $k = $null }
    if ($null -eq $k) { return $null }
    return (Get-TblLook $k.tema $k.zaglavlje $k.zebra $k.linije $k.gustina $k.grupe)                 # 1.40.0: grupe
}
function Get-RuleParams($rule) {
    $p = $null
    if ($rule.Table.Columns.Contains('acParametri')) {
        $j = Get-Str $rule['acParametri']
        if ($j) { try { $p = $j | ConvertFrom-Json } catch { $p = $null } }
    }
    $script:TblLook = Get-RuleTblLook $p                                         # 1.37.0: Write-Xlsx / Write-CerPdf za ovo pravilo
    $script:FirmHead = Get-RuleFirmHead $p                                       # 1.38.0: zaglavlje firme
    Set-PeriodNames $p                                                           # 1.47.0: bez nedjelje
    $obj = @(); $period = 'JUCE'; $top = 0; $bez = $false; $lock = $false; $subj = ''; $cc = @(); $uslov = 0; $vr = [decimal]0
    $izgled = ''; $razmak = 1; $naslovGrupe = $true; $slikaPx = 64
    $vrste = @(); $identi = ''; $nacin = ''; $ana = $false; $sumarno = @(); $unAkt = $true; $unZal = $false
    $kart = $null; $anim = $true; $zar = $true
    if ($null -ne $p) {
        # 1.32.0 (Cer IT 3.66.0): zarada (RUC) i marza u prodaji i obracunu (bez kljuca = da); izgled kartica: Get-AnaLook (izgledKartica)
        if ($null -ne $p.zarada) { $zar = [bool]$p.zarada }
        # 1.31.0 (Cer IT 3.64.0): kartice u mejlu i bez Analitike u prilogu (bez kljuca = kao Analitika), animacije kartica (bez kljuca = da)
        if ($null -ne $p.kartice) { $kart = [bool]$p.kartice }
        if ($null -ne $p.animacije) { $anim = [bool]$p.animacije }
        # prodaja (1.13.0): vrste dokumenata (prazno = veleprodaja + maloprodaja), identi, nacin (NEPRODATI = artikli bez prodaje),
        # analitika (list sa grafikonima), sumarno (kriterijumi sumarne tabele - i za ZALIHE), samoAktivni / samoSaZalihom za neprodate
        if ($p.vrste) { $vrste = @($p.vrste | ForEach-Object { ([string]$_).Trim().ToUpper() } | Where-Object { $_ -match '^[0-9A-Z]{4}$' } | Select-Object -Unique) }
        if ($p.identi) { $identi = ([string]$p.identi).Trim() }
        if ([string]$p.nacin -eq 'NEPRODATI') { $nacin = 'NEPRODATI' }
        if ($p.analitika) { $ana = $true }
        if ($p.sumarno) { $sumarno = @($p.sumarno | ForEach-Object { ([string]$_).Trim() } | Where-Object { $SummaryDims.Contains($_) } | Select-Object -Unique) }
        if ($null -ne $p.samoAktivni) { $unAkt = [bool]$p.samoAktivni }
        if ($p.samoSaZalihom) { $unZal = $true }
        # izgled Excel tabele (1.12.0): '' obicna, GRUPE_PRAVILO = po klasifikacijama iz pravila, GRUPE_KLASIF = po klasifikaciji artikla
        # 1.18.0: KARTICE_PRAVILO / KARTICE_KLASIF = iste grupe, svaka na svom listu Excela
        if ($p.izgled -and @('GRUPE_PRAVILO', 'GRUPE_KLASIF', 'KARTICE_PRAVILO', 'KARTICE_KLASIF') -contains [string]$p.izgled) { $izgled = [string]$p.izgled }
        if ($p.razmak) { $razmak = [Math]::Max(1, [Math]::Min(2, [int]$p.razmak)) }
        if ($p.slikaPx) { try { $slikaPx = [Math]::Max(24, [Math]::Min(400, [int]$p.slikaPx)) } catch { } }       # velicina slike artikla (1.21.0)
        if ($p.bezNaslovaGrupe) { $naslovGrupe = $false }
        if ($p.bezZalihe) { $bez = [bool]$p.bezZalihe }
        if ($p.zakljucani) { $lock = [bool]$p.zakljucani }
        if ($p.naslov) { $subj = ([string]$p.naslov).Trim() }
        if ($p.cc) { $cc = [string[]](Get-Recipients ([string]$p.cc)) }      # Get-Recipients vraca listu (bez @() omotaca)
        if ($p.zalihaUslov) { $uslov = [Math]::Max(0, [array]::IndexOf([string[]]@('', 'VISE', 'MANJE', 'JEDNAKO'), [string]$p.zalihaUslov)) }
        if ($null -ne $p.zalihaVrijednost) { try { $vr = [decimal]$p.zalihaVrijednost } catch { $vr = [decimal]0 } }
        if ($p.period) { $period = [string]$p.period }
        if ($p.objekti) { $obj = @($p.objekti | ForEach-Object { ([string]$_).Trim() } | Where-Object { $_ }) }
        if ($p.top) { $top = [int]$p.top }
    }
    if (-not $PeriodNames.Contains($period)) { $period = 'JUCE' }
    return @{ Period = $period; Objekti = $obj; Top = $top; BezZalihe = $bez; Zakljucani = $lock; Naslov = $subj
              Cc = [string[]]$cc; Uslov = $uslov; Vrijednost = $vr; Izgled = $izgled; Razmak = $razmak; NaslovGrupe = $naslovGrupe; SlikaPx = $slikaPx; Raw = $p
              Vrste = [string[]]$vrste; Identi = $identi; Nacin = $nacin; Analitika = $ana; Sumarno = [string[]]$sumarno; UnAktivni = $unAkt; UnSaZalihom = $unZal
              Kartice = $(if ($null -eq $kart) { $ana } else { $kart }); Animacije = $anim; Zarada = $zar }
}

# Podrazumijevane vrste dokumenata (1.15.0): isti spisak za sve izvjestaje prodaje i za Obracun bez izabranih vrsta.
# U pravilu se mogu izabrati i druge (acParametri.vrste). Isti spisak je u Cer IT-u ($RepSalesDocTypes).
$SalesDocTypes = @(
    '3000', '3001', '3002', '3003', '3004', '3005', '3006', '3007', '3008', '3009', '300A', '300C', '3010', '3011', '3071', '3081',
    '3090', '3091', '3092', '3093', '3094', '3095', '3096',
    '3100', '3110', '3111', '3121', '3131', '3141', '3142', '3151', '3161', '3162', '3163', '3164', '3165', '3166', '3167', '3168',
    '3169', '316A', '316B', '316C', '3170', '3171', '3172', '3175', '3181', '3191', '3192', '3193', '3194', '3195', '3196', '31A1', '31C2',
    '3211', '3221', '3231', '3241', '3242', '3251', '3261', '3262', '3263', '3264', '3265', '3271', '3291', '3292', '3293', '3294',
    '3295', '3296', '32A1', '32C1')
# Kriterijumi sumarne tabele (acParametri.sumarno). Zalihe i artikli bez prodaje: prvih 6 (osobine artikla); prodaja i obracun: svi
# (osim kriterijuma po kojem je izvjestaj vec grupisan: objekat / korisnik / kupac / artikal)
$SummaryDims = [ordered]@{
    'klas' = 'Klasifikacija'; 'grupa' = 'Grupa klasifikacije'; 'podgrupa' = 'Podgrupa klasifikacije'; 'brend' = 'Brend'
    'proizv' = 'Proizvođač'; 'dob' = 'Primarni dobavljač'; 'artikal' = 'Artikal'; 'objekat' = 'Objekat'; 'vrsta' = 'Vrsta dokumenta'
    'kupac' = 'Kupac'; 'korisnik' = 'Korisnik (nosilac troška)'; 'mjesec' = 'Mjesec'
}
$SalesGroupDim = @{ 'PROD_OBJEKAT' = 'objekat'; 'PROD_KORISNIK' = 'korisnik'; 'PROD_KUPAC' = 'kupac'; 'PROD_ARTIKAL' = 'artikal' }

# 1.35.0: nabavna vrijednost stavke samo uz ispravnu nabavnu (zalihe) cijenu. Pantheonova prosjecna cijena zaliha zna "eksplodirati"
# (npr. zaliha 0,0001 kom sa ostatkom vrijednosti -> cijena 500.000 po komadu), pa je zarada bila negativna u milijardama, a
# pretvaranje u decimal je pucalo (Arithmetic overflow error converting float to data type numeric). Ispravna je cijena 0 (usluge, kao
# ranije) ili pozitivna cijena kod koje je nabavna vrijednost stavke najvise 50 x vrijednost bez PDV (prodaja ispod 2 % nabavne se ne
# dogadja); stavka bez prodajne vrijednosti (poklon, 0 EUR) do 100.000 nabavne. Neispravna stavka: nabavna = vrijednost bez PDV
# (zarada te stavke 0) i broji se u NabLosih - napomena u mejlu i READ_-_Neispravne_nabavne_cijene.sql za provjeru u Pantheonu.
# 1.36.0: sve u float, BEZ pretvaranja u decimal u #b - SQL Server izraz iz CROSS APPLY moze izracunati i za stavke koje WHERE
# (period) kasnije izbaci, pa je jedna pokvarena stavka bilo gdje u bazi rusila obracun ("Ova godina": Arithmetic overflow).
# Kolicina >= 1e9 i iznosi >= 1e11 (ocigledno pokvareni) racunaju se kao 0 i broje u ValLosih (napomena u mejlu).
$sqlNabApply = @'
    CROSS APPLY (SELECT CASE WHEN ABS(ISNULL(mi.anQty, 0)) < 1e9 THEN ISNULL(mi.anQty, 0) ELSE 0 END AS Qty,
                        CASE WHEN ABS(ISNULL(mi.anPVVATBase, 0)) < 1e11 THEN ISNULL(mi.anPVVATBase, 0) ELSE 0 END AS Base,
                        CASE WHEN ABS(ISNULL(mi.anPVVAT, 0)) < 1e11 THEN ISNULL(mi.anPVVAT, 0) ELSE 0 END AS Vat,
                        CASE WHEN ABS(ISNULL(mi.anPVForPay, 0)) < 1e11 THEN ISNULL(mi.anPVForPay, 0) ELSE 0 END AS Pay,
                        CASE WHEN ABS(ISNULL(mi.anStockPrice, 0)) < 1e9 THEN ISNULL(mi.anStockPrice, 0) ELSE -1 END AS SP,
                        CASE WHEN ABS(ISNULL(mi.anQty, 0)) < 1e9 AND ABS(ISNULL(mi.anPVVATBase, 0)) < 1e11 AND ABS(ISNULL(mi.anPVVAT, 0)) < 1e11
                                  AND ABS(ISNULL(mi.anPVForPay, 0)) < 1e11 THEN 0 ELSE 1 END AS Los) cv
    CROSS APPLY (SELECT CASE WHEN cv.SP = 0 THEN 1
                             WHEN cv.SP < 0 THEN 0
                             WHEN ABS(cv.Base) >= 0.01 THEN CASE WHEN ABS(cv.Qty * cv.SP) <= 50 * ABS(cv.Base) THEN 1 ELSE 0 END
                             WHEN ABS(cv.Qty * cv.SP) <= 100000 THEN 1 ELSE 0 END AS Ok) nk
    CROSS APPLY (SELECT CASE WHEN nk.Ok = 1 THEN cv.Qty * cv.SP ELSE cv.Base END AS Nab) nv
'@

$sqlSales = @'
SET NOCOUNT ON;
DECLARE @obj TABLE (o varchar(30) COLLATE DATABASE_DEFAULT PRIMARY KEY);
INSERT INTO @obj (o) SELECT DISTINCT LTRIM(RTRIM(x.i.value('.', 'varchar(30)'))) FROM @objekti.nodes('/r/i') x(i);
DECLARE @nobj int = (SELECT COUNT(*) FROM @obj);
DECLARE @vr TABLE (v char(4) COLLATE DATABASE_DEFAULT PRIMARY KEY);
INSERT INTO @vr (v) SELECT DISTINCT LTRIM(RTRIM(x.i.value('.', 'varchar(4)'))) FROM @vrste.nodes('/r/i') x(i) WHERE LTRIM(RTRIM(x.i.value('.', 'varchar(4)'))) <> '';

IF OBJECT_ID('tempdb..#b') IS NOT NULL DROP TABLE #b;
SELECT m.acKey, m.acDocType, CAST(m.adDate AS date) AS Datum, m.acIssuer, m.acReceiver, mi.acIdent, cv.Qty AS anQty, cv.Base AS anPVVATBase, cv.Vat AS anPVVAT, cv.Pay AS anPVForPay,
       nv.Nab AS anNab, nk.Ok AS NabOk, cv.Los AS ValLos,                       -- 1.32.0: nabavna vrijednost (kolicina x nabavna cijena sa stavke); 1.35.0: samo ispravna; 1.36.0: float
       ISNULL(NULLIF(LTRIM(RTRIM(mi.acCostDrv)), ''), '') AS acCostDrv,         -- korisnik (radnik) = nosilac troska na stavci
       CAST(ISNULL(NULLIF(LTRIM(RTRIM(si.acClassif)), ''), N'(bez klasifikacije)') AS nvarchar(60)) AS Klas
INTO #b
FROM dbo.tHE_Move m
    JOIN @vr vr ON vr.v = m.acDocType
    JOIN dbo.tHE_MoveItem mi ON mi.acKey = m.acKey
    LEFT JOIN dbo.tHE_SetItem si ON si.acIdent = mi.acIdent
__NABAPPLY__
WHERE m.adDate >= @od AND m.adDate < @do
  AND (@fisk = 0 OR ISNULL(m.acFiskPrintNo, '') <> '')                    -- 1.41.0: Fiskalizovan DA
  AND (@nobj = 0 OR m.acIssuer IN (SELECT o FROM @obj))
  AND (@ncl = 0
       OR si.acClassif IN (SELECT LTRIM(RTRIM(x.i.value('.', 'varchar(60)'))) FROM @cle.nodes('/r/i') x(i))
       OR EXISTS (SELECT 1 FROM @clp.nodes('/r/i') y(i) WHERE si.acClassif LIKE LTRIM(RTRIM(y.i.value('.', 'varchar(60)')))))
  AND (@nid = 0
       OR mi.acIdent IN (SELECT LTRIM(RTRIM(x.i.value('.', 'varchar(16)'))) FROM @ide.nodes('/r/i') x(i))
       OR EXISTS (SELECT 1 FROM @idp.nodes('/r/i') y(i) WHERE mi.acIdent LIKE LTRIM(RTRIM(y.i.value('.', 'varchar(40)')))))
OPTION (RECOMPILE);

SELECT TOP (CASE WHEN @top > 0 THEN @top ELSE 2147483647 END)
    __GROUPCOLS__,
    COUNT(DISTINCT b.acKey)                         AS Dokumenata,
    COUNT(DISTINCT b.acIdent)                       AS Artikala,
    COUNT(DISTINCT NULLIF(LTRIM(RTRIM(b.acReceiver)), '')) AS Kupaca,
    MAX(b.Datum)                                    AS Zadnja,
    CAST(SUM(b.anQty) AS decimal(28, 3))            AS Kolicina,
    CAST(SUM(b.anPVVATBase) AS decimal(28, 2))      AS BezPDV,
    CAST(SUM(b.anPVVAT) AS decimal(28, 2))          AS PDV,
    CAST(SUM(b.anPVForPay) AS decimal(28, 2))       AS SaPDV,
    CAST(SUM(b.anNab) AS decimal(28, 2))            AS Nabavna
FROM #b b
    __JOINS__
GROUP BY __GROUPBY__
ORDER BY SUM(b.anPVForPay) DESC;

SELECT COUNT(DISTINCT b.acKey) AS Dokumenata, CAST(ISNULL(SUM(b.anQty), 0) AS decimal(28, 3)) AS Kolicina,
       CAST(ISNULL(SUM(b.anPVVATBase), 0) AS decimal(28, 2)) AS BezPDV, CAST(ISNULL(SUM(b.anPVVAT), 0) AS decimal(28, 2)) AS PDV,
       CAST(ISNULL(SUM(b.anPVForPay), 0) AS decimal(28, 2)) AS SaPDV, COUNT(*) AS Stavki,
       COUNT(DISTINCT b.acIdent) AS Artikala, COUNT(DISTINCT b.acReceiver) AS Kupaca, COUNT(DISTINCT b.acIssuer) AS Objekata, COUNT(DISTINCT b.Datum) AS Dana,
       CAST(ISNULL(SUM(b.anNab), 0) AS decimal(28, 2)) AS Nabavna, ISNULL(SUM(CASE WHEN b.NabOk = 0 THEN 1 ELSE 0 END), 0) AS NabLosih, ISNULL(SUM(b.ValLos), 0) AS ValLosih
FROM #b b;
__EXTRA__
DROP TABLE #b;
'@
$sqlSales = $sqlSales.Replace('__NABAPPLY__', $sqlNabApply.TrimEnd())
# Zbir po jednom kriterijumu (sumarna tabela i analitika); __J__ / __G__ / __O__ su fiksni izrazi iz $SalesDimSql (nikad tekst od korisnika)
$sqlSalesDim = @'
SELECT x.G AS Grupa, COUNT(DISTINCT b.acIdent) AS Artikala, CAST(SUM(b.anQty) AS decimal(28, 3)) AS Kolicina, COUNT(DISTINCT b.acKey) AS Dokumenata,
       CAST(SUM(b.anPVVATBase) AS decimal(28, 2)) AS BezPDV, CAST(SUM(b.anPVVAT) AS decimal(28, 2)) AS PDV, CAST(SUM(b.anPVForPay) AS decimal(28, 2)) AS SaPDV,
       CAST(SUM(b.anNab) AS decimal(28, 2)) AS Nabavna
FROM #b b
    __J__
    CROSS APPLY (SELECT __G__ AS G) x
GROUP BY x.G
ORDER BY __O__;
'@
$sqlBrandJoin = "LEFT JOIN (SELECT ai.acIdent, MAX(CAST(ai.acValue AS nvarchar(200))) AS acValue FROM dbo._atributi_identi ai JOIN dbo._atributi_sifarnik a ON a.anQid = ai.anQidAtributa WHERE a.acName = 'Brend' GROUP BY ai.acIdent) br ON br.acIdent = b.acIdent"
$SalesDimSql = @{
    'klas'     = @{ J = ''; G = 'b.Klas'; O = 'x.G' }
    'grupa'    = @{ J = ''; G = "CASE WHEN CHARINDEX('-', b.Klas) > 0 THEN LEFT(b.Klas, CHARINDEX('-', b.Klas) - 1) ELSE b.Klas END"; O = 'x.G' }
    'podgrupa' = @{ J = ''; G = "CASE WHEN CHARINDEX('-', b.Klas, CHARINDEX('-', b.Klas) + 1) > 0 THEN LEFT(b.Klas, CHARINDEX('-', b.Klas, CHARINDEX('-', b.Klas) + 1) - 1) ELSE b.Klas END"; O = 'x.G' }
    'brend'    = @{ J = $sqlBrandJoin; G = "ISNULL(NULLIF(LTRIM(RTRIM(br.acValue)), N''), N'(bez brenda)')"; O = '' }
    'proizv'   = @{ J = 'LEFT JOIN dbo.tHE_SetItem si ON si.acIdent = b.acIdent'; G = "ISNULL(NULLIF(LTRIM(RTRIM(si.acFieldSA)), ''), N'(bez proizvođača)')"; O = '' }
    'dob'      = @{ J = 'LEFT JOIN dbo.tHE_SetItem si ON si.acIdent = b.acIdent LEFT JOIN dbo.tHE_SetSubj s ON s.acSubject = si.acSupplier'
                    G = "CASE WHEN LTRIM(RTRIM(ISNULL(si.acSupplier, ''))) = '' THEN N'(bez dobavljača)' ELSE LTRIM(RTRIM(si.acSupplier)) + ISNULL(N' - ' + NULLIF(LTRIM(RTRIM(s.acName2)), ''), N'') END"; O = '' }
    'objekat'  = @{ J = 'LEFT JOIN dbo.tHE_SetSubj s ON s.acSubject = b.acIssuer'; G = "LTRIM(RTRIM(b.acIssuer)) + ISNULL(N' - ' + NULLIF(LTRIM(RTRIM(s.acName2)), ''), N'')"; O = '' }
    'vrsta'    = @{ J = 'LEFT JOIN dbo.tPA_SetDocType dt ON dt.acDocType = b.acDocType'; G = "b.acDocType + ISNULL(N' ' + NULLIF(LTRIM(RTRIM(dt.acName)), ''), N'')"; O = '' }
    'dani'     = @{ J = ''; G = 'b.Datum'; O = 'x.G' }
    'artikal'  = @{ J = 'LEFT JOIN dbo.tHE_SetItem si ON si.acIdent = b.acIdent'; G = "LTRIM(RTRIM(b.acIdent)) + ISNULL(N' - ' + NULLIF(LTRIM(RTRIM(si.acName)), ''), N'')"; O = '' }
    'kupac'    = @{ J = 'LEFT JOIN dbo.tHE_SetSubj s ON s.acSubject = b.acReceiver'
                    G = "CASE WHEN LTRIM(RTRIM(ISNULL(b.acReceiver, ''))) = '' THEN N'(bez kupca)' ELSE LTRIM(RTRIM(b.acReceiver)) + ISNULL(N' - ' + NULLIF(LTRIM(RTRIM(s.acName2)), ''), N'') END"; O = '' }
    'korisnik' = @{ J = 'LEFT JOIN dbo.tHE_CostDrv cd ON cd.acCostDrv = b.acCostDrv'
                    G = "CASE WHEN b.acCostDrv = '' THEN N'(bez nosioca troška)' ELSE b.acCostDrv + ISNULL(N' - ' + NULLIF(LTRIM(RTRIM(cd.acName)), ''), N'') END"; O = '' }
    'mjesec'   = @{ J = ''; G = "RIGHT('0' + CAST(MONTH(b.Datum) AS varchar(2)), 2) + '.' + CAST(YEAR(b.Datum) AS varchar(4))"; O = 'MIN(b.Datum)' }
}
# 1.49.0: po nacinu placanja. Racun moze biti placen na vise nacina (tHE_MoveCash: dio kartica, dio gotovina) - iznosi racuna se dijele
# srazmjerno placanjima; povrat (acIsRefund) se oduzima. Dio koji nije u placanjima, i racun bez njih (virman), ide na nacin placanja iz
# zaglavlja (tHE_Move). Placanja razlicitog znaka (nejasno): cijeli racun na nacin iz zaglavlja. Udjeli racuna su uvijek 1, pa je UKUPNO isto.
$SalesDimSql['placanje'] = @{ Sql = @'
;WITH k AS (SELECT DISTINCT b.acKey FROM #b b),
h AS (SELECT k.acKey, LTRIM(RTRIM(m.acPayMethod)) AS pm, CAST(ISNULL(m.anForPay, 0) AS float) AS fp FROM k JOIN dbo.tHE_Move m ON m.acKey = k.acKey),
p AS (SELECT mc.acKey, LTRIM(RTRIM(mc.acPayMethod)) AS pm, SUM(CASE WHEN mc.acIsRefund = 'T' THEN -ABS(CAST(mc.anAmount AS float)) ELSE CAST(mc.anAmount AS float) END) AS a
      FROM k JOIN dbo.tHE_MoveCash mc ON mc.acKey = k.acKey GROUP BY mc.acKey, LTRIM(RTRIM(mc.acPayMethod))),
t AS (SELECT p.acKey, SUM(p.a) AS s, CASE WHEN ABS(SUM(p.a)) >= 0.01 AND (MIN(p.a) >= 0 OR MAX(p.a) <= 0) THEN 1 ELSE 0 END AS ok FROM p GROUP BY p.acKey),
d AS (SELECT h.acKey, h.pm, ISNULL(t.ok, 0) AS ok, CASE WHEN t.ok = 1 AND t.s * h.fp > 0 AND ABS(h.fp) - ABS(t.s) > 0.05 THEN h.fp ELSE t.s END AS osn, t.s
      FROM h LEFT JOIN t ON t.acKey = h.acKey),
w AS (SELECT p.acKey, p.pm, p.a / NULLIF(d.osn, 0) AS w FROM p JOIN d ON d.acKey = p.acKey WHERE d.ok = 1
      UNION ALL SELECT d.acKey, d.pm, (d.osn - d.s) / NULLIF(d.osn, 0) FROM d WHERE d.ok = 1 AND d.osn <> d.s
      UNION ALL SELECT d.acKey, d.pm, 1 FROM d WHERE d.ok = 0)
SELECT x.G AS Grupa, COUNT(DISTINCT b.acIdent) AS Artikala, CAST(SUM(b.anQty * w.w) AS decimal(28, 3)) AS Kolicina, COUNT(DISTINCT b.acKey) AS Dokumenata,
       CAST(SUM(b.anPVVATBase * w.w) AS decimal(28, 2)) AS BezPDV, CAST(SUM(b.anPVVAT * w.w) AS decimal(28, 2)) AS PDV, CAST(SUM(b.anPVForPay * w.w) AS decimal(28, 2)) AS SaPDV,
       CAST(SUM(b.anNab * w.w) AS decimal(28, 2)) AS Nabavna
FROM #b b
    JOIN w ON w.acKey = b.acKey
    LEFT JOIN dbo.tHE_SetPayMet pm ON pm.acPayMethod = w.pm
    CROSS APPLY (SELECT CASE WHEN w.pm = '' THEN N'(bez načina plaćanja)' ELSE ISNULL(NULLIF(LTRIM(RTRIM(pm.acName)), ''), w.pm) END AS G) x
GROUP BY x.G
ORDER BY SUM(b.anPVForPay * w.w) DESC;
'@ }
# Dodatni SQL zbirovi (sumarna tabela, analitika) nad #b, redom kako su u $need
function Get-DimExtraSql($need) {
    return (@($need) | ForEach-Object {
        $d = $SalesDimSql[$_]
        if ($d.Sql) { return $d.Sql }                                             # 1.49.0: svoj upit (nacin placanja)
        $sqlSalesDim.Replace('__J__', $d.J).Replace('__G__', $d.G).Replace('__O__', $(if ($d.O) { $d.O } else { 'SUM(b.anPVForPay) DESC' }))
    }) -join "`n"
}
function Add-Need($need, $keys) { foreach ($k in @($keys)) { if ($k -and -not $need.Contains($k)) { [void]$need.Add($k) } } }
# Grupisanje po tipu: kolone (alias -> zaglavlje u Excelu), join za nazive, GROUP BY. Fiksni tekst (nikad iz baze).
$SalesGroups = @{
    'PROD_OBJEKAT'  = @{ Cols = "b.acIssuer AS Sifra, ISNULL(MAX(s.acName2), '') AS Naziv"
                         Joins = 'LEFT JOIN dbo.tHE_SetSubj s ON s.acSubject = b.acIssuer'; GroupBy = 'b.acIssuer'
                         Head = @(@('Sifra', 'Objekat'), @('Naziv', 'Naziv objekta')); Label = 'objekti' }
    # korisnik (radnik) = nosilac troska na stavci dokumenta; stavke bez nosioca su jedan red "(bez nosioca troska)"
    'PROD_KORISNIK' = @{ Cols = "CASE WHEN b.acCostDrv = '' THEN '(bez nosioca troška)' ELSE b.acCostDrv END AS Sifra, ISNULL(MAX(cd.acName), '') AS Naziv"
                         Joins = 'LEFT JOIN dbo.tHE_CostDrv cd ON cd.acCostDrv = b.acCostDrv'
                         GroupBy = 'b.acCostDrv'
                         Head = @(@('Sifra', 'Nosilac troška'), @('Naziv', 'Naziv nosioca')); Label = 'korisnici' }
    'PROD_KUPAC'    = @{ Cols = "b.acReceiver AS Sifra, ISNULL(MAX(s.acName2), '') AS Naziv"
                         Joins = 'LEFT JOIN dbo.tHE_SetSubj s ON s.acSubject = b.acReceiver'; GroupBy = 'b.acReceiver'
                         Head = @(@('Sifra', 'Kupac'), @('Naziv', 'Naziv kupca')); Label = 'kupci' }
    'PROD_ARTIKAL'  = @{ Cols = "b.acIdent AS Sifra, ISNULL(MAX(si.acName), '') AS Naziv, ISNULL(MAX(si.acClassif), '') AS Klasifikacija, ISNULL(MAX(si.acUM), '') AS JM"
                         Joins = 'LEFT JOIN dbo.tHE_SetItem si ON si.acIdent = b.acIdent'; GroupBy = 'b.acIdent'
                         Head = @(@('Sifra', 'Ident'), @('Naziv', 'Naziv'), @('Klasifikacija', 'Klasifikacija'), @('JM', 'JM')); Label = 'artikli' }
}

# Izgled prodaje (1.19.0): grupe / kartice po kriterijumu (acParametri.izgled = GRUPE / KARTICE, acParametri.grupa). Izraz grupe je isti
# kao u $SalesDimSql (isti tekst grupe - zbir grupe je iz istog zbira kao sumarna tabela), sa svojim aliasima (g...) da se ne sudari
# sa join-om tipa izvjestaja. Fiksni tekst (nikad iz baze).
$SalesGrpSql = @{
    'klas'     = @{ J = ''; G = $SalesDimSql['klas'].G }
    'grupa'    = @{ J = ''; G = $SalesDimSql['grupa'].G }
    'podgrupa' = @{ J = ''; G = $SalesDimSql['podgrupa'].G }
    'mjesec'   = @{ J = ''; G = $SalesDimSql['mjesec'].G }
    'brend'    = @{ J = $sqlBrandJoin.Replace(') br ON br.acIdent', ') gbr ON gbr.acIdent'); G = "ISNULL(NULLIF(LTRIM(RTRIM(gbr.acValue)), N''), N'(bez brenda)')" }
    'proizv'   = @{ J = 'LEFT JOIN dbo.tHE_SetItem gsi ON gsi.acIdent = b.acIdent'; G = "ISNULL(NULLIF(LTRIM(RTRIM(gsi.acFieldSA)), ''), N'(bez proizvođača)')" }
    'dob'      = @{ J = 'LEFT JOIN dbo.tHE_SetItem gsi ON gsi.acIdent = b.acIdent LEFT JOIN dbo.tHE_SetSubj gss ON gss.acSubject = gsi.acSupplier'
                    G = "CASE WHEN LTRIM(RTRIM(ISNULL(gsi.acSupplier, ''))) = '' THEN N'(bez dobavljača)' ELSE LTRIM(RTRIM(gsi.acSupplier)) + ISNULL(N' - ' + NULLIF(LTRIM(RTRIM(gss.acName2)), ''), N'') END" }
    'artikal'  = @{ J = 'LEFT JOIN dbo.tHE_SetItem gsi ON gsi.acIdent = b.acIdent'; G = "LTRIM(RTRIM(b.acIdent)) + ISNULL(N' - ' + NULLIF(LTRIM(RTRIM(gsi.acName)), ''), N'')" }
    'objekat'  = @{ J = 'LEFT JOIN dbo.tHE_SetSubj gss ON gss.acSubject = b.acIssuer'; G = "LTRIM(RTRIM(b.acIssuer)) + ISNULL(N' - ' + NULLIF(LTRIM(RTRIM(gss.acName2)), ''), N'')" }
    'vrsta'    = @{ J = 'LEFT JOIN dbo.tPA_SetDocType gdt ON gdt.acDocType = b.acDocType'; G = "b.acDocType + ISNULL(N' ' + NULLIF(LTRIM(RTRIM(gdt.acName)), ''), N'')" }
    'kupac'    = @{ J = 'LEFT JOIN dbo.tHE_SetSubj gss ON gss.acSubject = b.acReceiver'
                    G = "CASE WHEN LTRIM(RTRIM(ISNULL(b.acReceiver, ''))) = '' THEN N'(bez kupca)' ELSE LTRIM(RTRIM(b.acReceiver)) + ISNULL(N' - ' + NULLIF(LTRIM(RTRIM(gss.acName2)), ''), N'') END" }
    'korisnik' = @{ J = 'LEFT JOIN dbo.tHE_CostDrv gcd ON gcd.acCostDrv = b.acCostDrv'
                    G = "CASE WHEN b.acCostDrv = '' THEN N'(bez nosioca troška)' ELSE b.acCostDrv + ISNULL(N' - ' + NULLIF(LTRIM(RTRIM(gcd.acName)), ''), N'') END" }
}
# Izgled prodaje iz pravila: @{ Layout = '' / GRUPE / KARTICE; Dim } (kriterijum po kojem je izvjestaj vec grupisan ne vazi;
# artikli bez prodaje: samo osobine artikla)
function Get-SalesLayout($prm, [string]$tip, [bool]$unsold) {
    $res = @{ Layout = ''; Dim = '' }
    $p = $prm.Raw
    if ($null -eq $p) { return $res }
    $lay = [string]$p.izgled; $d = [string]$p.grupa
    if (@('GRUPE', 'KARTICE') -notcontains $lay -or -not $SummaryDims.Contains($d) -or $d -eq $SalesGroupDim[$tip]) { return $res }
    if ($unsold -and @('klas', 'grupa', 'podgrupa', 'brend', 'proizv', 'dob') -notcontains $d) { return $res }
    $res.Layout = $lay; $res.Dim = $d
    return $res
}
# Redoslijed grupa: klasifikacije po nazivu, mjeseci po datumu, ostalo kako dolaze (najveci prvi); (bez ...) na kraju
function Get-GroupOrder([string]$dim, $keys) {
    $k = @($keys)
    if (@('klas', 'grupa', 'podgrupa') -contains $dim) { $k = @($k | Sort-Object @{ Expression = { ([string]$_).StartsWith('(') } }, @{ Expression = { [string]$_ } }) }
    else { $k = @(@($k | Where-Object { -not ([string]$_).StartsWith('(') }) + @($k | Where-Object { ([string]$_).StartsWith('(') })) }
    return , $k
}
function Format-RowCount([int]$n, [string]$one, [string]$few, [string]$many) {
    if ($n % 10 -eq 1 -and $n % 100 -ne 11) { return "$n $one" }
    if (($n % 10) -in 2..4 -and ($n % 100) -notin 12..14) { return "$n $few" }
    return "$n $many"
}
# Layout za Write-Xlsx iz grupa (lista @{ Key; Rows (bez zbira); Sub }): GRUPE = boje + red zbira grupe + grupa UKUPNO na kraju;
# KARTICE = svaka grupa na svom listu (zbir kao UKUPNO) + list Ukupno (zbir po grupama i UKUPNO)
function New-GroupedLayout([string]$layout, [string]$dimLabel, $groups, $total, [int]$col0Idx = 0) {
    $list = New-Object System.Collections.ArrayList
    foreach ($g in $groups) {
        $rows = New-Object System.Collections.ArrayList
        foreach ($x in $g.Rows) { [void]$rows.Add($x) }
        $sub = [object[]]$g.Sub.Clone()
        $sub[$col0Idx] = $(if ($layout -eq 'KARTICE') { 'UKUPNO' } else { 'Ukupno grupe' })
        [void]$rows.Add($sub)
        [void]$list.Add(@{ Key = [string]$g.Key; Title = "$($dimLabel): $($g.Key)  ·  $(Format-RowCount @($g.Rows).Count 'red' 'reda' 'redova')"; Rows = $rows })
    }
    if ($layout -eq 'KARTICE') {
        $rows = New-Object System.Collections.ArrayList
        foreach ($g in $groups) { $sub = [object[]]$g.Sub.Clone(); $sub[$col0Idx] = [string]$g.Key; [void]$rows.Add($sub) }
        [void]$rows.Add($total)
        [void]$list.Add(@{ Key = 'Ukupno'; Title = 'Ukupno'; Rows = $rows })
        return @{ Groups = $list; Gap = 1; TitleRow = $true; Sheets = $true }
    }
    [void]$list.Add(@{ Key = 'UKUPNO'; Title = 'UKUPNO (sve grupe)'; Rows = @(, $total) })
    return @{ Groups = $list; Gap = 1; TitleRow = $true }
}

# ---------- pomocne: kodovi, sumarne tabele, analitika (1.13.0) ----------
# Klasifikacije / identi: bez % = tacno, sa % = obrazac (_ i [ su obicni znakovi); odvojeni zarezom, ; ili novim redom
function Split-Codes([string]$text) {
    $exact = New-Object System.Collections.ArrayList; $pats = New-Object System.Collections.ArrayList
    foreach ($v in ([string]$text -split '[,;\r\n]+')) {
        $v = $v.Trim(); if (-not $v) { continue }
        if ($v.Contains('%')) { [void]$pats.Add(($v -replace '\[', '[[]' -replace '_', '[_]')) } else { [void]$exact.Add($v) }
    }
    return @{ Exact = $exact; Pats = $pats; Count = ($exact.Count + $pats.Count) }
}
# Grupa (nivo 1: P09) i podgrupa (nivo 2: P09-01) klasifikacije
function Get-KlasLevel([string]$k, [int]$level) {
    $parts = $k.Split('-')
    if ($parts.Count -le $level) { return $k }
    return ($parts[0..($level - 1)] -join '-')
}
function Format-ChartLabel([string]$s, [int]$max = 42) { $s = $s.Trim(); if ($s.Length -gt $max) { return $s.Substring(0, $max - 1) + '…' }; return $s }
# Prvih $n po vrijednosti + Ostalo (samo pozitivne vrijednosti - za pogacu); ulaz: lista @{ L; V }
function Get-TopShare($list, [int]$n = 7) {
    $pos = @($list | Where-Object { [decimal]$_.V -gt 0 } | Sort-Object { [decimal]$_.V } -Descending)
    $cats = New-Object System.Collections.ArrayList; $vals = New-Object System.Collections.ArrayList
    $rest = [decimal]0
    for ($i = 0; $i -lt $pos.Count; $i++) {
        if ($i -lt $n) { [void]$cats.Add((Format-ChartLabel ([string]$pos[$i].L) 34)); [void]$vals.Add([decimal]$pos[$i].V) } else { $rest += [decimal]$pos[$i].V }
    }
    if ($rest -gt 0) { [void]$cats.Add('Ostalo'); [void]$vals.Add($rest) }
    return @{ Cats = $cats.ToArray(); Vals = $vals.ToArray() }
}
function Get-DocTypesText($prm, [bool]$art = $false) {
    if ($prm.Vrste.Count -eq 0) { return "podrazumijevane ($($SalesDocTypes.Count) vrsta: veleprodaja, maloprodaja i 32xx)" }
    return ($prm.Vrste -join ', ')
}
# Sumarna tabela prodaje (iz SQL zbira po kriterijumu): Artikala, Količina, Dokumenata, Bez PDV, PDV, Sa PDV, Udio %
# 1.32.0: $zar = i Zarada (RUC) i Marza % (prije Sa PDV - Sa PDV i Udio % ostaju zadnje dvije kolone)
function Get-SalesSummaryBlocks($dims, $sets, $tot, [bool]$zar = $false) {
    $blocks = New-Object System.Collections.ArrayList
    $totSa = [decimal]$tot['SaPDV']
    $mz = { param($b, $n) $(if ([decimal]$b -ne 0) { [decimal][Math]::Round(([decimal]$b - [decimal]$n) / [decimal]$b * 100, 2) } else { [decimal]0 }) }
    foreach ($d in $dims) {
        $st = $sets[$d]; if ($null -eq $st) { continue }
        $rows = New-Object System.Collections.ArrayList
        foreach ($r in $st.Rows) {
            $sa = [decimal]$r['SaPDV']
            $x = @((Get-Str $r['Grupa']), [int]$r['Artikala'], [decimal]$r['Kolicina'], [int]$r['Dokumenata'], [decimal]$r['BezPDV'], [decimal]$r['PDV'])
            if ($zar) { $x += @(([decimal]$r['BezPDV'] - [decimal]$r['Nabavna']), (& $mz $r['BezPDV'] $r['Nabavna'])) }
            $x += @($sa, $(if ($totSa -ne 0) { [decimal][Math]::Round($sa / $totSa * 100, 2) } else { [decimal]0 }))
            [void]$rows.Add([object[]]$x)
        }
        $hd = @($SummaryDims[$d], 'Artikala', 'Količina', 'Dokumenata', 'Bez PDV', 'PDV'); $kd = @('text', 'int', 'num', 'int', 'num', 'num')
        $tt = @('UKUPNO', [int]$tot['Artikala'], [decimal]$tot['Kolicina'], [int]$tot['Dokumenata'], [decimal]$tot['BezPDV'], [decimal]$tot['PDV'])
        if ($zar) { $hd += @('Zarada (RUC)', 'Marža %'); $kd += @('num', 'pct'); $tt += @(([decimal]$tot['BezPDV'] - [decimal]$tot['Nabavna']), (& $mz $tot['BezPDV'] $tot['Nabavna'])) }
        $hd += @('Sa PDV', 'Udio %'); $kd += @('num', 'pct'); $tt += @($totSa, [decimal]100)
        [void]$blocks.Add(@{ Title = "Po kriterijumu: $($SummaryDims[$d])"; Headers = $hd; Kinds = $kd; Rows = $rows; Total = [object[]]$tt })
    }
    return , $blocks
}
# Sumarna tabela spiska artikala (Zalihe, neprodati): $items = lista @{ Klas; Brend; Proizv; Dob; Zaliha; Vrijednost }
# Artikala, Sa zalihom, Zaliha, Vrijednost (MP sa PDV), Udio % vrijednosti; klasifikacije po nazivu, ostalo po vrijednosti
function Get-ItemSummaryBlocks($items, $dims) {
    $blocks = New-Object System.Collections.ArrayList
    $totV = [decimal]0; $totZ = [decimal]0; $totS = 0
    foreach ($it in $items) { $totV += $it.Vrijednost; $totZ += $it.Zaliha; if ($it.Zaliha -gt 0) { $totS++ } }
    foreach ($d in $dims) {
        if (@('klas', 'grupa', 'podgrupa', 'brend', 'proizv', 'dob') -notcontains $d) { continue }
        $agg = @{}
        foreach ($it in $items) {
            $k = switch ($d) { 'klas' { $it.Klas } 'grupa' { Get-KlasLevel $it.Klas 1 } 'podgrupa' { Get-KlasLevel $it.Klas 2 } 'brend' { $it.Brend } 'proizv' { $it.Proizv } default { $it.Dob } }
            if (-not $agg.ContainsKey($k)) { $agg[$k] = @{ N = 0; S = 0; Z = [decimal]0; V = [decimal]0 } }
            $a = $agg[$k]; $a.N++; if ($it.Zaliha -gt 0) { $a.S++ }; $a.Z += $it.Zaliha; $a.V += $it.Vrijednost
        }
        $keys = $(if (@('klas', 'grupa', 'podgrupa') -contains $d) { @($agg.Keys | Sort-Object) } else { @($agg.Keys | Sort-Object { $agg[$_].V } -Descending) })
        $rows = New-Object System.Collections.ArrayList
        foreach ($k in $keys) {
            $a = $agg[$k]
            [void]$rows.Add([object[]]@([string]$k, [int]$a.N, [int]$a.S, [decimal]$a.Z, [decimal][Math]::Round($a.V, 2), $(if ($totV -ne 0) { [decimal][Math]::Round($a.V / $totV * 100, 2) } else { [decimal]0 })))
        }
        [void]$blocks.Add(@{ Title = "Po kriterijumu: $($SummaryDims[$d])"; Headers = @($SummaryDims[$d], 'Artikala', 'Sa zalihom', 'Zaliha', 'Vrijednost zalihe (MP)', 'Udio %')
                             Kinds = @('text', 'int', 'int', 'num', 'num', 'pct'); Rows = $rows
                             Total = [object[]]@('UKUPNO', [int]@($items).Count, [int]$totS, $totZ, [decimal][Math]::Round($totV, 2), [decimal]100) })
    }
    return , $blocks
}
# Analitika prodaje: pokazatelji i grafikoni (top 10, udio, po danima, po vrsti dokumenta, po objektima)
# 1.32.0: $zar = kartica Zarada (RUC) sa marzom (druga, svojom bojom), Nabavna vrijednost i grafikon Top po zaradi
function New-SalesAnalytics([string]$tip, [string]$naziv, [string]$perText, $dt, $tot, $sets, $g, [bool]$zar = $false) {
    $totSa = [decimal]$tot['SaPDV']; $docs = [int]$tot['Dokumenata']
    $kpis = New-Object System.Collections.ArrayList
    [void]$kpis.Add(@{ Label = 'Prodaja sa PDV'; Value = $totSa })
    $pi = $(if ($zar) { Get-ProfitInfo $tot['BezPDV'] $tot['Nabavna'] } else { $null })
    if ($null -ne $pi) { [void]$kpis.Add((New-ProfitKpi $pi)) }
    [void]$kpis.Add(@{ Label = 'Bez PDV'; Value = [decimal]$tot['BezPDV'] })
    if ($null -ne $pi) { [void]$kpis.Add(@{ Label = 'Nabavna vrijednost'; Value = $pi.Nab; SubPct = $(if ($null -ne $pi.NaNab) { [decimal][Math]::Round([decimal]$pi.NaNab, 1) } else { $null }); SubText = 'RUC na nabavnu' }) }
    [void]$kpis.Add(@{ Label = 'PDV'; Value = [decimal]$tot['PDV']; SubPct = (Get-AnaPct ([decimal]$tot['PDV']) $totSa); SubText = 'prodaje sa PDV' })
    [void]$kpis.Add(@{ Label = 'Dokumenata'; Value = $docs; Int = $true })
    [void]$kpis.Add(@{ Label = 'Prosjek po dok. (sa PDV)'; Value = $(if ($docs) { [decimal][Math]::Round($totSa / $docs, 2) } else { [decimal]0 }) })
    [void]$kpis.Add(@{ Label = 'Stavki'; Value = [int]$tot['Stavki']; Int = $true })
    [void]$kpis.Add(@{ Label = 'Artikala'; Value = [int]$tot['Artikala']; Int = $true })
    [void]$kpis.Add(@{ Label = 'Količina'; Value = [decimal]$tot['Kolicina'] })
    [void]$kpis.Add(@{ Label = 'Kupaca'; Value = [int]$tot['Kupaca']; Int = $true })
    [void]$kpis.Add(@{ Label = 'Objekata'; Value = [int]$tot['Objekata']; Int = $true })              # sa zaradom: 12 kartica (3 reda po 4)
    $charts = New-Object System.Collections.ArrayList
    # 1) top 10 po grupisanju izvjestaja (vodoravne trake; najveci gore - zato obrnutim redom)
    $top = @($dt.Rows | Select-Object -First 10)
    if ($top.Count -gt 0) {
        [array]::Reverse($top)
        [void]$charts.Add(@{ Type = 'bar'; Title = "Top $($top.Count) - $($g.Label) (sa PDV)"; Name = 'Sa PDV'
                             Cats = @($top | ForEach-Object { Format-ChartLabel ((Get-Str $_['Sifra']) + $(if (Get-Str $_['Naziv']) { ' ' + (Get-Str $_['Naziv']) })) })
                             Vals = @($top | ForEach-Object { [decimal]$_['SaPDV'] }) })
    }
    # 2) udio: za artikle po grupi klasifikacije, inace po grupisanju izvjestaja (prvih 7 + Ostalo)
    if ($tip -eq 'PROD_ARTIKAL') {
        $src = @($sets['grupa'].Rows | ForEach-Object { @{ L = (Get-Str $_['Grupa']); V = [decimal]$_['SaPDV'] } }); $ttl = 'Udio po grupi klasifikacije'
    } else {
        $src = @($dt.Rows | ForEach-Object { @{ L = ((Get-Str $_['Sifra']) + $(if (Get-Str $_['Naziv']) { ' ' + (Get-Str $_['Naziv']) })); V = [decimal]$_['SaPDV'] } }); $ttl = "Udio - $($g.Label)"
    }
    $ts = Get-TopShare $src 7
    if ($ts.Vals.Count -gt 0) { [void]$charts.Add(@{ Type = 'pie'; Title = $ttl; Name = 'Sa PDV'; Cats = $ts.Cats; Vals = $ts.Vals }) }
    # 2b) 1.32.0: top 10 po zaradi (RUC = bez PDV - nabavna vrijednost)
    if ($null -ne $pi) {
        $pl = @($dt.Rows | ForEach-Object { @{ L = ((Get-Str $_['Sifra']) + $(if (Get-Str $_['Naziv']) { ' ' + (Get-Str $_['Naziv']) })); V = ([decimal]$_['BezPDV'] - [decimal]$_['Nabavna']) } })
        Add-Chart $charts (New-ProfitChart $pl "Top 10 po zaradi (RUC) - $($g.Label)")
    }
    # 3) po danima (preko 62 dana: po mjesecima)
    $days = @($sets['dani'].Rows)
    if ($days.Count -gt 1) {
        if ($days.Count -gt 62) {
            $mo = [ordered]@{}
            foreach ($r in $days) { $k = ([datetime]$r['Grupa']).ToString('MM.yyyy'); if (-not $mo.Contains($k)) { $mo[$k] = [decimal]0 }; $mo[$k] += [decimal]$r['SaPDV'] }
            [void]$charts.Add(@{ Type = 'col'; Title = 'Prodaja po mjesecima (sa PDV)'; Name = 'Sa PDV'; Cats = @($mo.Keys); Vals = @($mo.Values) })
        } else {
            [void]$charts.Add(@{ Type = 'line'; Title = 'Prodaja po danima (sa PDV)'; Name = 'Sa PDV'
                                 Cats = @($days | ForEach-Object { ([datetime]$_['Grupa']).ToString('dd.MM.') }); Vals = @($days | ForEach-Object { [decimal]$_['SaPDV'] }) })
        }
    }
    # 4) po vrsti dokumenta
    $ts = Get-TopShare @($sets['vrsta'].Rows | ForEach-Object { @{ L = (Get-Str $_['Grupa']); V = [decimal]$_['SaPDV'] } }) 7
    if ($ts.Vals.Count -gt 0) { [void]$charts.Add(@{ Type = 'doughnut'; Title = 'Po vrsti dokumenta'; Name = 'Sa PDV'; Cats = $ts.Cats; Vals = $ts.Vals }) }
    # 5) po objektima (nije potrebno kad je izvjestaj vec po objektu)
    if ($tip -ne 'PROD_OBJEKAT') {
        $ob = @($sets['objekat'].Rows | Select-Object -First 12)
        if ($ob.Count -gt 0) {
            [void]$charts.Add(@{ Type = 'col'; Title = 'Po objektima (sa PDV)'; Name = 'Sa PDV'
                                 Cats = @($ob | ForEach-Object { Format-ChartLabel (Get-Str $_['Grupa']) 24 }); Vals = @($ob | ForEach-Object { [decimal]$_['SaPDV'] }) })
        }
    }
    return @{ Title = "Analitika - $naziv"; Subtitle = "$($SalesTypes[$tip]), $perText"; Kpis = $kpis.ToArray(); Charts = $charts.ToArray() }
}
# Analitika neprodatih artikala: pokazatelji, vrijednost zalihe po grupi, top 10 po vrijednosti, starost (dana od zadnje prodaje)
function New-UnsoldAnalytics([string]$naziv, [string]$perText, $items) {
    $n = @($items).Count; $sz = 0; $zal = [decimal]0; $val = [decimal]0; $never = 0; $dSum = 0; $dN = 0
    $bucket = [ordered]@{ 'do 90 dana' = 0; '91 - 180 dana' = 0; '181 - 365 dana' = 0; 'preko godinu' = 0; 'bez prodaje u istoriji' = 0 }
    foreach ($it in $items) {
        if ($it.Zaliha -gt 0) { $sz++ }
        $zal += $it.Zaliha; $val += $it.Vrijednost
        if ($null -eq $it.Dana) { $never++; $bucket['bez prodaje u istoriji']++ }
        else {
            $dSum += $it.Dana; $dN++
            if ($it.Dana -le 90) { $bucket['do 90 dana']++ } elseif ($it.Dana -le 180) { $bucket['91 - 180 dana']++ } elseif ($it.Dana -le 365) { $bucket['181 - 365 dana']++ } else { $bucket['preko godinu']++ }
        }
    }
    $kpis = @(
        @{ Label = 'Artikala bez prodaje'; Value = $n; Int = $true }, @{ Label = 'Sa zalihom'; Value = $sz; Int = $true; SubPct = (Get-AnaPct $sz $n); SubText = 'artikala bez prodaje' },
        @{ Label = 'Ukupna zaliha'; Value = $zal }, @{ Label = 'Vrijednost zalihe (MP)'; Value = [decimal][Math]::Round($val, 2) },
        @{ Label = 'Bez prodaje u istoriji'; Value = $never; Int = $true; SubPct = (Get-AnaPct $never $n); SubText = 'artikala bez prodaje' },
        @{ Label = 'Prosjek dana od prodaje'; Value = $(if ($dN) { [int][Math]::Round($dSum / $dN) } else { 0 }); Int = $true })
    $charts = New-Object System.Collections.ArrayList
    $agg = @{}
    foreach ($it in $items) { $k = Get-KlasLevel $it.Klas 1; if (-not $agg.ContainsKey($k)) { $agg[$k] = [decimal]0 }; $agg[$k] += $it.Vrijednost }
    $ts = Get-TopShare @($agg.Keys | ForEach-Object { @{ L = $_; V = $agg[$_] } }) 7
    if ($ts.Vals.Count -gt 0) { [void]$charts.Add(@{ Type = 'pie'; Title = 'Vrijednost zalihe po grupi klasifikacije'; Name = 'Vrijednost'; Cats = $ts.Cats; Vals = $ts.Vals }) }
    $top = @($items | Where-Object { $_.Vrijednost -gt 0 } | Sort-Object { $_.Vrijednost } -Descending | Select-Object -First 10)
    if ($top.Count -gt 0) {
        [array]::Reverse($top)
        [void]$charts.Add(@{ Type = 'bar'; Title = "Top $($top.Count) po vrijednosti zalihe"; Name = 'Vrijednost'
                             Cats = @($top | ForEach-Object { Format-ChartLabel "$($_.Ident) $($_.Naziv)" }); Vals = @($top | ForEach-Object { $_.Vrijednost }) })
    }
    [void]$charts.Add(@{ Type = 'col'; Title = 'Artikli po vremenu od zadnje prodaje'; Name = 'Artikala'; Cats = @($bucket.Keys); Vals = @($bucket.Values | ForEach-Object { [decimal]$_ }) })
    return @{ Title = "Analitika - $naziv"; Subtitle = "Artikli bez prodaje, $perText"; Kpis = $kpis; Charts = $charts.ToArray() }
}
# ---------- pomocne za grafikone iz zbirova po kriterijumu (kolone Grupa + vrijednost) (1.14.0) ----------
# Prvih $n po koloni $col (samo pozitivne), najveci prvi
function Get-DimTop($set, [string]$col, [int]$n) {
    if ($null -eq $set) { return , @() }
    $rows = @($set.Rows | Where-Object { [decimal]$_[$col] -gt 0 } | Sort-Object { [decimal]$_[$col] } -Descending | Select-Object -First $n)
    return , $rows
}
# Vodoravne trake: u Excelu se crtaju odozdo, zato najmanji prvi (najveci je gore)
function New-BarChart($rows, [string]$col, [string]$title, [string]$name) {
    $asc = @($rows | Sort-Object { [decimal]$_[$col] })
    if ($asc.Count -eq 0) { return $null }
    return @{ Type = 'bar'; Title = $title; Name = $name; Cats = @($asc | ForEach-Object { Format-ChartLabel (Get-Str $_['Grupa']) }); Vals = @($asc | ForEach-Object { [decimal]$_[$col] }) }
}
function New-ShareChart([string]$type, $set, [string]$col, [string]$title, [string]$name) {
    if ($null -eq $set) { return $null }
    $ts = Get-TopShare @($set.Rows | ForEach-Object { @{ L = (Get-Str $_['Grupa']); V = [decimal]$_[$col] } }) 7
    if ($ts.Vals.Count -eq 0) { return $null }
    return @{ Type = $type; Title = $title; Name = $name; Cats = $ts.Cats; Vals = $ts.Vals }
}
# Po danima (linija); preko 62 dana po mjesecima (stubici)
function New-DaysChart($set, [string]$col, [string]$what) {
    if ($null -eq $set) { return $null }
    $days = @($set.Rows)
    if ($days.Count -lt 2) { return $null }
    if ($days.Count -gt 62) {
        $mo = [ordered]@{}
        foreach ($r in $days) { $k = ([datetime]$r['Grupa']).ToString('MM.yyyy'); if (-not $mo.Contains($k)) { $mo[$k] = [decimal]0 }; $mo[$k] += [decimal]$r[$col] }
        return @{ Type = 'col'; Title = "$what po mjesecima"; Name = $what; Cats = @($mo.Keys); Vals = @($mo.Values) }
    }
    return @{ Type = 'line'; Title = "$what po danima"; Name = $what
              Cats = @($days | ForEach-Object { ([datetime]$_['Grupa']).ToString('dd.MM.') }); Vals = @($days | ForEach-Object { [decimal]$_[$col] }) }
}
function Add-Chart($charts, $ch) { if ($null -ne $ch) { [void]$charts.Add($ch) } }
# 1.32.0: kartica Zarada (RUC) - svojom bojom (Profit), znacka marza %; gubitak se tako i zove
function New-ProfitKpi($pi) {
    return @{ Label = $(if ($pi.Ruc -lt 0) { 'Gubitak (RUC)' } else { 'Zarada (RUC)' }); Value = $pi.Ruc; Profit = $true
              SubPct = $(if ($null -ne $pi.Marza) { [decimal][Math]::Round([decimal]$pi.Marza, 1) } else { $null }); SubText = 'marža' }
}
# Top 10 po zaradi (samo pozitivna zarada; vodoravne trake, najveca gore - u Excelu obrnutim redom); $list = @{ L; V }
function New-ProfitChart($list, [string]$title) {
    $top = @($list | Where-Object { [decimal]$_.V -gt 0 } | Sort-Object { [decimal]$_.V } -Descending | Select-Object -First 10)
    if ($top.Count -eq 0) { return $null }
    [array]::Reverse($top)
    return @{ Type = 'bar'; Title = $title; Name = 'Zarada (RUC)'; Profit = $true
              Cats = @($top | ForEach-Object { Format-ChartLabel ([string]$_.L) }); Vals = @($top | ForEach-Object { [decimal][Math]::Round([decimal]$_.V, 2) }) }
}
# Zbir vrijednosti artikala po osobini (lista @{ L; V }, najveci prvi)
function Get-ItemValueList($items, [string]$what) {
    $agg = @{}
    foreach ($it in $items) {
        $k = $(if ($what -eq 'grupa') { Get-KlasLevel $it.Klas 1 } else { [string]$it[$what] })
        if (-not $agg.ContainsKey($k)) { $agg[$k] = [decimal]0 }
        $agg[$k] += $it.Vrijednost
    }
    $list = @($agg.Keys | ForEach-Object { @{ L = $_; V = $agg[$_] } } | Sort-Object { [decimal]$_.V } -Descending)
    return , $list
}
function New-ListBarChart($list, [string]$title, [string]$name, [int]$n = 10) {
    $top = @($list | Where-Object { [decimal]$_.V -gt 0 } | Select-Object -First $n)
    if ($top.Count -eq 0) { return $null }
    [array]::Reverse($top)
    return @{ Type = 'bar'; Title = $title; Name = $name; Cats = @($top | ForEach-Object { Format-ChartLabel ([string]$_.L) }); Vals = @($top | ForEach-Object { [decimal]$_.V }) }
}

# Analitika zaliha (1.14.0): pokazatelji, vrijednost po grupi, top 10 artikala, po brendu, stanje zalihe, po dobavljacu
function New-StockAnalytics([string]$naziv, $items, [string]$sub) {
    $n = @($items).Count; $sz = 0; $nul = 0; $neg = 0; $zal = [decimal]0; $val = [decimal]0
    foreach ($it in $items) {
        if ($it.Zaliha -gt 0) { $sz++ } elseif ($it.Zaliha -lt 0) { $neg++ } else { $nul++ }
        $zal += $it.Zaliha; $val += $it.Vrijednost
    }
    $kpis = @(
        @{ Label = 'Artikala'; Value = $n; Int = $true }, @{ Label = 'Sa zalihom'; Value = $sz; Int = $true; SubPct = (Get-AnaPct $sz $n); SubText = 'artikala' },
        @{ Label = 'Bez zalihe (0)'; Value = $nul; Int = $true; SubPct = (Get-AnaPct $nul $n); SubText = 'artikala' }, @{ Label = 'Negativna zaliha'; Value = $neg; Int = $true; SubPct = (Get-AnaPct $neg $n); SubText = 'artikala' },
        @{ Label = 'Ukupna zaliha'; Value = $zal }, @{ Label = 'Vrijednost zalihe (MP sa PDV)'; Value = [decimal][Math]::Round($val, 2); Mail = $false },
        @{ Label = 'Prosječno po artiklu sa zalihom'; Value = $(if ($sz) { [decimal][Math]::Round($val / $sz, 2) } else { [decimal]0 }); Mail = $false })      # 1.27.0: samo u Excelu
    $charts = New-Object System.Collections.ArrayList
    $ts = Get-TopShare (Get-ItemValueList $items 'grupa') 7
    if ($ts.Vals.Count -gt 0) { [void]$charts.Add(@{ Type = 'pie'; Title = 'Vrijednost zalihe po grupi klasifikacije'; Name = 'Vrijednost'; Cats = $ts.Cats; Vals = $ts.Vals }) }
    $top = @($items | Where-Object { $_.Vrijednost -gt 0 } | Sort-Object { $_.Vrijednost } -Descending | Select-Object -First 10)
    if ($top.Count -gt 0) {
        [array]::Reverse($top)
        [void]$charts.Add(@{ Type = 'bar'; Title = "Top $($top.Count) artikala po vrijednosti zalihe"; Name = 'Vrijednost'
                             Cats = @($top | ForEach-Object { Format-ChartLabel "$($_.Ident) $($_.Naziv)" }); Vals = @($top | ForEach-Object { $_.Vrijednost }) })
    }
    Add-Chart $charts (New-ListBarChart (Get-ItemValueList $items 'Brend') 'Vrijednost zalihe po brendu (top 10)' 'Vrijednost')
    $st = Get-TopShare @(@{ L = 'Sa zalihom'; V = [decimal]$sz }, @{ L = 'Bez zalihe (0)'; V = [decimal]$nul }, @{ L = 'Negativna zaliha'; V = [decimal]$neg }) 7
    if ($st.Vals.Count -gt 0) { [void]$charts.Add(@{ Type = 'doughnut'; Title = 'Artikli po stanju zalihe'; Name = 'Artikala'; Cats = $st.Cats; Vals = $st.Vals }) }
    Add-Chart $charts (New-ListBarChart (Get-ItemValueList $items 'Dob') 'Vrijednost zalihe po dobavljaču (top 10)' 'Vrijednost')
    return @{ Title = "Analitika - $naziv"; Subtitle = "Zalihe $sub"; Kpis = $kpis; Charts = $charts.ToArray() }
}
# Analitika obracuna (1.14.0): vrijednost bez PDV kao u Pantheonovom ispisu 164
# 1.32.0: $pi = Get-ProfitInfo (zarada iz zbira stavki) - kartica Zarada (RUC), Nabavna vrijednost i Top 10 artikala po zaradi
function New-ObracunAnalytics([string]$naziv, [string]$perText, $tot, $sets, [decimal]$popust, $pi = $null) {
    $bez = [decimal]$tot['BezPDV']; $docs = [int]$tot['Dokumenata']
    $kl = New-Object System.Collections.ArrayList
    [void]$kl.Add(@{ Label = 'Vrijednost bez PDV'; Value = $bez })
    if ($null -ne $pi) { [void]$kl.Add((New-ProfitKpi $pi)) }
    [void]$kl.Add(@{ Label = 'Sa PDV'; Value = [decimal]$tot['SaPDV'] })
    if ($null -ne $pi) { [void]$kl.Add(@{ Label = 'Nabavna vrijednost'; Value = $pi.Nab; SubPct = $(if ($null -ne $pi.NaNab) { [decimal][Math]::Round([decimal]$pi.NaNab, 1) } else { $null }); SubText = 'RUC na nabavnu' }) }
    [void]$kl.Add(@{ Label = 'PDV'; Value = [decimal]$tot['PDV']; SubPct = (Get-AnaPct ([decimal]$tot['PDV']) ([decimal]$tot['SaPDV'])); SubText = 'iznosa sa PDV' })
    foreach ($x in @(@{ Label = 'Popust'; Value = $popust }, @{ Label = 'Dokumenata'; Value = $docs; Int = $true },
                     @{ Label = 'Prosjek po dok. (bez PDV)'; Value = $(if ($docs) { [decimal][Math]::Round($bez / $docs, 2) } else { [decimal]0 }) },
                     @{ Label = 'Stavki'; Value = [int]$tot['Stavki']; Int = $true }, @{ Label = 'Artikala'; Value = [int]$tot['Artikala']; Int = $true },
                     @{ Label = 'Količina'; Value = [decimal]$tot['Kolicina'] }, @{ Label = 'Kupaca'; Value = [int]$tot['Kupaca']; Int = $true })) { [void]$kl.Add($x) }
    if ($null -eq $pi) { [void]$kl.Add(@{ Label = 'Objekata'; Value = [int]$tot['Objekata']; Int = $true }) }
    $kpis = $kl.ToArray()
    $charts = New-Object System.Collections.ArrayList
    $t = Get-DimTop $sets['kupac'] 'BezPDV' 10
    Add-Chart $charts (New-BarChart $t 'BezPDV' "Top $($t.Count) kupaca (bez PDV)" 'Bez PDV')
    $t = Get-DimTop $sets['artikal'] 'BezPDV' 10
    Add-Chart $charts (New-BarChart $t 'BezPDV' "Top $($t.Count) artikala (bez PDV)" 'Bez PDV')
    if ($null -ne $pi -and $null -ne $sets['artikal']) {
        $pl = @($sets['artikal'].Rows | ForEach-Object { @{ L = (Get-Str $_['Grupa']); V = ([decimal]$_['BezPDV'] - [decimal]$_['Nabavna']) } })
        Add-Chart $charts (New-ProfitChart $pl 'Top 10 artikala po zaradi (RUC)')
    }
    Add-Chart $charts (New-ShareChart 'pie' $sets['grupa'] 'BezPDV' 'Udio po grupi klasifikacije' 'Bez PDV')
    Add-Chart $charts (New-DaysChart $sets['dani'] 'BezPDV' 'Promet (bez PDV)')
    Add-Chart $charts (New-ShareChart 'doughnut' $sets['vrsta'] 'BezPDV' 'Po vrsti dokumenta' 'Bez PDV')
    $t = Get-DimTop $sets['objekat'] 'BezPDV' 12
    if ($t.Count -gt 0) {
        [void]$charts.Add(@{ Type = 'col'; Title = 'Po objektima (bez PDV)'; Name = 'Bez PDV'
                             Cats = @($t | ForEach-Object { Format-ChartLabel (Get-Str $_['Grupa']) 24 }); Vals = @($t | ForEach-Object { [decimal]$_['BezPDV'] }) })
    }
    return @{ Title = "Analitika - $naziv"; Subtitle = "$(Get-TypeLabel 'OBRACUN' 'Obračun izdatih računa'), $perText"; Kpis = $kpis; Charts = $charts.ToArray() }
}

# ---------- 1.30.0: kartice pokazatelja (Cer IT 3.63.0); 1.32.0 (Cer IT 3.66.0): teme, stilovi, animacije, Outlook, Zarada ----------
# Teme (acParametri.izgledKartica.tema): prelaz Base -> Mid -> Deep (kartica u boji), Solid = jedna boja (bgcolor, programi bez prelaza),
# Dark = tekst znacke na svijetloj podlozi, Light / Line = svijetla podloga i okvir, Glow = sjenka (R,G,B), OnLbl / OnSub / OnBadge = tekst
# na kartici u boji, Mark / MarkOff = natpis CEROVO na kartici u boji / na bijeloj, Border = okvir bijele kartice, Chart = boje grafikona.
# Cerovo narandzasta je ista kao do 1.31.0. Zarada (RUC) ima svoju boju (zelena; u temi Smaragd zlatna), gubitak je crven.
$AnaThemes = [ordered]@{
    'CEROVO'  = @{ Name = 'Cerovo narandžasta'; Base = '#F7931D'; Mid = '#E8740F'; Deep = '#D4570A'; Solid = '#E06A0E'; Dark = '#B35C00'; Light = '#FFF3E6'; Line = '#F2DCC4'
                   Glow = '217,104,15'; OnLbl = '#FFF4E6'; OnSub = '#FFE9CF'; OnBadge = '#C25A07'; Mark = '#FFE3C2'; MarkOff = '#E9B985'; Border = '#ECE6DF'; Text = '#B35C00'; Profit = 'ZARADA'
                   Chart = @('F7931D', '378ADD', '1D9E75', '7F77DD', 'D85A30', 'C2185B', '8C8C8C', 'E8B400', '2BB3C0', 'B57EDC') }
    'PONOC'   = @{ Name = 'Ponoć plava'; Base = '#4A68B0'; Mid = '#34508F'; Deep = '#1E2F5C'; Solid = '#2E4785'; Dark = '#22386B'; Light = '#EEF2FA'; Line = '#D6DEF0'
                   Glow = '30,47,92'; OnLbl = '#E6ECFA'; OnSub = '#D3DDF5'; OnBadge = '#2E4785'; Mark = '#C9D5F2'; MarkOff = '#AAB9DD'; Border = '#E2E6EE'; Text = '#22386B'; Profit = 'ZARADA'
                   Chart = @('34508F', '5B8DEF', 'F2A541', '4FB3A9', 'C06C84', '9BB7F0', '8C8C8C', '6C5CE7', 'E8B400', '2BB3C0') }
    'SMARAGD' = @{ Name = 'Smaragd'; Base = '#24B98A'; Mid = '#13956B'; Deep = '#0A6E4F'; Solid = '#118A63'; Dark = '#0B6247'; Light = '#EAF7F1'; Line = '#CBEBDD'
                   Glow = '10,110,79'; OnLbl = '#E3F7EE'; OnSub = '#CFF0E1'; OnBadge = '#0E7A57'; Mark = '#BDEBD6'; MarkOff = '#93D3B6'; Border = '#E0E9E5'; Text = '#0B6247'; Profit = 'ZLATO'
                   Chart = @('13956B', '3FC1A0', 'F2A541', '378ADD', '7F77DD', 'D85A30', '8C8C8C', 'E8B400', '2BB3C0', 'B57EDC') }
    'OKEAN'   = @{ Name = 'Okean'; Base = '#36A3E0'; Mid = '#1F7FC4'; Deep = '#135A94'; Solid = '#1B70B0'; Dark = '#11568A'; Light = '#EBF5FC'; Line = '#CFE4F6'
                   Glow = '19,90,148'; OnLbl = '#E4F2FC'; OnSub = '#CFE6F8'; OnBadge = '#155F9C'; Mark = '#C2E0F6'; MarkOff = '#98C7EA'; Border = '#E1E8EF'; Text = '#11568A'; Profit = 'ZARADA'
                   Chart = @('1F7FC4', '56CCF2', 'F2994A', '6FCF97', '9B51E0', '2BB3C0', '8C8C8C', 'EB5757', 'E8B400', 'B57EDC') }
    'GRAFIT'  = @{ Name = 'Grafit'; Base = '#636C7A'; Mid = '#474F5B'; Deep = '#2B3038'; Solid = '#3D444F'; Dark = '#2B3038'; Light = '#F2F3F5'; Line = '#DDE1E6'
                   Glow = '43,48,56'; OnLbl = '#EDEFF2'; OnSub = '#DCE0E6'; OnBadge = '#3D444F'; Mark = '#CDD2D9'; MarkOff = '#B3BAC4'; Border = '#E3E6EA'; Text = '#2B3038'; Profit = 'ZARADA'
                   Chart = @('474F5B', 'F7931D', '8A96A6', '378ADD', '1D9E75', 'B0B8C4', 'C2185B', 'E8B400', '2BB3C0', '7F77DD') }
    'BORDO'   = @{ Name = 'Bordo'; Base = '#C44558'; Mid = '#A02D40'; Deep = '#74192A'; Solid = '#962839'; Dark = '#74192A'; Light = '#FBEFF1'; Line = '#F2D5DA'
                   Glow = '116,25,42'; OnLbl = '#FCE8EC'; OnSub = '#F6D3DA'; OnBadge = '#962839'; Mark = '#F2C6CF'; MarkOff = '#DDA1AD'; Border = '#EEE3E5'; Text = '#74192A'; Profit = 'ZARADA'
                   Chart = @('A02D40', 'E07A5F', 'F2CC8F', '81B29A', '3D405B', 'C06C84', '8C8C8C', '6D597A', 'E8B400', '2BB3C0') }
    'AMETIST' = @{ Name = 'Ametist'; Base = '#A07AE6'; Mid = '#7C52C8'; Deep = '#56309A'; Solid = '#6D45B8'; Dark = '#4E2A8C'; Light = '#F5F0FC'; Line = '#E3D8F6'
                   Glow = '86,48,154'; OnLbl = '#F0E8FD'; OnSub = '#E2D4FA'; OnBadge = '#6D45B8'; Mark = '#DCCBF7'; MarkOff = '#BFA6EA'; Border = '#E8E3F0'; Text = '#4E2A8C'; Profit = 'ZARADA'
                   Chart = @('7C52C8', 'B794F4', 'F6AD55', '4FD1C5', 'F56565', '63B3ED', '8C8C8C', 'ED64A6', 'E8B400', '1D9E75') }
    'KORAL'   = @{ Name = 'Koral'; Base = '#E37E6D'; Mid = '#D9503A'; Deep = '#8B3325'; Solid = '#C34834'; Dark = '#983829'; Light = '#FCF1EF'; Line = '#F7DCD8'
                   Glow = '139,51,37'; OnLbl = '#FBEEEB'; OnSub = '#F7DCD8'; OnBadge = '#BF4633'; Mark = '#F5D2CC'; MarkOff = '#ECA89C'; Border = '#E5DFE0'; Text = '#983829'; Profit = 'ZARADA'
                   Chart = @('D9503A', 'F4A261', '2A9D8F', '264653', 'E9C46A', '8AB17D', '8C8C8C', '6D597A', '2BB3C0', 'B57EDC') }
    'SUNCE'   = @{ Name = 'Sunce (jantar)'; Base = '#EF9E1E'; Mid = '#C27C0E'; Deep = '#7C4F09'; Solid = '#AF700D'; Dark = '#88570A'; Light = '#FAF5EC'; Line = '#F3E5CF'
                   Glow = '124,79,9'; OnLbl = '#F9F2E7'; OnSub = '#F3E5CF'; OnBadge = '#AB6D0C'; Mark = '#EFDDC0'; MarkOff = '#E0BE86'; Border = '#E4E2DE'; Text = '#88570A'; Profit = 'ZARADA'
                   Chart = @('C27C0E', 'F2C14E', '378ADD', '1D9E75', 'D85A30', '7F77DD', '8C8C8C', 'C2185B', '2BB3C0', '6D597A') }
    'LIMETA'  = @{ Name = 'Limeta'; Base = '#6AC226'; Mid = '#4E8F1C'; Deep = '#325C12'; Solid = '#468119'; Dark = '#376414'; Light = '#F1F6ED'; Line = '#DCE9D2'
                   Glow = '50,92,18'; OnLbl = '#EDF4E8'; OnSub = '#DCE9D2'; OnBadge = '#457E19'; Mark = '#D1E2C4'; MarkOff = '#A6C78E'; Border = '#DDE3DF'; Text = '#376414'; Profit = 'ZLATO'
                   Chart = @('4E8F1C', '9BD055', 'F2A541', '378ADD', '7F77DD', 'D85A30', '8C8C8C', '2BB3C0', 'C2185B', 'E8B400') }
    'TIRKIZ'  = @{ Name = 'Tirkiz'; Base = '#14C4BE'; Mid = '#0E8C88'; Deep = '#095A57'; Solid = '#0D7E7A'; Dark = '#0A625F'; Light = '#ECF6F5'; Line = '#CFE8E7'
                   Glow = '9,90,87'; OnLbl = '#E7F4F3'; OnSub = '#CFE8E7'; OnBadge = '#0C7B78'; Mark = '#C0E1E0'; MarkOff = '#86C6C4'; Border = '#D9E2E5'; Text = '#0A625F'; Profit = 'ZLATO'
                   Chart = @('0E8C88', '5CD1C8', 'F2A541', '378ADD', 'D85A30', '7F77DD', '8C8C8C', 'E8B400', 'C2185B', '6FCF97') }
    'INDIGO'  = @{ Name = 'Indigo'; Base = '#7375D3'; Mid = '#4547C4'; Deep = '#2C2D7D'; Solid = '#3E40B0'; Dark = '#303289'; Light = '#F0F0FA'; Line = '#DADAF3'
                   Glow = '44,45,125'; OnLbl = '#ECEDF9'; OnSub = '#DADAF3'; OnBadge = '#3D3EAC'; Mark = '#CFCFF0'; MarkOff = '#A2A3E2'; Border = '#DCDEE9'; Text = '#303289'; Profit = 'ZARADA'
                   Chart = @('4547C4', '8C8FF2', 'F2A541', '2BB3C0', 'E76F51', '6FCF97', '8C8C8C', 'C2185B', 'E8B400', 'B57EDC') }
    'LAVANDA' = @{ Name = 'Lavanda'; Base = '#9E90D9'; Mid = '#7663C9'; Deep = '#4C3F81'; Solid = '#6A59B5'; Dark = '#53458D'; Light = '#F4F3FB'; Line = '#E4E0F4'
                   Glow = '76,63,129'; OnLbl = '#F1EFFA'; OnSub = '#E4E0F4'; OnBadge = '#6857B1'; Mark = '#DBD6F1'; MarkOff = '#BAB1E4'; Border = '#DFE0E9'; Text = '#53458D'; Profit = 'ZARADA'
                   Chart = @('7663C9', 'B7A9F0', 'F4A261', '4FB3A9', 'E07A9F', '63B3ED', '8C8C8C', 'E8B400', 'D85A30', '1D9E75') }
    'ROZA'    = @{ Name = 'Roza'; Base = '#D66D9B'; Mid = '#C93D7A'; Deep = '#81274E'; Solid = '#B5376E'; Dark = '#8D2B55'; Light = '#FBEFF4'; Line = '#F4D8E4'
                   Glow = '129,39,78'; OnLbl = '#FAECF2'; OnSub = '#F4D8E4'; OnBadge = '#B1366B'; Mark = '#F1CDDC'; MarkOff = '#E49EBC'; Border = '#E4DEE4'; Text = '#8D2B55'; Profit = 'ZARADA'
                   Chart = @('C93D7A', 'F28DB2', '2BB3C0', 'F2A541', '7F77DD', '1D9E75', '8C8C8C', '378ADD', 'E8B400', '6D597A') }
    'FUKSIJA' = @{ Name = 'Fuksija'; Base = '#CB45B6'; Mid = '#A42E92'; Deep = '#691D5D'; Solid = '#942983'; Dark = '#732066'; Light = '#F8EEF6'; Line = '#EDD5E9'
                   Glow = '105,29,93'; OnLbl = '#F6EAF4'; OnSub = '#EDD5E9'; OnBadge = '#902880'; Mark = '#E7C9E3'; MarkOff = '#D296C8'; Border = '#E2DDE6'; Text = '#732066'; Profit = 'ZARADA'
                   Chart = @('A42E92', 'E07CD0', 'F2A541', '2BB3C0', '378ADD', '1D9E75', '8C8C8C', 'D85A30', 'E8B400', '7F77DD') }
    'COKOLADA'= @{ Name = 'Čokolada'; Base = '#A6653F'; Mid = '#7A4A2E'; Deep = '#4E2F1D'; Solid = '#6E4329'; Dark = '#553420'; Light = '#F4F1EE'; Line = '#E4DBD5'
                   Glow = '78,47,29'; OnLbl = '#F2EDEA'; OnSub = '#E4DBD5'; OnBadge = '#6B4128'; Mark = '#DCD0C9'; MarkOff = '#BCA496'; Border = '#E0DFE0'; Text = '#553420'; Profit = 'ZARADA'
                   Chart = @('7A4A2E', 'C08552', 'E9C46A', '4F8A8B', 'A3B18A', 'D4A373', '8C8C8C', '6D597A', '2A9D8F', 'B57EDC') }
    'MASLINA' = @{ Name = 'Maslina'; Base = '#8DA23A'; Mid = '#66752A'; Deep = '#414B1B'; Solid = '#5C6926'; Dark = '#47521D'; Light = '#F3F4EE'; Line = '#E0E3D4'
                   Glow = '65,75,27'; OnLbl = '#F0F1EA'; OnSub = '#E0E3D4'; OnBadge = '#5A6725'; Mark = '#D7DBC8'; MarkOff = '#B2BA94'; Border = '#DEE1DF'; Text = '#47521D'; Profit = 'ZLATO'
                   Chart = @('66752A', 'A3B35C', 'D9A441', '4F8A8B', 'B5651D', '7F77DD', '8C8C8C', '2BB3C0', 'C2185B', 'E8B400') }
    'PIJESAK' = @{ Name = 'Pijesak'; Base = '#BA935F'; Mid = '#9A7442'; Deep = '#634A2A'; Solid = '#8B683B'; Dark = '#6C512E'; Light = '#F7F4F0'; Line = '#EBE3D9'
                   Glow = '99,74,42'; OnLbl = '#F5F1EC'; OnSub = '#EBE3D9'; OnBadge = '#88663A'; Mark = '#E5DBCE'; MarkOff = '#CCBAA0'; Border = '#E1E1E1'; Text = '#6C512E'; Profit = 'ZARADA'
                   Chart = @('9A7442', 'D4B483', '4F8A8B', 'C1666B', '48A9A6', '7F77DD', '8C8C8C', 'E8B400', '378ADD', '6D597A') }
    'NOC'     = @{ Name = 'Noć (tamna)'; Base = '#3E4E68'; Mid = '#273142'; Deep = '#191F2A'; Solid = '#232C3B'; Dark = '#1B222E'; Light = '#EEEFF0'; Line = '#D4D6D9'
                   Glow = '25,31,42'; OnLbl = '#E9EAEC'; OnSub = '#D4D6D9'; OnBadge = '#222B3A'; Mark = '#C7C9CE'; MarkOff = '#9398A0'; Border = '#DBDDE1'; Text = '#1B222E'; Profit = 'ZARADA'
                   Chart = @('273142', 'F7931D', '5B8DEF', '1D9E75', 'E76F51', '9AA5B1', 'C2185B', 'E8B400', '2BB3C0', 'B57EDC') }
}
$AnaProfit = @{
    'ZARADA'  = @{ Base = '#2CC38E'; Mid = '#14A06F'; Deep = '#0B7A54'; Solid = '#12925F'; Dark = '#0A6447'; Light = '#E8F8F0'; Line = '#BFE8D4'; Glow = '11,122,84'
                   OnLbl = '#E4F8EF'; OnSub = '#D0F2E2'; OnBadge = '#0E7D57'; Mark = '#BDEBD6'; MarkOff = '#8FD3B4'; Border = '#BFE8D4'; Text = '#0B7A54' }
    'ZLATO'   = @{ Base = '#E8B12E'; Mid = '#C99213'; Deep = '#9A6C05'; Solid = '#B9850E'; Dark = '#7F5900'; Light = '#FDF7E6'; Line = '#F1E2B3'; Glow = '154,108,5'
                   OnLbl = '#FFF5DC'; OnSub = '#FCEBC0'; OnBadge = '#946A05'; Mark = '#F7E3AE'; MarkOff = '#DDBF6B'; Border = '#F1E2B3'; Text = '#8A6204' }
    'GUBITAK' = @{ Base = '#EF6B6B'; Mid = '#D64545'; Deep = '#A82828'; Solid = '#C53838'; Dark = '#8F1F1F'; Light = '#FDEEEE'; Line = '#F5C9C9'; Glow = '168,40,40'
                   OnLbl = '#FDECEC'; OnSub = '#FAD6D6'; OnBadge = '#B42F2F'; Mark = '#F6CACA'; MarkOff = '#E59A9A'; Border = '#F5C9C9'; Text = '#B42318' }
}
$AnaStyles = @('ISTAKNUTA', 'TONIRANE', 'SVE', 'MINIMAL')
$AnaAnims = @('BEZ', 'POJAVA', 'PODIZANJE', 'KLIZANJE', 'UVECANJE')
$AnaHovers = @('BEZ', 'PODIZANJE', 'SJAJ', 'UVECANJE')
$AnaShadows = @('BEZ', 'BLAGA', 'IZRAZENA')
$AnaRadii = @(4, 8, 14, 20)
$CerOrange = $AnaThemes['CEROVO']
# ---------- 1.33.0 (Cer IT 3.67.0): obiljezja sektora (acParametri.sektor) ----------
# Svaki sektor ima svoju ikonicu (SVG putanja 24 x 24, crta je CerIcon iz CerPdf.cs - bez System.Drawing) i boju. Ikonica ide
# u kartice mejla (izgledKartica.ikona: BEDZ = krug u uglu, VODENI = veliki providni znak, UZ_NAZIV = ispred naziva kartice,
# ZAGLAVLJE = samo naslov Analitike, BEZ), u naslov Analitike, u PDF (pored naslova svake strane; VODENI i vodeni zig strane)
# i u Excel (znak desno od zaglavlja tabele, boja jezicka lista). Boja znaka: boja sektora ili teme (izgledKartica.ikonaBoja).
$Sectors = [ordered]@{
    'VODOVOD' = @{ Name = 'Vodovod'; Color = '#0B84D8'; Light = '#E8F3FC'; Keys = @('vodovod', 'vodoinst')
                Path = 'M3 6.5 v6 M3 9.5 h9 a3.5 3.5 0 0 1 3.5 3.5 v1.5 M8.5 9.5 V6 M6 6 h5 M15.5 17.2 c-0.8 1.1 -1.4 1.9 -1.4 2.6 a1.4 1.4 0 0 0 2.8 0 c0 -0.7 -0.6 -1.5 -1.4 -2.6 z' }
    'STRUJA' = @{ Name = 'Struja'; Color = '#6D4CDB'; Light = '#F0ECFC'; Keys = @('struj', 'elektr')
                Path = 'M13.5 2.5 L5 13.5 h6.2 l-1.2 8 L19 10.3 h-6.4 l0.9 -7.8 z' }
    'MASINE' = @{ Name = 'Mašine i alat'; Color = '#4F5B66'; Light = '#EEF0F2'; Keys = @('mašin', 'masin', 'alat')
                Path = 'M19.2 10.27 L21.51 10.72 L21.51 13.28 L19.2 13.73 L18.31 15.87 L19.63 17.82 L17.82 19.63 L15.87 18.31 L13.73 19.2 L13.28 21.51 L10.72 21.51 L10.27 19.2 L8.13 18.31 L6.18 19.63 L4.37 17.82 L5.69 15.87 L4.8 13.73 L2.49 13.28 L2.49 10.72 L4.8 10.27 L5.69 8.13 L4.37 6.18 L6.18 4.37 L8.13 5.69 L10.27 4.8 L10.72 2.49 L13.28 2.49 L13.73 4.8 L15.87 5.69 L17.82 4.37 L19.63 6.18 L18.31 8.13 Z M15 12 a3 3 0 1 1 -6 0 a3 3 0 1 1 6 0 z' }
    'DRVNI' = @{ Name = 'Drvni sektor (stolarija)'; Color = '#8B5A2B'; Light = '#F6EEE6'; Keys = @('drvn', 'stolar', 'drvo')
                Path = 'M12 2.8 l5.2 6.4 h-2.6 l4.4 5.6 H5 l4.4 -5.6 H6.8 z M12 14.8 v5.4 M8.3 20.6 h7.4' }
    'KERAMIKA' = @{ Name = 'Keramika i sanitarije'; Color = '#0E9C8E'; Light = '#E6F6F4'; Keys = @('keram', 'sanitar')
                Path = 'M3.5 12 h17 v1.8 a5.2 5.2 0 0 1 -5.2 5.2 H8.7 a5.2 5.2 0 0 1 -5.2 -5.2 z M7 19 l-1 2 M17 19 l1 2 M6.5 12 V6.3 a2.3 2.3 0 0 1 4.2 -1.3' }
    'DEKOR' = @{ Name = 'Home & Decor'; Color = '#C2416B'; Light = '#FBEAF0'; Keys = @('decor', 'dekor', 'home')
                Path = 'M3.5 11.2 L12 4 l8.5 7.2 M5.8 9.5 V20 h12.4 V9.5 M12 17.4 l-2.7 -2.6 a1.65 1.65 0 0 1 2.4 -2.3 l0.3 0.3 0.3 -0.3 a1.65 1.65 0 0 1 2.4 2.3 z' }
    'RASVJETA' = @{ Name = 'Rasvjeta'; Color = '#E8A317'; Light = '#FDF5E2'; Keys = @('rasvjet', 'svjetl', 'lamp')
                Path = 'M12 2.5 v4.2 M6 13 a6 6 0 0 1 12 0 z M10 13 a2 2 0 0 0 4 0 M5.6 17.2 l-1.8 1.8 M18.4 17.2 l1.8 1.8 M12 18.4 v2.8' }
}
$SectorStyles = @('BEDZ', 'VODENI', 'UZ_NAZIV', 'ZAGLAVLJE', 'BEZ')
$script:MarkImages = @{}                     # cid -> @{ Cid; Type; Bytes } (ikonice sektora za mejl; Get-MailImages)
# PNG ikonice sektora za mejl (dvostruka velicina zbog ostrine); vraca cid. $var: hdr / bw / bf (krug u uglu na bijeloj /
# u boji), ww / wf (vodeni znak), iw / if (uz naziv)
function Get-SectorImg($sek, [string]$var, [string]$col) {
    $hex = $col.TrimStart('#').ToUpperInvariant()
    $cid = 'cerit-sek-' + $sek.Key.ToLowerInvariant() + '-' + $var + '-' + $hex + '@cerovo'
    if ($null -eq $script:MarkImages) { $script:MarkImages = @{} }
    if (-not $script:MarkImages.ContainsKey($cid)) {
        $b = switch ($var) {
            'hdr' { [CerIcon]::Png($sek.Path, 40, '#FFFFFF', 1.0, 2.1, $col, 1.0, 0.6) }
            'bw'  { [CerIcon]::Png($sek.Path, 56, '#FFFFFF', 1.0, 2.0, $col, 1.0, 0.58) }
            'bf'  { [CerIcon]::Png($sek.Path, 56, $col, 1.0, 2.1, '#FFFFFF', 1.0, 0.58) }
            'ww'  { [CerIcon]::Png($sek.Path, 160, $col, 0.13, 1.6, $null, 0, 1.0) }
            'wf'  { [CerIcon]::Png($sek.Path, 160, '#FFFFFF', 0.26, 1.6, $null, 0, 1.0) }
            'if'  { [CerIcon]::Png($sek.Path, 30, '#FFFFFF', 1.0, 2.2, $null, 0, 1.0) }
            default { [CerIcon]::Png($sek.Path, 30, $col, 1.0, 2.2, $null, 0, 1.0) }
        }
        $script:MarkImages[$cid] = @{ Cid = $cid; Type = 'image/png'; Bytes = [byte[]]$b }
    }
    return $cid
}
# 1.34.0: sektori iz dbo._Izvjestaji_Sektori (Cer IT 3.68.0 - Sektori...); bez tabele ili prazne ostaju ugradjeni ($Sectors gore)
function Get-SectorLight([string]$hex) {
    $h = ([string]$hex).TrimStart('#')
    if ($h -notmatch '^[0-9A-Fa-f]{6}$') { return '#F2F2F2' }
    $c = @(0, 2, 4 | ForEach-Object { [Convert]::ToInt32($h.Substring($_, 2), 16) })
    return ('#' + (($c | ForEach-Object { '{0:X2}' -f [int][Math]::Round($_ + (255 - $_) * 0.9) }) -join ''))
}
function Read-Sectors($conn) {
    try {
        $t = Get-Table $conn ("IF OBJECT_ID('dbo._Izvjestaji_Sektori', 'U') IS NOT NULL " +
                              "EXEC sp_executesql N'SELECT acKljuc, acNaziv, acBoja, acSvijetla, acIkona, acRijeci FROM dbo._Izvjestaji_Sektori ORDER BY anRedoslijed, acNaziv;' " +
                              "ELSE SELECT CAST(NULL AS varchar(30)) AS acKljuc WHERE 1 = 0;")
        if ($t.Rows.Count -eq 0 -or -not $t.Columns.Contains('acIkona')) { return }
        $m = [ordered]@{}
        foreach ($r in $t.Rows) {
            $k = (Get-Str $r['acKljuc']).Trim().ToUpperInvariant(); $c = (Get-Str $r['acBoja']).Trim(); $p = (Get-Str $r['acIkona']).Trim()
            if (-not $k -or $c -notmatch '^#[0-9A-Fa-f]{6}$' -or -not $p) { continue }
            $l = (Get-Str $r['acSvijetla']).Trim(); if ($l -notmatch '^#[0-9A-Fa-f]{6}$') { $l = Get-SectorLight $c }
            $w = @((Get-Str $r['acRijeci']) -split '[,;]' | ForEach-Object { $_.Trim().ToLowerInvariant() } | Where-Object { $_ })
            $m[$k] = @{ Name = (Get-Str $r['acNaziv']).Trim(); Color = $c.ToUpperInvariant(); Light = $l.ToUpperInvariant(); Keys = $w; Path = $p }
        }
        if ($m.Count) { $script:Sectors = $m }
    } catch { Write-FileLog "Sektori iz baze se ne mogu ucitati ($($_.Exception.Message)) - koriste se ugradjeni." }
}
# sektor pravila (acParametri.sektor) ili $null; nepoznat kljuc = bez obiljezja
function Get-RuleSector($raw) {
    if ($null -eq $raw) { return $null }
    $k = ''
    try { $k = ([string]$raw.sektor).Trim().ToUpperInvariant() } catch { $k = '' }
    if (-not $k -or -not $Sectors.Contains($k)) { return $null }
    $s = $Sectors[$k]
    return @{ Key = $k; Name = $s.Name; Color = $s.Color; Light = $s.Light; Path = $s.Path }
}
# Izgled kartica iz pravila (acParametri.izgledKartica, 1.32.0): tema, stil (ISTAKNUTA = prva u boji, ostale bijele; TONIRANE = ostale
# tonirane; SVE = sve u boji; MINIMAL = bijele sa linijom u boji), animacija pri otvaranju, efekat pod misem, pulsiranje istaknutih,
# zaobljenje (px), sjenka, logo u cosku, Outlook (VML: zaobljene kartice i prelaz i u Outlooku za Windows). Bez kljuca = kao 1.31.0
# (animacije = false iskljucuje animaciju i efekat). Zarada = acParametri.zarada (bez kljuca = da).
function Get-AnaLook($prm) {
    $l = @{ Tema = 'CEROVO'; Stil = 'ISTAKNUTA'; Anim = 'PODIZANJE'; Hover = 'PODIZANJE'; Puls = $false; Ugao = 14; Sjenka = 'BLAGA'; Logo = $true; Vml = $true
            Zarada = $true; Explicit = $false; Sek = $null; Ikona = 'BEDZ'; IkonaBoja = 'SEKTOR' }
    if ($null -ne $prm) {
        if ($null -ne $prm.Animacije -and -not $prm.Animacije) { $l.Anim = 'BEZ'; $l.Hover = 'BEZ' }
        if ($null -ne $prm.Zarada) { $l.Zarada = [bool]$prm.Zarada }
        $k = $null
        if ($null -ne $prm.Raw) { try { $k = $prm.Raw.izgledKartica } catch { $k = $null } }
        if ($null -ne $prm.Raw) { $l.Sek = Get-RuleSector $prm.Raw }                    # 1.33.0: obiljezje sektora
        if ($null -ne $k) {
            $l.Explicit = $true
            $v = ([string]$k.tema).Trim().ToUpperInvariant(); if ($AnaThemes.Contains($v)) { $l.Tema = $v }
            $v = ([string]$k.stil).Trim().ToUpperInvariant(); if ($AnaStyles -contains $v) { $l.Stil = $v }
            $v = ([string]$k.animacija).Trim().ToUpperInvariant(); if ($AnaAnims -contains $v) { $l.Anim = $v }
            $v = ([string]$k.hover).Trim().ToUpperInvariant(); if ($AnaHovers -contains $v) { $l.Hover = $v }
            $v = ([string]$k.sjenka).Trim().ToUpperInvariant(); if ($AnaShadows -contains $v) { $l.Sjenka = $v }
            if ($null -ne $k.ugao) { try { $u = [int]$k.ugao; if ($AnaRadii -contains $u) { $l.Ugao = $u } } catch { } }
            if ($null -ne $k.puls) { $l.Puls = [bool]$k.puls }
            if ($null -ne $k.logo) { $l.Logo = [bool]$k.logo }
            if ($null -ne $k.outlook) { $l.Vml = [bool]$k.outlook }
            $v = ([string]$k.ikona).Trim().ToUpperInvariant(); if ($SectorStyles -contains $v) { $l.Ikona = $v }
            if (([string]$k.ikonaBoja).Trim().ToUpperInvariant() -eq 'TEMA') { $l.IkonaBoja = 'TEMA' }
        }
    }
    $l.T = $AnaThemes[$l.Tema]
    $l.P = $AnaProfit[$l.T.Profit]
    $l.Loss = $AnaProfit['GUBITAK']
    $l.MarkCol = $(if ($null -eq $l.Sek) { '' } elseif ($l.IkonaBoja -eq 'TEMA') { $l.T.Mid } else { $l.Sek.Color })
    return $l
}
# boja '#RRGGBB' iz 'R,G,B' (VML sjenka)
function ConvertTo-HexRgb([string]$rgb) {
    $p = @($rgb -split ',' | ForEach-Object { [int]$_.Trim() })
    if ($p.Count -ne 3) { return '#000000' }
    return '#' + $p[0].ToString('X2') + $p[1].ToString('X2') + $p[2].ToString('X2')
}
# Stil za programe koji ga podrzavaju (Apple Mail, iOS, Outlook za Mac, Cer IT pregled): animacija pri otvaranju (redom, kartica po
# kartica), efekat pod misem, pulsiranje istaknutih (3 puta), na telefonu dvije kartice u redu. Ostali programi prikazu iste kartice
# bez animacije (sve bitno je u inline stilu); Outlook za Windows dobija VML kartice (Get-AnaHtml).
function Get-AnaCss($l) {
    $g = $l.T.Glow; $gz = $l.P.Glow
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append('<style type="text/css">')
    if ($l.Hover -ne 'BEZ') {
        [void]$sb.Append('.cerk{transition:transform .25s ease,box-shadow .25s ease}')
        switch ($l.Hover) {
            'SJAJ'     { [void]$sb.Append('.cerk:hover{box-shadow:0 0 0 2px rgba(' + $g + ',.45),0 10px 24px rgba(' + $g + ',.20)!important}.cerk-z:hover{box-shadow:0 0 0 2px rgba(' + $gz + ',.45),0 10px 24px rgba(' + $gz + ',.20)!important}') }
            'UVECANJE' { [void]$sb.Append('.cerk:hover{transform:scale(1.035);box-shadow:0 12px 26px rgba(' + $g + ',.20)!important}.cerk-z:hover{box-shadow:0 12px 26px rgba(' + $gz + ',.24)!important}') }
            default    { [void]$sb.Append('.cerk:hover{transform:translateY(-3px);box-shadow:0 12px 26px rgba(' + $g + ',.20)!important}.cerk-z:hover{box-shadow:0 12px 26px rgba(' + $gz + ',.24)!important}') }
        }
    }
    if ($l.Anim -ne 'BEZ') {
        $kf = switch ($l.Anim) {
            'POJAVA'   { 'from{opacity:0}to{opacity:1}' }
            'KLIZANJE' { 'from{opacity:0;transform:translateX(-16px)}to{opacity:1;transform:translateX(0)}' }
            'UVECANJE' { 'from{opacity:0;transform:scale(.9)}to{opacity:1;transform:scale(1)}' }
            default    { 'from{opacity:0;transform:translateY(8px)}to{opacity:1;transform:translateY(0)}' }
        }
        $dur = switch ($l.Anim) { 'POJAVA' { '.8s ease-out' } 'KLIZANJE' { '.6s cubic-bezier(.2,.8,.2,1)' } 'UVECANJE' { '.5s cubic-bezier(.2,.8,.2,1)' } default { '.55s ease-out' } }
        $step = $(if ($l.Anim -eq 'KLIZANJE') { 0.09 } else { 0.07 })
        [void]$sb.Append('.cerk-in{animation:cerkIn ' + $dur + ' backwards}')
        for ($i = 1; $i -le 7; $i++) { [void]$sb.Append('.cerk-d' + $i + '{animation-delay:' + ([Math]::Round($i * $step, 2)).ToString('0.00', [Globalization.CultureInfo]::InvariantCulture).TrimStart('0') + 's}') }
        [void]$sb.Append('@keyframes cerkIn{' + $kf + '}')
    }
    if ($l.Puls) {
        [void]$sb.Append('.cerk-p{animation:cerkPuls 2.8s ease-in-out 1s 3}.cerk-pz{animation:cerkPulsZ 2.8s ease-in-out 1.4s 3}' +
                         '@keyframes cerkPuls{0%,100%{box-shadow:0 0 0 0 rgba(' + $g + ',0)}50%{box-shadow:0 0 0 7px rgba(' + $g + ',.16)}}' +
                         '@keyframes cerkPulsZ{0%,100%{box-shadow:0 0 0 0 rgba(' + $gz + ',0)}50%{box-shadow:0 0 0 7px rgba(' + $gz + ',.18)}}')
    }
    if ($l.Hover -ne 'BEZ' -or $l.Anim -ne 'BEZ' -or $l.Puls) { [void]$sb.Append('@media (prefers-reduced-motion:reduce){.cerk,.cerk-in,.cerk-p,.cerk-pz{animation:none!important;transition:none!important}}') }
    [void]$sb.Append('@media only screen and (max-width:620px){.cerk-col{display:inline-block!important;width:50%!important;box-sizing:border-box!important;padding:0 6px 10px 0!important}}')
    [void]$sb.Append('</style>')
    return $sb.ToString()
}
# Kartice u mejlu (1.31.0): samo kad su ukljucene u pravilu (acParametri.kartice; bez kljuca = Analitika); napomena gdje je Analitika u prilogu
# =====================================================================
#  1.48.0: STAVKE ANALITIKE U TEKSTU MEJLA PO IZBORU (Cer IT 4.16.0)
# =====================================================================
# acParametri.mejlAnalitika = { stavke: [...], prvih: 10 }. Svaka stavka je tabela sa trakom, ne zavisi od Analitike u prilogu.
# Uz izabrane stavke kartice pokazatelja ostaju po svom izboru, a dva ugradjena grafikona se ne ponavljaju. Bez kljuca: kao do sada.
$MailAnaItems = [ordered]@{
    'artikal'    = @{ D = 'artikal';  T = 'Top {0} artikala'; Top = $true }
    'artikalRUC' = @{ D = 'artikal';  T = 'Top {0} artikala po zaradi (RUC)'; Top = $true; Ruc = $true }
    'kupac'      = @{ D = 'kupac';    T = 'Top {0} kupaca'; Top = $true }
    'kupacRUC'   = @{ D = 'kupac';    T = 'Top {0} kupaca po zaradi (RUC)'; Top = $true; Ruc = $true }
    'grupa'      = @{ D = 'grupa';    T = 'Po primarnim klasifikacijama' }
    'klas'       = @{ D = 'klas';     T = 'Top {0} sekundarnih klasifikacija'; Top = $true }
    'brend'      = @{ D = 'brend';    T = 'Top {0} brendova'; Top = $true }
    'proizv'     = @{ D = 'proizv';   T = 'Top {0} proizvođača'; Top = $true }
    'dob'        = @{ D = 'dob';      T = 'Top {0} dobavljača'; Top = $true }
    'korisnik'   = @{ D = 'korisnik'; T = 'Top {0} korisnika (nosilac troška)'; Top = $true }
    'placanje'   = @{ D = 'placanje'; T = 'Po načinu plaćanja' }                 # 1.49.0
    'objekat'    = @{ D = 'objekat';  T = 'Po objektima' }
    'vrsta'      = @{ D = 'vrsta';    T = 'Po vrsti dokumenta' }
    'dani'       = @{ D = 'dani';     T = 'Po danima' }
    'mjesec'     = @{ D = 'mjesec';   T = 'Po mjesecima' }
}
$MailAnaStock = @('artikal', 'grupa', 'klas', 'brend', 'proizv', 'dob')           # zalihe i artikli bez prodaje: vrijednost zalihe
function Get-MailAna($prm) {
    $m = $(if ($null -ne $prm -and $null -ne $prm.Raw) { $prm.Raw.mejlAnalitika } else { $null })
    $sel = @(if ($null -ne $m) { $m.stavke | ForEach-Object { [string]$_ } })
    $k = @($MailAnaItems.Keys | Where-Object { $sel -contains $_ })
    $n = 0; if ($null -ne $m) { [void][int]::TryParse([string]$m.prvih, [ref]$n) }
    return @{ Keys = $k; N = $(if ($n -gt 0) { [Math]::Max(3, [Math]::Min(50, $n)) } else { 10 }) }
}
function Get-MailAnaNeed($prm) { return @((Get-MailAna $prm).Keys | ForEach-Object { $MailAnaItems[$_].D } | Select-Object -Unique) }
# nazivi klasifikacija (P01 -> naziv) iz Pantheonovog sifarnika; bez njih ostaje samo sifra
$script:KlasNames = $null
function Initialize-KlasNames($conn, $prm) {
    if ($null -ne $script:KlasNames -or @((Get-MailAna $prm).Keys | Where-Object { @('grupa', 'klas') -contains $_ }).Count -eq 0) { return }
    $h = @{}
    try { $t = Get-Table $conn 'SELECT LTRIM(RTRIM(acClassif)) AS k, LTRIM(RTRIM(acName)) AS n FROM dbo.tHE_SetItemCateg;'; foreach ($r in $t.Rows) { $h[(Get-Str $r['k']).ToUpperInvariant()] = Get-Str $r['n'] } }
    catch { Write-FileLog "Nazivi klasifikacija se ne mogu ucitati ($($_.Exception.Message)) - u mejlu samo sifre." }
    $script:KlasNames = $h
}
# $rows: @{ L; V; B (bez PDV); N (nabavna) }; $tot: @{ V; B; N }; $lbl = naziv iznosa; $zar = kolone RUC i Marza
function New-MailAnaBlock($it, $rows, $tot, [int]$n, [string]$lbl, [bool]$zar) {
    $en = [Globalization.CultureInfo]::GetCultureInfo('en-US')
    $ruc = [bool]$it.Ruc
    $all = $(if ($ruc) { [decimal]$tot.B - [decimal]$tot.N } else { [decimal]$tot.V })
    foreach ($r in $rows) { $r.X = $(if ($ruc) { [decimal]$r.B - [decimal]$r.N } else { [decimal]$r.V }) }
    $cnt = @($rows).Count; $max = $(if ($it.Top) { $n } else { 62 })
    $list = @($(if ($it.Top) { $rows | Where-Object { $_.X -gt 0 } | Sort-Object { $_.X } -Descending } else { $rows }) | Select-Object -First $max)
    if ($list.Count -eq 0) { return '' }
    $big = [decimal]0; foreach ($r in $list) { if ($r.X -gt $big) { $big = $r.X } }
    $col = $(if ($null -ne $TblLook) { [string]$TblLook.Base } else { [string]$script:MailAccent })
    if ($ruc) { $col = '#15803D' }
    $f = "font-family:'Segoe UI',Arial,sans-serif"; $td = "padding:5px 10px 5px 0;border-bottom:1px solid #E5E7EB;$f"; $num = "$td;text-align:right;white-space:nowrap"
    $sb = New-Object System.Text.StringBuilder
    $ttl = [string]::Format([string]$it.T, $list.Count)
    [void]$sb.Append('<p style="margin:22px 0 4px 0;' + $f + ';font-size:14px;font-weight:bold">' + (Format-Html $ttl) + ' <span style="font-weight:normal;font-size:12px;color:#666">(' + (Format-Html $(if ($ruc) { 'RUC = bez PDV - nabavna' } else { $lbl })) + ')</span></p>')
    [void]$sb.Append('<table cellspacing="0" cellpadding="0" border="0" style="border-collapse:collapse;font-size:12px"><tr>')
    $heads = @(@($(if ($it.Top) { '#' } else { '' }), 'left'), @('Naziv', 'left'), @($(if ($ruc) { 'RUC' } else { 'Iznos' }), 'right'), @('Udio', 'right'))
    if ($zar) { if (-not $ruc) { $heads += , @('RUC', 'right') }; $heads += , @("Mar$([char]0x17E)a", 'right') }
    $heads += , @('', 'left')
    foreach ($h in $heads) { [void]$sb.Append('<td style="padding:4px 10px 4px 0;border-bottom:2px solid ' + $col + ';' + $f + ';font-size:11px;color:#666;white-space:nowrap;text-align:' + $h[1] + '">' + $(if ($h[0]) { Format-Html $h[0] } else { '&nbsp;' }) + '</td>') }
    [void]$sb.Append('</tr>')
    $pct = { param($a, $b) if ([decimal]$b -ne 0) { ([double]([decimal]$a / [decimal]$b)).ToString('0.0 %', $en) } else { '-' } }
    $line = { param($no, $name, $r, $x, $sum)
        $bw = $(if ($sum) { ';font-weight:bold' } else { '' })
        [void]$sb.Append('<tr><td style="' + $td + ';color:#888">' + $(if ($no) { $no } else { '&nbsp;' }) + '</td><td style="' + $td + $bw + '">' + (Format-Html ([string]$name)) + '</td><td style="' + $num + ';font-weight:bold">' + ([decimal]$x).ToString('N2', $en) +
            '</td><td style="' + $num + ';color:#666">' + (& $pct $x $all) + '</td>')
        if ($zar) {
            $rv = [decimal]$r.B - [decimal]$r.N
            if (-not $ruc) { [void]$sb.Append('<td style="' + $num + $bw + ';color:#15803D">' + $rv.ToString('N2', $en) + '</td>') }
            [void]$sb.Append('<td style="' + $num + ';color:#666">' + (& $pct $rv $r.B) + '</td>')
        }
        $w = $(if (-not $sum -and $big -gt 0) { [int][Math]::Round(110 * [Math]::Max(0.0, [double]([decimal]$x / $big))) } else { 0 })
        [void]$sb.Append('<td width="110" style="' + $td + ';width:110px">' + $(if ($w -ge 1) { '<table cellspacing="0" cellpadding="0" border="0" style="border-collapse:collapse"><tr><td width="' + $w + '" height="9" bgcolor="' + $col + '" style="width:' + $w + 'px;height:9px;background:' + $col + ';font-size:1px;line-height:9px">&nbsp;</td></tr></table>' } else { '&nbsp;' }) + '</td></tr>') }
    $i = 0
    foreach ($r in $list) { $i++; & $line $(if ($it.Top) { $i } else { '' }) $r.L $r $r.X $false }
    if (-not $it.Top) {
        if ($cnt -gt $list.Count) { [void]$sb.Append('<tr><td colspan="' + $heads.Count + '" style="' + $td + ';color:#888">' + "... još $($cnt - $list.Count) redova" + '</td></tr>') }
        & $line '' 'UKUPNO' $tot $all $true
    }
    [void]$sb.Append('</table>')
    return $sb.ToString()
}
function Get-KlasLabel([string]$d, [string]$k) {
    if (@('grupa', 'klas') -notcontains $d -or $null -eq $script:KlasNames) { return $k }
    $n = [string]$script:KlasNames[$k.ToUpperInvariant()]
    if ($n -and $n -ne $k) { return "$k - $n" }
    return $k
}
# prodaja i obracun: isti zbirovi (#b) kao sumarna tabela i analitika; $col = SaPDV / BezPDV
function Get-MailAnaHtml($prm, $sets, $tot, [string]$col) {
    $m = Get-MailAna $prm; if ($m.Keys.Count -eq 0) { return '' }
    $lbl = $(if ($col -eq 'BezPDV') { 'bez PDV' } else { 'sa PDV' }); $o = ''
    $tt = @{ V = [decimal]$tot[$col]; B = [decimal]$tot['BezPDV']; N = [decimal]$tot['Nabavna'] }
    foreach ($k in $m.Keys) {
        $it = $MailAnaItems[$k]; $st = $sets[$it.D]
        if ($null -eq $st -or ($it.Ruc -and -not $prm.Zarada)) { continue }
        $rows = @(foreach ($r in $st.Rows) {
            $g = $r['Grupa']; $l = $(if ($g -is [datetime]) { $g.ToString('dd.MM.yyyy') } else { Get-KlasLabel $it.D (Get-Str $g) })
            @{ L = $l; V = [decimal]$r[$col]; B = [decimal]$r['BezPDV']; N = [decimal]$r['Nabavna'] } })
        $o += (New-MailAnaBlock $it $rows $tt $m.N $lbl ([bool]$prm.Zarada)) + "`n"
    }
    return $o
}
# zalihe i artikli bez prodaje: vrijednost zalihe
function Get-MailAnaItemsHtml($prm, $items) {
    $m = Get-MailAna $prm; $o = ''; if ($m.Keys.Count -eq 0) { return '' }
    $sum = [decimal]0; foreach ($x in $items) { $sum += [decimal]$x.Vrijednost }
    foreach ($k in $m.Keys) {
        if ($MailAnaStock -notcontains $k) { continue }
        $it = $MailAnaItems[$k]; $agg = [ordered]@{}
        foreach ($x in $items) {
            $l = $(switch ($k) { 'artikal' { "$($x.Ident) - $($x.Naziv)" } 'grupa' { Get-KlasLevel ([string]$x.Klas) 1 } 'klas' { [string]$x.Klas } 'brend' { [string]$x.Brend } 'proizv' { [string]$x.Proizv } default { [string]$x.Dob } })
            if (-not $l) { $l = '(bez podatka)' }
            if (-not $agg.Contains($l)) { $agg[$l] = [decimal]0 }
            $agg[$l] += [decimal]$x.Vrijednost
        }
        $keys = $(if ($it.Top) { @($agg.Keys) } else { @($agg.Keys | Sort-Object) })
        $rows = @(foreach ($q in $keys) { @{ L = (Get-KlasLabel $it.D $q); V = $agg[$q]; B = [decimal]0; N = [decimal]0 } })
        $o += (New-MailAnaBlock $it $rows @{ V = $sum; B = [decimal]0; N = [decimal]0 } $m.N 'vrijednost zalihe' $false) + "`n"
    }
    return $o
}
function Get-AnaMailHtml($ana, $prm, $out) {
    if ($null -eq $ana -or $null -eq $prm -or -not $prm.Kartice) { return '' }
    $where = ''
    if ($prm.Analitika -and $null -ne $out -and -not $out.NoAtt) {
        $w = @()
        if ($out.Format -ne 'XLSX') { $w += 'PDF - prva strana' }
        if ($out.Xlsx) { $w += 'Excel - list Analitika' }
        $where = $w -join ', '
    }
    $lk = Get-AnaLook $prm; if ((Get-MailAna $prm).Keys.Count -gt 0) { $lk.NoCharts = $true }      # 1.48.0: izabrane stavke umjesto dva grafikona
    return Get-AnaHtml $ana $where $lk
}
$script:BrandLogo = $null
# Logo za kartice (Cer IT - Potpis i napomena: Logo na karticama): red acCid = cerit-logo@cerovo u _Izvjestaji_PotpisSlike.
# Ne zavisi od potpisa (i bez potpisa je u karticama). Bez loga: diskretan natpis CEROVO.
$BrandLogoCid = 'cerit-logo@cerovo'
function Get-BrandLogo($conn) {
    try {
        $t = Get-Table $conn "SELECT CASE WHEN OBJECT_ID('dbo._Izvjestaji_PotpisSlike', 'U') IS NULL THEN 0 ELSE 1 END AS Postoji;"
        if ([int]$t.Rows[0]['Postoji'] -ne 1) { return $null }
        $r = Get-Table $conn "SELECT TOP 1 acTip, acSlika FROM dbo._Izvjestaji_PotpisSlike WHERE acCid = @c AND acTip LIKE 'image/%';" @{ '@c' = @{ Type = [System.Data.SqlDbType]::VarChar; Size = 100; Value = $BrandLogoCid } }
        if ($r.Rows.Count -eq 0 -or -not ($r.Rows[0]['acSlika'] -is [byte[]])) { return $null }
        $b = [byte[]]$r.Rows[0]['acSlika']
        $sz = Get-ImgSize $b
        if ($null -eq $sz) { return $null }
        return @{ Cid = $BrandLogoCid; Type = (Get-Str $r.Rows[0]['acTip']); Bytes = $b; W = $sz[0]; H = $sz[1] }
    } catch { Write-FileLog "Logo za kartice se ne moze ucitati ($($_.Exception.Message)) - kartice bez loga."; return $null }
}
# Sirina i visina slike (PNG, JPEG, GIF) iz bajtova; $null ako nije slika
function Get-ImgSize([byte[]]$b) {
    if ($null -eq $b -or $b.Length -lt 24) { return $null }
    if ($b[0] -eq 0x89 -and $b[1] -eq 0x50 -and $b[2] -eq 0x4E -and $b[3] -eq 0x47) {
        $w = ([int]$b[16] -shl 24) -bor ([int]$b[17] -shl 16) -bor ([int]$b[18] -shl 8) -bor [int]$b[19]
        $h = ([int]$b[20] -shl 24) -bor ([int]$b[21] -shl 16) -bor ([int]$b[22] -shl 8) -bor [int]$b[23]
        if ($w -gt 0 -and $h -gt 0) { return @($w, $h) }
        return $null
    }
    if ($b[0] -eq 0x47 -and $b[1] -eq 0x49 -and $b[2] -eq 0x46) { return @(([int]$b[6] -bor ([int]$b[7] -shl 8)), ([int]$b[8] -bor ([int]$b[9] -shl 8))) }
    if ($b[0] -eq 0xFF -and $b[1] -eq 0xD8) { $ji = [CerPdf]::JpegInfo($b); if ($null -ne $ji) { return @($ji[0], $ji[1]) } }
    return $null
}
# Mali logo ili natpis u gornjem desnom cosku kartice. Uzak logo (znak) u krugu, sirok (natpis) bez kruga. Vraca @{ Html; W }.
# $filled = kartica u boji; $pal = paleta kartice (tema ili Zarada)
function Get-AnaCorner([bool]$filled, $pal = $null) {
    if ($null -eq $pal) { $pal = $CerOrange }
    $lg = $script:BrandLogo
    if ($null -ne $lg -and [int]$lg.H -gt 0) {
        $ar = [double]$lg.W / [double]$lg.H
        if ($ar -le 1.6) {
            $ih = 16; $iw = [int][Math]::Max(8, [Math]::Round($ih * $ar))
            if ($iw -gt 18) { $iw = 18; $ih = [int][Math]::Max(8, [Math]::Round($iw / $ar)) }
            $bd = $(if ($filled) { '#FFFFFF' } else { $pal.Line })
            return @{ W = 34; Html = '<table role="presentation" cellpadding="0" cellspacing="0" border="0" align="right" style="border-collapse:separate"><tr>' +
                   '<td width="28" height="28" align="center" valign="middle" bgcolor="#FFFFFF" style="width:28px;height:28px;background:#FFFFFF;border:1px solid ' + $bd + ';border-radius:50%;line-height:1px;font-size:1px">' +
                   '<img src="cid:' + $lg.Cid + '" width="' + $iw + '" height="' + $ih + '" alt="Cerovo" style="display:inline-block;width:' + $iw + 'px;height:' + $ih + 'px;border:0;outline:none;opacity:.9"></td></tr></table>' }
        }
        $ih = 11; $iw = [int][Math]::Round($ih * $ar)
        if ($iw -gt 48) { $iw = 48; $ih = [int][Math]::Max(6, [Math]::Round($iw / $ar)) }
        $op = $(if ($filled) { '.95' } else { '.55' })
        $img = '<img src="cid:' + $lg.Cid + '" width="' + $iw + '" height="' + $ih + '" alt="Cerovo" style="display:block;width:' + $iw + 'px;height:' + $ih + 'px;border:0;outline:none;opacity:' + $op + '">'
        if ($filled) {
            # na kartici u boji logo u bijeloj plocici (citljiv i kad je logo u boji)
            return @{ W = $iw + 16; Html = '<table role="presentation" cellpadding="0" cellspacing="0" border="0" align="right" style="border-collapse:separate"><tr>' +
                   '<td bgcolor="#FFFFFF" style="background:#FFFFFF;border-radius:6px;padding:3px 5px">' + $img + '</td></tr></table>' }
        }
        return @{ W = $iw + 6; Html = '<table role="presentation" cellpadding="0" cellspacing="0" border="0" align="right"><tr><td style="padding-top:2px">' + $img + '</td></tr></table>' }
    }
    $c = $(if ($filled) { $pal.Mark } else { $pal.MarkOff })
    return @{ W = 46; Html = '<div style="text-align:right;font-family:''Segoe UI'',Arial,sans-serif;font-size:8px;font-weight:700;letter-spacing:1.6px;line-height:12px;color:' + $c + '">CEROVO</div>' }
}
# Izgled jedne kartice: $kind = main (prva), profit (Zarada) ili plain; vraca boje, okvir, sjenku i da li je u boji
function Get-AnaSkin([string]$kind, $l, [bool]$loss = $false) {
    $t = $l.T
    $pal = $(if ($kind -eq 'profit') { $(if ($loss) { $AnaProfit['GUBITAK'] } else { $l.P }) } else { $t })
    $filled = ($l.Stil -ne 'MINIMAL') -and ($kind -ne 'plain' -or $l.Stil -eq 'SVE')
    $s = @{ Pal = $pal; Filled = $filled; Extra = ''; Bar = '' }
    if ($filled) {
        $s.Bg = $pal.Solid; $s.Stroke = $pal.Mid
        $s.Css = 'background-color:' + $pal.Solid + ';background-image:linear-gradient(135deg,' + $pal.Base + ' 0%,' + $pal.Mid + ' 55%,' + $pal.Deep + ' 100%);border:1px solid ' + $pal.Mid
        $s.Lbl = $pal.OnLbl; $s.Val = '#FFFFFF'; $s.Sub = $pal.OnSub; $s.BadgeBg = '#FFFFFF'; $s.BadgeFg = $pal.OnBadge
    } else {
        $s.Lbl = '#6B7785'; $s.Val = '#1F2328'; $s.Sub = '#8A949E'; $s.BadgeBg = $pal.Light; $s.BadgeFg = $pal.Dark
        if ($l.Stil -eq 'MINIMAL') {
            $bg = $(if ($kind -eq 'profit') { $pal.Light } else { '#FFFFFF' })
            $bd = $(if ($kind -eq 'profit') { $pal.Line } else { $t.Border })
            $bar = $(if ($kind -eq 'plain') { $t.Line } else { $pal.Mid })
            $s.Bg = $bg; $s.Stroke = $bd; $s.Bar = $bar
            $s.Css = 'background:' + $bg + ';border:1px solid ' + $bd + ';border-left:4px solid ' + $bar
            if ($kind -ne 'plain') { $s.Val = $pal.Text }
            if ($kind -eq 'profit') { $s.BadgeBg = '#FFFFFF' }
        } elseif ($l.Stil -eq 'TONIRANE') {
            $s.Bg = $t.Light; $s.Stroke = $t.Line; $s.Bar = $t.Base
            $s.Css = 'background:' + $t.Light + ';border:1px solid ' + $t.Line + ';border-top:3px solid ' + $t.Base
            $s.BadgeBg = '#FFFFFF'
        } else {
            $s.Bg = '#FFFFFF'; $s.Stroke = $t.Border
            $s.Css = 'background:#FFFFFF;border:1px solid ' + $t.Border
        }
    }
    $s.Shadow = switch ($l.Sjenka) {
        'BEZ'      { '' }
        'IZRAZENA' { $(if ($filled) { 'box-shadow:0 10px 24px rgba(' + $pal.Glow + ',.36)' } else { 'box-shadow:0 6px 18px rgba(16,24,40,.12)' }) }
        default    { $(if ($filled) { 'box-shadow:0 6px 16px rgba(' + $pal.Glow + ',.28)' } else { 'box-shadow:0 1px 3px rgba(16,24,40,.06)' }) }
    }
    return $s
}
# Jedna kartica: naziv, logo u cosku, vrijednost (manja slova za dug broj) i opciono znacka sa udjelom (SubPct %, SubText).
# $rowSub: neka kartica u redu ima znacku - ostale dobiju prazan red iste visine (kartice u redu su iste visine).
# Vraca @{ Html = kartica za programe sa HTML-om; Inner = sadrzaj (i za VML karticu u Outlooku); Skin }.
function Get-AnaKpiCard($k, [string]$kind, [int]$idx, $en, [string]$f, [bool]$rowSub, $l) {
    $v = $(if ($k.Int) { ([decimal]$k.Value).ToString('N0', $en) } else { ([decimal]$k.Value).ToString('N2', $en) })
    $fs = $(if ($v.Length -le 9) { 24 } elseif ($v.Length -le 12) { 20 } else { 17 })
    $sk = Get-AnaSkin $kind $l ($kind -eq 'profit' -and [decimal]$k.Value -lt 0)
    $sub = ''; $badge = ''
    if ($null -ne $k.SubPct -and $k.SubText) {
        $pt = ([decimal]$k.SubPct).ToString('0.0', $en) + ' %'
        # 1.36.0: znacka je celija tabele (bgcolor), tekst pored nje posebna celija - ne spajaju se sa brojem iznad (Outlook)
        $badge = '<table role="presentation" cellpadding="0" cellspacing="0" border="0" style="border-collapse:separate"><tr>' +
                 '<td bgcolor="' + $sk.BadgeBg + '" style="background:' + $sk.BadgeBg + ';border-radius:999px;padding:1px 7px;font-size:10.5px;line-height:16px;font-weight:700;color:' + $sk.BadgeFg + ';white-space:nowrap;' + $f + '">' + $pt + '</td>' +
                 '<td style="padding-left:6px;font-size:10.5px;line-height:16px;color:' + $sk.Sub + ';white-space:nowrap;' + $f + '">' + (Format-Html ([string]$k.SubText)) + '</td></tr></table>'
        $sub = '<div style="margin-top:8px">' + $badge + '</div>'
    } elseif ($rowSub) { $sub = '<div style="margin-top:8px;font-size:10.5px;line-height:18px">&nbsp;</div>' }
    $corner = ''
    $ms = $(if ($null -ne $l.Sek) { $l.Ikona } else { '' })                  # 1.33.0: obiljezje sektora
    if ($ms -eq 'BEDZ') {
        $bc = Get-SectorImg $l.Sek $(if ($sk.Filled) { 'bf' } else { 'bw' }) $l.MarkCol
        $corner = '<td valign="top" align="right" width="34" style="width:34px;padding-left:6px">' +
                  '<img src="cid:' + $bc + '" width="28" height="28" alt="' + (Format-Html $l.Sek.Name) + '" title="' + (Format-Html $l.Sek.Name) + '" style="display:block;width:28px;height:28px;border:0;outline:none"></td>'
    } elseif ($l.Logo) {
        $cn = Get-AnaCorner $sk.Filled $sk.Pal
        $corner = '<td valign="top" align="right" width="' + $cn.W + '" style="width:' + $cn.W + 'px;padding-left:6px">' + $cn.Html + '</td>'
    }
    $ico = ''
    if ($ms -eq 'UZ_NAZIV') {
        $ico = '<img src="cid:' + (Get-SectorImg $l.Sek $(if ($sk.Filled) { 'if' } else { 'iw' }) $l.MarkCol) + '" width="15" height="15" alt="" style="display:inline-block;width:15px;height:15px;border:0;vertical-align:-3px;margin-right:5px">'
    }
    # 1.33.0: naziv u okviru od tacno dva reda (duzi se odsijece) - sve kartice u redu iste visine; dug naziv sitnijim slovima
    $lf = $(if (([string]$k.Label).Length -gt 20) { '10.5px' } else { '11.5px' })
    $inner = '<table role="presentation" cellpadding="0" cellspacing="0" border="0" width="100%"><tr>' +
             '<td valign="top" height="30" style="height:30px;font-size:' + $lf + ';font-weight:600;line-height:15px;color:' + $sk.Lbl + ';' + $f + '">' +
             '<div style="height:30px;max-height:30px;overflow:hidden">' + $ico + (Format-Html ([string]$k.Label)) + '</div></td>' +
             $corner + '</tr></table>' +
             '<div style="margin-top:8px;font-size:' + $fs + 'px;font-weight:700;line-height:30px;letter-spacing:-0.3px;color:' + $sk.Val + ';white-space:nowrap;' + $f + '">' + $v + '</div>' + $sub
    $cl = @()
    if ($l.Hover -ne 'BEZ') { $cl += 'cerk'; if ($kind -eq 'profit') { $cl += 'cerk-z' } }
    if ($l.Anim -ne 'BEZ') { $d = [Math]::Min(7, $idx); $cl += 'cerk-in'; if ($d -gt 0) { $cl += "cerk-d$d" } }
    $cls = $(if ($cl.Count -gt 0) { ' class="' + ($cl -join ' ') + '"' } else { '' })
    $pcls = ''
    if ($l.Puls -and $kind -eq 'main' -and $sk.Filled) { $pcls = ' class="cerk-p"' } elseif ($l.Puls -and $kind -eq 'profit') { $pcls = ' class="cerk-pz"' }
    $r = [string]$l.Ugao
    $css = $sk.Css
    if ($ms -eq 'VODENI') {
        # veliki providni znak sektora dolje desno (pozadina kartice; u boji preko prelaza)
        $wc = Get-SectorImg $l.Sek $(if ($sk.Filled) { 'wf' } else { 'ww' }) $l.MarkCol
        if ($sk.Filled) {
            $css += ';background-image:url(cid:' + $wc + '),linear-gradient(135deg,' + $sk.Pal.Base + ' 0%,' + $sk.Pal.Mid + ' 55%,' + $sk.Pal.Deep + ' 100%)' +
                    ';background-repeat:no-repeat,no-repeat;background-position:right -10px bottom -12px,0 0;background-size:78px 78px,100% 100%'
        } else {
            $css += ';background-image:url(cid:' + $wc + ');background-repeat:no-repeat;background-position:right -10px bottom -12px;background-size:78px 78px'
        }
    }
    $html = '<table role="presentation"' + $cls + ' cellpadding="0" cellspacing="0" border="0" width="100%" style="border-collapse:separate;border-radius:' + $r + 'px;' + $sk.Shadow + '"><tr>' +
            '<td bgcolor="' + $sk.Bg + '"' + $pcls + ' valign="top" style="' + $css + ';border-radius:' + $r + 'px;padding:12px 12px 13px 14px;' + $f + '">' + $inner + '</td></tr></table>'
    # 1.36.0: Outlook za Windows (Word, i tamni rezim) - sadrzaj kartice kao redovi tabele u celiji sa bgcolor (Get-AnaHtml): naziv,
    # broj, znacka; boje pozadine i teksta zajedno, pa ih tamni rezim mijenja zajedno (broj se vise ne gubi, brojevi se ne spajaju)
    $mcorner = $corner -replace 'padding-left:6px', 'padding-left:6px;mso-line-height-rule:exactly'
    $mso = '<table role="presentation" cellpadding="0" cellspacing="0" border="0" width="100%" style="border-collapse:collapse"><tr>' +
           '<td valign="top" height="30" style="height:30px;font-size:' + $lf + ';font-weight:bold;line-height:15px;mso-line-height-rule:exactly;color:' + $sk.Lbl + ';' + $f + '">' + $ico + (Format-Html ([string]$k.Label)) + '</td>' + $mcorner + '</tr>' +
           '<tr><td colspan="2" style="padding-top:6px;font-size:' + $fs + 'px;font-weight:bold;line-height:30px;mso-line-height-rule:exactly;color:' + $sk.Val + ';white-space:nowrap;' + $f + '">' + $v + '</td></tr>' +
           $(if ($badge) { '<tr><td colspan="2" style="padding-top:6px">' + $badge + '</td></tr>' } elseif ($rowSub) { '<tr><td colspan="2" height="24" style="height:24px;font-size:1px;line-height:1px">&nbsp;</td></tr>' } else { '' }) +
           '</table>'
    $mcss = 'background:' + $sk.Bg + ';border:1px solid ' + $sk.Stroke + $(if ($sk.Bar -and $l.Stil -eq 'MINIMAL') { ';border-left:4px solid ' + $sk.Bar } elseif ($sk.Bar -and $l.Stil -eq 'TONIRANE') { ';border-top:3px solid ' + $sk.Bar } else { '' })
    return @{ Html = $html; Inner = $inner; Skin = $sk; Mso = $mso; MsoCss = $mcss }
}
# Udio u % (za znacku kartice); $null kad nema osnove
function Get-AnaPct($part, $whole) { if ($null -eq $whole -or [decimal]$whole -eq 0) { return $null }; return [decimal][Math]::Round([double]([decimal]$part / [decimal]$whole) * 100, 1) }
# Analitika u mejlu (1.27.0; kartice 1.30.0; teme i Outlook 1.32.0): pokazatelji kao kartice (prva istaknuta; Zarada svojom bojom) i prva
# dva grafikona (bez linijskog) kao trake sa podlogom. Osnova su tabele i inline stil; animacija i hover su dodatak (<style>, klase
# cerk*). Outlook za Windows (Word) dobija iste kartice kao VML oblike (<!--[if mso]>), ostali programi HTML (<!--[if !mso]>).
# Pokazatelj sa Mail = $false je samo u prilogu. $where = gdje je Analitika u prilogu (napomena ispod; prazno = bez napomene);
# $look = Get-AnaLook (ili $true / $false = podrazumijevani izgled sa / bez animacija, kao 1.31.0).
function Get-AnaHtml($ana, [string]$where = '', $look = $null) {
    if ($null -eq $ana) { return '' }
    $l = $look
    if ($null -eq $l -or $l -is [bool]) { $l = Get-AnaLook $null; if ($look -is [bool] -and -not $look) { $l.Anim = 'BEZ'; $l.Hover = 'BEZ' } }
    $en = [Globalization.CultureInfo]::GetCultureInfo('en-US')
    $acc = $(if ($script:MailAccent) { [string]$script:MailAccent } else { '#C77C12' })
    $bar = $(if ($l.Explicit) { $l.T.Solid } else { $acc })                           # 1.32.0: izabrana tema boji i grafikone
    $chartCols = $(if ($l.Explicit) { $l.T.Chart } else { $ChartColors })
    $f = "font-family:'Segoe UI',Arial,sans-serif"
    $sb = New-Object System.Text.StringBuilder
    # 1.33.0: znak i naziv sektora desno u naslovu
    $pill = ''
    if ($null -ne $l.Sek -and $l.Ikona -ne 'BEZ') {
        $pill = '<td align="right" valign="middle" style="padding-left:10px;' + $f + '"><table role="presentation" cellpadding="0" cellspacing="0" border="0" align="right" style="border-collapse:separate"><tr>' +
                '<td bgcolor="' + $l.Sek.Light + '" style="background:' + $l.Sek.Light + ';border:1px solid ' + $l.MarkCol + ';border-radius:999px;padding:3px 12px 3px 3px;white-space:nowrap">' +
                '<img src="cid:' + (Get-SectorImg $l.Sek 'hdr' $l.MarkCol) + '" width="20" height="20" alt="" style="display:inline-block;width:20px;height:20px;border:0;vertical-align:middle">' +
                '<span style="font-size:12px;font-weight:700;line-height:20px;color:' + $l.MarkCol + ';vertical-align:middle;padding-left:7px">' + (Format-Html $l.Sek.Name) + '</span></td></tr></table></td>'
    }
    [void]$sb.Append('<table role="presentation" cellpadding="0" cellspacing="0" border="0"' + $(if ($pill) { ' width="100%"' } else { '' }) + ' style="' + $(if ($pill) { 'max-width:720px;' } else { '' }) + 'margin:24px 0 8px 0;border-collapse:collapse"><tr>' +
                     '<td width="4" bgcolor="' + $bar + '" style="width:4px;background:' + $bar + ';font-size:1px;line-height:1px">&nbsp;</td>' +
                     '<td style="padding:1px 0 1px 10px;' + $f + '"><div style="font-size:16px;font-weight:600;line-height:21px;color:#1F2328">Analitika</div>' +
                     $(if ($ana.Subtitle) { '<div style="font-size:12px;line-height:16px;color:#6B7785">' + (Format-Html ([string]$ana.Subtitle)) + '</div>' } else { '' }) +
                     '</td>' + $pill + '</tr></table>')
    $kp = @(@($ana.Kpis) | Where-Object { $null -ne $_ -and $_.Mail -ne $false -and ($l.Zarada -or -not $_.Profit) })
    if ($kp.Count -gt 0) {
        [void]$sb.Append((Get-AnaCss $l))
        $per = 4
        $cards = New-Object System.Collections.ArrayList
        $rowSubs = New-Object System.Collections.ArrayList
        for ($i = 0; $i -lt $kp.Count; $i += $per) {
            $rs = (@($kp[$i..([Math]::Min($kp.Count, $i + $per) - 1)] | Where-Object { $null -ne $_.SubPct -and $_.SubText }).Count -gt 0)
            for ($j = $i; $j -lt [Math]::Min($kp.Count, $i + $per); $j++) {
                $kind = $(if ($kp[$j].Profit) { 'profit' } elseif ($j -eq 0) { 'main' } else { 'plain' })
                [void]$cards.Add((Get-AnaKpiCard $kp[$j] $kind $j $en $f $rs $l))
                [void]$rowSubs.Add($rs)
            }
        }
        # Outlook za Windows (1.36.0): mreza celija sa bgcolor - 4 kartice po 170 px, razmak 10 px; celije u redu iste visine.
        # (do 1.35.0 VML oblici: u tamnom rezimu Outlook nije mijenjao boju oblika, a jeste boju teksta - brojevi su nestajali)
        [void]$sb.Append('<!--[if mso]><table role="presentation" cellpadding="0" cellspacing="0" border="0" width="710" style="width:710px;border-collapse:collapse">')
        for ($i = 0; $i -lt $cards.Count; $i += $per) {
            if ($i -gt 0) { [void]$sb.Append('<tr><td colspan="7" height="10" style="height:10px;font-size:1px;line-height:1px">&nbsp;</td></tr>') }
            [void]$sb.Append('<tr>')
            for ($j = $i; $j -lt $i + $per; $j++) {
                if ($j -gt $i) { [void]$sb.Append('<td width="10" style="width:10px;font-size:1px;line-height:1px">&nbsp;</td>') }
                if ($j -ge $cards.Count) { [void]$sb.Append('<td width="170" style="width:170px">&nbsp;</td>'); continue }
                [void]$sb.Append('<td width="170" valign="top" bgcolor="' + $cards[$j].Skin.Bg + '" style="width:170px;' + $cards[$j].MsoCss + ';padding:12px 12px 12px 14px;' + $f + '">' + $cards[$j].Mso + '</td>')
            }
            [void]$sb.Append('</tr>')
        }
        [void]$sb.Append('</table><![endif]--><!--[if !mso]><!-->')
        [void]$sb.Append('<table role="presentation" cellpadding="0" cellspacing="0" border="0" width="100%" style="max-width:720px;border-collapse:separate;border-spacing:0">')
        for ($i = 0; $i -lt $cards.Count; $i += $per) {
            [void]$sb.Append('<tr>')
            for ($j = $i; $j -lt $i + $per; $j++) {
                $pad = $(if ($j -lt $i + $per - 1) { 'padding:0 10px 10px 0' } else { 'padding:0 0 10px 0' })
                if ($j -ge $cards.Count) { [void]$sb.Append('<td class="cerk-col" width="25%" style="width:25%;' + $pad + '">&nbsp;</td>'); continue }
                [void]$sb.Append('<td class="cerk-col" width="25%" valign="top" style="width:25%;' + $pad + '">' + $cards[$j].Html + '</td>')
            }
            [void]$sb.Append('</tr>')
        }
        [void]$sb.Append('</table><!--<![endif]-->')
    }
    $shown = 0
    foreach ($ch in @($ana.Charts)) {
        if ($l.NoCharts -or $shown -ge 2 -or $ch.Type -eq 'line' -or @($ch.Vals).Count -eq 0) { continue }
        if ($ch.Profit -and -not $l.Zarada) { continue }
        $shown++
        $cats = @($ch.Cats); $vals = @($ch.Vals | ForEach-Object { [decimal]$_ })
        if ($ch.Type -eq 'bar') { [array]::Reverse($cats); [array]::Reverse($vals) }          # u Excelu obrnutim redom, ovdje najveci prvi
        $max = [decimal]0; $sum = [decimal]0; foreach ($v in $vals) { if ($v -gt $max) { $max = $v }; $sum += $v }
        $pct = ($ch.Type -eq 'pie' -or $ch.Type -eq 'doughnut')
        $cr = [Math]::Min(12, [Math]::Max(4, [int]$l.Ugao - 4))
        [void]$sb.Append('<table role="presentation" cellpadding="0" cellspacing="0" border="0" width="100%" style="max-width:720px;margin:8px 0 0 0;border-collapse:separate"><tr>' +
                         '<td style="background:#FFFFFF;border:1px solid #E3E7EB;border-radius:' + $cr + 'px;padding:12px 14px 10px 14px;' + $f + '">' +
                         '<div style="font-size:12.5px;font-weight:600;line-height:17px;color:#33393F;margin:0 0 8px 0">' + (Format-Html $ch.Title) + '</div>' +
                         '<table role="presentation" cellpadding="0" cellspacing="0" border="0" width="100%" style="border-collapse:collapse;font-size:12px">')
        for ($i = 0; $i -lt $vals.Count; $i++) {
            $w = $(if ($max -gt 0) { [int][Math]::Max(1, [Math]::Round([double]($vals[$i] / $max) * 100)) } else { 1 })
            $txt = $(if ($pct -and $sum -gt 0) { ([Math]::Round([double]($vals[$i] / $sum) * 100, 1)).ToString('0.0', $en) + ' %' } else { $vals[$i].ToString('N0', $en) })
            $col = $(if ($pct) { '#' + $chartCols[$i % $chartCols.Count] } elseif ($ch.Profit) { $l.P.Mid } else { $bar })      # udio: boje dijelova; zarada: boja zarade
            [void]$sb.Append('<tr><td style="padding:3px 12px 3px 0;color:#33393F;white-space:nowrap;' + $f + '">' + (Format-Html ([string]$cats[$i])) + '</td>' +
                             '<td width="55%" style="width:55%;padding:3px 10px 3px 0"><table role="presentation" cellpadding="0" cellspacing="0" border="0" width="100%"><tr>' +
                             '<td bgcolor="#EEF1F4" style="background:#EEF1F4;border-radius:4px;font-size:1px;line-height:1px">' +
                             '<table role="presentation" cellpadding="0" cellspacing="0" border="0" width="' + $w + '%" style="width:' + $w + '%"><tr>' +
                             '<td height="9" bgcolor="' + $col + '" style="height:9px;background:' + $col + ';border-radius:4px;font-size:1px;line-height:1px">&nbsp;</td></tr></table>' +
                             '</td></tr></table></td>' +
                             '<td style="padding:3px 0;text-align:right;white-space:nowrap;color:#1F2328;font-weight:600;' + $f + '">' + $txt + '</td></tr>')
        }
        [void]$sb.Append('</table></td></tr></table>')
    }
    if ($where) { [void]$sb.Append('<p style="margin:8px 0 0 0;' + $f + ';color:#8A949E;font-size:11px">Svi pokazatelji i grafikoni su u prilogu (' + (Format-Html $where) + ').</p>') }
    return $sb.ToString()
}
# ---------- 1.32.0 (Cer IT 3.66.0): ukupna zarada (RUC) i marza ----------
# Nabavna vrijednost = kolicina x nabavna (zalihe) cijena sa stavke (tHE_MoveItem.anStockPrice, kao Pantheonovi pregledi RVC);
# RUC = prodaja bez PDV - nabavna vrijednost; marza % = RUC / prodaja bez PDV; RUC na nabavnu % = RUC / nabavna vrijednost.
# RUC = prodaja bez PDV - nabavna vrijednost; Marza % = RUC / prodaja bez PDV x 100; RUC na nabavnu = RUC / nabavna x 100.
# 1.36.0: nabavna suprotnog znaka od prodaje (npr. prodaja +, nabavna -) nije moguca - procenti se tada ne prikazuju (Sumnja),
# a u mejlu pise da nabavna vrijednost iz Pantheona nije pouzdana (umjesto besmislenih npr. 299.763 % marze).
function Get-ProfitInfo($bez, $nab) {
    $b = [decimal]$bez; $n = [decimal]$nab; $r = $b - $n
    $sumnja = (($b -gt 0 -and $n -lt 0) -or ($b -lt 0 -and $n -gt 0))
    return @{ Bez = $b; Nab = $n; Ruc = $r; Sumnja = $sumnja
              Marza = $(if ($b -ne 0 -and -not $sumnja) { [decimal][Math]::Round($r / $b * 100, 2) } else { $null })
              NaNab = $(if ($n -ne 0 -and -not $sumnja) { [decimal][Math]::Round($r / $n * 100, 2) } else { $null }) }
}
# 1.35.0: napomena kad stavke imaju neispravnu nabavnu cijenu ($sqlNabApply: za njih je zarada 0) - samo uz prikaz zarade
function Get-NabNote($tot, [bool]$zarada) {
    if ($null -eq $tot) { return '' }
    $t = ''
    # 1.36.0: stavke sa ocigledno pokvarenom kolicinom / iznosom (racunaju se kao 0) - vazi i bez zarade
    if ($tot.Table.Columns.Contains('ValLosih')) {
        $v = 0; try { $v = [int]$tot['ValLosih'] } catch { }
        if ($v -gt 0) { $t += " $v $(if ($v % 10 -eq 1 -and $v % 100 -ne 11) { 'stavka ima' } else { 'stavki ima' }) neispravnu količinu ili iznos u Pantheonu (preko 100 milijardi) - računate su kao 0." }
    }
    if (-not $zarada -or -not $tot.Table.Columns.Contains('NabLosih')) { return $t }
    $n = 0; try { $n = [int]$tot['NabLosih'] } catch { }
    if ($n -le 0) { return $t }
    return $t + " Zarada: $n $(if ($n % 10 -eq 1 -and $n % 100 -ne 11) { 'stavka ima' } else { 'stavki ima' }) neispravnu nabavnu cijenu u Pantheonu (npr. prevelika prosječna cijena zaliha) - za njih zarada nije računata (0)."
}
# Istaknut iznos zarade u tekstu mejla (ispod osnovnih brojeva): boja zarade iz teme (zelena / zlatna), gubitak crveno.
# Obicna tabela sa podlogom i lijevom linijom - isto izgleda i u Outlooku za Windows.
function Get-ProfitMailHtml($pi, $l) {
    if ($null -eq $pi) { return '' }
    $en = [Globalization.CultureInfo]::GetCultureInfo('en-US')
    $loss = ($pi.Ruc -lt 0)
    $z = $(if ($loss) { $AnaProfit['GUBITAK'] } elseif ($null -ne $l) { $l.P } else { $AnaProfit['ZARADA'] })
    $f = "font-family:'Segoe UI',Arial,sans-serif"
    $pill = ''
    if ($null -ne $pi.Marza) {
        # 1.36.0: znacka marze u svojoj celiji pored iznosa (ne span sa pozadinom - Outlook / tamni rezim)
        $pill = '<td valign="middle" style="padding-left:10px"><table role="presentation" cellpadding="0" cellspacing="0" border="0" style="border-collapse:separate"><tr>' +
                '<td bgcolor="#FFFFFF" style="background:#FFFFFF;border:1px solid ' + $z.Line + ';border-radius:999px;padding:1px 9px;color:' + $z.Dark + ';font-size:12px;font-weight:bold;line-height:18px;white-space:nowrap;' + $f + '">' +
                ([decimal]$pi.Marza).ToString('0.0', $en) + ' % marža</td></tr></table></td>'
    }
    $det = 'Prodaja bez PDV ' + $pi.Bez.ToString('N2', $en) + '&nbsp; − &nbsp;nabavna vrijednost ' + $pi.Nab.ToString('N2', $en)
    if ($null -ne $pi.NaNab) { $det += '&nbsp; · &nbsp;RUC na nabavnu ' + ([decimal]$pi.NaNab).ToString('0.0', $en) + ' %' }
    if ($pi.Sumnja) { $det += '<br/><b>Nabavna vrijednost iz Pantheona nije pouzdana</b> (suprotnog znaka od prodaje) - zarada i marža nisu tačne; provjeri nabavne cijene (READ_-_Neispravne_nabavne_cijene.sql).' }
    return '<table role="presentation" cellpadding="0" cellspacing="0" border="0" style="margin:14px 0 4px 0;border-collapse:separate"><tr>' +
           '<td width="4" bgcolor="' + $z.Mid + '" style="width:4px;background:' + $z.Mid + ';border-radius:4px 0 0 4px;font-size:1px;line-height:1px">&nbsp;</td>' +
           '<td bgcolor="' + $z.Light + '" style="background:' + $z.Light + ';border:1px solid ' + $z.Line + ';border-left:0;border-radius:0 10px 10px 0;padding:10px 18px 11px 14px;' + $f + '">' +
           '<div style="font-size:11px;font-weight:700;letter-spacing:.6px;line-height:15px;color:' + $z.Dark + '">' + $(if ($loss) { 'UKUPAN GUBITAK (RUC)' } else { 'UKUPNA ZARADA (RUC)' }) + '</div>' +
           '<table role="presentation" cellpadding="0" cellspacing="0" border="0" style="margin-top:2px;border-collapse:collapse"><tr>' +
           '<td style="font-size:22px;font-weight:bold;line-height:30px;mso-line-height-rule:exactly;color:' + $z.Text + ';white-space:nowrap;' + $f + '">' + $pi.Ruc.ToString('N2', $en) + '</td>' + $pill + '</tr></table>' +
           '<div style="font-size:11.5px;line-height:16px;color:#5B6B63">' + $det + '</div>' +
           '</td></tr></table>'
}
# Zarada za prilog: PDF - traka ispod naslova (CerPdfOpt.Strip), Excel - istaknuti redovi ispod tabele ($extra.Foot)
function Get-ProfitFoot($pi) {
    if ($null -eq $pi) { return $null }
    $f = New-Object System.Collections.ArrayList
    [void]$f.Add(@{ Label = 'Prodaja bez PDV'; Value = $pi.Bez; Kind = 'num' })
    [void]$f.Add(@{ Label = 'Nabavna vrijednost'; Value = $pi.Nab; Kind = 'num' })
    [void]$f.Add(@{ Label = $(if ($pi.Ruc -lt 0) { 'Gubitak (RUC)' } else { 'Zarada (RUC)' }); Value = $pi.Ruc; Kind = 'num'; Big = $true })
    if ($null -ne $pi.Marza) { [void]$f.Add(@{ Label = 'Marža % (od prodaje bez PDV)'; Value = [decimal]$pi.Marza; Kind = 'pct' }) }
    if ($null -ne $pi.NaNab) { [void]$f.Add(@{ Label = 'RUC na nabavnu %'; Value = [decimal]$pi.NaNab; Kind = 'pct' }) }
    return , $f.ToArray()
}
# Prvi blok sumarne tabele u mejlu (prvih 10 redova: naziv, vrijednost, udio)
function Get-SummaryHtml($blocks, [bool]$xlsx = $true) {
    if ($null -eq $blocks -or @($blocks).Count -eq 0) { return '' }
    $en = [Globalization.CultureInfo]::GetCultureInfo('en-US')
    $b = @($blocks)[0]
    $vi = @($b.Kinds).Count - 2                                     # predzadnja kolona = vrijednost (Sa PDV / Vrijednost zalihe)
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append('<p style="margin:16px 0 4px 0;color:#666;font-size:12px">' + (Format-Html $b.Title) + ' (' + (Format-Html $b.Headers[$vi]) + ', udio):</p><table style="border-collapse:collapse;font-size:13px">')
    foreach ($r in @($b.Rows | Select-Object -First 10)) {
        [void]$sb.Append('<tr><td style="padding:2px 14px 2px 0">' + (Format-Html ([string]$r[0])) + '</td><td style="padding:2px 14px 2px 0;text-align:right">' +
                         ([decimal]$r[$vi]).ToString($(if ($b.Kinds[$vi] -eq 'int') { 'N0' } else { 'N2' }), $en) + '</td><td style="padding:2px 0;text-align:right;color:#666">' + ([decimal]$r[$vi + 1]).ToString('0.00', $en) + ' %</td></tr>')
    }
    if (@($b.Rows).Count -gt 10) { [void]$sb.Append('<tr><td style="padding:2px 0;color:#888" colspan="3">... ukupno ' + @($b.Rows).Count + ' redova' + $(if ($xlsx) { ' - sve na listu Sumarno u Excelu' } else { '' }) + '</td></tr>') }
    [void]$sb.Append('</table>')
    return $sb.ToString()
}
# =====================================================================
#  1.27.0: PRILOG PDF, EXCEL ILI OBA za sve tipove (Cer IT 3.60.0; kao Prati artikal)
# =====================================================================
# acParametri.format = PDF / XLSX / OBA (bez = Excel, kao do sada), acParametri.orijentacija = USPRAVNO (bez = polozena strana).
# PDF je ista tabela kao glavni list Excela (grupe kao trake u boji, redovi zbira podebljani, slika artikla); listovi Analitika i
# Sumarno su samo u Excelu (pokazatelji i prvih 10 redova sumarne tabele su i u mejlu). Isti generator PDF-a kao Prati artikal
# (Write-CerPdf, bez stampaca; od 1.28.0 u C#).
$TypeAccent = @{ 'ZALIHE' = '#C77C12'; 'PRATI' = '#0F7B8A'; 'PROD_OBJEKAT' = '#1D9E75'; 'PROD_KORISNIK' = '#7F77DD'; 'PROD_KUPAC' = '#378ADD'
                 'OBRACUN' = '#C2185B'; 'PROD_ARTIKAL' = '#D85A30'; 'SQL' = '#5B6B7F' }
$script:TypeColors = @{}
# =====================================================================
#  1.46.0: MEJL BEZ PRILOGA I STILOVI TABELE U MEJLU (Cer IT 4.14.0)
# =====================================================================
# acParametri.prilog = false: nema fajla uz mejl, tabela je u tekstu mejla. acParametri.mejlTabela = { stil, redova }:
# KLASICNA (bez), LINIJE, ZEBRA, MREZA, TAMNO, ZBIJENA; samo po gradovima i REDOVI (grad = red, udio) i KARTICE (kartica po gradu).
# 1.47.1: Outlook u tamnoj temi obrne svjetlinu boja, pa je sasvim svijetla nijansa skoro ista kao pozadina prozora (kao da je providna).
# Udio bijele u nijansi grada: redovi i UKUPNO - dovoljno jako da i obrnuta boja bude puna, a crn tekst citljiv u svijetloj temi
$MailTint = 0.78; $MailSumTint = 0.55
# 1.48.1: Outlook za Windows (Word) margin-top tabele doda iznad teksta u SVAKOJ celiji, a uz visinu reda koja nije cio broj piksela
# ostavi bijelu liniju izmedju teksta i donjeg razmaka celije. Zato: razmak je iznad tabele (MailGap), a visina reda i razmaci su
# tacni i djeljivi sa 4 (cio broj i na ekranu uvecanom na 125 / 150 %).
$MailGap = '<div style="font-size:12px;line-height:12px;mso-line-height-rule:exactly">&nbsp;</div>'
$MailLh = ';line-height:20px;mso-line-height-rule:exactly'
$MailTblKinds = @('KLASICNA', 'LINIJE', 'ZEBRA', 'MREZA', 'TAMNO', 'ZBIJENA', 'REDOVI', 'KARTICE')
function Test-NoAttach($prm) { return ($null -ne $prm -and $null -ne $prm.Raw -and $null -ne $prm.Raw.prilog -and @('0', 'false', 'ne') -contains ([string]$prm.Raw.prilog).ToLowerInvariant()) }
function Get-MailTbl($prm) {
    $m = $(if ($null -ne $prm -and $null -ne $prm.Raw) { $prm.Raw.mejlTabela } else { $null })
    $k = ([string]$m.stil).Trim().ToUpperInvariant(); if ($MailTblKinds -notcontains $k) { $k = 'KLASICNA' }
    $n = 0; [void][int]::TryParse([string]$m.redova, [ref]$n)
    return @{ Stil = $k; Max = $(if ($n -gt 0) { [Math]::Max(10, [Math]::Min(500, $n)) } else { 100 }); Set = ($n -gt 0); NoAtt = (Test-NoAttach $prm) }
}
# $cols: @{ Head; Align = L/R/C; Hex }, $rows: @{ Cells; Sum } | @{ Band; Color } | @{ More = tekst }. Samo inline stilovi i bgcolor (Outlook).
function New-MailTblHtml($cols, $rows, [string]$stil) {
    $n = @($cols).Count
    $acc = [string]$script:MailAccent; $hbg = ''; $hfg = '#FFFFFF'
    if ($null -ne $TblLook) { $acc = [string]$TblLook.Base; if ($TblLook.HeadBg) { $hbg = [string]$TblLook.HeadBg; $hfg = [string]$TblLook.HeadFg } }
    $anyHex = (@($cols | Where-Object { $_.Hex }).Count -gt 0)
    $o = @{ Pad = '8px 9px'; Font = 13; Line = 'border:1px solid #D9D9D9'; HBg = $(if ($hbg) { $hbg } elseif ($anyHex) { '#334155' } else { '#E4E4E4' }); HFg = $(if ($hbg) { $hfg } elseif ($anyHex) { '#FFFFFF' } else { '#222222' }); Zebra = ''; SBg = '#CBD5E1'; SFg = '#222222'; Tint = $MailTint; STint = $MailSumTint; SLine = '' }
    switch ($stil) {
        'LINIJE'  { $o.Line = 'border-bottom:1px solid #E5E7EB'; $o.HBg = ''; $o.HFg = Get-TblMix $acc '#000000' 0.35; $o.SBg = ''; $o.Tint = 0; $o.STint = 0; $o.SLine = ';border-top:2px solid ' + $acc; $o.Pad = '8px 10px' }
        'ZEBRA'   { $o.Line = ''; $o.HBg = $(if ($hbg) { $hbg } else { $acc }); $o.HFg = $(if ($hbg) { $hfg } else { '#FFFFFF' }); $o.Zebra = Get-TblMix $acc '#FFFFFF' 0.84; $o.SBg = Get-TblMix $acc '#FFFFFF' $MailSumTint; $o.Tint = 0; $o.Pad = '8px 10px' }
        'MREZA'   { $o.Line = 'border:1px solid #94A3B8'; $o.HBg = Get-TblMix $acc '#FFFFFF' $MailTint; $o.HFg = Get-TblMix $acc '#000000' 0.45; $o.SBg = '#CBD5E1'; $o.Tint = 0; $o.SLine = ';border-top:3px double #475569' }
        'TAMNO'   { $o.Line = 'border-bottom:1px solid #E2E8F0'; $o.HBg = '#1F2937'; $o.HFg = '#FFFFFF'; $o.SBg = '#1F2937'; $o.SFg = '#FFFFFF'; $o.Tint = 0; $o.STint = 0; $o.Pad = '8px 10px' }
        'ZBIJENA' { $o.Line = 'border-bottom:1px solid #E5E7EB'; $o.Pad = '0 6px'; $o.Font = 11; $o.Zebra = '#E8EDF3'; $o.Tint = 0 }
    }
    $al = @($cols | ForEach-Object { if ($_.Align -eq 'R') { 'right' } elseif ($_.Align -eq 'C') { 'center' } else { 'left' } })
    $base = 'padding:' + $o.Pad + $MailLh + $(if ($o.Line) { ';' + $o.Line })
    $st = New-Object 'string[]' $n; $ss = New-Object 'string[]' $n; $tb = New-Object 'string[]' $n; $ts = New-Object 'string[]' $n
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append("$MailGap<div style=""overflow-x:auto""><table cellspacing=""0"" cellpadding=""0"" style=""border-collapse:collapse;font-size:$($o.Font)px""><tr>")
    for ($c = 0; $c -lt $n; $c++) {
        $x = [string]$cols[$c].Hex; $bg = $o.HBg; $fg = $o.HFg; $ex = ''
        if ($x) {
            switch ($stil) {
                'LINIJE' { $fg = $x; $ex = ";border-bottom:3px solid $x" }
                'MREZA'  { $bg = Get-TblMix $x '#FFFFFF' $MailTint; $fg = Get-TblMix $x '#000000' 0.35 }
                'TAMNO'  { $ex = ";border-top:4px solid $x" }
                default  { $bg = $x; $fg = '#FFFFFF' }
            }
        } elseif ($stil -eq 'LINIJE') { $ex = ";border-bottom:3px solid $acc" } elseif ($stil -eq 'TAMNO' -and $anyHex) { $ex = ';border-top:4px solid #1F2937' }
        $nw = $(if ($cols[$c].Wrap) { '' } else { ';white-space:nowrap' })
        $b1 = ''; $b2 = ''; if ($bg) { $b1 = ' bgcolor="' + $bg + '"'; $b2 = ';background:' + $bg }
        [void]$sb.Append('<th' + $b1 + ' style="' + $base + $b2 + ';color:' + $fg + ';text-align:' + $al[$c] + $ex + ';white-space:nowrap">' + (Format-Html ([string]$cols[$c].Head)) + '</th>')
        $tb[$c] = $(if ($x -and $o.Tint) { Get-TblMix $x '#FFFFFF' $o.Tint } else { '' })
        $ts[$c] = $(if ($x -and $o.STint) { Get-TblMix $x '#FFFFFF' $o.STint } else { $o.SBg })
        $st[$c] = "$base;text-align:$($al[$c])$nw"
        $ss[$c] = "$base;text-align:$($al[$c]);white-space:nowrap;font-weight:bold;color:$($o.SFg)$($o.SLine)"
    }
    [void]$sb.Append('</tr>')
    $i = 0
    foreach ($r in $rows) {
        if ($null -ne $r.More) { [void]$sb.Append("<tr><td colspan=""$n"" style=""$base;color:#888"">$(Format-Html ([string]$r.More))</td></tr>"); continue }
        if ($null -ne $r.Band) {
            $x = $(if ($r.Color) { [string]$r.Color } else { $acc }); $i = 0
            $bs = $(switch ($stil) { 'LINIJE' { "color:$x;border-bottom:2px solid $x;padding-top:14px" } 'MREZA' { $q = Get-TblMix $x '#FFFFFF' 0.82; "background:$q;color:$(Get-TblMix $x '#000000' 0.35)" } default { "background:$x;color:#FFFFFF" } })
            $bb = $(if ($bs -match '^background:(#[0-9A-Fa-f]{6})') { ' bgcolor="' + $Matches[1] + '"' } else { '' })
            [void]$sb.Append("<tr><td colspan=""$n""$bb style=""$base;$bs;font-weight:bold"">$(Format-Html ([string]$r.Band))</td></tr>"); continue
        }
        [void]$sb.Append('<tr>')
        for ($c = 0; $c -lt $n; $c++) {
            if ($r.Sum) { $bg = $ts[$c]; $q = $ss[$c] } else { $bg = $(if ($o.Zebra -and ($i % 2)) { $o.Zebra } else { $tb[$c] }); $q = $st[$c]; if ($cols[$c].Bold) { $q += ';font-weight:bold' } }
            if ($null -ne $r.Colors -and $r.Colors[$c]) { $q += ";color:$($r.Colors[$c])" }
            [void]$sb.Append('<td'); if ($bg) { [void]$sb.Append(' bgcolor="' + $bg + '"') }
            [void]$sb.Append(' style="' + $q); if ($bg) { [void]$sb.Append(";background:$bg") }
            [void]$sb.Append('">').Append((Format-Html ([string]$r.Cells[$c]))).Append('</td>')
        }
        [void]$sb.Append('</tr>'); $i++
    }
    [void]$sb.Append('</table></div>')
    return $sb.ToString()
}
function Test-MailSumRow($r) { foreach ($v in @($r)) { if ($v -is [string] -and $v.Trim() -match '^UKUPNO\b') { return $true } }; return $false }
# tabela priloga kao tabela u mejlu: prvih Max redova, zadnji redovi UKUPNO uvijek; slike se izostavljaju. $en: brojevi 1,234.56 kao ostatak mejla
function Get-MailTableHtml([string[]]$heads, $rows, $layout, $prm, [string[]]$colHex, [bool]$en = $true) {
    $mt = Get-MailTbl $prm; $max = $mt.Max
    if ($en) { $WatchCul = [Globalization.CultureInfo]::GetCultureInfo('en-US') }             # vazi i u ConvertTo-PdfCellText
    $gr = $(if ($null -ne $layout -and @($layout.Groups).Count -gt 0) { @($layout.Groups) } else { @(@{ Rows = $rows }) })
    $isG = ($null -ne $layout -and @($layout.Groups).Count -gt 0)
    $total = 0; $left = $max; $ng = New-Object System.Collections.ArrayList; $last = $null
    foreach ($g in $gr) {
        $gn = $g.Rows.Count; $total += $gn; if ($gn) { $last = $g.Rows }
        if ($left -le 0 -or $gn -eq 0) { continue }
        $tk = [Math]::Min($left, $gn); $left -= $tk
        $part = New-Object System.Collections.ArrayList; for ($q = 0; $q -lt $tk; $q++) { [void]$part.Add($g.Rows[$q]) }
        [void]$ng.Add(@{ Key = $g.Key; Title = $g.Title; Hex = $g.Hex; Rows = $part })
    }
    if ($total -eq 0) { return '' }
    $tail = New-Object System.Collections.ArrayList
    if ($total -gt $max) { for ($q = $last.Count - 1; $q -ge [Math]::Max(0, $last.Count - 3); $q--) { if (Test-MailSumRow $last[$q]) { $tail.Insert(0, $last[$q]) } else { break } } }
    $rest = $total - $max - $tail.Count
    # jedan prolaz: iste decimale u svim redovima, i u redu UKUPNO
    if ($tail.Count) { if ($isG) { [void]$ng.Add(@{ Title = [string][char]1; Rows = $tail }) } else { foreach ($x in $tail) { [void]$ng[0].Rows.Add($x) } } }
    $pd = ConvertTo-PdfData $heads $ng[0].Rows $(if ($isG) { @{ Groups = $ng } } else { $null }) $null
    $keep = @(for ($c = 0; $c -lt $pd.Cols.Count; $c++) { if (-not $pd.Cols[$c].Pic) { $c } })
    $cols = @(foreach ($c in $keep) { @{ Head = $pd.Cols[$c].Head; Align = $pd.Cols[$c].Align; Wrap = $pd.Cols[$c].Wrap; Hex = $(if ($null -ne $colHex -and $c -lt $colHex.Count -and [string]$colHex[$c] -match '^#') { $colHex[$c] } else { '' }) } })
    $list = New-Object System.Collections.ArrayList; $moreAt = $(if ($rest -gt 0) { "... još $($rest.ToString('N0', [Globalization.CultureInfo]::GetCultureInfo('en-US'))) redova (u mejlu je prvih $max)" } else { '' })
    foreach ($r in $pd.Rows) {
        if ($null -ne $r.Band) { if ([string]$r.Band -eq [string][char]1) { if ($moreAt) { [void]$list.Add(@{ More = $moreAt }); $moreAt = '' } } else { [void]$list.Add(@{ Band = $r.Band; Color = $r.Color }) }; continue }
        [void]$list.Add(@{ Cells = @(foreach ($c in $keep) { $r.Cells[$c] }); Sum = ($null -ne $r.Bold); Colors = $(if ($null -ne $r.Colors) { @(foreach ($c in $keep) { $r.Colors[$c] }) } else { $null }) })
    }
    if ($moreAt) { $list.Insert([Math]::Max(0, $list.Count - $(if ($isG) { 0 } else { $tail.Count })), @{ More = $moreAt }) }
    return New-MailTblHtml $cols $list $(if (@('REDOVI', 'KARTICE') -contains $mt.Stil) { 'KLASICNA' } else { $mt.Stil })
}
function Get-OutFormat($prm) {
    $f = 'XLSX'; $land = $true
    $p = $(if ($null -ne $prm) { $prm.Raw } else { $null })
    if ($null -ne $p) {
        if (@('PDF', 'XLSX', 'OBA') -contains [string]$p.format) { $f = [string]$p.format }
        if ([string]$p.orijentacija -eq 'USPRAVNO') { $land = $false }
    }
    return @{ Format = $f; Landscape = $land }
}
# Vrijednost celije za PDF (tekst); $dec = broj decimala kolone
function ConvertTo-PdfCellText($v, [int]$dec) {
    if ($null -eq $v -or $v -is [DBNull]) { return '' }
    if ($v -is [CerAkcPrice]) { return $v.New.ToString('N' + $dec, $WatchCul) }
    if ($v -is [datetime]) { if ($v.TimeOfDay.TotalSeconds -gt 0) { return $v.ToString('dd.MM.yyyy HH:mm') } return $v.ToString('dd.MM.yyyy') }
    if ($v -is [bool]) { if ($v) { return 'DA' } return 'NE' }
    if ($v -is [byte] -or $v -is [int16] -or $v -is [int] -or $v -is [long]) { return ([long]$v).ToString('N0', $WatchCul) }
    if ($v -is [decimal] -or $v -is [double] -or $v -is [single]) { return ([decimal]$v).ToString('N' + $dec, $WatchCul) }
    return ([string]$v).Trim()
}
# Excel tabela (zaglavlja, redovi, layout sa grupama, slike) -> kolone i redovi za Write-CerPdf
function ConvertTo-PdfData([string[]]$heads, $rows, $layout, $pics) {
    $picMark = [string][char]1 + 'IMG:'
    $n = $heads.Count
    $src = New-Object System.Collections.ArrayList                          # @{ Band; Color } ili @{ Vals }
    if ($null -ne $layout -and @($layout.Groups).Count -gt 0) {
        $gi = 0
        foreach ($g in $layout.Groups) {
            $bc = $(if ($g.Hex) { [string]$g.Hex } elseif ($null -ne $TblLook -and $TblLook.Grupe) { [string]$TblLook.Base } else { '#' + $ChartColors[$gi % $ChartColors.Count] })      # 1.40.0: tema i za grupe
            [void]$src.Add(@{ Band = $(if ($g.Title) { [string]$g.Title } else { [string]$g.Key }); Color = $bc })
            foreach ($x in $g.Rows) { [void]$src.Add(@{ Vals = $x }) }
            $gi++
        }
    } else { foreach ($x in $rows) { [void]$src.Add(@{ Vals = $x }) } }
    # vrsta kolone: broj (desno, decimale), slika, tekst (dug tekst se lomi)
    $num = New-Object 'int[]' $n; $txt = New-Object 'int[]' $n; $pic = New-Object 'bool[]' $n; $dec = New-Object 'int[]' $n; $len = New-Object 'int[]' $n; $isDec = New-Object 'bool[]' $n
    $cnt = 0
    foreach ($e in $src) {
        if ($null -ne $e.Band) { continue }
        $vals = @($e.Vals)
        for ($c = 0; $c -lt [Math]::Min($n, $vals.Count); $c++) {
            $v = $vals[$c]
            if ($null -eq $v -or $v -is [DBNull]) { continue }
            if ($v -is [string]) {
                if ($v.StartsWith($picMark)) { $pic[$c] = $true; continue }
                if ($v.Trim()) { $txt[$c]++; $len[$c] = [Math]::Max($len[$c], $v.Trim().Length) }
                continue
            }
            if ($v -is [CerAkcPrice] -or $v -is [decimal] -or $v -is [double] -or $v -is [single]) {
                $num[$c]++; $isDec[$c] = $true
                $d = [decimal]$v; $k = 0
                while ($k -lt 4 -and $d -ne [Math]::Truncate($d)) { $d *= 10; $k++ }
                $dec[$c] = [Math]::Max($dec[$c], $k)
            } elseif ($v -is [byte] -or $v -is [int16] -or $v -is [int] -or $v -is [long]) { $num[$c]++ }
            else { $txt[$c]++; $len[$c] = [Math]::Max($len[$c], ([string]$v).Length) }
        }
        if (++$cnt -gt 3000) { break }
    }
    $cols = @(for ($c = 0; $c -lt $n; $c++) {
        $h = [string]$heads[$c]
        $qty = ($h -match '(?i)koli[cč]in|zalih|kol\.')
        if ($isDec[$c]) { $dec[$c] = $(if ($qty) { [Math]::Min(3, $dec[$c]) } else { [Math]::Max(2, [Math]::Min(4, $dec[$c])) }) }
        $isNum = ($num[$c] -gt 0 -and $num[$c] -ge $txt[$c])
        @{ Head = $h; Pic = $pic[$c]; Wrap = (-not $isNum -and -not $pic[$c] -and $len[$c] -gt 22); Align = $(if ($pic[$c]) { 'C' } elseif ($isNum) { 'R' } else { 'L' }) }
    })
    $out = New-Object System.Collections.ArrayList
    foreach ($e in $src) {
        if ($null -ne $e.Band) { [void]$out.Add(@{ Band = $e.Band; Color = $e.Color }); continue }
        $vals = @($e.Vals)
        $cells = New-Object 'string[]' $n
        $empty = $true; $sumRow = $false; $akc = $null
        for ($c = 0; $c -lt $n; $c++) {
            $v = $(if ($c -lt $vals.Count) { $vals[$c] } else { $null })
            if ($v -is [string] -and $v.StartsWith($picMark)) { $cells[$c] = $v.Substring($picMark.Length); continue }
            $cells[$c] = ConvertTo-PdfCellText $v $dec[$c]
            if ($cells[$c]) { $empty = $false }
            if ($v -is [string] -and $v.Trim() -match '^(UKUPNO|Ukupno)\b') { $sumRow = $true }
            if ($v -is [CerAkcPrice]) { if ($null -eq $akc) { $akc = New-Object 'string[]' $n }; $akc[$c] = '#C62828' }
        }
        if ($empty) { continue }                                              # prazan red (razmak izmedju grupa u Excelu)
        # naslov grupe u tabeli (samo prva celija, npr. "Vrsta dokumenta: 3000 - ..."): traka
        $only0 = $true; for ($c = 1; $c -lt $n; $c++) { if ($cells[$c]) { $only0 = $false; break } }
        if ($only0 -and $n -gt 2 -and $cells[0].Contains(':') -and -not $sumRow) { [void]$out.Add(@{ Band = $cells[0]; Color = $script:MailAccent }); continue }
        $row = @{ Cells = $cells }
        if ($sumRow) { $row.Bold = New-Object 'bool[]' $n; for ($c = 0; $c -lt $n; $c++) { $row.Bold[$c] = $true } }
        if ($null -ne $akc) { $row.Colors = $akc }
        [void]$out.Add($row)
    }
    return @{ Cols = $cols; Rows = $out }
}
# Prilozi izvjestaja po formatu pravila. $file = putanja .xlsx (PDF: ista, .pdf). $pdfo = @{ Title; Sub } (PDF).
# Vraca @{ Main; More; Files; Xlsx (u prilogu je Excel); Note (napomena za mejl); Kinds (PDF / Excel / PDF i Excel) }
function Write-ReportOut([string]$file, [string]$sheet, [string[]]$heads, $rows, $layout, $extra, $pics, $prm, $pdfo) {
    $of = Get-OutFormat $prm
    if (Test-NoAttach $prm) {                                                            # 1.46.0: samo mejl
        $body = $(if ($sheet -eq 'Po gradovima') { '' } else { Get-MailTableHtml $heads $rows $layout $prm $(if ($null -ne $extra) { $extra.ColHex } else { $null }) })
        return @{ Main = ''; More = @(); Files = @(); Xlsx = $false; Note = ''; Kinds = 'bez priloga'; Format = 'BEZ'; NoAtt = $true; Body = $body; Gdje = 'ispod je' }
    }
    # 1.31.0: analitika se racuna i za kartice u mejlu; u prilogu (list Excela, prva strana PDF-a) samo kad je izabrana
    $anaOn = ($null -ne $extra -and $null -ne $extra.Analytics -and ($null -eq $prm -or $prm.Analitika))
    if ($null -ne $extra -and $null -ne $extra.Analytics -and -not $anaOn) { $extra = @{ Summary = $extra.Summary; Analytics = $null; Profit = $extra.Profit; More = $extra.More; Pal = $extra.Pal; ColHex = $extra.ColHex } }
    # 1.32.0: zarada (RUC) u prilogu - Excel: istaknuti redovi ispod tabele, PDF: traka ispod naslova; izgled kartica za PDF Analitiku
    $look = Get-AnaLook $prm
    if ($null -ne $extra -and $null -ne $extra.Profit) { $extra.Foot = Get-ProfitFoot $extra.Profit }
    if ($null -ne $look.Sek) {                                                          # 1.33.0: znak sektora u Excelu
        if ($null -eq $extra) { $extra = @{ Summary = $null; Analytics = $null } }
        $extra.Mark = @{ Png = [CerIcon]::Png($look.Sek.Path, 48, '#FFFFFF', 1.0, 2.0, $look.MarkCol, 1.0, 0.58); Color = ('FF' + $look.MarkCol.TrimStart('#').ToUpperInvariant()); Name = $look.Sek.Name }
    }
    $files = New-Object System.Collections.ArrayList
    $note = ''
    $nRows = $(if ($null -ne $layout -and @($layout.Groups).Count -gt 0) { $nn = 0; foreach ($g in $layout.Groups) { $nn += @($g.Rows).Count }; $nn } else { @($rows).Count })
    if ($of.Format -ne 'PDF') {
        Set-ReqPhase "pravim Excel ($nRows redova)"
        Write-Xlsx $file $sheet $heads $rows $layout $extra $pics
        if ($null -ne $pics -and (Get-Item -LiteralPath $file).Length -gt 18MB) {
            # prilog sa slikama bi bio prevelik za mejl: isti Excel bez slika (kolona ostaje prazna) + napomena u mejlu
            $mb = [Math]::Round((Get-Item -LiteralPath $file).Length / 1MB, 1)
            Write-Xlsx $file $sheet $heads $rows $layout $extra $null
            $note += " Slike artikala nisu u Excelu: sa slikama bi prilog imao $mb MB (najviše 18 MB) - izaberi manju veličinu slike ili suzi izvještaj."
            Write-FileLog "Slike artikala ($sheet): Excel $mb MB - poslat bez slika."
        }
        [void]$files.Add($file)
    }
    if ($of.Format -ne 'XLSX') {
        $pf = [IO.Path]::ChangeExtension($file, '.pdf')
        Set-ReqPhase "pravim PDF ($nRows redova)"
        $swp = [Diagnostics.Stopwatch]::StartNew()
        $pd = ConvertTo-PdfData $heads $rows $layout $pics
        $px = $(if ($null -ne $pics -and [int]$pics.Px -gt 0) { [int]$pics.Px } else { 40 })
        $po = @{ Title = [string]$pdfo.Title; Sub = [string]$pdfo.Sub; Firm = $(if ($null -ne $script:SetRow) { Get-Str $script:SetRow['acPosiljalacNaziv'] } else { '' })
                 Right = "Napravljeno $((Get-Date).ToString('dd.MM.yyyy HH:mm'))"; Footer = "Cer IT  ·  $DocOrg  ·  $([string]$pdfo.Title)"
                 Landscape = $of.Landscape; Font = $(if ($of.Landscape) { 7.5 } else { 7 }); PicPt = [Math]::Max(24, [Math]::Min(72, [Math]::Round($px * 0.75, 1)))
                 Pics = $(if ($null -ne $pics) { $pics.Data } else { $null }); Accent = $script:MailAccent
                 Ana = $(if ($anaOn) { $extra.Analytics } else { $null }); Look = $look
                 Strip = $(if ($null -ne $extra -and $null -ne $extra.Profit) { $extra.Profit } else { $null }) }
        if ($null -ne $extra -and $null -ne $extra.More) {                                # 1.44.0: racuni u istom PDF-u
            $m1 = @($extra.More)[0]; $pd2 = ConvertTo-PdfData $m1.Heads $m1.Rows $m1.Layout $null
            $po.Next = @{ Cols = $pd2.Cols; Rows = $pd2.Rows; Title = [string]$m1.Title }
        }
        if ($null -ne $extra -and $null -ne $extra.ColHex) {                              # 1.45.0: kolona u boji grada
            for ($c = 0; $c -lt [Math]::Min($pd.Cols.Count, $extra.ColHex.Count); $c++) { if ($extra.ColHex[$c]) { $pd.Cols[$c].Hex = $extra.ColHex[$c] } }
        }
        $np = Write-CerPdf $pf $pd.Cols $pd.Rows $po
        Write-FileLog "PDF $([IO.Path]::GetFileName($pf)): $(@($pd.Rows).Count) redova, $np strana, $([Math]::Round((Get-Item -LiteralPath $pf).Length / 1KB)) KB, $([Math]::Round($swp.Elapsed.TotalSeconds, 1)) s."
        if ($null -ne $pics -and (Get-Item -LiteralPath $pf).Length -gt 18MB) {
            $mb = [Math]::Round((Get-Item -LiteralPath $pf).Length / 1MB, 1)
            $po.Pics = $null
            [void](Write-CerPdf $pf $pd.Cols $pd.Rows $po)
            $note += " Slike artikala nisu u PDF-u: sa slikama bi prilog imao $mb MB (najviše 18 MB)."
        }
        if ($of.Format -eq 'OBA') { [void]$files.Add($pf) } else { [void]$files.Insert(0, $pf) }
    }
    $kinds = (@($files | ForEach-Object { if ([IO.Path]::GetExtension($_) -eq '.pdf') { 'PDF' } else { 'Excel' } })) -join ' i '
    return @{ Main = [string]$files[0]; More = @($files | Select-Object -Skip 1); Files = @($files); Xlsx = ($of.Format -ne 'PDF'); Note = $note; Kinds = $kinds; Format = $of.Format; NoAtt = $false; Body = ''; Gdje = 'u prilogu je' }
}
# Slanje sa svim prilozima; dodatni prilozi (drugi format) se poslije brisu (glavni brise pozivalac, kao do sada)
function Send-ReportOut($set, [string[]]$to, [string]$subject, [string]$html, $out, [string[]]$cc) {
    if ($DryRun) { return }
    Set-ReqPhase $(if ($null -ne $script:Capture) { 'pripremam pregled' } else { 'šaljem mejl' })
    try { Send-Report $set $to $subject $html $out.Main $cc @() ([string[]]@($out.More)) }
    finally { foreach ($x in @($out.More)) { Remove-Item -LiteralPath $x -ErrorAction SilentlyContinue } }
}
function Get-ReportFile($rule, [string]$naziv, [string]$folder, [string]$defPrefix, [datetime]$now) {
    $safe = ($naziv -replace '[\\/:\*\?"<>\|]', '_' -replace '\s+', '_')
    if (-not $safe) { $safe = "Pravilo_$($rule['anId'])" }
    $prefix = ''
    if ($rule.Table.Columns.Contains('acPrefiks')) { $prefix = Get-Str $rule['acPrefiks'] }
    $prefix = ($prefix -replace '[\\/:\*\?"<>\|]', '_' -replace '\s+', '_').Trim('_')
    if (-not $prefix) { $prefix = $defPrefix }
    return @{ Prefix = $prefix; File = (Join-Path $folder ("{0}_{1}_{2}.xlsx" -f $prefix, $safe, $now.ToString('yyyy-MM-dd_HHmm'))) }
}

# 1.27.0: kolone prodaje po izboru (acParametri.kolone, Cer IT 3.60.0; bez = kao do sada). Sifra (objekat / nosilac troska / kupac /
# ident) je uvijek prva. Prodaja po artiklu ima i osobine artikla (slika, brend, dobavljac) i zalihu sada (objekti iz podesavanja).
$SalesColCat = [ordered]@{
    'Slika' = 'Slika artikla'; 'Naziv' = ''; 'Klasifikacija' = 'Klasifikacija'; 'JM' = 'JM'; 'Brend' = 'Brend'; 'Dobavljac' = 'Primarni dobavljač'
    'Kolicina' = 'Količina'; 'Dokumenata' = 'Dokumenata'; 'Artikala' = 'Artikala'; 'Kupaca' = 'Kupaca'
    'BezPDV' = 'Bez PDV'; 'PDV' = 'PDV'; 'SaPDV' = 'Sa PDV'; 'Nabavna' = 'Nabavna vrijednost'; 'RUC' = 'Zarada (RUC)'; 'Marza' = 'Marža %'
    'Cijena' = 'Prosječna cijena (sa PDV)'; 'ProsjDok' = 'Prosjek po dokumentu (sa PDV)'; 'Udio' = 'Udio %'; 'Zaliha' = 'Zaliha sada'; 'Zadnja' = 'Zadnja prodaja'
}
$SalesColAllowed = @{
    'PROD_ARTIKAL'  = @('Slika', 'Naziv', 'Klasifikacija', 'JM', 'Brend', 'Dobavljac', 'Kolicina', 'Dokumenata', 'Kupaca', 'BezPDV', 'PDV', 'SaPDV', 'Nabavna', 'RUC', 'Marza', 'Cijena', 'Udio', 'Zaliha', 'Zadnja')
    'PROD_OBJEKAT'  = @('Naziv', 'Dokumenata', 'Artikala', 'Kupaca', 'Kolicina', 'BezPDV', 'PDV', 'SaPDV', 'Nabavna', 'RUC', 'Marza', 'ProsjDok', 'Udio', 'Zadnja')
    'PROD_KORISNIK' = @('Naziv', 'Dokumenata', 'Artikala', 'Kupaca', 'Kolicina', 'BezPDV', 'PDV', 'SaPDV', 'Nabavna', 'RUC', 'Marza', 'ProsjDok', 'Udio', 'Zadnja')
    'PROD_KUPAC'    = @('Naziv', 'Dokumenata', 'Artikala', 'Kolicina', 'BezPDV', 'PDV', 'SaPDV', 'Nabavna', 'RUC', 'Marza', 'ProsjDok', 'Udio', 'Zadnja')
}
$SalesColDefault = @{
    'PROD_ARTIKAL' = @('Naziv', 'Klasifikacija', 'JM', 'Kolicina', 'Dokumenata', 'BezPDV', 'PDV', 'SaPDV', 'Udio')
    'OSTALI'       = @('Naziv', 'Dokumenata', 'BezPDV', 'PDV', 'SaPDV', 'Udio')
}
# 1.41.0 (Cer IT 4.4.0): Fiskalizovan DA - prodato = racun sa fiskalnim brojem (tHE_Move.acFiskPrintNo). acParametri.fiskalizovano
# (bez kljuca = DA, i za pravila sacuvana ranije; false = i nefiskalizovani). Vazi za Obracun, Prodaju po artiklu / korisniku i Prati artikal.
$FiskTypes = @('PROD_ARTIKAL', 'PROD_KORISNIK')
function Get-RuleFisk($p) {
    if ($null -eq $p) { return 1 }
    $v = $null
    if ($p -is [System.Collections.IDictionary]) { if ($p.Contains('fiskalizovano')) { $v = $p['fiskalizovano'] } }
    elseif ($p.PSObject.Properties['fiskalizovano']) { $v = $p.fiskalizovano }
    if ($null -eq $v) { return 1 }
    if ($v -eq $false -or @('0', 'false', 'ne', 'no') -contains ([string]$v).Trim().ToLowerInvariant()) { return 0 }
    return 1
}
function Get-SalesCols([string]$tip, $prm) {
    $all = $SalesColAllowed[$tip]
    $sel = @()
    if ($null -ne $prm.Raw -and $null -ne $prm.Raw.kolone) { $sel = @(@($prm.Raw.kolone) | ForEach-Object { ([string]$_).Trim() } | Where-Object { $all -contains $_ }) }
    if ($sel.Count -eq 0) { $sel = $(if ($SalesColDefault.ContainsKey($tip)) { $SalesColDefault[$tip] } else { $SalesColDefault['OSTALI'] }) }
    $res = @('Sifra') + @($all | Where-Object { $sel -contains $_ })
    return , $res
}
function Invoke-SalesReport($conn, $set, $rule, [string[]]$to, [string]$folder) {
    $tip = Get-Str $rule['acTip']
    $g = $SalesGroups[$tip]
    if ($null -eq $g) { throw "Nepoznat tip izvještaja: $tip" }
    $naziv = Get-Str $rule['acNaziv']
    $prm = Get-RuleParams $rule
    $now = Get-Date
    $per = Get-Period $prm.Period $now $prm.Raw
    $perText = "$($PeriodNames[$prm.Period]) ($($per[0].ToString('dd.MM.yyyy')) - $($per[1].AddDays(-1).ToString('dd.MM.yyyy')))"
    $klas = Get-Str $rule['acKlasifikacije']
    $kc = Split-Codes $klas; $ic = Split-Codes $prm.Identi
    $isArt = ($tip -eq 'PROD_ARTIKAL')
    # Prodaja po artiklu (1.14.0): objekti se ne gledaju (bitno je samo artikal - dokument izabranih vrsta)
    $vrste = $SalesDocTypes
    if ($prm.Vrste.Count -gt 0) { $vrste = $prm.Vrste }
    $objekti = $(if ($isArt) { @() } else { @($prm.Objekti) })
    if ($isArt -and $prm.Nacin -eq 'NEPRODATI') { return Invoke-UnsoldReport $conn $set $rule $to $folder $prm $per $perText $kc $ic $vrste }
    # dodatni zbirovi: sumarna tabela (bez kriterijuma po kojem je izvjestaj vec grupisan) i analitika
    $sumDims = @(@($prm.Sumarno) | Where-Object { $_ -ne $SalesGroupDim[$tip] })
    $need = New-Object System.Collections.ArrayList
    Add-Need $need $sumDims
    if ($prm.Analitika -or $prm.Kartice) { Add-Need $need @('grupa', 'objekat', 'vrsta', 'dani') }
    Add-Need $need (Get-MailAnaNeed $prm); Initialize-KlasNames $conn $prm       # 1.48.0
    # kolone (1.27.0): osobine artikla samo kad su izabrane (dodatni spojevi)
    $keys = Get-SalesCols $tip $prm
    # izgled (1.19.0): grupe / kartice po kriterijumu - red ima i grupu; zbir grupe je iz zbira po tom kriterijumu; Prvih N po grupi
    $sl = Get-SalesLayout $prm $tip $false
    $cols = $g.Cols; $joins = $g.Joins; $grpBy = $g.GroupBy; $sqlTop = [int]$prm.Top
    if ($isArt) {
        if ($keys -contains 'Slika') { $cols += ', MAX(CAST(ISNULL(DATALENGTH(si.acPicture), 0) AS int)) AS SlikaB' }
        if ($keys -contains 'Brend') {
            $cols += ", ISNULL(MAX(CAST(xbr.acValue AS nvarchar(200))), N'') AS Brend"
            $joins += "`n    " + $sqlBrandJoin.Replace(') br ON br.acIdent', ') xbr ON xbr.acIdent')
        }
        if ($keys -contains 'Dobavljac') {
            $cols += ", ISNULL(MAX(CASE WHEN LTRIM(RTRIM(ISNULL(si.acSupplier, ''))) = '' THEN N'' ELSE LTRIM(RTRIM(si.acSupplier)) + ISNULL(N' - ' + NULLIF(LTRIM(RTRIM(xsup.acName2)), ''), N'') END), N'') AS Dobavljac"
            $joins += "`n    LEFT JOIN dbo.tHE_SetSubj xsup ON xsup.acSubject = si.acSupplier"
        }
    }
    if ($sl.Layout) {
        $gd = $SalesGrpSql[$sl.Dim]
        $cols += ", $($gd.G) AS Grp"; $joins += "`n    $($gd.J)"; $grpBy += ", $($gd.G)"; $sqlTop = 0
        Add-Need $need @($sl.Dim)
    }
    $sql = $sqlSales.Replace('__GROUPCOLS__', $cols).Replace('__JOINS__', $joins).Replace('__GROUPBY__', $grpBy).Replace('__EXTRA__', (Get-DimExtraSql $need))
    $ds = Get-DataSet $conn (Add-NoSundaySql $sql $prm.Raw) @{
        '@od' = @{ Type = [System.Data.SqlDbType]::DateTime; Value = $per[0] }; '@do' = @{ Type = [System.Data.SqlDbType]::DateTime; Value = $per[1] }
        '@objekti' = (ConvertTo-XmlList $objekti); '@vrste' = (ConvertTo-XmlList $vrste)
        '@ncl' = [int]$kc.Count; '@cle' = (ConvertTo-XmlList $kc.Exact); '@clp' = (ConvertTo-XmlList $kc.Pats)
        '@nid' = [int]$ic.Count; '@ide' = (ConvertTo-XmlList $ic.Exact); '@idp' = (ConvertTo-XmlList $ic.Pats); '@top' = $sqlTop
        '@fisk' = $(if ($FiskTypes -contains $tip) { Get-RuleFisk $prm.Raw } else { 0 }) }
    $dt = $ds.Tables[0]; $tot = $ds.Tables[1].Rows[0]
    if ($dt.Rows.Count -eq 0) { return @{ Count = 0; Skipped = $true; File = $null; Msg = "nema prodaje za period i kriterijume ($($PeriodNames[$prm.Period])) - izvještaj nije poslat" } }
    $sets = @{}
    for ($i = 0; $i -lt $need.Count; $i++) { $sets[$need[$i]] = $ds.Tables[2 + $i] }
    $totSa = [decimal]$tot['SaPDV']
    # zaliha sada (1.27.0): objekti za zalihu iz podesavanja slanja (kao Artikli i zalihe), inace svi objekti
    $zmap = @{}
    $sklad = @((Get-Str $set['acObjekti']) -split '[,;\r\n]+' | ForEach-Object { $_.Trim() } | Where-Object { $_ })
    if ($isArt -and $keys -contains 'Zaliha') {
        $zt = Get-Table $conn ("SELECT s.acIdent, CAST(SUM(s.anStock) AS decimal(19, 3)) AS Zaliha FROM dbo.tHE_Stock s " +
                               "WHERE s.acIdent IN (SELECT LTRIM(RTRIM(x.i.value('.', 'varchar(30)'))) FROM @ids.nodes('/r/i') x(i)) " +
                               "AND (@nw = 0 OR s.acWarehouse IN (SELECT LTRIM(RTRIM(y.i.value('.', 'varchar(30)'))) FROM @w.nodes('/r/i') y(i))) GROUP BY s.acIdent;") @{
            '@ids' = (ConvertTo-XmlList @($dt.Rows | ForEach-Object { Get-Str $_['Sifra'] })); '@w' = (ConvertTo-XmlList $sklad); '@nw' = [int]$sklad.Count }
        foreach ($z in $zt.Rows) { $zmap[(Get-Str $z['acIdent']).ToUpperInvariant()] = [decimal]$z['Zaliha'] }
    }
    # slika artikla (1.27.0): kao Artikli i zalihe - oznaka sa kljucem slike u celiji, slika iz kesa / baze
    $picMark = [string][char]1 + 'IMG:'
    $pics = $null; $picNote = ''; $picKeys = @{}
    if ($isArt -and $keys -contains 'Slika') {
        $kl = New-Object System.Collections.ArrayList
        foreach ($r in $dt.Rows) {
            $b = $r['SlikaB']
            if ($b -isnot [DBNull] -and [int]$b -gt 0) { $k = (Get-Str $r['Sifra']).ToUpperInvariant() + '|' + [int]$b; $picKeys[(Get-Str $r['Sifra']).ToUpperInvariant()] = $k; if (-not $kl.Contains($k)) { [void]$kl.Add($k) } }
        }
        try { $pics = @{ Px = [int]$prm.SlikaPx; Data = (Get-ReportPics $conn ([string[]]$kl) ([int]$prm.SlikaPx)) } }
        catch { Write-FileLog "Slike artikala ($naziv): $($_.Exception.Message) - bez slika."; $picNote = ' Slike artikala nisu u prilogu (greška pri čitanju slika).' }
    }
    # Excel / PDF: izabrane kolone; na kraju red UKUPNO (zbir grupe kod grupa / kartica)
    $headOf = @{ 'Sifra' = $g.Head[0][1]; 'Naziv' = $g.Head[1][1] }
    $heads = [string[]]@($keys | ForEach-Object { if ($headOf.ContainsKey($_)) { $headOf[$_] } else { $SalesColCat[$_] } })
    $iU = [array]::IndexOf([string[]]$keys, 'Udio')
    $num = { param($r, [string]$c) if ($r.Table.Columns.Contains($c) -and $r[$c] -isnot [DBNull]) { return $r[$c] } return $null }
    $mkRow = {
        param($r)
        $id = (Get-Str $r['Sifra'])
        $x = New-Object 'object[]' $keys.Count
        for ($i = 0; $i -lt $keys.Count; $i++) {
            $x[$i] = switch ($keys[$i]) {
                'Sifra'         { $id }
                'Naziv'         { Get-Str $r['Naziv'] }
                'Klasifikacija' { Get-Str $r['Klasifikacija'] }
                'JM'            { Get-Str $r['JM'] }
                'Brend'         { Get-Str $r['Brend'] }
                'Dobavljac'     { Get-Str $r['Dobavljac'] }
                'Slika'         { $(if ($null -ne $pics -and $picKeys.ContainsKey($id.ToUpperInvariant())) { $picMark + $picKeys[$id.ToUpperInvariant()] } else { '' }) }
                'Kolicina'      { [decimal]$r['Kolicina'] }
                'Dokumenata'    { [int]$r['Dokumenata'] }
                'Artikala'      { [int]$r['Artikala'] }
                'Kupaca'        { [int]$r['Kupaca'] }
                'BezPDV'        { [decimal]$r['BezPDV'] }
                'PDV'           { [decimal]$r['PDV'] }
                'SaPDV'         { [decimal]$r['SaPDV'] }
                'Nabavna'       { [decimal]$r['Nabavna'] }
                'RUC'           { [decimal]$r['BezPDV'] - [decimal]$r['Nabavna'] }
                'Marza'         { $(if ([decimal]$r['BezPDV'] -ne 0) { [decimal][Math]::Round(([decimal]$r['BezPDV'] - [decimal]$r['Nabavna']) / [decimal]$r['BezPDV'] * 100, 2) } else { '' }) }
                'Cijena'        { $(if ([decimal]$r['Kolicina'] -ne 0) { [decimal][Math]::Round([decimal]$r['SaPDV'] / [decimal]$r['Kolicina'], 2) } else { '' }) }
                'ProsjDok'      { $(if ([int]$r['Dokumenata'] -gt 0) { [decimal][Math]::Round([decimal]$r['SaPDV'] / [int]$r['Dokumenata'], 2) } else { '' }) }
                'Udio'          { $(if ($totSa -ne 0) { [decimal][Math]::Round([decimal]$r['SaPDV'] / $totSa * 100, 2) } else { [decimal]0 }) }
                'Zaliha'        { $(if ($zmap.ContainsKey($id.ToUpperInvariant())) { $zmap[$id.ToUpperInvariant()] } else { [decimal]0 }) }
                'Zadnja'        { $(if ($r['Zadnja'] -is [datetime]) { [datetime]$r['Zadnja'] } else { '' }) }
                default         { '' }
            }
        }
        return , $x
    }
    $mkSum = {
        param($src, [string]$label, [bool]$share)
        $x = New-Object 'object[]' $keys.Count
        $q = & $num $src 'Kolicina'; $d = & $num $src 'Dokumenata'; $sa = & $num $src 'SaPDV'; $bz = & $num $src 'BezPDV'; $nb = & $num $src 'Nabavna'
        for ($i = 0; $i -lt $keys.Count; $i++) {
            $k = $keys[$i]
            $x[$i] = $(if ($k -eq 'Sifra') { $label }
                       elseif (@('Kolicina', 'BezPDV', 'PDV', 'SaPDV', 'Nabavna') -contains $k) { $v = & $num $src $k; if ($null -ne $v) { [decimal]$v } else { '' } }
                       elseif ($k -eq 'RUC') { if ($null -ne $bz -and $null -ne $nb) { [decimal]$bz - [decimal]$nb } else { '' } }
                       elseif ($k -eq 'Marza') { if ($null -ne $bz -and $null -ne $nb -and [decimal]$bz -ne 0) { [decimal][Math]::Round(([decimal]$bz - [decimal]$nb) / [decimal]$bz * 100, 2) } else { '' } }
                       elseif (@('Dokumenata', 'Artikala', 'Kupaca') -contains $k) { $v = & $num $src $k; if ($null -ne $v) { [int]$v } else { '' } }
                       elseif ($k -eq 'Cijena') { if ($null -ne $q -and $null -ne $sa -and [decimal]$q -ne 0) { [decimal][Math]::Round([decimal]$sa / [decimal]$q, 2) } else { '' } }
                       elseif ($k -eq 'ProsjDok') { if ($null -ne $d -and $null -ne $sa -and [int]$d -gt 0) { [decimal][Math]::Round([decimal]$sa / [int]$d, 2) } else { '' } }
                       elseif ($k -eq 'Udio') { if (-not $share) { '' } elseif ($totSa -ne 0 -and $null -ne $sa) { [decimal][Math]::Round([decimal]$sa / $totSa * 100, 2) } else { [decimal]0 } }
                       else { '' })
        }
        return , $x
    }
    $rows = New-Object System.Collections.ArrayList
    $byGrp = [ordered]@{}
    foreach ($r in $dt.Rows) {
        $vals = & $mkRow $r
        if ($sl.Layout) {
            $gkey = Get-Str $r['Grp']; if (-not $gkey) { $gkey = '(prazno)' }
            if (-not $byGrp.Contains($gkey)) { $byGrp[$gkey] = New-Object System.Collections.ArrayList }
            if ($prm.Top -le 0 -or $byGrp[$gkey].Count -lt $prm.Top) { [void]$byGrp[$gkey].Add($vals) }      # Prvih N u svakoj grupi
            continue
        }
        [void]$rows.Add($vals)
    }
    $sum = & $mkSum $tot 'UKUPNO' (-not ($prm.Top -gt 0 -and -not $sl.Layout -and $dt.Rows.Count -ge $prm.Top))
    if ($iU -ge 0 -and $sum[$iU] -is [decimal]) { $sum[$iU] = [decimal]100 }
    $layout = $null
    if ($sl.Layout) {
        # zbir grupe: iz zbira po kriterijumu (dokumenti se ne broje dvaput); redoslijed grupa iz tog zbira
        $gset = $sets[$sl.Dim]
        $gsum = @{}
        foreach ($x in $gset.Rows) { $gsum[(Get-Str $x['Grupa'])] = $x }
        $order = Get-GroupOrder $sl.Dim @($gset.Rows | ForEach-Object { Get-Str $_['Grupa'] })
        $groups = New-Object System.Collections.ArrayList
        foreach ($k in $order) {
            if (-not $byGrp.Contains($k)) { continue }
            [void]$groups.Add(@{ Key = $k; Rows = $byGrp[$k]; Sub = (& $mkSum $gsum[$k] '' $true) })
        }
        foreach ($k in @($byGrp.Keys)) { if (-not $gsum.ContainsKey($k)) { [void]$groups.Add(@{ Key = $k; Rows = $byGrp[$k]; Sub = (& $mkSum $tot '' $false) }) } }      # ne bi trebalo
        $layout = New-GroupedLayout $sl.Layout $SummaryDims[$sl.Dim] $groups $sum
    } else { [void]$rows.Add($sum) }

    $pinfo = $(if ($prm.Zarada) { Get-ProfitInfo $tot['BezPDV'] $tot['Nabavna'] } else { $null })      # 1.32.0: zarada (RUC) i marza
    $extra = @{ Summary = $null; Analytics = $null; Profit = $pinfo }
    if ($sumDims.Count -gt 0) { $extra.Summary = Get-SalesSummaryBlocks $sumDims $sets $tot $prm.Zarada }
    if ($prm.Analitika -or $prm.Kartice) { $extra.Analytics = New-SalesAnalytics $tip $naziv $perText $dt $tot $sets $g $prm.Zarada }
    $rf = Get-ReportFile $rule $naziv $folder 'Prodaja' $now
    $file = $rf.File; $prefix = $rf.Prefix
    $tipLbl = Get-RuleTypeLabel $prm $tip $SalesTypes[$tip]
    $out = Write-ReportOut $file 'Prodaja' ([string[]]$heads) $rows $layout $extra $pics $prm @{ Title = "$tipLbl - $naziv"
        Sub = "Period: $perText$(if ($klas) { '  ·  klasifikacije: ' + $klas })$(if ($objekti.Count -gt 0) { '  ·  objekti: ' + ($objekti -join ', ') })" }
    $picNote += $out.Note

    $en = [Globalization.CultureInfo]::GetCultureInfo('en-US')
    $topHtml = ($dt.Rows | Select-Object -First 5 | ForEach-Object {
        "<tr><td style=""padding:3px 14px 3px 0"">$(Format-Html ((Get-Str $_['Sifra']) + $(if (Get-Str $_['Naziv']) { ' - ' + (Get-Str $_['Naziv']) })))</td><td style=""padding:3px 0;text-align:right"">$(([decimal]$_['SaPDV']).ToString('N2', $en))</td></tr>"
    }) -join ''
    $subject = Format-Subject $prm.Naslov '{prefiks} - {naziv} - {period}' $prefix $naziv $now $perText
    $note = "Vrste dokumenata: $(Format-Html (Get-DocTypesText $prm $isArt))."
    if ($objekti.Count -gt 0) { $note += ' Objekti: ' + (Format-Html ($objekti -join ', ')) + '.' }
    if ($klas) { $note += ' Klasifikacije: ' + (Format-Html $klas) + '.' }
    if ($prm.Identi) {
        $il = @(($prm.Identi -split '[,;\r\n]+') | ForEach-Object { $_.Trim() } | Where-Object { $_ })
        $note += $(if ($il.Count -le 8) { ' Artikli: ' + (Format-Html ($il -join ', ')) + '.' } else { " Izabrani artikli: $($il.Count) (" + (Format-Html ((@($il | Select-Object -First 6)) -join ', ')) + ', ...).' })
    }
    if ($prm.Top -gt 0) { $note += $(if ($sl.Layout) { " Prikazano prvih $($prm.Top) po vrijednosti u svakoj grupi." } else { " Prikazano prvih $($prm.Top) po vrijednosti." }) }
    if ($sl.Layout) { $note += " $(if ($sl.Layout -eq 'KARTICE') { 'Kartice' } else { 'Grupe' }) po koloni $(Format-Html $SummaryDims[$sl.Dim])." }
    if ($keys -contains 'Zaliha') { $note += ' Zaliha sada: ' + (Format-Html $(if ($sklad.Count) { $sklad -join ', ' } else { 'svi objekti' })) + '.' }
    $note += Format-Html (Get-NabNote $tot $prm.Zarada)
    $html = @"
<div style="font-family:Segoe UI,Arial,sans-serif;font-size:14px;color:#222">
<p>Poštovani,</p>
<p>$($out.Gdje) izvještaj <b>$(Format-Html $tipLbl)</b> za period <b>$(Format-Html $perText)</b>.</p>
<table style="border-collapse:collapse;font-size:13px">
<tr><td style="padding:3px 14px 3px 0;color:#666">Izvještaj</td><td style="padding:3px 0"><b>$(Format-Html $naziv)</b></td></tr>
<tr><td style="padding:3px 14px 3px 0;color:#666">Dokumenata</td><td style="padding:3px 0">$(([int]$tot['Dokumenata']).ToString('N0', $en))</td></tr>
<tr><td style="padding:3px 14px 3px 0;color:#666">Bez PDV</td><td style="padding:3px 0">$(([decimal]$tot['BezPDV']).ToString('N2', $en))</td></tr>
<tr><td style="padding:3px 14px 3px 0;color:#666">Sa PDV</td><td style="padding:3px 0"><b>$($totSa.ToString('N2', $en))</b></td></tr>
</table>
$(Get-ProfitMailHtml $extra.Profit (Get-AnaLook $prm))
$(if ($topHtml -and -not $prm.Kartice) { "<p style=""margin-top:14px;color:#666;font-size:12px"">Najviše (sa PDV):</p><table style=""border-collapse:collapse;font-size:13px"">$topHtml</table>" })
$(Get-AnaMailHtml $extra.Analytics $prm $out)
$(Get-MailAnaHtml $prm $sets $tot 'SaPDV')
$(Get-SummaryHtml $extra.Summary $out.Xlsx)
$($out.Body)
<p style="color:#666;font-size:12px">$note$(Format-Html $picNote)</p>
</div>
"@
    Send-ReportOut $set $to $subject $html $out $prm.Cc
    $ccTxt = $(if ($prm.Cc.Count -gt 0) { ", cc: $($prm.Cc -join ', ')" } else { '' })
    return @{ Count = $dt.Rows.Count; WithStock = [int]$tot['Dokumenata']; File = $out.Main
              Msg = "$($dt.Rows.Count) redova, $([int]$tot['Dokumenata']) dokumenata, sa PDV $($totSa.ToString('N2', $en))$(if ($null -ne $pinfo) { ', zarada (RUC) ' + $pinfo.Ruc.ToString('N2', $en) }) ($($PeriodNames[$prm.Period])), $($out.Kinds)$ccTxt" }
}

# ---------- Prodaja po artiklu: artikli BEZ prodaje u periodu (acParametri.nacin = NEPRODATI, 1.13.0) ----------
# Kandidati: artikli po klasifikacijama / identima (po izboru samo aktivni, samo sa zalihom), koji nemaju nijednu stavku izabranih vrsta
# dokumenata u periodu (i objektima, ako su zadati). Zaliha i cijena: objekti iz pravila, inace objekti iz podesavanja slanja, inace svi.
# Zadnja prodaja = zadnji takav dokument prije perioda (iste vrste i objekti).
$sqlUnsold = @'
SET NOCOUNT ON;
DECLARE @obj TABLE (o varchar(30) COLLATE DATABASE_DEFAULT PRIMARY KEY);
INSERT INTO @obj (o) SELECT DISTINCT LTRIM(RTRIM(x.i.value('.', 'varchar(30)'))) FROM @objekti.nodes('/r/i') x(i);
DECLARE @nobj int = (SELECT COUNT(*) FROM @obj);
DECLARE @skl TABLE (w varchar(30) COLLATE DATABASE_DEFAULT PRIMARY KEY);
INSERT INTO @skl (w) SELECT DISTINCT LTRIM(RTRIM(x.i.value('.', 'varchar(30)'))) FROM @sklad.nodes('/r/i') x(i);
DECLARE @nskl int = (SELECT COUNT(*) FROM @skl);
DECLARE @vr TABLE (v char(4) COLLATE DATABASE_DEFAULT PRIMARY KEY);
INSERT INTO @vr (v) SELECT DISTINCT LTRIM(RTRIM(x.i.value('.', 'varchar(4)'))) FROM @vrste.nodes('/r/i') x(i) WHERE LTRIM(RTRIM(x.i.value('.', 'varchar(4)'))) <> '';

-- 1) prodato u periodu
IF OBJECT_ID('tempdb..#p') IS NOT NULL DROP TABLE #p;
SELECT DISTINCT mi.acIdent
INTO #p
FROM dbo.tHE_Move m
    JOIN @vr vr ON vr.v = m.acDocType
    JOIN dbo.tHE_MoveItem mi ON mi.acKey = m.acKey
WHERE m.adDate >= @od AND m.adDate < @do
  AND (@fisk = 0 OR ISNULL(m.acFiskPrintNo, '') <> '')                    -- 1.41.0: Fiskalizovan DA
  AND (@nobj = 0 OR m.acIssuer IN (SELECT o FROM @obj))
OPTION (RECOMPILE);
CREATE CLUSTERED INDEX IX_p ON #p (acIdent);

-- 2) kandidati bez prodaje u periodu (zaliha i cijena u objektima zalihe)
IF OBJECT_ID('tempdb..#c') IS NOT NULL DROP TABLE #c;
SELECT si.acIdent, si.acName, si.acClassif, si.acUM,
       CAST(ISNULL(z.Zaliha, 0) AS decimal(19, 3)) AS Zaliha,
       CAST(ISNULL(pw.CijenaSa, si.anSalePrice) AS decimal(19, 4)) AS Cijena,
       CAST(ISNULL(NULLIF(LTRIM(RTRIM(br.acValue)), N''), N'(bez brenda)') AS nvarchar(200)) AS BrendStat,
       CAST(ISNULL(NULLIF(LTRIM(RTRIM(si.acFieldSA)), ''), N'(bez proizvođača)') AS nvarchar(255)) AS ProizvStat,
       CAST(CASE WHEN LTRIM(RTRIM(ISNULL(si.acSupplier, ''))) = '' THEN N'(bez dobavljača)'
                 ELSE LTRIM(RTRIM(si.acSupplier)) + ISNULL(N' - ' + NULLIF(LTRIM(RTRIM(sd.acName2)), ''), N'') END AS nvarchar(300)) AS DobStat
INTO #c
FROM dbo.tHE_SetItem si
    LEFT JOIN (SELECT s.acIdent, SUM(s.anStock) AS Zaliha
               FROM dbo.tHE_Stock s
               WHERE @nskl = 0 OR s.acWarehouse IN (SELECT w FROM @skl)
               GROUP BY s.acIdent) z ON z.acIdent = si.acIdent
    LEFT JOIN (SELECT x.acIdent, x.anSalePrice AS CijenaSa
               FROM (SELECT p.acIdent, p.anSalePrice,
                            ROW_NUMBER() OVER (PARTITION BY p.acIdent ORDER BY COUNT(*) DESC, p.anSalePrice DESC) AS rn
                     FROM dbo.tHE_SetItemPriceForWrh p
                     WHERE (@nskl = 0 OR p.acWarehouse IN (SELECT w FROM @skl)) AND p.anSalePrice <> 0
                     GROUP BY p.acIdent, p.anSalePrice) x
               WHERE x.rn = 1) pw ON pw.acIdent = si.acIdent
    LEFT JOIN (SELECT ai.acIdent, MAX(CAST(ai.acValue AS nvarchar(200))) AS acValue
               FROM dbo._atributi_identi ai JOIN dbo._atributi_sifarnik a ON a.anQid = ai.anQidAtributa
               WHERE a.acName = 'Brend' GROUP BY ai.acIdent) br ON br.acIdent = si.acIdent
    LEFT JOIN dbo.tHE_SetSubj sd ON sd.acSubject = si.acSupplier
WHERE (@ncl = 0
       OR si.acClassif IN (SELECT LTRIM(RTRIM(x.i.value('.', 'varchar(60)'))) FROM @cle.nodes('/r/i') x(i))
       OR EXISTS (SELECT 1 FROM @clp.nodes('/r/i') y(i) WHERE si.acClassif LIKE LTRIM(RTRIM(y.i.value('.', 'varchar(60)')))))
  AND (@nid = 0
       OR si.acIdent IN (SELECT LTRIM(RTRIM(x.i.value('.', 'varchar(16)'))) FROM @ide.nodes('/r/i') x(i))
       OR EXISTS (SELECT 1 FROM @idp.nodes('/r/i') y(i) WHERE si.acIdent LIKE LTRIM(RTRIM(y.i.value('.', 'varchar(40)')))))
  AND (@akt = 0 OR si.acActive = 'T')
  AND (@saZal = 0 OR ISNULL(z.Zaliha, 0) > 0)
  AND NOT EXISTS (SELECT 1 FROM #p p WHERE p.acIdent = si.acIdent)
OPTION (RECOMPILE);
CREATE CLUSTERED INDEX IX_c ON #c (acIdent);

-- 3) zadnja prodaja prije perioda (iste vrste dokumenata i objekti)
IF OBJECT_ID('tempdb..#z') IS NOT NULL DROP TABLE #z;
SELECT mi.acIdent, MAX(m.adDate) AS Zadnja
INTO #z
FROM dbo.tHE_Move m
    JOIN @vr vr ON vr.v = m.acDocType
    JOIN dbo.tHE_MoveItem mi ON mi.acKey = m.acKey
WHERE m.adDate < @od
  AND (@fisk = 0 OR ISNULL(m.acFiskPrintNo, '') <> '')                    -- 1.41.0: Fiskalizovan DA
  AND (@nobj = 0 OR m.acIssuer IN (SELECT o FROM @obj))
  AND EXISTS (SELECT 1 FROM #c c WHERE c.acIdent = mi.acIdent)
GROUP BY mi.acIdent
OPTION (RECOMPILE);

SELECT c.acIdent AS Ident, ISNULL(c.acName, '') AS Naziv, ISNULL(c.acClassif, '') AS Klasifikacija, ISNULL(c.acUM, '') AS JM,
       c.Zaliha, c.Cijena, CAST(c.Zaliha * c.Cijena AS decimal(19, 2)) AS Vrijednost,
       CAST(z.Zadnja AS date) AS ZadnjaProdaja, CASE WHEN z.Zadnja IS NULL THEN NULL ELSE DATEDIFF(day, z.Zadnja, GETDATE()) END AS DanaBezProdaje,
       CAST(ISNULL(NULLIF(LTRIM(RTRIM(c.acClassif)), ''), N'(bez klasifikacije)') AS nvarchar(60)) AS KlasStat, c.BrendStat, c.ProizvStat, c.DobStat
FROM #c c
    LEFT JOIN #z z ON z.acIdent = c.acIdent
ORDER BY c.acClassif, c.acIdent;
DROP TABLE #z; DROP TABLE #c; DROP TABLE #p;
'@
# 1.29.0 (Cer IT 3.62.0): kolone izvjestaja bez prodaje po izboru (acParametri.koloneNeprodati; Ident je uvijek prvi)
$UnsoldColCat = [ordered]@{
    'Naziv' = 'Naziv'; 'Klasifikacija' = 'Klasifikacija'; 'JM' = 'JM'; 'Brend' = 'Brend'; 'Proizv' = 'Proizvođač'; 'Dobavljac' = 'Primarni dobavljač'
    'Zaliha' = 'Zaliha'; 'Cijena' = 'Cijena sa PDV'; 'Vrijednost' = 'Vrijednost zalihe'; 'Zadnja' = 'Zadnja prodaja'; 'Dana' = 'Dana od zadnje prodaje'
}
$UnsoldColDefault = @('Naziv', 'Klasifikacija', 'JM', 'Zaliha', 'Cijena', 'Vrijednost', 'Zadnja', 'Dana')
function Get-UnsoldCols($p) {
    $sel = @()
    if ($null -ne $p -and $null -ne $p.koloneNeprodati) { $sel = @(@($p.koloneNeprodati) | ForEach-Object { ([string]$_).Trim() } | Where-Object { $UnsoldColCat.Contains($_) }) }
    if ($sel.Count -eq 0) { $sel = $UnsoldColDefault }
    return , ([string[]](@('Ident') + @($UnsoldColCat.Keys | Where-Object { $sel -contains $_ })))
}
function Invoke-UnsoldReport($conn, $set, $rule, [string[]]$to, [string]$folder, $prm, $per, [string]$perText, $kc, $ic, $vrste) {
    $naziv = Get-Str $rule['acNaziv']
    $klas = Get-Str $rule['acKlasifikacije']
    $now = Get-Date
    # objekti se ne gledaju (1.14.0): prodato = artikal na dokumentu izabranih vrsta u periodu, u bilo kojem objektu.
    # Kolona Zaliha (i Samo sa zalihom) = objekti za zalihu iz podesavanja slanja (kao Zalihe), inace svi.
    $sklad = @((Get-Str $set['acObjekti']) -split '[,;\r\n]+' | ForEach-Object { $_.Trim() } | Where-Object { $_ })
    $skladTxt = $(if ($sklad.Count -gt 0) { $sklad -join ', ' } else { 'svi objekti' })
    $dt = Get-Table $conn $sqlUnsold @{
        '@od' = @{ Type = [System.Data.SqlDbType]::DateTime; Value = $per[0] }; '@do' = @{ Type = [System.Data.SqlDbType]::DateTime; Value = $per[1] }
        '@objekti' = (ConvertTo-XmlList @()); '@sklad' = (ConvertTo-XmlList $sklad); '@vrste' = (ConvertTo-XmlList $vrste)
        '@ncl' = [int]$kc.Count; '@cle' = (ConvertTo-XmlList $kc.Exact); '@clp' = (ConvertTo-XmlList $kc.Pats)
        '@nid' = [int]$ic.Count; '@ide' = (ConvertTo-XmlList $ic.Exact); '@idp' = (ConvertTo-XmlList $ic.Pats)
        '@akt' = [int]$prm.UnAktivni; '@saZal' = [int]$prm.UnSaZalihom; '@fisk' = (Get-RuleFisk $prm.Raw) }
    if ($dt.Rows.Count -eq 0) { return @{ Count = 0; Skipped = $true; File = $null; Msg = "nema nijednog artikla bez prodaje za period i kriterijume ($($PeriodNames[$prm.Period])) - izvještaj nije poslat" } }
    $items = New-Object System.Collections.ArrayList
    foreach ($r in $dt.Rows) {
        [void]$items.Add(@{ Ident = (Get-Str $r['Ident']); Naziv = (Get-Str $r['Naziv']); KlasRaw = (Get-Str $r['Klasifikacija']); JM = (Get-Str $r['JM'])
                            Zaliha = [decimal]$r['Zaliha']; Cijena = [decimal]$r['Cijena']; Vrijednost = [decimal]$r['Vrijednost']
                            Zadnja = $r['ZadnjaProdaja']; Dana = $(if ($r['DanaBezProdaje'] -is [DBNull]) { $null } else { [int]$r['DanaBezProdaje'] })
                            Klas = (Get-Str $r['KlasStat']); Brend = (Get-Str $r['BrendStat']); Proizv = (Get-Str $r['ProizvStat']); Dob = (Get-Str $r['DobStat']) })
    }
    $extra = @{ Summary = $null; Analytics = $null }
    if (@($prm.Sumarno).Count -gt 0) { $extra.Summary = Get-ItemSummaryBlocks $items $prm.Sumarno }
    Initialize-KlasNames $conn $prm                                              # 1.48.0
    if ($prm.Analitika -or $prm.Kartice) { $extra.Analytics = New-UnsoldAnalytics $naziv $perText $items }
    # prvih N: po vrijednosti zalihe (sumarna tabela i analitika su za sve); kod grupa / kartica (1.19.0) u svakoj grupi
    $sl = Get-SalesLayout $prm 'PROD_ARTIKAL' $true
    $ukeys = Get-UnsoldCols $prm.Raw                                         # 1.29.0: kolone po izboru
    $heads = [string[]]@($ukeys | ForEach-Object { if ($_ -eq 'Ident') { 'Ident' } else { $UnsoldColCat[$_] } })
    $mkRow = {
        param($it)
        $x = New-Object 'object[]' $ukeys.Count
        for ($i = 0; $i -lt $ukeys.Count; $i++) {
            $x[$i] = switch ($ukeys[$i]) {
                'Ident' { $it.Ident } 'Naziv' { $it.Naziv } 'Klasifikacija' { $it.KlasRaw } 'JM' { $it.JM }
                'Brend' { $(if ($it.Brend -like '(bez *') { '' } else { $it.Brend }) }          # bez vrijednosti (natpis grupe) = prazno
                'Proizv' { $(if ($it.Proizv -like '(bez *') { '' } else { $it.Proizv }) }
                'Dobavljac' { $(if ($it.Dob -like '(bez *') { '' } else { $it.Dob }) }
                'Zaliha' { $it.Zaliha } 'Cijena' { $it.Cijena } 'Vrijednost' { $it.Vrijednost } 'Zadnja' { $it.Zadnja }
                'Dana' { $(if ($null -eq $it.Dana) { 'nikad' } else { $it.Dana }) }
                default { '' }
            }
        }
        return , $x
    }
    $mkUSum = {
        param([string]$label, [decimal]$z, [decimal]$v)
        $x = New-Object 'object[]' $ukeys.Count
        for ($i = 0; $i -lt $ukeys.Count; $i++) { $x[$i] = $(switch ($ukeys[$i]) { 'Zaliha' { $z } 'Vrijednost' { $v } default { '' } }) }
        $x[0] = $label
        return , $x
    }
    $rows = New-Object System.Collections.ArrayList
    $tZ = [decimal]0; $tV = [decimal]0; $withStock = 0
    $layout = $null
    if ($sl.Layout) {
        $by = [ordered]@{}; $byV = @{}
        foreach ($it in $items) {
            $k = switch ($sl.Dim) { 'klas' { $it.Klas } 'grupa' { Get-KlasLevel $it.Klas 1 } 'podgrupa' { Get-KlasLevel $it.Klas 2 } 'brend' { $it.Brend } 'proizv' { $it.Proizv } default { $it.Dob } }
            if (-not $k) { $k = '(prazno)' }
            if (-not $by.Contains($k)) { $by[$k] = New-Object System.Collections.ArrayList; $byV[$k] = [decimal]0 }
            [void]$by[$k].Add($it); $byV[$k] += $it.Vrijednost
        }
        $order = Get-GroupOrder $sl.Dim @($by.Keys | Sort-Object { $byV[$_] } -Descending)
        $groups = New-Object System.Collections.ArrayList
        foreach ($k in $order) {
            $gl = $by[$k]
            if ($prm.Top -gt 0 -and $gl.Count -gt $prm.Top) { $gl = @($gl | Sort-Object { $_.Vrijednost } -Descending | Select-Object -First $prm.Top) }
            $gr = New-Object System.Collections.ArrayList
            $gZ = [decimal]0; $gV = [decimal]0
            foreach ($it in $gl) { $gZ += $it.Zaliha; $gV += $it.Vrijednost; if ($it.Zaliha -gt 0) { $withStock++ }; [void]$gr.Add((& $mkRow $it)) }
            $tZ += $gZ; $tV += $gV
            [void]$groups.Add(@{ Key = $k; Rows = $gr; Sub = (& $mkUSum '' $gZ $gV) })
        }
        $layout = New-GroupedLayout $sl.Layout $SummaryDims[$sl.Dim] $groups (& $mkUSum 'UKUPNO' $tZ $tV)
    } else {
        $list = $items
        if ($prm.Top -gt 0 -and $items.Count -gt $prm.Top) { $list = @($items | Sort-Object { $_.Vrijednost } -Descending | Select-Object -First $prm.Top) }
        foreach ($it in $list) {
            $tZ += $it.Zaliha; $tV += $it.Vrijednost; if ($it.Zaliha -gt 0) { $withStock++ }
            [void]$rows.Add((& $mkRow $it))
        }
        [void]$rows.Add((& $mkUSum 'UKUPNO' $tZ $tV))
    }
    $rf = Get-ReportFile $rule $naziv $folder 'Prodaja' $now
    $file = $rf.File; $prefix = $rf.Prefix
    $out = Write-ReportOut $file 'Bez prodaje' $heads $rows $layout $extra $null $prm @{ Title = "$(Get-RuleTypeLabel $prm 'PROD_ARTIKAL' $SalesTypes['PROD_ARTIKAL']) - bez prodaje - $naziv"
                                                                                       Sub = "Period: $perText  ·  zaliha i cijena: $skladTxt$(if ($klas) { '  ·  klasifikacije: ' + $klas })" }

    $en = [Globalization.CultureInfo]::GetCultureInfo('en-US')
    $subject = Format-Subject $prm.Naslov '{prefiks} - {naziv} - {period}' $prefix $naziv $now $perText
    $note = "Bez prodaje = nijedna stavka u periodu na dokumentima vrsta: $(Format-Html (Get-DocTypesText $prm $true)) (u bilo kojem objektu)."
    $note += " Zaliha i cijena: $(Format-Html $skladTxt)."
    if ($klas) { $note += ' Klasifikacije: ' + (Format-Html $klas) + '.' }
    if ($prm.Identi) { $note += ' Identi: ' + (Format-Html $prm.Identi) + '.' }
    if ($prm.UnAktivni) { $note += ' Samo aktivni artikli.' }
    if ($prm.UnSaZalihom) { $note += ' Samo artikli sa zalihom.' }
    if ($prm.Top -gt 0 -and $items.Count -gt $prm.Top) { $note += $(if ($sl.Layout) { " U tabeli prvih $($prm.Top) po vrijednosti zalihe u svakoj grupi." } else { " U tabeli prvih $($prm.Top) po vrijednosti zalihe (od $($items.Count))." }) }
    if ($sl.Layout) { $note += " $(if ($out.NoAtt) { 'Grupe' } elseif ($sl.Layout -eq 'KARTICE') { 'Excel: kartice' } else { 'Excel: grupe' }) po koloni $(Format-Html $SummaryDims[$sl.Dim])." }
    $html = @"
<div style="font-family:Segoe UI,Arial,sans-serif;font-size:14px;color:#222">
<p>Poštovani,</p>
<p>$($out.Gdje) spisak artikala <b>bez prodaje</b> za period <b>$(Format-Html $perText)</b>.</p>
<table style="border-collapse:collapse;font-size:13px">
<tr><td style="padding:3px 14px 3px 0;color:#666">Izvještaj</td><td style="padding:3px 0"><b>$(Format-Html $naziv)</b></td></tr>
<tr><td style="padding:3px 14px 3px 0;color:#666">Artikala bez prodaje</td><td style="padding:3px 0"><b>$($items.Count.ToString('N0', $en))</b></td></tr>
<tr><td style="padding:3px 14px 3px 0;color:#666">Vrijednost zalihe (MP)</td><td style="padding:3px 0">$((($items | ForEach-Object { $_.Vrijednost } | Measure-Object -Sum).Sum -as [decimal]).ToString('N2', $en))</td></tr>
</table>
$(Get-AnaMailHtml $extra.Analytics $prm $out)
$(Get-MailAnaItemsHtml $prm $items)
$(Get-SummaryHtml $extra.Summary $out.Xlsx)
$($out.Body)
<p style="color:#666;font-size:12px">$note$(Format-Html $out.Note)</p>
</div>
"@
    Send-ReportOut $set $to $subject $html $out $prm.Cc
    $ccTxt = $(if ($prm.Cc.Count -gt 0) { ", cc: $($prm.Cc -join ', ')" } else { '' })
    return @{ Count = $items.Count; WithStock = $withStock; File = $out.Main; Msg = "$($items.Count) artikala bez prodaje ($($PeriodNames[$prm.Period])), $($out.Kinds)$ccTxt" }
}

# Naslov mejla: sablon pravila (ili podrazumijevani) sa zamjenama {prefiks} {naziv} {datum} {vrijeme} {period}
function Format-Subject([string]$tpl, [string]$def, [string]$prefix, [string]$naziv, [datetime]$now, [string]$period) {
    if (-not $tpl) { $tpl = $def }
    $r = $tpl
    foreach ($kv in @(@('{prefiks}', ($prefix -replace '_', ' ')), @('{naziv}', $naziv), @('{datum}', $now.ToString('dd.MM.yyyy')),
                      @('{vrijeme}', $now.ToString('HH:mm')), @('{period}', $period))) {
        $r = [regex]::Replace($r, [regex]::Escape($kv[0]), $kv[1].Replace('$', '$$'), 'IgnoreCase')
    }
    $r = ($r -replace '\s+', ' ' -replace '(\s*-\s*)+$', '').Trim()
    return $(if ($r) { $r } else { $naziv })
}

# =====================================================================
#  OBRACUN IZDATIH RACUNA - DETALJNO (kao Pantheonov ispis 164), tip OBRACUN
# =====================================================================
# Kriterijumi (acParametri, JSON): period, vrste (vrste dokumenata - obavezno), vrsteIdenata, ident, naziv, klas2 (sekundarna
# klasifikacija), kupac, dobavljac, objekti (skladiste / izdavalac), odjeljenje, nosilac, odgovorna, nacinPlacanja,
# prefiks (0 = svi, 1 = pozitivni, 2 = negativni). Primarna klasifikacija = acKlasifikacije pravila.
# Tekstualni kriterijumi: bez % = tacno, sa % = obrazac (npr. 8019%).
$sqlObracun = @'
SET NOCOUNT ON;
DECLARE @dt TABLE (v char(4) COLLATE DATABASE_DEFAULT PRIMARY KEY);
INSERT INTO @dt (v) SELECT DISTINCT LTRIM(RTRIM(x.i.value('.', 'varchar(4)'))) FROM @vrste.nodes('/r/i') x(i);
DECLARE @it TABLE (v varchar(3) COLLATE DATABASE_DEFAULT PRIMARY KEY);
INSERT INTO @it (v) SELECT DISTINCT LTRIM(RTRIM(x.i.value('.', 'varchar(3)'))) FROM @vrsteId.nodes('/r/i') x(i);
DECLARE @nit int = (SELECT COUNT(*) FROM @it);
DECLARE @obj TABLE (o varchar(30) COLLATE DATABASE_DEFAULT PRIMARY KEY);
INSERT INTO @obj (o) SELECT DISTINCT LTRIM(RTRIM(x.i.value('.', 'varchar(30)'))) FROM @objekti.nodes('/r/i') x(i);
DECLARE @nobj int = (SELECT COUNT(*) FROM @obj);
DECLARE @il TABLE (i varchar(16) COLLATE DATABASE_DEFAULT PRIMARY KEY);                   -- 1.28.0: izabrani artikli
INSERT INTO @il (i) SELECT DISTINCT LTRIM(RTRIM(x.i.value('.', 'varchar(16)'))) FROM @idl.nodes('/r/i') x(i) WHERE LTRIM(RTRIM(x.i.value('.', 'varchar(16)'))) <> '';
DECLARE @nil int = (SELECT COUNT(*) FROM @il);
-- stavke po kriterijumima (kolone kao #b u prodaji, da vaze isti zbirovi za sumarnu tabelu i analitiku - 1.14.0)
IF OBJECT_ID('tempdb..#b') IS NOT NULL DROP TABLE #b;
SELECT
    m.acKey, m.acDocType, CAST(m.adDate AS date) AS Datum, m.adDate, m.acKeyView, mi.anNo, m.acIssuer, m.acReceiver, mi.acIdent,
    cv.Qty AS anQty, cv.Base AS anPVVATBase, cv.Vat AS anPVVAT, cv.Pay AS anPVForPay,
    nv.Nab AS anNab, nk.Ok AS NabOk, cv.Los AS ValLos,                               -- 1.32.0: nabavna vrijednost stavke; 1.35.0: samo ispravna; 1.36.0: float
    ISNULL(NULLIF(LTRIM(RTRIM(mi.acCostDrv)), ''), '') AS acCostDrv,
    CAST(ISNULL(NULLIF(LTRIM(RTRIM(si.acClassif)), ''), N'(bez klasifikacije)') AS nvarchar(60)) AS Klas,
    ISNULL(dt.acName, '') AS VrstaNaziv, ISNULL(s.acName2, m.acReceiver) AS Kupac, ISNULL(mi.acName, '') AS Naziv, ISNULL(mi.acUM, '') AS JM,
    CASE WHEN ABS(ISNULL(mi.anPrice, 0)) < 1e11 THEN mi.anPrice ELSE 0 END AS anPrice,
    CASE WHEN ABS(ISNULL(mi.anRebate, 0)) < 1e6 THEN mi.anRebate ELSE 0 END AS anRebate, mi.anVAT,
    CASE WHEN ABS(ISNULL(mi.anPVDiscount, 0)) < 1e11 THEN ISNULL(mi.anPVDiscount, 0) ELSE 0 END AS anPVDiscount
INTO #b
FROM dbo.tHE_Move m
    JOIN @dt d ON d.v = m.acDocType
    JOIN dbo.tHE_MoveItem mi ON mi.acKey = m.acKey
    LEFT JOIN dbo.tHE_SetItem si ON si.acIdent = mi.acIdent
    LEFT JOIN dbo.tHE_SetSubj s ON s.acSubject = m.acReceiver
    LEFT JOIN dbo.tPA_SetDocType dt ON dt.acDocType = m.acDocType
    LEFT JOIN (SELECT x.anUserId, MIN(x.acSubject) AS acSubject, MIN(x.acUserId) AS acUserId FROM dbo.tPA_User x GROUP BY x.anUserId) u ON u.anUserId = m.anClerk
__NABAPPLY__
WHERE m.adDate >= @od AND m.adDate < @do
  AND (@fisk = 0 OR ISNULL(m.acFiskPrintNo, '') <> '')                    -- 1.41.0: Fiskalizovan DA
  AND (@nit = 0 OR si.acSetOfItem IN (SELECT v FROM @it))
  AND (@ident = '' OR mi.acIdent LIKE @ident)
  AND (@nil = 0 OR mi.acIdent IN (SELECT i FROM @il))
  AND (@naziv = '' OR mi.acName LIKE @naziv)
  AND (@ncl = 0
       OR si.acClassif IN (SELECT LTRIM(RTRIM(x.i.value('.', 'varchar(60)'))) FROM @cle.nodes('/r/i') x(i))
       OR EXISTS (SELECT 1 FROM @clp.nodes('/r/i') y(i) WHERE si.acClassif LIKE LTRIM(RTRIM(y.i.value('.', 'varchar(60)')))))
  AND (@klas2 = '' OR si.acClassif2 LIKE @klas2)
  AND (@kupac = '' OR m.acReceiver LIKE @kupac OR s.acName2 LIKE @kupac)
  AND (@dob = '' OR si.acSupplier LIKE @dob)
  AND (@nobj = 0 OR m.acIssuer IN (SELECT o FROM @obj))
  AND (@odj = '' OR m.acDept LIKE @odj)
  AND (@nos = '' OR mi.acCostDrv LIKE @nos                                     -- 1.34.0: sifra nosioca ili dio naziva
       OR EXISTS (SELECT 1 FROM dbo.tHE_CostDrv cdn WHERE cdn.acCostDrv = mi.acCostDrv AND cdn.acName LIKE N'%' + @nos + N'%'))
  AND (@odg = '' OR u.acSubject LIKE @odg OR u.acUserId LIKE @odg)
  AND (@np = '' OR m.acPayMethod LIKE @np)
  AND (@pref = 0 OR (@pref = 1 AND mi.anQty > 0) OR (@pref = 2 AND mi.anQty < 0))
OPTION (RECOMPILE);

SELECT
    b.acDocType                                         AS Vrsta,
    b.VrstaNaziv,
    b.acKeyView                                         AS Broj,
    b.adDate                                            AS Datum,
    b.Kupac,
    b.acIdent                                           AS Ident,
    b.Naziv,
    CAST(b.anQty AS decimal(19, 3))                     AS Kolicina,
    b.JM,
    ROUND(CAST(b.anPrice AS float), 4)                  AS Cijena,
    ROUND(CAST(b.anRebate AS float), 2)                 AS Rabat,
    ROUND(CAST(b.anVAT AS float), 2)                    AS PDV,
    b.anPVDiscount                                      AS Popust,
    b.anPVVATBase                                       AS Vrijednost,
    b.anPVForPay                                        AS SaPDV,
    b.anPVVAT                                           AS PDVIznos,
    CAST(ROUND(b.anNab, 2) AS decimal(19, 2))           AS Nabavna,
    b.acIssuer                                          AS Objekat,
    b.Klas                                              AS Klasifikacija,
    b.acCostDrv                                         AS Nosilac__OBRCOLS__
FROM #b b__OBRJOINS__
ORDER BY b.acDocType, b.acKeyView, b.anNo;

SELECT COUNT(DISTINCT b.acKey) AS Dokumenata, CAST(ISNULL(SUM(b.anQty), 0) AS decimal(28, 3)) AS Kolicina,
       CAST(ISNULL(SUM(b.anPVVATBase), 0) AS decimal(28, 2)) AS BezPDV, CAST(ISNULL(SUM(b.anPVVAT), 0) AS decimal(28, 2)) AS PDV,
       CAST(ISNULL(SUM(b.anPVForPay), 0) AS decimal(28, 2)) AS SaPDV, COUNT(*) AS Stavki,
       COUNT(DISTINCT b.acIdent) AS Artikala, COUNT(DISTINCT b.acReceiver) AS Kupaca, COUNT(DISTINCT b.acIssuer) AS Objekata, COUNT(DISTINCT b.Datum) AS Dana,
       CAST(ISNULL(SUM(b.anNab), 0) AS decimal(28, 2)) AS Nabavna, ISNULL(SUM(CASE WHEN b.NabOk = 0 THEN 1 ELSE 0 END), 0) AS NabLosih, ISNULL(SUM(b.ValLos), 0) AS ValLosih
FROM #b b;
__EXTRA__
DROP TABLE #b;
'@
$sqlObracun = $sqlObracun.Replace('__NABAPPLY__', $sqlNabApply.TrimEnd())

# Tekst kriterijuma -> LIKE obrazac (bez % = tacno; [ i _ se ne tumace kao dzokeri)
function ConvertTo-LikeArg([string]$s) {
    $s = ([string]$s).Trim()
    if (-not $s) { return '' }
    return ($s -replace '\[', '[[]' -replace '_', '[_]')
}
# ---------- Vlastiti upit (SQL) (1.16.0) ----------
# acParametri: sql (jedan SELECT / WITH), tipNaziv, period (+ od / do) za @od / @do (@do = dan poslije kraja perioda) i @danas,
# izgled ('GRUPE' = grupe po koloni, 'KARTICE' = svaka grupa na svom listu - 1.18.0), grupa (naziv kolone), vrijednost (naziv brojcane kolone; prazno = broj redova),
# ukupno, analitika, zbirno (sumarna tabela po koloni grupa). Upit se provjerava (samo citanje) i ovdje, prije izvrsavanja. Najvise 200.000 redova.
$SqlMaxRows = 200000
# Vrsta kolone po tipu podatka (num / date / text) - isto kao Get-GenColKinds, bez prolaza kroz podatke (1.17.0)
function Get-SqlColKinds($dt) {
    $k = New-Object 'string[]' $dt.Columns.Count
    for ($i = 0; $i -lt $dt.Columns.Count; $i++) {
        $t = $dt.Columns[$i].DataType
        $k[$i] = 'text'
        if ($t -eq [datetime]) { $k[$i] = 'date' }
        elseif (@([byte], [int16], [int], [long], [decimal], [double], [single]) -contains $t) { $k[$i] = 'num' }
    }
    return , $k
}
function Invoke-SqlReport($conn, $set, $rule, [string[]]$to, [string]$folder) {
    $naziv = Get-Str $rule['acNaziv']
    $prm = Get-RuleParams $rule
    $p = $prm.Raw
    $sql = $(if ($null -ne $p -and $p.sql) { [string]$p.sql } else { '' })
    $err = Test-ReadOnlySql $sql
    if ($err) { throw "Vlastiti upit: $err" }
    $now = Get-Date
    $per = Get-Period $prm.Period $now $p
    $perText = "$($PeriodNames[$prm.Period]) ($($per[0].ToString('dd.MM.yyyy')) - $($per[1].AddDays(-1).ToString('dd.MM.yyyy')))"
    $dt = Get-Table $conn ("SET NOCOUNT ON; SET ROWCOUNT $SqlMaxRows;`n" + $sql.Trim().TrimEnd(';') + "`n;SET ROWCOUNT 0;") @{
        '@od' = @{ Type = [System.Data.SqlDbType]::DateTime; Value = $per[0] }; '@do' = @{ Type = [System.Data.SqlDbType]::DateTime; Value = $per[1] }
        '@danas' = @{ Type = [System.Data.SqlDbType]::DateTime; Value = $now.Date } }
    if ($dt.Rows.Count -eq 0) { return @{ Count = 0; Skipped = $true; File = $null; Msg = 'upit nije vratio nijedan red - izvještaj nije poslat' } }
    $heads = [string[]]@($dt.Columns | ForEach-Object { $(if ($_.ColumnName) { $_.ColumnName } else { "Kolona $($_.Ordinal + 1)" }) })
    $rows = New-Object System.Collections.ArrayList
    foreach ($r in $dt.Rows) {
        $vals = New-Object 'object[]' $heads.Count
        for ($i = 0; $i -lt $heads.Count; $i++) { $v = $r[$i]; $vals[$i] = $(if ($v -is [string]) { $v.Trim() } elseif ($v -is [System.DBNull]) { $null } else { $v }) }
        [void]$rows.Add($vals)
    }
    $tipNaziv = $(if ($null -ne $p -and $p.tipNaziv) { ([string]$p.tipNaziv).Trim() } else { Get-TypeLabel 'SQL' 'Vlastiti upit' })
    $gname = $(if ($null -ne $p -and $p.grupa) { ([string]$p.grupa).Trim() } else { '' })
    $vname = $(if ($null -ne $p -and $p.vrijednost) { ([string]$p.vrijednost).Trim() } else { '' })
    $o = @{ Layout = $(if ($null -ne $p -and @('GRUPE', 'KARTICE') -contains [string]$p.izgled -and $gname) { [string]$p.izgled } else { '' })
            Gi = [array]::IndexOf($heads, $gname); Vi = $(if ($vname) { [array]::IndexOf($heads, $vname) } else { -1 })
            Analitika = (($prm.Analitika -or $prm.Kartice) -and $gname -ne ''); Sumarno = ($null -ne $p -and [bool]$p.zbirno -and $gname -ne '')
            Ukupno = ($null -ne $p -and [bool]$p.ukupno) }
    if (($o.Layout -or $o.Analitika -or $o.Sumarno) -and $o.Gi -lt 0) { $o.Layout = ''; $o.Analitika = $false; $o.Sumarno = $false }   # kolone vise nema u upitu
    $o.Kinds = Get-SqlColKinds $dt                                       # vrste kolona iz tipova (1.17.0)
    # 1.29.0 (Cer IT 3.62.0): kolone koje se ne prikazuju (acParametri.bezKolona); kolona za grupe i vrijednost ostaju
    $skip = @(Get-ParamList $p 'bezKolona')
    if ($skip.Count -gt 0) {
        $keep = @(for ($i = 0; $i -lt $heads.Count; $i++) { if (($skip -notcontains $heads[$i]) -or $heads[$i] -eq $gname -or $heads[$i] -eq $vname) { $i } })
        if ($keep.Count -gt 0 -and $keep.Count -lt $heads.Count) {
            $heads = [string[]]@($keep | ForEach-Object { $heads[$_] })
            $o.Kinds = [string[]]@($keep | ForEach-Object { $o.Kinds[$_] })
            $nr = New-Object System.Collections.ArrayList
            foreach ($x in $rows) { $v2 = New-Object 'object[]' $keep.Count; for ($j = 0; $j -lt $keep.Count; $j++) { $v2[$j] = $x[$keep[$j]] }; [void]$nr.Add($v2) }
            $rows = $nr
            $o.Gi = [array]::IndexOf($heads, $gname); $o.Vi = $(if ($vname) { [array]::IndexOf($heads, $vname) } else { -1 })
        }
    }
    $parts = Get-GenXlsxParts $naziv "$tipNaziv, $perText" $heads $rows $o
    $rf = Get-ReportFile $rule $naziv $folder 'Izvjestaj' $now
    $file = $rf.File; $prefix = $rf.Prefix
    $out = Write-ReportOut $file (Format-GenLabel $tipNaziv 31) $heads $parts.Rows $parts.Layout $parts.Extra $null $prm @{ Title = "$tipNaziv - $naziv"; Sub = "Period (@od - @do): $perText" }

    $en = [Globalization.CultureInfo]::GetCultureInfo('en-US')
    $subject = Format-Subject $prm.Naslov '{prefiks} - {naziv} - {datum}' $prefix $naziv $now $perText
    $capTxt = $(if ($dt.Rows.Count -ge $SqlMaxRows) { " (najviše $($SqlMaxRows.ToString('N0', $en)) redova - upit je vratio više)" } else { '' })
    $html = @"
<div style="font-family:Segoe UI,Arial,sans-serif;font-size:14px;color:#222">
<p>Poštovani,</p>
<p>$($out.Gdje) izvještaj <b>$(Format-Html $naziv)</b> ($(Format-Html $tipNaziv)) od $($now.ToString('dd.MM.yyyy.')) u $($now.ToString('HH:mm')).</p>
<table style="border-collapse:collapse;font-size:13px">
<tr><td style="padding:3px 14px 3px 0;color:#666">Redova</td><td style="padding:3px 0"><b>$($dt.Rows.Count.ToString('N0', $en))</b>$capTxt</td></tr>
<tr><td style="padding:3px 14px 3px 0;color:#666">Kolona</td><td style="padding:3px 0">$($heads.Count)</td></tr>
<tr><td style="padding:3px 14px 3px 0;color:#666">Period (@od - @do)</td><td style="padding:3px 0">$(Format-Html $perText)</td></tr>
</table>
$(Get-AnaMailHtml $parts.Extra.Analytics $prm $out)
$(Get-SummaryHtml $parts.Extra.Summary $out.Xlsx)
$($out.Body)
$(if ($out.Note) { '<p style="color:#666;font-size:12px">' + (Format-Html $out.Note.Trim()) + '</p>' })
</div>
"@
    Send-ReportOut $set $to $subject $html $out $prm.Cc
    $ccTxt = $(if ($prm.Cc.Count -gt 0) { ", cc: $($prm.Cc -join ', ')" } else { '' })
    return @{ Count = $dt.Rows.Count; WithStock = $heads.Count; File = $out.Main; Msg = "$($dt.Rows.Count) redova, $($heads.Count) kolona, $($out.Kinds)$ccTxt" }
}

function Get-ParamList($p, [string]$name) {
    if ($null -eq $p -or $null -eq $p.$name) { return @() }
    return @($p.$name | ForEach-Object { ([string]$_).Trim() } | Where-Object { $_ })
}

# 1.29.0 (Cer IT 3.62.0): kolone obracuna po izboru (acParametri.kolone; Broj je uvijek prvi). Bez izbora = kao do sada + Vrijednost sa PDV.
$ObrColCat = [ordered]@{
    'Datum' = 'Datum'; 'Kupac' = 'Kupac'; 'Objekat' = 'Objekat'; 'Ident' = 'Ident'; 'Slika' = 'Slika'; 'Naziv' = 'Naziv'; 'Klasifikacija' = 'Klasifikacija'
    'Brend' = 'Brend'; 'Dobavljac' = 'Primarni dobavljač'; 'Nosilac' = 'Nosilac troška'; 'Kolicina' = 'Količina'; 'JM' = 'JM'; 'Cijena' = 'Cijena'
    'CijenaPDV' = 'Cijena sa PDV'; 'Rabat' = 'R. %'; 'PDVp' = 'PDV %'; 'Popust' = 'Popust'; 'Vrijednost' = 'Vrijednost bez PDV'; 'PDV' = 'PDV'
    'SaPDV' = 'Vrijednost sa PDV'; 'Nabavna' = 'Nabavna vrijednost'; 'RUC' = 'Zarada (RUC)'; 'Marza' = 'Marža %'
}
$ObrColDefault = @('Datum', 'Kupac', 'Ident', 'Naziv', 'Kolicina', 'JM', 'Cijena', 'Rabat', 'PDVp', 'Popust', 'Vrijednost', 'SaPDV')
function Get-ObrCols($p) {
    $sel = @()
    if ($null -ne $p -and $null -ne $p.kolone) { $sel = @(@($p.kolone) | ForEach-Object { ([string]$_).Trim() } | Where-Object { $ObrColCat.Contains($_) }) }
    if ($sel.Count -eq 0) { $sel = $ObrColDefault }
    return , ([string[]](@('Broj') + @($ObrColCat.Keys | Where-Object { $sel -contains $_ })))
}
# ---------- 1.42.0 (Cer IT 4.10.0): izgled GRADOVI - prodaja po gradovima ----------
# acParametri: izgled = GRADOVI, gradovi = [{ naziv; objekti: [...] }] (redoslijed kolona), gradIznos = SaPDV (bez kljuca) / BezPDV,
# gradRed = '' (samo UKUPNO) / dani / vrsta / klas / artikal. Racunaju se samo objekti iz spiska; objekat pripada prvom gradu u kome je.
# 1.45.0: boje gradova (ista lista je u Cer IT-u, $RepGradColors) - bijeli tekst je citljiv na svakoj
$GradColors = @('#2563EB', '#C2410C', '#15803D', '#7C3AED', '#0E7490', '#BE185D', '#A16207', '#78350F', '#B91C1C', '#4D7C0F', '#4338CA', '#86198F')
$GradRows = @{ 'dani' = 'Datum'; 'vrsta' = 'Vrsta dokumenta'; 'klas' = 'Klasifikacija'; 'artikal' = 'Artikal' }
function Get-ObrGrad($p) {
    if ($null -eq $p -or [string]$p.izgled -ne 'GRADOVI') { return $null }
    $g = New-Object System.Collections.ArrayList; $map = @{}; $cl = New-Object System.Collections.ArrayList
    foreach ($x in @($p.gradovi)) {
        if ($null -eq $x) { continue }
        $n = ([string]$x.naziv).Trim(); if (-not $n) { continue }
        $i = $g.Add($n)
        [void]$cl.Add($(if ([string]$x.boja -match '^#[0-9A-Fa-f]{6}$') { ([string]$x.boja).ToUpperInvariant() } else { $GradColors[$i % $GradColors.Count] }))
        foreach ($o in @($x.objekti)) { $k = ([string]$o).Trim().ToUpperInvariant(); if ($k -and -not $map.ContainsKey($k)) { $map[$k] = $i } }
    }
    if ($g.Count -eq 0 -or $map.Count -eq 0) { throw 'Izvještaj po gradovima nema nijedan grad sa objektima - otvori pravilo u Cer IT-u i upiši gradove.' }
    $red = [string]$p.gradRed; if (-not $GradRows.ContainsKey($red)) { $red = '' }
    $bez = ([string]$p.gradIznos -eq 'BezPDV')
    return @{ Colors = $(if ($null -ne $p.gradBoje -and -not [bool]$p.gradBoje) { $null } else { , ([string[]]$cl.ToArray()) }); Names = [string[]]$g.ToArray(); Map = $map; Objekti = [string[]]@($map.Keys); Red = $red; Bez = $bez; Lbl = $(if ($bez) { 'Bez PDV' } else { 'Sa PDV' }) }
}
# upit: isti #b kao detaljni obracun (isti kriterijumi), a umjesto stavki zbir po redu i objektu; ostali zbirovi (ukupno, sumarno, analitika) isti
function Get-ObrGradSql($gr) {
    $a = $sqlObracun.IndexOf("SELECT`r`n    b.acDocType "); if ($a -lt 0) { $a = $sqlObracun.IndexOf("SELECT`n    b.acDocType ") }
    $z = $sqlObracun.IndexOf('SELECT COUNT(DISTINCT b.acKey) AS Dokumenata')
    if ($a -lt 0 -or $z -lt $a) { throw 'Upit obračuna po gradovima se ne može sastaviti.' }
    $ex = "CAST(N'' AS nvarchar(10))"; $jn = ''; $grp = 'b.acIssuer'
    if ($gr.Red) { $d = $SalesDimSql[$gr.Red]; $ex = $d.G; $jn = $d.J; $grp = "$($d.G), b.acIssuer" }
    $s = "SELECT $ex AS Red, LTRIM(RTRIM(b.acIssuer)) AS Objekat, CAST(SUM(b.anPVForPay) AS decimal(28, 6)) AS SaPDV, CAST(SUM(b.anPVVATBase) AS decimal(28, 6)) AS BezPDV, COUNT(*) AS Stavki`nFROM #b b $jn`nGROUP BY $grp;`n`n"
    return $sqlObracun.Substring(0, $a) + $s + $sqlObracun.Substring($z)
}
# zbir u memoriji: @{ Heads; Rows (redovi + UKUPNO); Total (iznos po gradu, zadnji = ukupno) }. Zaokruzuje se tek na kraju, kao u
# Pantheonovom ispisu - Ukupno se zato moze razlikovati za cent-dva od zbira prikazanih kolona.
function New-ObrGradTable($gr, $dt) {
    $n = $gr.Names.Count; $col = $(if ($gr.Bez) { 'BezPDV' } else { 'SaPDV' })
    $tot = New-Object 'decimal[]' ($n + 1); $by = @{}
    foreach ($r in $dt.Rows) {
        $o = (Get-Str $r['Objekat']).ToUpperInvariant(); if (-not $gr.Map.ContainsKey($o)) { continue }
        $i = [int]$gr.Map[$o]; $v = [decimal]$r[$col]
        $tot[$i] += $v; $tot[$n] += $v
        if ($gr.Red) {
            $k = $(if ($r['Red'] -is [datetime]) { ([datetime]$r['Red']).ToString('yyyy-MM-dd') } else { Get-Str $r['Red'] })
            if (-not $by.ContainsKey($k)) { $by[$k] = New-Object 'decimal[]' ($n + 1) }
            $by[$k][$i] += $v; $by[$k][$n] += $v
        }
    }
    $rd = { param($a) for ($j = 0; $j -lt $a.Count; $j++) { $a[$j] = [Math]::Round($a[$j], 2, [MidpointRounding]::AwayFromZero) } }
    & $rd $tot; foreach ($k in @($by.Keys)) { & $rd $by[$k] }
    $rows = New-Object System.Collections.ArrayList
    $keys = $(if ($gr.Red -eq 'artikal') { @($by.Keys | Sort-Object @{ Expression = { $by[$_][$n] }; Descending = $true }, @{ Expression = { $_ } }) } else { @($by.Keys | Sort-Object) })
    foreach ($k in $keys) {
        $l = $k; if ($gr.Red -eq 'dani') { $q = $k.Split('-'); $l = "$($q[2]).$($q[1]).$($q[0])" }
        [void]$rows.Add([object[]](@($l) + @($by[$k] | ForEach-Object { $_ })))
    }
    [void]$rows.Add([object[]](@('UKUPNO') + @($tot | ForEach-Object { $_ })))
    return @{ Heads = [string[]](@($(if ($gr.Red) { $GradRows[$gr.Red] } else { $gr.Lbl })) + $gr.Names + @('Ukupno')); Rows = $rows; Total = $tot }
}
# 1.43.0: racuni iz zbira ($racuni = zadnji skup upita): grupa po gradu, redoslijed gradova kao u tabeli. Vraca @{ Heads; Layout; Count }
$sqlObrGradDocs = @'

SELECT LTRIM(RTRIM(b.acKeyView)) AS Broj, MIN(b.Datum) AS Datum, b.acDocType AS Vrsta, MIN(b.VrstaNaziv) AS VrstaNaziv, LTRIM(RTRIM(b.acIssuer)) AS Objekat, MIN(b.Kupac) AS Kupac,
       COUNT(*) AS Stavki, CAST(SUM(b.anPVVATBase) AS decimal(28, 6)) AS BezPDV, CAST(SUM(b.anPVForPay) AS decimal(28, 6)) AS SaPDV
FROM #b b
GROUP BY b.acKey, b.acKeyView, b.acDocType, b.acIssuer
ORDER BY MIN(b.Datum), b.acKeyView;
'@
# $obl: 164 (naslov grada, racuni, UKUPNO, prazan red), BOJE (grupe u bojama), KARTICE (grad = list), OBICNA (kolona Grad)
function New-ObrGradDocs($gr, $dt, [string]$obl = 'BOJE') {
    $r2 = { param($v) [Math]::Round([decimal]$v, 2, [MidpointRounding]::AwayFromZero) }
    $n = $gr.Names.Count; $g = @(for ($i = 0; $i -lt $n; $i++) { @{ Rows = (New-Object System.Collections.ArrayList); St = 0; B = [decimal]0; S = [decimal]0 } })
    $cnt = 0; $st = 0; $tb = [decimal]0; $ts = [decimal]0
    foreach ($x in $dt.Rows) {
        $o = (Get-Str $x['Objekat']).ToUpperInvariant(); if (-not $gr.Map.ContainsKey($o)) { continue }
        $q = $g[[int]$gr.Map[$o]]; $b = [decimal]$x['BezPDV']; $s = [decimal]$x['SaPDV']
        [void]$q.Rows.Add([object[]]@((Get-Str $x['Broj']), ([datetime]$x['Datum']).ToString('dd.MM.yyyy', [Globalization.CultureInfo]::InvariantCulture), (Get-Str $x['Vrsta']), (Get-Str $x['VrstaNaziv']), (Get-Str $x['Objekat']), (Get-Str $x['Kupac']), [int]$x['Stavki'], (& $r2 $b), (& $r2 ($s - $b)), (& $r2 $s)))
        $q.St += [int]$x['Stavki']; $q.B += $b; $q.S += $s; $cnt++; $st += [int]$x['Stavki']; $tb += $b; $ts += $s
    }
    $sum = { param($l, $c, $b, $s) , [object[]]@($l, '', '', '', '', '', $c, (& $r2 $b), (& $r2 ($s - $b)), (& $r2 $s)) }
    $groups = New-Object System.Collections.ArrayList
    for ($i = 0; $i -lt $n; $i++) { if ($g[$i].Rows.Count) { [void]$groups.Add(@{ Key = $gr.Names[$i]; Hex = $(if ($null -ne $gr.Colors) { $gr.Colors[$i] } else { '' }); Rows = $g[$i].Rows; Sub = (& $sum '' $g[$i].St $g[$i].B $g[$i].S) }) } }
    $heads = [string[]]@('Broj', 'Datum', 'Vrsta', 'Naziv vrste', 'Objekat', 'Kupac', 'Stavki', 'Bez PDV', 'PDV', 'Sa PDV')
    $tot = & $sum 'UKUPNO' $st $tb $ts
    $res = @{ Heads = $heads; Rows = $null; Layout = $null; Count = $cnt; Pal = $null; Sheet = 'Računi'; Title = "Računi ($cnt)" }
    if ($obl -eq 'OBICNA') {
        $res.Heads = [string[]](@('Grad') + $heads); $res.Rows = New-Object System.Collections.ArrayList
        foreach ($q in $groups) { foreach ($x in $q.Rows) { [void]$res.Rows.Add([object[]](@($q.Key) + $x)) } }
        $tot[0] = ''; [void]$res.Rows.Add([object[]](@('UKUPNO') + $tot))
    } elseif ($obl -eq '164') {
        $res.Rows = New-Object System.Collections.ArrayList
        foreach ($q in $groups) {
            [void]$res.Rows.Add([object[]]@("Grad: $($q.Key)", '', '', '', '', '', '', '', '', ''))
            foreach ($x in $q.Rows) { [void]$res.Rows.Add($x) }
            $q.Sub[0] = "UKUPNO $($q.Key)"; [void]$res.Rows.Add($q.Sub)
            [void]$res.Rows.Add([object[]]@('', '', '', '', '', '', '', '', '', ''))
        }
        [void]$res.Rows.Add($tot)
    } else {
        $res.Layout = New-GroupedLayout $(if ($obl -eq 'KARTICE') { 'KARTICE' } else { 'GRUPE' }) 'Grad' $groups $tot
        if ($obl -ne 'KARTICE') { foreach ($q in $res.Layout.Groups) { if ($q.Key -ne 'UKUPNO') { $q.Rows[$q.Rows.Count - 1][0] = "UKUPNO $($q.Key)"; $q.Title = "Grad: $($q.Key)  ·  računa: $($q.Rows.Count - 1)" } else { $q.Title = 'UKUPNO (svi gradovi)' } } }
    }
    if ($null -ne $res.Layout -and $null -ne $gr.Colors) {                       # 1.45.0: grupa u boji svog grada (paleta za Excel, traka u PDF-u)
        $k = 0; foreach ($q in $groups) { $res.Layout.Groups[$k].Hex = $q.Hex; $k++ }
        $res.Layout.Groups[$k].Hex = '#64748B'
        $res.Pal = @($res.Layout.Groups | ForEach-Object { , @(('FF' + (Get-TblMix $_.Hex '#FFFFFF' 0.9).TrimStart('#').ToUpperInvariant()), ('FF' + (Get-TblMix $_.Hex '#FFFFFF' 0.62).TrimStart('#').ToUpperInvariant())) })
    }
    return $res
}
# tabela u tekstu mejla (do 40 redova + UKUPNO)
# 1.46.0: stil tabele u mejlu (mejlTabela.stil); KLASICNA = kao do sada
function Get-ObrGradHtml($gt, $gr, $mt) {
    $en = [Globalization.CultureInfo]::GetCultureInfo('en-US'); $max = 40
    if ($null -eq $mt) { $mt = @{ Stil = 'KLASICNA'; Max = 40; Set = $false; NoAtt = $false } }
    if ($mt.Set -or $mt.NoAtt) { $max = $mt.Max }
    $moreTxt = $(if ($mt.NoAtt) { "redova (u mejlu je prvih $max)" } else { 'redova - svi su u prilogu' })
    $nR = $gt.Rows.Count - 1; $nG = $gr.Names.Count
    if (@('REDOVI', 'KARTICE') -contains $mt.Stil) {
        $tr = $gt.Rows[$nR]; $all = [decimal]$tr[$nG + 1]; $sb = New-Object System.Text.StringBuilder
        $hx = @(for ($i = 0; $i -lt $nG; $i++) { if ($null -ne $gr.Colors) { [string]$gr.Colors[$i] } else { [string]$script:MailAccent } })
        $pc = @(for ($i = 0; $i -lt $nG; $i++) { if ($all) { [double]([decimal]$tr[$i + 1] / $all) } else { 0.0 } })
        $pm = [double]($pc | Measure-Object -Maximum).Maximum                          # najduza traka = najveci grad
        if ($mt.Stil -eq 'REDOVI') {
            $td = 'padding:8px 12px;border-bottom:1px solid #E5E7EB;white-space:nowrap' + $MailLh
            [void]$sb.Append("$MailGap<table cellspacing=""0"" cellpadding=""0"" style=""border-collapse:collapse;font-size:13px""><tr>")
            foreach ($h in @(@('Grad', 'left', ''), @((Format-Html $gr.Lbl), 'right', ''), @('Udio', 'right', ''), @('&nbsp;', 'left', ';width:170px'))) { [void]$sb.Append("<th bgcolor=""#334155"" style=""padding:8px 12px$MailLh;background:#334155;color:#FFFFFF;text-align:$($h[1])$($h[2])"">$($h[0])</th>") }
            [void]$sb.Append('</tr>')
            for ($i = 0; $i -lt $nG; $i++) {
                $wd = $(if ($pm -gt 0) { [int][Math]::Round(150 * [Math]::Max(0.0, $pc[$i]) / $pm) } else { 0 })
                $bar = $(if ($wd -ge 1) { "<table cellspacing=""0"" cellpadding=""0"" style=""border-collapse:collapse""><tr><td width=""$wd"" height=""10"" bgcolor=""$($hx[$i])"" style=""width:${wd}px;height:10px;background:$($hx[$i]);font-size:1px;line-height:10px"">&nbsp;</td></tr></table>" } else { '&nbsp;' })
                [void]$sb.Append("<tr><td style=""$td;border-left:5px solid $($hx[$i]);font-weight:bold;color:$($hx[$i])"">$(Format-Html $gr.Names[$i])</td><td style=""$td;text-align:right"">$(([decimal]$tr[$i + 1]).ToString('N2', $en))</td><td style=""$td;text-align:right;color:#666"">$($pc[$i].ToString('0.0 %', $en))</td><td style=""$td"">$bar</td></tr>")
            }
            [void]$sb.Append("<tr><td bgcolor=""#CBD5E1"" style=""$td;background:#CBD5E1;border-left:5px solid #334155;font-weight:bold"">UKUPNO</td><td bgcolor=""#CBD5E1"" style=""$td;background:#CBD5E1;text-align:right;font-weight:bold"">$($all.ToString('N2', $en))</td><td bgcolor=""#CBD5E1"" colspan=""2"" style=""$td;background:#CBD5E1"">&nbsp;</td></tr></table>")
        } else {
            [void]$sb.Append($MailGap + '<table cellspacing="0" cellpadding="0" style="border-collapse:separate"><tr>')
            for ($i = 0; $i -lt $nG; $i++) {
                if ($i -and $i % 3 -eq 0) { [void]$sb.Append('</tr><tr>') }
                $lt = Get-TblMix $hx[$i] '#FFFFFF' $MailTint; $dk = Get-TblMix $hx[$i] '#000000' 0.35
                [void]$sb.Append("<td valign=""top"" style=""padding:0 8px 8px 0""><table cellspacing=""0"" cellpadding=""0"" width=""180"" style=""border-collapse:collapse;width:180px""><tr><td bgcolor=""$lt"" style=""background:$lt;border-left:5px solid $($hx[$i]);padding:8px 12px""><div style=""font-size:12px;line-height:16px;mso-line-height-rule:exactly;font-weight:bold;color:$dk"">$(Format-Html $gr.Names[$i])</div><div style=""font-size:18px;line-height:24px;mso-line-height-rule:exactly;font-weight:bold;color:#1F2937;white-space:nowrap"">$(([decimal]$tr[$i + 1]).ToString('N2', $en))</div><div style=""font-size:11px;line-height:16px;mso-line-height-rule:exactly;color:#444"">$($pc[$i].ToString('0.0 %', $en)) od ukupno</div></td></tr></table></td>")
            }
            $cs3 = [Math]::Min(3, $nG)
            [void]$sb.Append("</tr><tr><td colspan=""$cs3"" style=""padding:0 8px 0 0""><table cellspacing=""0"" cellpadding=""0"" width=""100%"" style=""border-collapse:collapse;width:100%""><tr><td bgcolor=""#1F2937"" style=""background:#1F2937;padding:8px 14px;line-height:24px;mso-line-height-rule:exactly;color:#FFFFFF;font-size:13px;font-weight:bold"">UKUPNO</td><td bgcolor=""#1F2937"" align=""right"" style=""background:#1F2937;padding:8px 14px;line-height:24px;mso-line-height-rule:exactly;color:#FFFFFF;font-size:18px;font-weight:bold;text-align:right;white-space:nowrap"">$($all.ToString('N2', $en))</td></tr></table></td></tr></table>")
        }
        if ($nR -lt 1) { return $sb.ToString() }
        return $sb.ToString() + (Get-ObrGradHtml $gt $gr @{ Stil = 'LINIJE'; Max = $max; Set = $true; NoAtt = $mt.NoAtt })       # razrada (po danu, vrsti...) ispod
    }
    if ($mt.Stil -ne 'KLASICNA') {
        $cols = @(for ($c = 0; $c -lt $gt.Heads.Count; $c++) { @{ Head = $gt.Heads[$c]; Align = $(if ($c) { 'R' } else { 'L' }); Bold = ($c -eq $gt.Heads.Count - 1); Hex = $(if ($null -ne $gr.Colors -and $c -gt 0 -and $c -le $nG) { $gr.Colors[$c - 1] } else { '' }) } })
        $list = New-Object System.Collections.ArrayList
        for ($i = 0; $i -le $nR; $i++) {
            if ($i -ge $max -and $i -lt $nR) { if ($i -eq $max) { [void]$list.Add(@{ More = "... još $($nR - $max) $moreTxt" }) }; continue }
            $r = $gt.Rows[$i]; [void]$list.Add(@{ Sum = ($i -eq $nR); Cells = @(for ($c = 0; $c -lt $r.Count; $c++) { if ($c) { ([decimal]$r[$c]).ToString('N2', $en) } else { [string]$r[$c] } }) })
        }
        return New-MailTblHtml $cols $list $mt.Stil
    }
    $td = 'border:1px solid #D9D9D9;padding:8px 9px;white-space:nowrap' + $MailLh
    $sb = New-Object System.Text.StringBuilder
    # 1.45.0: boja grada - zaglavlje puna boja, iznosi svijetla nijansa; ostale kolone kao zaglavlje teme
    $nc = $gt.Heads.Count; $hb = New-Object 'string[]' $nc; $hf = New-Object 'string[]' $nc; $cb = New-Object 'string[]' $nc; $cs = New-Object 'string[]' $nc
    $nb = '#E4E4E4'; $nf = '#222222'
    if ($null -ne $gr.Colors) { $nb = '#334155'; $nf = '#FFFFFF'; if ($null -ne $TblLook -and $TblLook.HeadBg) { $nb = [string]$TblLook.HeadBg; $nf = [string]$TblLook.HeadFg } }
    for ($c = 0; $c -lt $nc; $c++) {
        $hb[$c] = $nb; $hf[$c] = $nf; $cb[$c] = ''; $cs[$c] = '#CBD5E1'
        if ($null -ne $gr.Colors -and $c -gt 0 -and $c -lt $nc - 1) { $x = $gr.Colors[$c - 1]; $hb[$c] = $x; $hf[$c] = '#FFFFFF'; $cb[$c] = Get-TblMix $x '#FFFFFF' $MailTint; $cs[$c] = Get-TblMix $x '#FFFFFF' $MailSumTint }
    }
    [void]$sb.Append($MailGap + '<div style="overflow-x:auto"><table cellspacing="0" cellpadding="0" style="border-collapse:collapse;font-size:13px"><tr>')
    for ($c = 0; $c -lt $gt.Heads.Count; $c++) { [void]$sb.Append("<th bgcolor=""$($hb[$c])"" style=""$td;background:$($hb[$c]);color:$($hf[$c]);text-align:$(if ($c) { 'right' } else { 'left' })"">$(Format-Html $gt.Heads[$c])</th>") }
    [void]$sb.Append('</tr>')
    $n = $gt.Rows.Count - 1
    for ($i = 0; $i -le $n; $i++) {
        if ($i -ge $max -and $i -lt $n) { if ($i -eq $max) { [void]$sb.Append("<tr><td colspan=""$($gt.Heads.Count)"" style=""$td;color:#888"">... još $($n - $max) $moreTxt</td></tr>") }; continue }
        $r = $gt.Rows[$i]; $b = ($i -eq $n)
        [void]$sb.Append('<tr>')
        for ($c = 0; $c -lt $r.Count; $c++) {
            $v = $(if ($c) { ([decimal]$r[$c]).ToString('N2', $en) } else { Format-Html ([string]$r[$c]) })
            $w = $(if ($b -or $c -eq $r.Count - 1) { ';font-weight:bold' } else { '' })
            $bc = $(if ($b) { $cs[$c] } else { $cb[$c] }); $bg = $(if ($bc) { " bgcolor=""$bc""" } else { '' })
            [void]$sb.Append("<td$bg style=""$td;text-align:$(if ($c) { 'right' } else { 'left' })$w$(if ($bc) { ";background:$bc;color:#222" })"">$v</td>")
        }
        [void]$sb.Append('</tr>')
    }
    [void]$sb.Append('</table></div>')
    return $sb.ToString()
}
# izvjestaj po gradovima ($ds: [0] zbir po redu i objektu, [1] ukupno, dalje dodatni zbirovi)
function Invoke-ObrGradReport($set, $rule, [string[]]$to, [string]$folder, $prm, $gr, $ds, $sets, [string]$perText, $vrste, [datetime]$now, $racuni = $null) {
    $naziv = Get-Str $rule['acNaziv']; $tot = $ds.Tables[1].Rows[0]
    if ($ds.Tables[0].Rows.Count -eq 0) { return @{ Count = 0; Skipped = $true; File = $null; Msg = "nema nijedne stavke za period, gradove i kriterijume ($($PeriodNames[$prm.Period])) - izvještaj nije poslat" } }
    $en = [Globalization.CultureInfo]::GetCultureInfo('en-US')
    $gt = New-ObrGradTable $gr $ds.Tables[0]
    $n = $gr.Names.Count; $all = $gt.Total[$n]
    $rf = Get-ReportFile $rule $naziv $folder 'Obracun' $now
    $tip = Get-RuleTypeLabel $prm 'OBRACUN' 'Obračun izdatih računa'
    $pinfo = $(if ($prm.Zarada) { Get-ProfitInfo $tot['BezPDV'] $tot['Nabavna'] } else { $null })
    $extra = @{ Summary = $null; Analytics = $null; Profit = $pinfo }
    if (@($prm.Sumarno).Count -gt 0) { $extra.Summary = Get-SalesSummaryBlocks $prm.Sumarno $sets $tot $prm.Zarada }
    if ($prm.Analitika -or $prm.Kartice) { $extra.Analytics = New-ObracunAnalytics $naziv $perText $tot $sets ([decimal]0) $pinfo }
    $gd = $null; $gdIn = $false
    if ($null -ne $racuni) {                                                         # 1.43.0 / 1.44.0: spisak racuna
        $obl = [string]$prm.Raw.racuniOblik; if (@('164', 'BOJE', 'KARTICE', 'OBICNA') -notcontains $obl) { $obl = 'BOJE' }
        $gd = New-ObrGradDocs $gr $racuni $obl
        $gdIn = ([string]$prm.Raw.racuni -eq 'DOK'); if ($gdIn) { $extra.More = @($gd); $extra.Pal = $gd.Pal }
    }
    if ($null -ne $gr.Colors) { $nh = $(if ($null -eq $TblLook) { 'H#334155' } else { '' }); $extra.ColHex = [string[]](@($nh) + $gr.Colors + @($nh)) }      # 1.45.0: boje kolona u Excelu i PDF-u ('H#...' = samo zaglavlje)
    $out = Write-ReportOut $rf.File 'Po gradovima' $gt.Heads $gt.Rows $null $extra $null $prm @{ Title = "$tip - $naziv"; Sub = "Prodaja po gradovima, $($gr.Lbl.ToLower().Replace('pdv', 'PDV'))  ·  period: $perText" }
    $docHtml = ''
    if ($out.NoAtt -and $null -ne $gd) {                                             # 1.46.0: bez priloga - spisak racuna u mejlu
        $docHtml = '<p style="margin:20px 0 0 0;font-size:14px"><b>Računi (' + $gd.Count + ')</b></p>' + (Get-MailTableHtml $gd.Heads $gd.Rows $gd.Layout $prm $null)
        $out.Kinds += ", računa $($gd.Count)"
    }
    elseif ($gdIn) { $out.Kinds += ", računa $($gd.Count)"; $out.Note += ' Svi računi iz zbira su u istom dokumentu, poslije tabele po gradovima.' }
    elseif ($null -ne $gd) {                                                         # 1.43.0: poseban prilog - uvijek Excel
        $df = Join-Path ([IO.Path]::GetDirectoryName($rf.File)) ([IO.Path]::GetFileNameWithoutExtension($rf.File) + '_racuni.xlsx')
        Write-Xlsx $df 'Računi' $gd.Heads $gd.Rows $gd.Layout @{ Pal = $gd.Pal }
        $out.More = @(@($out.More) + $df); $out.Files = @(@($out.Files) + $df)
        $out.Kinds += " + spisak računa ($($gd.Count))"; $out.Note += ' Svi računi iz zbira su u prilogu _racuni.xlsx.'
    }
    $gl = (0..($n - 1) | ForEach-Object { $i = $_; "$($gr.Names[$i]): " + (@($gr.Map.Keys | Where-Object { $gr.Map[$_] -eq $i } | Sort-Object) -join ', ') }) -join '; '
    $subject = Format-Subject $prm.Naslov '{prefiks} - {naziv} - {period}' $rf.Prefix $naziv $now $perText
    $html = @"
<div style="font-family:Segoe UI,Arial,sans-serif;font-size:14px;color:#222">
<p>Poštovani,</p>
<p><b>$(Format-Html $naziv)</b> - prodaja po gradovima $($gr.Lbl.ToLower().Replace('pdv', 'PDV')) za period <b>$(Format-Html $perText)</b>.$(if (-not $out.NoAtt) { ' Ista tabela je u prilogu.' })</p>
$(Get-ObrGradHtml $gt $gr (Get-MailTbl $prm))
<p style="font-size:13px;color:#444">Ukupno $($gr.Lbl.ToLower().Replace('pdv', 'PDV')): <b>$($all.ToString('N2', $en))</b> &nbsp;·&nbsp; dokumenata: $(([int]$tot['Dokumenata']).ToString('N0', $en)) &nbsp;·&nbsp; stavki: $(([int]$tot['Stavki']).ToString('N0', $en))</p>
$(Get-ProfitMailHtml $extra.Profit (Get-AnaLook $prm))
$(Get-AnaMailHtml $extra.Analytics $prm $out)
$(Get-MailAnaHtml $prm $sets $tot $(if ($gr.Bez) { 'BezPDV' } else { 'SaPDV' }))
$(Get-SummaryHtml $extra.Summary $out.Xlsx)
$docHtml
<p style="color:#666;font-size:12px">Gradovi: $(Format-Html $gl).<br/>Vrste dokumenata: $(Format-Html ($vrste -join ', ')).$(Format-Html (Get-NabNote $tot $prm.Zarada))$(Format-Html $out.Note)</p>
</div>
"@
    Send-ReportOut $set $to $subject $html $out $prm.Cc
    $ccTxt = $(if ($prm.Cc.Count -gt 0) { ", cc: $($prm.Cc -join ', ')" } else { '' })
    return @{ Count = $gt.Rows.Count; WithStock = $n; File = $out.Main; Msg = "po gradovima ($n), $($gr.Lbl.ToLower().Replace('pdv', 'PDV')) $($all.ToString('N2', $en)) ($($PeriodNames[$prm.Period])), $($out.Kinds)$ccTxt" }
}
function Invoke-ObracunReport($conn, $set, $rule, [string[]]$to, [string]$folder) {
    $naziv = Get-Str $rule['acNaziv']
    $prm = Get-RuleParams $rule
    $p = $prm.Raw
    $vrste = Get-ParamList $p 'vrste'
    if ($vrste.Count -eq 0) { $vrste = $SalesDocTypes }                     # bez izabranih vrsta: podrazumijevane (1.15.0)
    $now = Get-Date
    $per = Get-Period $prm.Period $now $p
    $exact = New-Object System.Collections.ArrayList; $pats = New-Object System.Collections.ArrayList
    $klas = Get-Str $rule['acKlasifikacije']
    foreach ($v in ($klas -split '[,;\r\n]+')) {
        $v = $v.Trim(); if (-not $v) { continue }
        if ($v.Contains('%')) { [void]$pats.Add(($v -replace '\[', '[[]' -replace '_', '[_]')) } else { [void]$exact.Add($v) }
    }
    $txt = { param($n) @{ Type = [System.Data.SqlDbType]::NVarChar; Size = 200; Value = (ConvertTo-LikeArg $(if ($null -ne $p) { [string]$p.$n } else { '' })) } }
    $pref = 0; if ($null -ne $p -and $p.prefiks) { $pref = [int]$p.prefiks }
    # sumarna tabela i analitika (1.14.0): zbirovi nad istim stavkama
    $need = New-Object System.Collections.ArrayList
    Add-Need $need @($prm.Sumarno)
    if ($prm.Analitika -or $prm.Kartice) { Add-Need $need @('kupac', 'artikal', 'grupa', 'dani', 'vrsta', 'objekat') }
    Add-Need $need (Get-MailAnaNeed $prm); Initialize-KlasNames $conn $prm       # 1.48.0
    # kolone (1.29.0): osobine artikla samo kad su izabrane (dodatni spojevi)
    $gr = Get-ObrGrad $p                                                    # 1.42.0: po gradovima (nema stavki ni kolona stavki)
    $keys = $(if ($null -ne $gr) { , ([string[]]@('Broj')) } else { Get-ObrCols $p })
    $oc = ''; $oj = ''
    if ($keys -contains 'Slika' -or $keys -contains 'Dobavljac') { $oj += "`n    LEFT JOIN dbo.tHE_SetItem si ON si.acIdent = b.acIdent" }
    if ($keys -contains 'Slika') { $oc += ",`n    CAST(ISNULL(DATALENGTH(si.acPicture), 0) AS int) AS SlikaB" }
    if ($keys -contains 'Brend') { $oc += ",`n    ISNULL(CAST(br.acValue AS nvarchar(200)), N'') AS Brend"; $oj += "`n    " + $sqlBrandJoin }
    if ($keys -contains 'Dobavljac') {
        $oc += ",`n    CASE WHEN LTRIM(RTRIM(ISNULL(si.acSupplier, ''))) = '' THEN N'' ELSE LTRIM(RTRIM(si.acSupplier)) + ISNULL(N' - ' + NULLIF(LTRIM(RTRIM(xsup.acName2)), ''), N'') END AS Dobavljac"
        $oj += "`n    LEFT JOIN dbo.tHE_SetSubj xsup ON xsup.acSubject = si.acSupplier"
    }
    $gDocs = ($null -ne $gr -and [bool]$p.racuni)                            # 1.43.0
    $qObr = $(if ($null -ne $gr) { Get-ObrGradSql $gr } else { $sqlObracun })
    $qObr = Add-NoSundaySql $qObr $p                                             # 1.47.0
    $ds = Get-DataSet $conn ($qObr.Replace('__OBRCOLS__', $oc).Replace('__OBRJOINS__', $oj).Replace('__EXTRA__', (Get-DimExtraSql $need) + $(if ($gDocs) { $sqlObrGradDocs } else { '' }))) @{
        '@od' = @{ Type = [System.Data.SqlDbType]::DateTime; Value = $per[0] }; '@do' = @{ Type = [System.Data.SqlDbType]::DateTime; Value = $per[1] }
        '@vrste' = (ConvertTo-XmlList $vrste); '@vrsteId' = (ConvertTo-XmlList (Get-ParamList $p 'vrsteIdenata')); '@objekti' = (ConvertTo-XmlList $(if ($null -ne $gr) { $gr.Objekti } else { Get-ParamList $p 'objekti' }))
        '@ncl' = [int]($exact.Count + $pats.Count); '@cle' = (ConvertTo-XmlList $exact); '@clp' = (ConvertTo-XmlList $pats)
        '@ident' = (& $txt 'ident'); '@naziv' = (& $txt 'naziv'); '@klas2' = (& $txt 'klas2'); '@kupac' = (& $txt 'kupac'); '@dob' = (& $txt 'dobavljac')
        '@odj' = (& $txt 'odjeljenje'); '@nos' = (& $txt 'nosilac'); '@odg' = (& $txt 'odgovorna'); '@np' = (& $txt 'nacinPlacanja'); '@pref' = $pref
        '@idl' = (ConvertTo-XmlList (Get-ParamList $p 'identi')); '@fisk' = (Get-RuleFisk $p) }
    $dt = $ds.Tables[0]; $tot = $ds.Tables[1].Rows[0]
    $sets = @{}
    for ($i = 0; $i -lt $need.Count; $i++) { $sets[$need[$i]] = $ds.Tables[2 + $i] }
    if ($null -ne $gr) {
        $d1 = $per[0].ToString('dd.MM.yyyy'); $d2 = $per[1].AddDays(-1).ToString('dd.MM.yyyy'); $pt = $(if ($d1 -eq $d2) { $d1 } else { "$d1 - $d2" })
        $pn = [string]$PeriodNames[$prm.Period]; if ($pn -and $pn -ne 'period') { $pt = "$pn ($pt)" }      # 1.45.0: bez "period (...)", jedan dan = jedan datum
        $gRac = $null; if ($gDocs) { $gRac = $ds.Tables[$ds.Tables.Count - 1] }
        return Invoke-ObrGradReport $set $rule $to $folder $prm $gr $ds $sets $pt $vrste $now $gRac
    }
    if ($dt.Rows.Count -eq 0) { return @{ Count = 0; Skipped = $true; File = $null; Msg = "nema nijedne stavke za period i kriterijume ($($PeriodNames[$prm.Period])) - izvještaj nije poslat" } }
    # Excel (1.19.0, acParametri.izgled): '' = kao Pantheonov 164 (naslov vrste, stavke, UKUPNO vrsta dokumenta, prazan red; na kraju
    # UKUPNO), BOJE = iste grupe u bojama, KARTICE = svaka vrsta na svom listu + list Ukupno, OBICNA = jedna tabela sa kolonom Vrsta
    $lay = $(if ($null -ne $p -and @('BOJE', 'KARTICE', 'OBICNA') -contains [string]$p.izgled) { [string]$p.izgled } else { '' })
    $heads = [string[]]@($keys | ForEach-Object { if ($_ -eq 'Broj') { 'Broj' } else { $ObrColCat[$_] } })
    $nk = $keys.Count
    $iLbl = [array]::IndexOf($keys, 'Naziv'); if ($iLbl -lt 0) { $iLbl = 0 }          # natpis UKUPNO: kolona Naziv (inace prva)
    $sumKeys = @('Kolicina', 'Popust', 'Vrijednost', 'PDV', 'SaPDV', 'Nabavna', 'RUC')
    $iMz = [array]::IndexOf($keys, 'Marza')                                       # 1.32.0: marza % zbira = RUC / vrijednost bez PDV
    # slika artikla (1.29.0): kao Prodaja po artiklu - oznaka sa kljucem slike u celiji
    $picMark = [string][char]1 + 'IMG:'
    $pics = $null; $picNote = ''; $picKeys = @{}
    if ($keys -contains 'Slika') {
        $kl = New-Object System.Collections.ArrayList
        foreach ($r in $dt.Rows) {
            $b = $r['SlikaB']; $id = (Get-Str $r['Ident']).ToUpperInvariant()
            if ($b -isnot [DBNull] -and [int]$b -gt 0 -and -not $picKeys.ContainsKey($id)) { $k = $id + '|' + [int]$b; $picKeys[$id] = $k; [void]$kl.Add($k) }
        }
        try { $pics = @{ Px = [int]$prm.SlikaPx; Data = (Get-ReportPics $conn ([string[]]$kl) ([int]$prm.SlikaPx)) } }
        catch { Write-FileLog "Slike artikala ($naziv): $($_.Exception.Message) - bez slika."; $picNote = ' Slike artikala nisu u prilogu (greška pri čitanju slika).' }
    }
    # zbir (natpis + zbirne kolone); $s = @{ Kolicina; Popust; Vrijednost; PDV; SaPDV; Nabavna; RUC }
    $mkSum = {
        param([string]$label, $s)
        $x = New-Object 'object[]' $nk
        for ($i = 0; $i -lt $nk; $i++) { $x[$i] = $(if ($sumKeys -contains $keys[$i]) { [decimal]$s[$keys[$i]] } else { '' }) }
        if ($iMz -ge 0 -and [decimal]$s.Vrijednost -ne 0) { $x[$iMz] = [decimal][Math]::Round([decimal]$s.RUC / [decimal]$s.Vrijednost * 100, 2) }
        if ($label) { $x[$iLbl] = $label }
        return , $x
    }
    $newSum = { @{ Kolicina = [decimal]0; Popust = [decimal]0; Vrijednost = [decimal]0; PDV = [decimal]0; SaPDV = [decimal]0; Nabavna = [decimal]0; RUC = [decimal]0 } }
    $all = & $newSum
    $tQ = [decimal]0; $tP = [decimal]0; $tV = [decimal]0; $tS = [decimal]0
    $docs = @{}; $byType = [ordered]@{}
    foreach ($r in $dt.Rows) {
        $vk = ([string]$r['Vrsta']).Trim()
        if (-not $byType.Contains($vk)) { $byType[$vk] = @{ Naziv = ([string]$r['VrstaNaziv']).Trim(); V = [decimal]0; D = @{}; Q = [decimal]0; P = [decimal]0; S = (& $newSum); Rows = (New-Object System.Collections.ArrayList) } }
        $x = $byType[$vk]
        $q = [decimal]$r['Kolicina']; $pp = [decimal]$r['Popust']; $vv = [decimal]$r['Vrijednost']; $sa = [decimal]$r['SaPDV']; $pv = [decimal]$r['PDVIznos']
        $nb = [decimal]$r['Nabavna']
        $x.Q += $q; $x.P += $pp; $x.V += $vv; $tQ += $q; $tP += $pp; $tV += $vv; $tS += $sa
        foreach ($t in @($x.S, $all)) { $t.Kolicina += $q; $t.Popust += $pp; $t.Vrijednost += $vv; $t.PDV += $pv; $t.SaPDV += $sa; $t.Nabavna += $nb; $t.RUC += ($vv - $nb) }
        $docs[[string]$r['Broj']] = $true; $x.D[[string]$r['Broj']] = $true
        $id = ([string]$r['Ident']).Trim()
        $row = New-Object 'object[]' $nk
        for ($i = 0; $i -lt $nk; $i++) {
            $row[$i] = switch ($keys[$i]) {
                'Broj'          { ([string]$r['Broj']).Trim() }
                'Datum'         { $r['Datum'] }
                'Kupac'         { ([string]$r['Kupac']).Trim() }
                'Objekat'       { Get-Str $r['Objekat'] }
                'Ident'         { $id }
                'Slika'         { $(if ($null -ne $pics -and $picKeys.ContainsKey($id.ToUpperInvariant())) { $picMark + $picKeys[$id.ToUpperInvariant()] } else { '' }) }
                'Naziv'         { ([string]$r['Naziv']).Trim() }
                'Klasifikacija' { Get-Str $r['Klasifikacija'] }
                'Brend'         { Get-Str $r['Brend'] }
                'Dobavljac'     { Get-Str $r['Dobavljac'] }
                'Nosilac'       { Get-Str $r['Nosilac'] }
                'Kolicina'      { $q }
                'JM'            { ([string]$r['JM']).Trim() }
                'Cijena'        { [double]$r['Cijena'] }
                'CijenaPDV'     { $(if ($q -ne 0) { [decimal][Math]::Round($sa / $q, 4) } else { '' }) }
                'Rabat'         { [double]$r['Rabat'] }
                'PDVp'          { [double]$r['PDV'] }
                'Popust'        { $pp }
                'Vrijednost'    { $vv }
                'PDV'           { $pv }
                'SaPDV'         { $sa }
                'Nabavna'       { $nb }
                'RUC'           { $vv - $nb }
                'Marza'         { $(if ($vv -ne 0) { [decimal][Math]::Round(($vv - $nb) / $vv * 100, 2) } else { '' }) }
                default         { '' }
            }
        }
        [void]$x.Rows.Add($row)
    }
    $blank = { $e = New-Object 'object[]' $nk; for ($i = 0; $i -lt $nk; $i++) { $e[$i] = '' }; return , $e }
    $rows = New-Object System.Collections.ArrayList
    $layout = $null
    $totRow = & $mkSum 'UKUPNO' $all
    if ($lay -eq 'OBICNA') {
        $heads = [string[]](@('Vrsta') + $heads)
        foreach ($vk in $byType.Keys) {
            $vt = $(if ($byType[$vk].Naziv) { "$vk - $($byType[$vk].Naziv)" } else { $vk })
            foreach ($x in $byType[$vk].Rows) { [void]$rows.Add([object[]](@($vt) + $x)) }
        }
        $t0 = & $mkSum '' $all
        [void]$rows.Add([object[]](@('UKUPNO') + $t0))
    } elseif ($lay -eq 'BOJE' -or $lay -eq 'KARTICE') {
        $groups = New-Object System.Collections.ArrayList
        foreach ($vk in $byType.Keys) {
            $x = $byType[$vk]
            [void]$groups.Add(@{ Key = $(if ($x.Naziv) { "$vk $($x.Naziv)" } else { $vk }); Rows = $x.Rows; Sub = (& $mkSum '' $x.S) })
        }
        $layout = New-GroupedLayout $(if ($lay -eq 'KARTICE') { 'KARTICE' } else { 'GRUPE' }) 'Vrsta dokumenta' $groups $totRow $iLbl
        if ($lay -eq 'BOJE') { foreach ($g in $layout.Groups) { if ($g.Key -ne 'UKUPNO') { $g.Rows[$g.Rows.Count - 1][$iLbl] = 'UKUPNO vrsta dokumenta' } } }
    } else {
        foreach ($vk in $byType.Keys) {
            $x = $byType[$vk]
            $hr = & $blank; $hr[0] = "Vrsta dokumenta: $vk - $($x.Naziv)"
            [void]$rows.Add($hr)
            foreach ($y in $x.Rows) { [void]$rows.Add($y) }
            [void]$rows.Add((& $mkSum 'UKUPNO vrsta dokumenta' $x.S))
            [void]$rows.Add((& $blank))
        }
        [void]$rows.Add($totRow)
    }

    $safe = ($naziv -replace '[\\/:\*\?"<>\|]', '_' -replace '\s+', '_')
    if (-not $safe) { $safe = "Pravilo_$($rule['anId'])" }
    $prefix = ''
    if ($rule.Table.Columns.Contains('acPrefiks')) { $prefix = Get-Str $rule['acPrefiks'] }
    $prefix = ($prefix -replace '[\\/:\*\?"<>\|]', '_' -replace '\s+', '_').Trim('_')
    if (-not $prefix) { $prefix = 'Obracun' }
    $file = Join-Path $folder ("{0}_{1}_{2}.xlsx" -f $prefix, $safe, $now.ToString('yyyy-MM-dd_HHmm'))
    $perText = "$($PeriodNames[$prm.Period]) ($($per[0].ToString('dd.MM.yyyy')) - $($per[1].AddDays(-1).ToString('dd.MM.yyyy')))"
    $pinfo = $(if ($prm.Zarada) { Get-ProfitInfo $all.Vrijednost $all.Nabavna } else { $null })     # 1.32.0: iz zbira stavki (kao red UKUPNO)
    $extra = @{ Summary = $null; Analytics = $null; Profit = $pinfo }
    if (@($prm.Sumarno).Count -gt 0) { $extra.Summary = Get-SalesSummaryBlocks $prm.Sumarno $sets $tot $prm.Zarada }
    if ($prm.Analitika -or $prm.Kartice) { $extra.Analytics = New-ObracunAnalytics $naziv $perText $tot $sets $tP $pinfo }
    $out = Write-ReportOut $file 'Obracun' $heads $rows $layout $extra $pics $prm @{ Title = "$(Get-RuleTypeLabel $prm 'OBRACUN' 'Obračun izdatih računa') - $naziv"; Sub = "Period: $perText  ·  vrste dokumenata: $($vrste -join ', ')" }
    $picNote += $out.Note

    $en = [Globalization.CultureInfo]::GetCultureInfo('en-US')
    $typeHtml = ($byType.Keys | ForEach-Object {
        $x = $byType[$_]
        "<tr><td style=""padding:3px 14px 3px 0"">$(Format-Html "$_ - $($x.Naziv)")</td><td style=""padding:3px 14px 3px 0;text-align:right"">$($x.D.Count)</td><td style=""padding:3px 0;text-align:right"">$($x.V.ToString('N2', $en))</td></tr>"
    }) -join ''
    $subject = Format-Subject $prm.Naslov '{prefiks} - {naziv} - {period}' $prefix $naziv $now $perText
    $html = @"
<div style="font-family:Segoe UI,Arial,sans-serif;font-size:14px;color:#222">
<p>Poštovani,</p>
<p>$($out.Gdje) <b>$(Format-Html (Get-RuleTypeLabel $prm 'OBRACUN' 'Obračun izdatih računa')) - detaljno</b> za period <b>$(Format-Html $perText)</b>.</p>
<table style="border-collapse:collapse;font-size:13px">
<tr><td style="padding:3px 14px 3px 0;color:#666">Izvještaj</td><td style="padding:3px 0"><b>$(Format-Html $naziv)</b></td></tr>
<tr><td style="padding:3px 14px 3px 0;color:#666">Dokumenata</td><td style="padding:3px 0">$($docs.Count.ToString('N0', $en))</td></tr>
<tr><td style="padding:3px 14px 3px 0;color:#666">Stavki</td><td style="padding:3px 0">$($dt.Rows.Count.ToString('N0', $en))</td></tr>
<tr><td style="padding:3px 14px 3px 0;color:#666">Popust</td><td style="padding:3px 0">$($tP.ToString('N2', $en))</td></tr>
<tr><td style="padding:3px 14px 3px 0;color:#666">Vrijednost (bez PDV)</td><td style="padding:3px 0"><b>$($tV.ToString('N2', $en))</b></td></tr>
<tr><td style="padding:3px 14px 3px 0;color:#666">Sa PDV</td><td style="padding:3px 0">$($tS.ToString('N2', $en))</td></tr>
</table>
$(Get-ProfitMailHtml $extra.Profit (Get-AnaLook $prm))
$(if ($typeHtml) { "<p style=""margin-top:14px;color:#666;font-size:12px"">Po vrstama dokumenata (dokumenata, vrijednost bez PDV):</p><table style=""border-collapse:collapse;font-size:13px"">$typeHtml</table>" })
$(Get-AnaMailHtml $extra.Analytics $prm $out)
$(Get-MailAnaHtml $prm $sets $tot 'BezPDV')
$(Get-SummaryHtml $extra.Summary $out.Xlsx)
$($out.Body)
<p style="color:#666;font-size:12px">Vrste dokumenata: $(Format-Html ($vrste -join ', ')).$(Format-Html (Get-NabNote $tot $prm.Zarada))$(Format-Html $picNote)</p>
</div>
"@
    Send-ReportOut $set $to $subject $html $out $prm.Cc
    $ccTxt = $(if ($prm.Cc.Count -gt 0) { ", cc: $($prm.Cc -join ', ')" } else { '' })
    return @{ Count = $dt.Rows.Count; WithStock = $docs.Count; File = $out.Main
              Msg = "$($docs.Count) dokumenata, $($dt.Rows.Count) stavki, vrijednost $($tV.ToString('N2', $en))$(if ($null -ne $pinfo) { ', zarada (RUC) ' + $pinfo.Ruc.ToString('N2', $en) }) ($($PeriodNames[$prm.Period]))$ccTxt" }
}

# 1.25.0: $cap (New-LogCap) = detalji slanja u dbo._Izvjestaji_LogDetalji (isti anId kao red loga)
# =====================================================================
#  PDF BEZ STAMPACA (1.26.0): tabela -> PDF fajl, bez "Microsoft Print to PDF" (skripta radi kao servis / SQL Agent job).
#  A4 polozeno ili uspravno, Helvetica (WinAnsi + nasa slova Č Ć Đ preko /Differences), zaglavlje kolona na svakoj strani,
#  prelom teksta u celiji, trake grupa u boji, slike artikala (JPEG iz kesa, bez ponovnog kodiranja), "Strana i / n".
# =====================================================================
# sirine znakova 32..126 (1/1000 em): Helvetica i Helvetica-Bold (Adobe AFM)
$PdfWR = [int[]]@(278, 278, 355, 556, 556, 889, 667, 191, 333, 333, 389, 584, 278, 333, 278, 278, 556, 556, 556, 556, 556, 556, 556, 556, 556, 556,
                  278, 278, 584, 584, 584, 556, 1015, 667, 667, 722, 722, 667, 611, 778, 722, 278, 500, 667, 556, 833, 722, 778, 667, 778, 722, 667,
                  611, 722, 667, 944, 667, 667, 611, 278, 278, 278, 469, 556, 333, 556, 556, 500, 556, 556, 278, 556, 556, 222, 222, 500, 222, 833,
                  556, 556, 556, 556, 333, 500, 278, 556, 500, 722, 500, 500, 500, 334, 260, 334, 584)
$PdfWB = [int[]]@(278, 333, 474, 556, 556, 889, 722, 238, 333, 333, 389, 584, 278, 333, 278, 278, 556, 556, 556, 556, 556, 556, 556, 556, 556, 556,
                  333, 333, 584, 584, 584, 611, 975, 722, 722, 722, 722, 667, 611, 778, 722, 278, 556, 722, 611, 833, 722, 778, 667, 778, 722, 667,
                  611, 722, 667, 944, 667, 667, 611, 333, 278, 333, 584, 556, 333, 556, 611, 556, 611, 556, 333, 611, 611, 278, 278, 556, 278, 889,
                  611, 611, 611, 611, 389, 556, 333, 611, 556, 778, 556, 556, 500, 389, 280, 389, 584)
# znakovi van ASCII: unicode -> @(kod u fontu, sirina, sirina bold). Č Ć č ć Đ đ su u /Differences fonta (129, 141, 144, 157, 208, 240)
$PdfExt = @{}
foreach ($e in @(@(0x0160, 0x8A, 667, 667), @(0x0161, 0x9A, 500, 556), @(0x017D, 0x8E, 611, 611), @(0x017E, 0x9E, 500, 500),
                 @(0x010C, 0x8D, 722, 722), @(0x010D, 0x9D, 500, 556), @(0x0106, 0x81, 722, 722), @(0x0107, 0x90, 500, 556),
                 @(0x0110, 0xD0, 722, 722), @(0x0111, 0xF0, 556, 611), @(0x20AC, 0x80, 556, 556), @(0x2013, 0x96, 556, 556),
                 @(0x2014, 0x97, 1000, 1000), @(0x2026, 0x85, 1000, 1000), @(0x00B7, 0xB7, 278, 278), @(0x00B0, 0xB0, 400, 400),
                 @(0x201E, 0x84, 333, 500), @(0x201C, 0x93, 333, 500), @(0x201D, 0x94, 333, 500), @(0x2018, 0x91, 222, 278),
                 @(0x2019, 0x92, 222, 278), @(0x00D7, 0xD7, 584, 584), @(0x2022, 0x95, 350, 350), @(0x00A0, 0x20, 278, 278))) {
    $PdfExt[[int]$e[0]] = @([int]$e[1], [int]$e[2], [int]$e[3])
}
$PdfEncDiff = '/Differences [129 /Cacute 141 /Ccaron 144 /cacute 157 /ccaron 208 /Dcroat 240 /dcroat]'
# 1.28.0: racun i crtanje PDF-a u C# (isti izgled kao 1.26.0; PowerShell je za 10.000+ redova trajao minutima)
if (-not ('CerPdf' -as [type])) {
    Add-CerType 'CerPdf' @'
using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;
// PDF tabela bez stampaca (Posalji-Izvjestaje.ps1 1.28.0: isti izgled kao 1.26.0, racun i crtanje u C# - brzo i za 10.000+ redova;
// Cer IT 3.63.0: isti fajl u aplikaciji - resursi\CerPdf.cs - za Posalji na e-mail; 1.31.0 / 3.64.0: strana Analitika).
// Kolona: Head, Align (L / R / C), Pic (slika artikla), Wrap (dug tekst se lomi). Red: Band + Color (traka grupe) ili Cells
// (kod slike: kljuc slike), Bold i Colors po celiji.
public sealed class CerPdfCol { public string Head; public string Align; public bool Pic; public bool Wrap; public string Hex; }
public sealed class CerPdfRow { public string Band; public string Color; public string[] Cells; public bool[] Bold; public string[] Colors; }
public sealed class CerPdfOpt {
    public string Title; public string Sub; public string Firm; public string Right; public string Footer; public string Accent; public string Created;
    public bool Landscape; public double Font; public double PicPt;
    public string[] PicKeys; public byte[][] PicBytes;
    public CerPdfAna Ana;
    public CerPdfKpi[] Strip;
    // 1.33.0: obiljezje sektora - ikonica (SVG putanja 24 x 24, CerIcon) u krugu boje sektora pored naslova svake strane;
    // MarkWater = i veliki providni znak (vodeni zig) na svakoj strani
    public string MarkPath; public string MarkColor; public string MarkName; public bool MarkWater;
    // 1.37.0 / Cer IT 3.72.0: izgled tabele - zaglavlje (podloga, tekst, linija ispod; "" = bez podloge), naizmjenicni redovi
    // (ZebraBg; "" = bez), linije (Grid: -1 kao ranije, 0 bez, 1 izmedju redova, 2 mreza). Bez ovih polja izgled je kao ranije.
    // 1.44.0: druga tabela sa svojim kolonama (racuni po gradovima)
    public IList<CerPdfCol> Cols2; public IList<CerPdfRow> Rows2; public string Title2;
    public string HeadBg; public string HeadFg; public string HeadLine; public double HeadLineW; public string ZebraBg; public string GridColor; public int Grid = -1;
    // 1.38.0 / Cer IT 3.74.0: razmak u celiji (Pad, 0 = 3,2), okvir zaglavlja u boji linije (HeadBox), zaglavlje firme (logo JPEG i
    // tekst A / B iz Pantheona - kao na fakturama): FirmHead 0 bez, 1 prva strana, 2 svaka strana
    public double Pad; public bool HeadBox; public byte[] FirmLogo; public string FirmTextA; public string FirmTextB; public int FirmHead;
}
// 1.31.0 / Cer IT 3.64.0: Analitika na prvoj strani PDF-a (prije tabele) - kartice pokazatelja (prva istaknuta narandzastim prelazom)
// i grafikoni (bar, col, line, pie, doughnut). Vrijednosti i oznake su vec formatirane (PowerShell, isti format kao tabela).
// 1.32.0 / Cer IT 3.66.0: teme kartica - Pal (13 boja: Base, Deep, OnLbl, OnSub, OnBadge, Light, Dark, Line, Mark, MarkOff, Text, Border, Mid),
// Style (ISTAKNUTA, TONIRANE, SVE, MINIMAL), Radius (px kao u mejlu), NoMark (bez natpisa CEROVO), Bar (boja traka grafikona); kartica sa
// svojom paletom (Pal, npr. Zarada) je uvijek istaknuta. Strip (CerPdfOpt) = traka sa zaradom ispod naslova prve strane.
// Bez ovih polja izgled je kao 1.31.0.
public sealed class CerPdfKpi { public string Label; public string Value; public string Badge; public string Sub; public string[] Pal; }
public sealed class CerPdfChart { public string Type; public string Title; public string[] Cats; public double[] Vals; public string[] Labels; public bool Profit; }
public sealed class CerPdfAna {
    public string Title; public string Sub; public CerPdfKpi[] Kpis; public CerPdfChart[] Charts; public string[] Colors;
    public string[] Pal; public string Style; public double Radius; public bool NoMark; public string Bar; public string ProfitBar;
    // 1.33.0: obiljezje sektora na karticama: MarkStyle BEDZ (krug u uglu), VODENI (veliki providni znak), UZ_NAZIV, ZAGLAVLJE
    public string MarkPath; public string MarkColor; public string MarkName; public string MarkStyle;
}
public static class CerPdf {
    static int[] WR; static int[] WB; static Dictionary<int, int[]> Ext; static string EncDiff;
    static readonly CultureInfo Inv = CultureInfo.InvariantCulture;
    // 1.30.0 / Cer IT 3.63.0: ugradjene sirine (Helvetica i Helvetica-Bold, Adobe AFM) - isti izvor u skripti i u Cer IT-u
    // (resursi\CerPdf.cs); Init sa drugim tabelama ih zamjenjuje.
    static readonly int[] DefWR = { 278, 278, 355, 556, 556, 889, 667, 191, 333, 333, 389, 584, 278, 333, 278, 278, 556, 556, 556, 556, 556, 556, 556, 556, 556, 556,
        278, 278, 584, 584, 584, 556, 1015, 667, 667, 722, 722, 667, 611, 778, 722, 278, 500, 667, 556, 833, 722, 778, 667, 778, 722, 667,
        611, 722, 667, 944, 667, 667, 611, 278, 278, 278, 469, 556, 333, 556, 556, 500, 556, 556, 278, 556, 556, 222, 222, 500, 222, 833,
        556, 556, 556, 556, 333, 500, 278, 556, 500, 722, 500, 500, 500, 334, 260, 334, 584 };
    static readonly int[] DefWB = { 278, 333, 474, 556, 556, 889, 722, 238, 333, 333, 389, 584, 278, 333, 278, 278, 556, 556, 556, 556, 556, 556, 556, 556, 556, 556,
        333, 333, 584, 584, 584, 611, 975, 722, 722, 722, 722, 667, 611, 778, 722, 278, 556, 722, 611, 833, 722, 778, 667, 778, 722, 667,
        611, 722, 667, 944, 667, 667, 611, 333, 278, 333, 584, 556, 333, 556, 611, 556, 611, 556, 333, 611, 611, 278, 278, 556, 278, 889,
        611, 611, 611, 611, 389, 556, 333, 611, 556, 778, 556, 556, 500, 389, 280, 389, 584 };
    // unicode, kod u fontu, sirina, sirina bold (C C c c D d su u /Differences fonta)
    static readonly int[] DefExt = { 0x0160, 0x8A, 667, 667, 0x0161, 0x9A, 500, 556, 0x017D, 0x8E, 611, 611, 0x017E, 0x9E, 500, 500,
        0x010C, 0x8D, 722, 722, 0x010D, 0x9D, 500, 556, 0x0106, 0x81, 722, 722, 0x0107, 0x90, 500, 556,
        0x0110, 0xD0, 722, 722, 0x0111, 0xF0, 556, 611, 0x20AC, 0x80, 556, 556, 0x2013, 0x96, 556, 556,
        0x2014, 0x97, 1000, 1000, 0x2026, 0x85, 1000, 1000, 0x00B7, 0xB7, 278, 278, 0x00B0, 0xB0, 400, 400,
        0x201E, 0x84, 333, 500, 0x201C, 0x93, 333, 500, 0x201D, 0x94, 333, 500, 0x2018, 0x91, 222, 278,
        0x2019, 0x92, 222, 278, 0x00D7, 0xD7, 584, 584, 0x2022, 0x95, 350, 350, 0x00A0, 0x20, 278, 278 };
    const string DefEnc = "/Differences [129 /Cacute 141 /Ccaron 144 /cacute 157 /ccaron 208 /Dcroat 240 /dcroat]";
    public static void EnsureInit() { if (WR == null) { Init(DefWR, DefWB, DefExt, DefEnc); } }
    // sirine 32..126 (regular, bold), dodatni znakovi: cetvorke (unicode, kod u fontu, sirina, sirina bold)
    public static void Init(int[] wr, int[] wb, int[] ext, string encDiff) {
        WR = wr; WB = wb; EncDiff = encDiff;
        Ext = new Dictionary<int, int[]>();
        for (int i = 0; i + 3 < ext.Length; i += 4) { Ext[ext[i]] = new int[] { ext[i + 1], ext[i + 2], ext[i + 3] }; }
    }
    public static int CharW(int c, bool bold) {
        if (c >= 32 && c <= 126) { return bold ? WB[c - 32] : WR[c - 32]; }
        int[] e;
        if (Ext.TryGetValue(c, out e)) { return bold ? e[2] : e[1]; }
        if (c == 0x2192) { return 917; }
        if (c >= 0xC0 && c <= 0x24F) {
            int b = (int)(((char)c).ToString().Normalize(NormalizationForm.FormD)[0]);
            if (b >= 32 && b <= 126) { return CharW(b, bold); }
        }
        return 556;
    }
    public static int RawW(string s, bool bold) {
        if (string.IsNullOrEmpty(s)) { return 0; }
        EnsureInit();
        int w = 0;
        for (int i = 0; i < s.Length; i++) { w += CharW((int)s[i], bold); }
        return w;
    }
    public static double TextW(string s, bool bold, double size) {
        if (string.IsNullOrEmpty(s)) { return 0.0; }
        return (double)RawW(s, bold) * size / 1000.0;
    }
    // tekst -> PDF string (bez zagrada): ASCII ostaje, ostalo oktalno po kodu fonta; nepoznat znak = ?
    public static string PdfStr(string s) {
        StringBuilder sb = new StringBuilder();
        if (s == null) { return ""; }
        EnsureInit();
        for (int i = 0; i < s.Length; i++) {
            char ch = s[i]; int c = (int)ch;
            if (c >= 32 && c <= 126) {
                if (ch == '(' || ch == ')' || ch == '\\') { sb.Append('\\'); }
                sb.Append(ch); continue;
            }
            if (c == 0x2192) { sb.Append("->"); continue; }
            int code = 63; int[] e;
            if (Ext.TryGetValue(c, out e)) { code = e[0]; }
            else if (c >= 0xA1 && c <= 0xFF && c != 0xD0 && c != 0xF0) { code = c; }
            else if (c == 9 || c == 10 || c == 13) { code = 32; }
            else if (c >= 0xC0 && c <= 0x24F) {
                int b = (int)(ch.ToString().Normalize(NormalizationForm.FormD)[0]);
                if (b >= 32 && b <= 126) { code = b; }
            }
            if (code >= 32 && code <= 126) { sb.Append((char)code); }
            else { sb.Append('\\').Append(Convert.ToString(code, 8).PadLeft(3, '0')); }
        }
        return sb.ToString();
    }
    // prelom teksta na sirinu w (rijeci; predugacka rijec se sijece), najvise max redova (zadnji sa ...)
    public static string[] SplitLines(string s, bool bold, double size, double w, int max) {
        List<string> outl = new List<string>();
        if (string.IsNullOrEmpty(s)) { return new string[0]; }
        foreach (string para in Regex.Split(s, "\r?\n")) {
            string line = "";
            foreach (string w0 in para.Split(' ')) {
                string word = w0;
                if (word.Length == 0) { continue; }
                string tr = line.Length > 0 ? line + " " + word : word;
                if (TextW(tr, bold, size) <= w) { line = tr; continue; }
                if (line.Length > 0) { outl.Add(line); line = ""; }
                while (TextW(word, bold, size) > w && word.Length > 1) {
                    int n = word.Length - 1;
                    while (n > 1 && TextW(word.Substring(0, n), bold, size) > w) { n--; }
                    outl.Add(word.Substring(0, n)); word = word.Substring(n);
                }
                line = word;
            }
            if (line.Length > 0 || outl.Count == 0) { outl.Add(line); }
        }
        if (outl.Count > max) {
            string[] keep = new string[max];
            for (int i = 0; i < max; i++) { keep[i] = outl[i]; }
            string last = keep[max - 1];
            while (last.Length > 1 && TextW(last + "\u2026", bold, size) > w) { last = last.Substring(0, last.Length - 1); }
            keep[max - 1] = last.TrimEnd() + "\u2026";
            return keep;
        }
        return outl.ToArray();
    }
    public static string Rgb(string hex) {
        string h = hex.TrimStart('#'); if (h.Length == 8) { h = h.Substring(2); }
        return (Convert.ToInt32(h.Substring(0, 2), 16) / 255.0).ToString("0.###", Inv) + " " +
               (Convert.ToInt32(h.Substring(2, 2), 16) / 255.0).ToString("0.###", Inv) + " " +
               (Convert.ToInt32(h.Substring(4, 2), 16) / 255.0).ToString("0.###", Inv);
    }
    // boja izmijesana sa bijelom (t = udio boje 0..1) - svijetla podloga trake grupe
    public static string Tint(string hex, double t) {
        string h = hex.TrimStart('#'); if (h.Length == 8) { h = h.Substring(2); }
        string[] p = new string[3];
        for (int i = 0; i < 3; i++) { p[i] = ((1 - t) + t * Convert.ToInt32(h.Substring(2 * i, 2), 16) / 255.0).ToString("0.###", Inv); }
        return p[0] + " " + p[1] + " " + p[2];
    }
    // JPEG: sirina, visina i broj komponenti iz SOF markera; null = nije JPEG koji PDF zna (DCTDecode)
    public static int[] JpegInfo(byte[] b) {
        if (b == null || b.Length < 4 || b[0] != 0xFF || b[1] != 0xD8) { return null; }
        int i = 2;
        while (i + 9 < b.Length) {
            if (b[i] != 0xFF) { i++; continue; }
            int m = b[i + 1];
            if (m == 0xD8 || m == 0x01 || (m >= 0xD0 && m <= 0xD7)) { i += 2; continue; }
            int len = ((int)b[i + 2] << 8) + (int)b[i + 3];
            if ((m >= 0xC0 && m <= 0xC3) || (m >= 0xC5 && m <= 0xC7) || (m >= 0xC9 && m <= 0xCB) || (m >= 0xCD && m <= 0xCF)) {
                int h = ((int)b[i + 5] << 8) + (int)b[i + 6]; int w = ((int)b[i + 7] << 8) + (int)b[i + 8]; int nc = (int)b[i + 9];
                if (w <= 0 || h <= 0 || (nc != 1 && nc != 3 && nc != 4)) { return null; }
                return new int[] { w, h, nc };
            }
            i += 2 + len;
        }
        return null;
    }
    static string F(double v) { return v.ToString("0.##", Inv); }
    static bool Has(string s) { return !string.IsNullOrEmpty(s); }
    static string Cell(CerPdfRow r, int c) { return (r.Cells != null && c < r.Cells.Length && r.Cells[c] != null) ? r.Cells[c] : ""; }
    public static byte[] Zlib(byte[] data) {
        using (MemoryStream ms = new MemoryStream()) {
            ms.WriteByte(0x78); ms.WriteByte(0x9C);
            using (DeflateStream ds = new DeflateStream(ms, CompressionMode.Compress, true)) { ds.Write(data, 0, data.Length); }
            uint a = 1, b = 0;
            for (int i = 0; i < data.Length; i++) { a = (a + data[i]) % 65521; b = (b + a) % 65521; }
            uint ad = (b << 16) | a;
            ms.WriteByte((byte)(ad >> 24)); ms.WriteByte((byte)(ad >> 16)); ms.WriteByte((byte)(ad >> 8)); ms.WriteByte((byte)ad);
            return ms.ToArray();
        }
    }
    sealed class Img { public byte[] Bytes; public int W; public int H; public int C; public string Name; public int Obj; }
    sealed class Meas { public string[][] Lines; public double H; }
    sealed class St {
        public List<StringBuilder> Pages = new List<StringBuilder>(); public StringBuilder Page; public double Y; public int Zebra;
    }
    sealed class Pg { public StringBuilder Sb; public double Y; }
    // Tabela u PDF fajl; vraca broj strana
    public static int Write(string path, IList<CerPdfCol> cols, IList<CerPdfRow> rows, CerPdfOpt o) {
        EnsureInit();
        double pw = o.Landscape ? 841.89 : 595.28; double ph = o.Landscape ? 595.28 : 841.89;
        double mg = 28.0; double fs = o.Font > 0 ? o.Font : 7.5; double lh = fs * 1.22; double pad = o.Pad > 0 ? o.Pad : 3.2;
        double avail = pw - 2 * mg;
        int n = cols.Count;
        double picPt = o.PicPt > 0 ? o.PicPt : 36;
        string accent = Has(o.Accent) ? o.Accent : "#0F7B8A";
        // sirine kolona (kao 1.26.0): prirodna sirina, najmanja (Wrap: do najduze rijeci / 44 pt), tvrda (najduza rijec);
        // kad ni najmanje ne staju: manja slova (po 0,5 pt, do 5,5 pt), pa manje slike, pa sve srazmjerno.
        // Sirina teksta je linearna u velicini slova: sirine (1/1000 em) se racunaju jednom, isti rezultat kao racun u svakom krugu.
        // 1.44.0: racun sirina je u calcCols jer se radi za svaku tabelu dokumenta (cols / rows / n se mijenjaju za drugu)
        double fs0 = fs; double picPt0 = picPt;
        double[] wid = null; double[] xs = null; string[][] hLines = null; int hRows = 1; double hdrH = 0;
        Action calcCols = delegate {
        fs = fs0; picPt = picPt0;
        int[] maxRaw = new int[n]; int[] maxWord = new int[n]; int[] headWord = new int[n];
        for (int c = 0; c < n; c++) {
            CerPdfCol col = cols[c];
            if (col.Pic) { continue; }
            foreach (string wd in (col.Head ?? "").Split(' ')) { headWord[c] = Math.Max(headWord[c], RawW(wd, true)); }
            int cnt = 0;
            for (int ri = 0; ri < rows.Count; ri++) {
                CerPdfRow r = rows[ri];
                if (r.Band != null) { continue; }
                string t = Cell(r, c);
                if (t.Length > 0) {
                    maxRaw[c] = Math.Max(maxRaw[c], RawW(t, false));
                    if (col.Wrap) { foreach (string wd in t.Split(' ')) { maxWord[c] = Math.Max(maxWord[c], RawW(wd, false)); } }
                }
                if (++cnt > 4000) { break; }
            }
        }
        double[] nat = new double[n]; double[] min = new double[n]; double[] hard = new double[n];
        for (int tr = 0; tr < 14; tr++) {
            lh = fs * 1.22;
            nat = new double[n]; min = new double[n]; hard = new double[n];
            for (int c = 0; c < n; c++) {
                CerPdfCol col = cols[c];
                if (col.Pic) { nat[c] = picPt + 2 * pad; min[c] = nat[c]; hard[c] = nat[c]; continue; }
                double hw = Math.Max(0.0, headWord[c] > 0 ? (double)headWord[c] * fs / 1000.0 : 0.0);
                double cw = Math.Max(0.0, Math.Min(230.0, maxRaw[c] > 0 ? (double)maxRaw[c] * fs / 1000.0 : 0.0));
                double lw = col.Wrap ? Math.Max(0.0, Math.Min(70.0, maxWord[c] > 0 ? (double)maxWord[c] * fs / 1000.0 : 0.0)) : 0.0;
                nat[c] = Math.Ceiling(Math.Max(cw, hw) + 2 * pad + 1);
                min[c] = col.Wrap ? Math.Ceiling(Math.Max(hw, Math.Max(lw, Math.Min(cw, 44.0))) + 2 * pad + 1) : nat[c];
                min[c] = Math.Min(min[c], nat[c]);
                hard[c] = col.Wrap ? Math.Min(min[c], Math.Ceiling(Math.Max(hw, lw) + 2 * pad + 1)) : min[c];
            }
            double ms0 = 0; for (int c = 0; c < n; c++) { ms0 += min[c]; }
            if (ms0 <= avail) { break; }
            if (fs > 5.5) { fs = Math.Max(5.5, fs - 0.5); }
            else if (picPt > 24) { picPt = Math.Max(24.0, Math.Round(picPt * 0.8, 1)); }
            else { break; }
        }
        wid = (double[])nat.Clone();
        double sum = 0; for (int c = 0; c < n; c++) { sum += wid[c]; }
        if (sum > avail) {
            double flex = 0.0; for (int c = 0; c < n; c++) { flex += wid[c] - min[c]; }
            double k = flex > 0 ? Math.Min(1.0, (sum - avail) / flex) : 0.0;
            for (int c = 0; c < n; c++) { wid[c] -= (wid[c] - min[c]) * k; }
            sum = 0; for (int c = 0; c < n; c++) { sum += wid[c]; }
            if (sum > avail) {
                flex = 0.0; for (int c = 0; c < n; c++) { flex += wid[c] - hard[c]; }
                k = flex > 0 ? Math.Min(1.0, (sum - avail) / flex) : 0.0;
                for (int c = 0; c < n; c++) { wid[c] -= (wid[c] - hard[c]) * k; }
                sum = 0; for (int c = 0; c < n; c++) { sum += wid[c]; }
            }
            if (sum > avail) {
                double fix = 0.0; for (int c = 0; c < n; c++) { if (cols[c].Pic) { fix += wid[c]; } }
                k = (avail - fix) / (sum - fix);
                for (int c = 0; c < n; c++) { if (!cols[c].Pic) { wid[c] *= k; } }
            }
        } else if (sum < avail) {
            List<int> wi = new List<int>();
            for (int c = 0; c < n; c++) { if (cols[c].Wrap) { wi.Add(c); } }
            if (wi.Count == 0) { for (int c = 0; c < n; c++) { if (!cols[c].Pic) { wi.Add(c); } } }
            double ws = 0.0; foreach (int c in wi) { ws += wid[c]; }
            if (ws > 0) { double extra = avail - sum; foreach (int c in wi) { wid[c] += extra * wid[c] / ws; } }
        }
        xs = new double[n + 1]; xs[0] = mg;
        for (int c = 0; c < n; c++) { xs[c + 1] = xs[c] + wid[c]; }
        hLines = new string[n][];
        for (int c = 0; c < n; c++) { hLines[c] = SplitLines(cols[c].Head ?? "", true, fs, wid[c] - 2 * pad, 3); }
        hRows = 1; for (int c = 0; c < n; c++) { hRows = Math.Max(hRows, hLines[c].Length); }
        hdrH = hRows * lh + 2 * pad + 1;
        };
        calcCols();
        // slike: jedan XObject po kljucu (kljuc bez obzira na velika / mala slova)
        Dictionary<string, Img> imgs = new Dictionary<string, Img>(StringComparer.OrdinalIgnoreCase);
        List<string> imgOrder = new List<string>();
        if (o.PicKeys != null && o.PicBytes != null) {
            for (int i = 0; i < o.PicKeys.Length && i < o.PicBytes.Length; i++) {
                int[] ji = JpegInfo(o.PicBytes[i]);
                if (ji == null) { continue; }
                string key = o.PicKeys[i];
                if (!imgs.ContainsKey(key)) { imgOrder.Add(key); }
                imgs[key] = new Img { Bytes = o.PicBytes[i], W = ji[0], H = ji[1], C = ji[2], Name = "Im" + (imgs.ContainsKey(key) ? imgOrder.IndexOf(key) + 1 : imgs.Count + 1) };
            }
        }
        // 1.38.0: logo firme za zaglavlje (JPEG)
        Img firmImg = null;
        if (o.FirmHead > 0 && o.FirmLogo != null) {
            int[] fj = JpegInfo(o.FirmLogo);
            if (fj != null && fj[0] > 0 && fj[1] > 0) { firmImg = new Img { Bytes = o.FirmLogo, W = fj[0], H = fj[1], C = fj[2], Name = "ImFirma" }; imgs["\u0001CerFirma"] = firmImg; imgOrder.Add("\u0001CerFirma"); }
        }
        St st = new St();
        double bottom = ph - mg - 16;
        string title = o.Title ?? "";
        List<string[]> shades = new List<string[]>();                          // prelazi (/Sh0, /Sh1 ...): kartice analitike i traka zarade
        // zaglavlje strane: prva strana naslov, podnaslov, firma i linija; ostale kratko; vraca y ispod zaglavlja
        // 1.38.0: zaglavlje firme (kao na fakturama) - logo lijevo, tekst A (podebljano) i B desno, tanka linija ispod; vraca y ispod
        Func<StringBuilder, double, double> firm = delegate(StringBuilder sbp, double top) {
            bool on = o.FirmHead == 2 || (o.FirmHead == 1 && st.Pages.Count == 1);
            if (!on || (firmImg == null && !Has(o.FirmTextA) && !Has(o.FirmTextB))) { return top; }
            double lw = 0, lhH = 0;
            if (firmImg != null) { double sc = Math.Min(170.0 / firmImg.W, 44.0 / firmImg.H); lw = firmImg.W * sc; lhH = firmImg.H * sc; }
            double tw = avail - (lw > 0 ? lw + 24 : 0);
            string[] la = Has(o.FirmTextA) ? SplitLines(o.FirmTextA, true, 10.5, tw, 3) : new string[0];
            string[] lb = Has(o.FirmTextB) ? SplitLines(o.FirmTextB, false, 7.5, tw, 7) : new string[0];
            double th = la.Length * 13 + lb.Length * 9.6 + (la.Length > 0 && lb.Length > 0 ? 2 : 0);
            double h = Math.Max(lhH, th);
            if (firmImg != null) { sbp.Append("q ").Append(F(lw)).Append(" 0 0 ").Append(F(lhH)).Append(' ').Append(F(mg)).Append(' ').Append(F(ph - top - (h + lhH) / 2)).Append(" cm /").Append(firmImg.Name).Append(" Do Q\n"); }
            double ty = top + (h - th) / 2;
            foreach (string l in la) { ty += 13; double w = TextW(l, true, 10.5); sbp.Append("BT /F2 10.5 Tf ").Append(Rgb("#1F2328")).Append(" rg 1 0 0 1 ").Append(F(pw - mg - w)).Append(' ').Append(F(ph - ty + 2.6)).Append(" Tm (").Append(PdfStr(l)).Append(") Tj ET\n"); }
            if (la.Length > 0 && lb.Length > 0) { ty += 2; }
            foreach (string l in lb) { ty += 9.6; double w = TextW(l, false, 7.5); sbp.Append("BT /F1 7.5 Tf ").Append(Rgb("#5F6B76")).Append(" rg 1 0 0 1 ").Append(F(pw - mg - w)).Append(' ').Append(F(ph - ty + 2)).Append(" Tm (").Append(PdfStr(l)).Append(") Tj ET\n"); }
            double ly = top + h + 7;
            sbp.Append(Rgb("#D9DEE3")).Append(" RG 0.6 w ").Append(F(mg)).Append(' ').Append(F(ph - ly)).Append(" m ").Append(F(mg + avail)).Append(' ').Append(F(ph - ly)).Append(" l S\n");
            return ly + 12;
        };
        Func<StringBuilder, double> head = delegate(StringBuilder sbp) {
            double top = firm(sbp, mg);
            bool fh = top > mg;
            bool mark = Has(o.MarkPath) && Has(o.MarkColor);
            if (st.Pages.Count == 1) {
                // 1.33.0: znak sektora lijevo od naslova, naziv sektora iznad podnaslova
                double tx = mg;
                if (mark) { Badge(sbp, o.MarkPath, mg, top - 4, 26, ph, o.MarkColor, "#FFFFFF", 2.1); tx = mg + 33; }
                sbp.Append("BT /F2 15 Tf ").Append(Rgb("#1F2328")).Append(" rg 1 0 0 1 ").Append(F(tx)).Append(' ').Append(F(ph - top - 13)).Append(" Tm (").Append(PdfStr(title)).Append(") Tj ET\n");
                double ty = top + 18;
                if (mark && Has(o.MarkName)) {
                    ty += 10;
                    sbp.Append("BT /F2 7 Tf 0.6 Tc ").Append(Rgb(o.MarkColor)).Append(" rg 1 0 0 1 ").Append(F(tx)).Append(' ').Append(F(ph - ty)).Append(" Tm (").Append(PdfStr(o.MarkName.ToUpper(new CultureInfo("hr-HR")))).Append(") Tj 0 Tc ET\n");
                }
                if (Has(o.Sub)) {
                    foreach (string sl in SplitLines(o.Sub, false, 8.5, avail - 170 - (tx - mg), 3)) {
                        ty += 11;
                        sbp.Append("BT /F1 8.5 Tf ").Append(Rgb("#5F6B76")).Append(" rg 1 0 0 1 ").Append(F(tx)).Append(' ').Append(F(ph - ty)).Append(" Tm (").Append(PdfStr(sl)).Append(") Tj ET\n");
                    }
                }
                if (Has(o.Firm) && !fh) {
                    double fw = TextW(o.Firm, true, 9);
                    sbp.Append("BT /F2 9 Tf ").Append(Rgb(accent)).Append(" rg 1 0 0 1 ").Append(F(pw - mg - fw)).Append(' ').Append(F(ph - top - 11)).Append(" Tm (").Append(PdfStr(o.Firm)).Append(") Tj ET\n");
                }
                if (Has(o.Right)) {
                    double rw = TextW(o.Right, false, 8);
                    sbp.Append("BT /F1 8 Tf ").Append(Rgb("#5F6B76")).Append(" rg 1 0 0 1 ").Append(F(pw - mg - rw)).Append(' ').Append(F(ph - top - 24)).Append(" Tm (").Append(PdfStr(o.Right)).Append(") Tj ET\n");
                }
                ty += 8;
                sbp.Append(Rgb(accent)).Append(" rg ").Append(F(mg)).Append(' ').Append(F(ph - ty - 1.6)).Append(' ').Append(F(avail)).Append(" 1.6 re f\n");
                if (o.Strip != null && o.Strip.Length > 0) { return StripDraw(sbp, o.Strip, ph, mg, avail, ty + 9, shades) + 10; }
                return ty + 10;
            }
            double tx2 = mg;
            if (mark) { Badge(sbp, o.MarkPath, mg, top - 2.5, 12, ph, o.MarkColor, "#FFFFFF", 2.3); tx2 = mg + 16; }
            sbp.Append("BT /F2 8 Tf ").Append(Rgb("#5F6B76")).Append(" rg 1 0 0 1 ").Append(F(tx2)).Append(' ').Append(F(ph - top - 8)).Append(" Tm (").Append(PdfStr(title)).Append(") Tj ET\n");
            sbp.Append(Rgb(accent)).Append(" rg ").Append(F(mg)).Append(' ').Append(F(ph - top - 13)).Append(' ').Append(F(avail)).Append(" 0.8 re f\n");
            return top + 19;
        };
        Action colHead = null;
        Action startPage = delegate {
            StringBuilder sbp = new StringBuilder();
            st.Page = sbp; st.Pages.Add(sbp);
            st.Y = head(sbp);
            colHead();
        };
        colHead = delegate {
            StringBuilder sbp = st.Page;
            // zaglavlje kolona
            double yy = st.Y;
            string hbg = o.HeadBg == null ? "#EEF1F4" : o.HeadBg;
            if (hbg.Length > 0) { sbp.Append(Rgb(hbg)).Append(" rg ").Append(F(mg)).Append(' ').Append(F(ph - yy - hdrH)).Append(' ').Append(F(avail)).Append(' ').Append(F(hdrH)).Append(" re f\n"); }
            // 1.45.0: kolona sa svojom bojom (grad) - zaglavlje puna boja, bijeli tekst
            for (int c = 0; c < n; c++) { if (Has(cols[c].Hex)) { sbp.Append(Rgb(cols[c].Hex.TrimStart('H'))).Append(" rg ").Append(F(xs[c])).Append(' ').Append(F(ph - yy - hdrH)).Append(' ').Append(F(wid[c])).Append(' ').Append(F(hdrH)).Append(" re f\n"); } }
            if (o.HeadBox) {
                sbp.Append(Rgb(Has(o.HeadLine) ? o.HeadLine : "#C9D0D6")).Append(" RG 0.7 w ");
                for (int c = 0; c <= n; c++) { sbp.Append(F(xs[c])).Append(' ').Append(F(ph - yy)).Append(" m ").Append(F(xs[c])).Append(' ').Append(F(ph - yy - hdrH)).Append(" l "); }
                sbp.Append(F(mg)).Append(' ').Append(F(ph - yy)).Append(" m ").Append(F(mg + avail)).Append(' ').Append(F(ph - yy)).Append(" l S\n");
            }
            else if (o.Grid == 2) {
                sbp.Append(Rgb(Has(o.GridColor) ? o.GridColor : "#D3D8DE")).Append(" RG 0.5 w ");
                for (int c = 0; c <= n; c++) { sbp.Append(F(xs[c])).Append(' ').Append(F(ph - yy)).Append(" m ").Append(F(xs[c])).Append(' ').Append(F(ph - yy - hdrH)).Append(" l "); }
                sbp.Append(F(mg)).Append(' ').Append(F(ph - yy)).Append(" m ").Append(F(mg + avail)).Append(' ').Append(F(ph - yy)).Append(" l S\n");
            }
            sbp.Append(Rgb(Has(o.HeadLine) ? o.HeadLine : "#C9D0D6")).Append(" RG ").Append(F(o.HeadLineW > 0 ? o.HeadLineW : 0.6)).Append(" w ").Append(F(mg)).Append(' ').Append(F(ph - yy - hdrH)).Append(" m ").Append(F(mg + avail)).Append(' ').Append(F(ph - yy - hdrH)).Append(" l S\n");
            for (int c = 0; c < n; c++) {
                string[] ln = hLines[c]; int li = 0;
                foreach (string t in ln) {
                    double tw = TextW(t, true, fs);
                    string al = cols[c].Align ?? "";
                    double tx = string.Equals(al, "R", StringComparison.OrdinalIgnoreCase) ? xs[c + 1] - pad - tw
                              : (string.Equals(al, "C", StringComparison.OrdinalIgnoreCase) || cols[c].Pic) ? xs[c] + (wid[c] - tw) / 2 : xs[c] + pad;
                    double bs = yy + pad + (hRows - ln.Length) * lh + li * lh + fs * 0.9;
                    sbp.Append("BT /F2 ").Append(F(fs)).Append(" Tf ").Append(Rgb(Has(cols[c].Hex) ? "#FFFFFF" : Has(o.HeadFg) ? o.HeadFg : "#2B3138")).Append(" rg 1 0 0 1 ").Append(F(tx)).Append(' ').Append(F(ph - bs)).Append(" Tm (").Append(PdfStr(t)).Append(") Tj ET\n");
                    li++;
                }
            }
            st.Y = yy + hdrH;
            st.Zebra = 0;
        };
        Func<CerPdfRow, Meas> measure = delegate(CerPdfRow r) {
            string[][] cl = new string[n][];
            double rhMax = lh;
            for (int c = 0; c < n; c++) {
                if (cols[c].Pic) { string pk = Cell(r, c); if (pk.Length > 0 && imgs.ContainsKey(pk)) { rhMax = Math.Max(rhMax, picPt); } continue; }
                string t = Cell(r, c);
                string[] lines = t.Length == 0 ? new string[0] : SplitLines(t, false, fs, wid[c] - 2 * pad, cols[c].Wrap ? 4 : 2);
                cl[c] = lines;
                rhMax = Math.Max(rhMax, lines.Length * lh);
            }
            Meas m = new Meas(); m.Lines = cl; m.H = rhMax + 2 * pad;
            return m;
        };
        // analitika na prvoj strani; tabela ispod nje ako ima mjesta (zaglavlje i bar par redova), inace na sljedecoj strani
        if (o.Ana != null && ((o.Ana.Kpis != null && o.Ana.Kpis.Length > 0) || (o.Ana.Charts != null && o.Ana.Charts.Length > 0))) {
            Func<Pg> newPage = delegate {
                StringBuilder sbp = new StringBuilder();
                st.Page = sbp; st.Pages.Add(sbp);
                Pg pg = new Pg(); pg.Sb = sbp; pg.Y = head(sbp);
                return pg;
            };
            double yEnd;
            AnaDraw(o.Ana, newPage, ph, mg, avail, bottom, accent, shades, out yEnd);
            if (yEnd + 14 + hdrH + 6 * (lh + 2 * pad) <= bottom) {
                st.Page.Append(Rgb(accent)).Append(" rg ").Append(F(mg)).Append(' ').Append(F(ph - yEnd - 2 - 15)).Append(" 3 15 re f\n");
                st.Page.Append("BT /F2 12 Tf ").Append(Rgb("#1F2328")).Append(" rg 1 0 0 1 ").Append(F(mg + 9)).Append(' ').Append(F(ph - yEnd - 13)).Append(" Tm (").Append(PdfStr("Tabela")).Append(") Tj ET\n");
                st.Y = yEnd + 24;
                colHead();
            } else { startPage(); }
        } else { startPage(); }
        for (int part = 0; part < (o.Cols2 != null && o.Rows2 != null ? 2 : 1); part++) {
        if (part == 1) {
            // druga tabela: ispod prve ako ima mjesta (inace nova strana), naslov dijela, svoje kolone
            cols = o.Cols2; rows = o.Rows2; n = cols.Count;
            calcCols();
            StringBuilder sb2 = st.Page; double y2 = st.Y + 16;
            if (y2 + 22 + hdrH + 8 * (lh + 2 * pad) > bottom) { sb2 = new StringBuilder(); st.Page = sb2; st.Pages.Add(sb2); y2 = head(sb2) + 2; }      // nema mjesta ispod: nova strana
            if (Has(o.Title2)) {
                sb2.Append(Rgb(accent)).Append(" rg ").Append(F(mg)).Append(' ').Append(F(ph - y2 - 15)).Append(" 3 15 re f\n");
                sb2.Append("BT /F2 12 Tf ").Append(Rgb("#1F2328")).Append(" rg 1 0 0 1 ").Append(F(mg + 9)).Append(' ').Append(F(ph - y2 - 11.5)).Append(" Tm (").Append(PdfStr(o.Title2)).Append(") Tj ET\n");
                y2 += 22;
            }
            st.Y = y2;
            colHead();
        }
        int nRows = rows.Count;
        Meas nextM = null;
        for (int ri = 0; ri < nRows; ri++) {
            CerPdfRow r = rows[ri];
            if (r.Band != null) {
                double bh = lh + 2 * pad + 3;
                double need = bh + lh + 2 * pad;                                  // traka ne ostaje sama na dnu strane
                if (ri + 1 < nRows && rows[ri + 1].Band == null) { nextM = measure(rows[ri + 1]); need = bh + 2 + nextM.H; }
                if (st.Y + need > bottom) { startPage(); }
                StringBuilder sbb = st.Page; double yb = st.Y + 2;
                string bc = Has(r.Color) ? r.Color : accent;
                sbb.Append(Tint(bc, 0.14)).Append(" rg ").Append(F(mg)).Append(' ').Append(F(ph - yb - bh + 1)).Append(' ').Append(F(avail)).Append(' ').Append(F(bh - 1)).Append(" re f\n");
                sbb.Append(Rgb(bc)).Append(" rg ").Append(F(mg)).Append(' ').Append(F(ph - yb - bh + 1)).Append(" 3 ").Append(F(bh - 1)).Append(" re f\n");
                sbb.Append("BT /F2 ").Append(F(fs + 0.5)).Append(" Tf ").Append(Rgb("#1F2328")).Append(" rg 1 0 0 1 ").Append(F(mg + 9)).Append(' ').Append(F(ph - yb - pad - fs - 1)).Append(" Tm (").Append(PdfStr(r.Band)).Append(") Tj ET\n");
                st.Y = yb + bh;
                st.Zebra = 0;
                continue;
            }
            Meas mm = nextM != null ? nextM : measure(r); nextM = null;
            string[][] cls = mm.Lines; double rh = mm.H;
            if (st.Y + rh > bottom) { startPage(); }
            StringBuilder sb = st.Page; double yy = st.Y;
            string zbg = o.ZebraBg == null ? "#F7F9FA" : o.ZebraBg;
            if (st.Zebra % 2 == 1 && zbg.Length > 0) { sb.Append(Rgb(zbg)).Append(" rg ").Append(F(mg)).Append(' ').Append(F(ph - yy - rh)).Append(' ').Append(F(avail)).Append(' ').Append(F(rh)).Append(" re f\n"); }
            st.Zebra++;
            for (int c = 0; c < n; c++) {
                if (Has(cols[c].Hex) && cols[c].Hex[0] != 'H') { sb.Append(Tint(cols[c].Hex, r.Bold != null && c < r.Bold.Length && r.Bold[c] ? 0.15 : 0.07)).Append(" rg ").Append(F(xs[c])).Append(' ').Append(F(ph - yy - rh)).Append(' ').Append(F(wid[c])).Append(' ').Append(F(rh)).Append(" re f\n"); }
            }
            for (int c = 0; c < n; c++) {
                if (cols[c].Pic) {
                    string k = Cell(r, c);
                    Img im;
                    if (k.Length > 0 && imgs.TryGetValue(k, out im)) {
                        double sc = Math.Min(picPt / im.W, picPt / im.H);
                        double iw = im.W * sc; double ih = im.H * sc;
                        double ix = xs[c] + (wid[c] - iw) / 2; double iy = yy + (rh - ih) / 2;
                        sb.Append("q ").Append(F(iw)).Append(" 0 0 ").Append(F(ih)).Append(' ').Append(F(ix)).Append(' ').Append(F(ph - iy - ih)).Append(" cm /").Append(im.Name).Append(" Do Q\n");
                    }
                    continue;
                }
                string[] lines = cls[c];
                if (lines == null || lines.Length == 0) { continue; }
                string al = cols[c].Align ?? "";
                double ty0 = yy + (rh - lines.Length * lh) / 2;
                int li = 0;
                string col = (r.Colors != null && c < r.Colors.Length && Has(r.Colors[c])) ? r.Colors[c] : "#1F2328";
                string fnt = (r.Bold != null && c < r.Bold.Length && r.Bold[c]) ? "/F2" : "/F1";
                string rgb = Rgb(col);
                foreach (string t in lines) {
                    double tw = TextW(t, false, fs);
                    double tx = string.Equals(al, "R", StringComparison.OrdinalIgnoreCase) ? xs[c + 1] - pad - tw
                              : string.Equals(al, "C", StringComparison.OrdinalIgnoreCase) ? xs[c] + (wid[c] - tw) / 2 : xs[c] + pad;
                    sb.Append("BT ").Append(fnt).Append(' ').Append(F(fs)).Append(" Tf ").Append(rgb).Append(" rg 1 0 0 1 ").Append(F(tx)).Append(' ').Append(F(ph - ty0 - li * lh - fs * 0.9)).Append(" Tm (").Append(PdfStr(t)).Append(") Tj ET\n");
                    li++;
                }
            }
            if (o.Grid < 0) { sb.Append(Rgb("#E3E7EB")).Append(" RG 0.4 w ").Append(F(mg)).Append(' ').Append(F(ph - yy - rh)).Append(" m ").Append(F(mg + avail)).Append(' ').Append(F(ph - yy - rh)).Append(" l S\n"); }
            else if (o.Grid > 0) {
                sb.Append(Rgb(Has(o.GridColor) ? o.GridColor : "#D3D8DE")).Append(" RG 0.5 w ").Append(F(mg)).Append(' ').Append(F(ph - yy - rh)).Append(" m ").Append(F(mg + avail)).Append(' ').Append(F(ph - yy - rh)).Append(" l ");
                if (o.Grid == 2) { for (int c = 0; c <= n; c++) { sb.Append(F(xs[c])).Append(' ').Append(F(ph - yy)).Append(" m ").Append(F(xs[c])).Append(' ').Append(F(ph - yy - rh)).Append(" l "); } }
                sb.Append("S\n");
            }
            st.Y = yy + rh;
        }
        if (nRows == 0) {
            st.Page.Append("BT /F1 9 Tf ").Append(Rgb("#5F6B76")).Append(" rg 1 0 0 1 ").Append(F(mg)).Append(' ').Append(F(ph - st.Y - 16)).Append(" Tm (").Append(PdfStr("Nema redova.")).Append(") Tj ET\n");
        }
        }
        // podnozje: tekst lijevo, Strana i / n desno
        int np = st.Pages.Count;
        for (int i = 0; i < np; i++) {
            StringBuilder sbp = st.Pages[i];
            double fy = mg - 4;
            if (Has(o.MarkPath) && Has(o.MarkColor) && o.MarkWater) {
                // 1.33.0: vodeni zig sektora (preko sadrzaja, jedva vidljiv - /GW)
                double ws = Math.Min(260, avail * 0.42);
                sbp.Append("q /GW gs\n").Append(CerIcon.Pdf(o.MarkPath, pw - mg - ws - 6, ph - mg - 22 - ws, ws, ph, Rgb(o.MarkColor), 1.4)).Append("Q\n");
            }
            sbp.Append(Rgb("#D5DBE0")).Append(" RG 0.5 w ").Append(F(mg)).Append(' ').Append(F(fy + 9)).Append(" m ").Append(F(mg + avail)).Append(' ').Append(F(fy + 9)).Append(" l S\n");
            if (Has(o.Footer)) { sbp.Append("BT /F1 7 Tf ").Append(Rgb("#7A8590")).Append(" rg 1 0 0 1 ").Append(F(mg)).Append(' ').Append(F(fy)).Append(" Tm (").Append(PdfStr(o.Footer)).Append(") Tj ET\n"); }
            string pt = "Strana " + (i + 1).ToString(Inv) + " / " + np.ToString(Inv);
            double ptw = TextW(pt, false, 7);
            sbp.Append("BT /F1 7 Tf ").Append(Rgb("#7A8590")).Append(" rg 1 0 0 1 ").Append(F(pw - mg - ptw)).Append(' ').Append(F(fy)).Append(" Tm (").Append(PdfStr(pt)).Append(") Tj ET\n");
        }
        // fajl: objekti 1 katalog, 2 strane, 3-4 fontovi, 5 info, slike, pa za svaku stranu sadrzaj + strana
        Encoding lat = Encoding.GetEncoding(28591);
        using (MemoryStream ms = new MemoryStream()) {
            List<long> offs = new List<long>();
            Action<string> wr = delegate(string s) { byte[] bb = lat.GetBytes(s); ms.Write(bb, 0, bb.Length); };
            Action<int, string> obj = delegate(int id, string body) {
                while (offs.Count < id) { offs.Add(0); }
                offs[id - 1] = ms.Position; wr(id.ToString(Inv) + " 0 obj\n" + body + "\nendobj\n");
            };
            Action<int, string, byte[]> objStream = delegate(int id, string dict, byte[] data) {
                while (offs.Count < id) { offs.Add(0); }
                offs[id - 1] = ms.Position;
                wr(id.ToString(Inv) + " 0 obj\n<< " + dict + " /Length " + data.Length.ToString(Inv) + " >>\nstream\n");
                ms.Write(data, 0, data.Length);
                wr("\nendstream\nendobj\n");
            };
            wr("%PDF-1.4\n%"); ms.Write(new byte[] { 0xE2, 0xE3, 0xCF, 0xD3 }, 0, 4); wr("\n");
            int nextId = 6;
            foreach (string key in imgOrder) { imgs[key].Obj = nextId; nextId++; }
            int shId = nextId; nextId += shades.Count;
            StringBuilder kids = new StringBuilder();
            for (int i = 0; i < np; i++) { if (i > 0) { kids.Append(' '); } kids.Append((nextId + 2 * i + 1).ToString(Inv)).Append(" 0 R"); }
            obj(1, "<< /Type /Catalog /Pages 2 0 R >>");
            obj(2, "<< /Type /Pages /Kids [" + kids.ToString() + "] /Count " + np.ToString(Inv) + " >>");
            obj(3, "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding << /Type /Encoding /BaseEncoding /WinAnsiEncoding " + EncDiff + " >> >>");
            obj(4, "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold /Encoding << /Type /Encoding /BaseEncoding /WinAnsiEncoding " + EncDiff + " >> >>");
            string created = Has(o.Created) ? o.Created : DateTime.Now.ToString("yyyyMMddHHmmss", Inv);
            obj(5, "<< /Title " + HexU(title) + " /Producer " + HexU("Cer IT - Posalji-Izvjestaje.ps1") + " /CreationDate (D:" + created + ") >>");
            foreach (string key in imgOrder) {
                Img im = imgs[key];
                string cs = im.C == 1 ? "/DeviceGray" : (im.C == 4 ? "/DeviceCMYK /Decode [1 0 1 0 1 0 1 0]" : "/DeviceRGB");
                objStream(im.Obj, "/Type /XObject /Subtype /Image /Width " + im.W.ToString(Inv) + " /Height " + im.H.ToString(Inv) + " /ColorSpace " + cs + " /BitsPerComponent 8 /Filter /DCTDecode", im.Bytes);
            }
            for (int i = 0; i < shades.Count; i++) {
                obj(shId + i, "<< /ShadingType 2 /ColorSpace /DeviceRGB /Coords [0 1 1 0] /Function << /FunctionType 2 /Domain [0 1] /C0 [" + Rgb(shades[i][0]) + "] /C1 [" + Rgb(shades[i][1]) + "] /N 1 >> /Extend [true true] >>");
            }
            string xo = "";
            if (shades.Count > 0) {
                StringBuilder sh = new StringBuilder(" /Shading << ");
                for (int i = 0; i < shades.Count; i++) { if (i > 0) { sh.Append(' '); } sh.Append("/Sh").Append(i.ToString(Inv)).Append(' ').Append((shId + i).ToString(Inv)).Append(" 0 R"); }
                xo = sh.Append(" >>").ToString();
            }
            // 1.33.0: providnost za znak sektora (GW vodeni zig strane, GC / GD znak na kartici u boji / na bijeloj)
            if ((Has(o.MarkPath) && Has(o.MarkColor)) || (o.Ana != null && Has(o.Ana.MarkPath) && Has(o.Ana.MarkColor))) {
                xo += " /ExtGState << /GW << /Type /ExtGState /CA 0.07 /ca 0.07 >> /GC << /Type /ExtGState /CA 0.24 /ca 0.24 >> /GD << /Type /ExtGState /CA 0.12 /ca 0.12 >> >>";
            }
            if (imgOrder.Count > 0) {
                StringBuilder x = new StringBuilder(" /XObject << ");
                for (int i = 0; i < imgOrder.Count; i++) { Img im = imgs[imgOrder[i]]; if (i > 0) { x.Append(' '); } x.Append('/').Append(im.Name).Append(' ').Append(im.Obj.ToString(Inv)).Append(" 0 R"); }
                x.Append(" >>"); xo += x.ToString();
            }
            for (int i = 0; i < np; i++) {
                int cid = nextId + 2 * i;
                byte[] raw = lat.GetBytes(st.Pages[i].ToString());
                objStream(cid, "/Filter /FlateDecode", Zlib(raw));
                obj(cid + 1, "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 " + F(pw) + " " + F(ph) + "] /Resources << /Font << /F1 3 0 R /F2 4 0 R >>" + xo + " >> /Contents " + cid.ToString(Inv) + " 0 R >>");
            }
            long xref = ms.Position;
            int cnt = offs.Count + 1;
            wr("xref\n0 " + cnt.ToString(Inv) + "\n0000000000 65535 f \n");
            foreach (long of in offs) { wr(of.ToString("0000000000", Inv) + " 00000 n \n"); }
            wr("trailer\n<< /Size " + cnt.ToString(Inv) + " /Root 1 0 R /Info 5 0 R >>\nstartxref\n" + xref.ToString(Inv) + "\n%%EOF\n");
            File.WriteAllBytes(path, ms.ToArray());
        }
        return np;
    }
    // ---------- 1.31.0: strana Analitika (kartice i grafikoni) ----------
    // y se racuna odozgo (kao u tabeli); PDF y = ph - y
    static void Txt(StringBuilder sb, double ph, bool bold, double size, string color, double x, double yBase, string s) {
        if (string.IsNullOrEmpty(s)) { return; }
        sb.Append("BT ").Append(bold ? "/F2 " : "/F1 ").Append(F(size)).Append(" Tf ").Append(Rgb(color)).Append(" rg 1 0 0 1 ").Append(F(x)).Append(' ').Append(F(ph - yBase)).Append(" Tm (").Append(PdfStr(s)).Append(") Tj ET\n");
    }
    // tekst skracen na sirinu w (sa ...)
    static string Fit(string s, bool bold, double size, double w) {
        if (string.IsNullOrEmpty(s) || TextW(s, bold, size) <= w) { return s ?? ""; }
        string t = s;
        while (t.Length > 1 && TextW(t + "\u2026", bold, size) > w) { t = t.Substring(0, t.Length - 1); }
        return t.TrimEnd() + "\u2026";
    }
    // zaobljen pravougaonik (putanja bez bojenja); x, yTop odozgo
    static string RRect(double x, double yTop, double w, double h, double r, double ph) {
        r = Math.Max(0.0, Math.Min(r, Math.Min(w, h) / 2));
        double x0 = x, x1 = x + w, y1 = ph - yTop, y0 = ph - yTop - h, k = 0.5523 * r;
        StringBuilder p = new StringBuilder();
        p.Append(F(x0 + r)).Append(' ').Append(F(y0)).Append(" m ").Append(F(x1 - r)).Append(' ').Append(F(y0)).Append(" l ");
        p.Append(F(x1 - r + k)).Append(' ').Append(F(y0)).Append(' ').Append(F(x1)).Append(' ').Append(F(y0 + r - k)).Append(' ').Append(F(x1)).Append(' ').Append(F(y0 + r)).Append(" c ");
        p.Append(F(x1)).Append(' ').Append(F(y1 - r)).Append(" l ");
        p.Append(F(x1)).Append(' ').Append(F(y1 - r + k)).Append(' ').Append(F(x1 - r + k)).Append(' ').Append(F(y1)).Append(' ').Append(F(x1 - r)).Append(' ').Append(F(y1)).Append(" c ");
        p.Append(F(x0 + r)).Append(' ').Append(F(y1)).Append(" l ");
        p.Append(F(x0 + r - k)).Append(' ').Append(F(y1)).Append(' ').Append(F(x0)).Append(' ').Append(F(y1 - r + k)).Append(' ').Append(F(x0)).Append(' ').Append(F(y1 - r)).Append(" c ");
        p.Append(F(x0)).Append(' ').Append(F(y0 + r)).Append(" l ");
        p.Append(F(x0)).Append(' ').Append(F(y0 + r - k)).Append(' ').Append(F(x0 + r - k)).Append(' ').Append(F(y0)).Append(' ').Append(F(x0 + r)).Append(' ').Append(F(y0)).Append(" c h ");
        return p.ToString();
    }
    // luk kruga od ugla a0 do a1 (radijani, PDF koordinate, centar cx, cy) kao Bezier segmenti do 90 stepeni; bez pocetnog m
    static void Arc(StringBuilder sb, double cx, double cy, double r, double a0, double a1) {
        int segs = Math.Max(1, (int)Math.Ceiling(Math.Abs(a1 - a0) / (Math.PI / 2) - 1e-9));
        double d = (a1 - a0) / segs;
        for (int i = 0; i < segs; i++) {
            double ta = a0 + i * d, tb = ta + d, k = 4.0 / 3.0 * Math.Tan(d / 4);
            double c1x = cx + r * (Math.Cos(ta) - k * Math.Sin(ta)), c1y = cy + r * (Math.Sin(ta) + k * Math.Cos(ta));
            double c2x = cx + r * (Math.Cos(tb) + k * Math.Sin(tb)), c2y = cy + r * (Math.Sin(tb) - k * Math.Cos(tb));
            sb.Append(F(c1x)).Append(' ').Append(F(c1y)).Append(' ').Append(F(c2x)).Append(' ').Append(F(c2y)).Append(' ')
              .Append(F(cx + r * Math.Cos(tb))).Append(' ').Append(F(cy + r * Math.Sin(tb))).Append(" c ");
        }
    }
    static string Col(CerPdfAna a, int i, string accent) {
        if (a.Colors != null && a.Colors.Length > 0) { string c = a.Colors[i % a.Colors.Length]; if (Has(c)) { return c.StartsWith("#") ? c : "#" + c; } }
        return accent;
    }
    // krug (cetiri Bezierove krive) kao PDF putanja; y odozgo
    static string Circle(double cx, double cy, double r, double ph) {
        double k = 0.5523 * r, Y = ph - cy;
        return F(cx + r) + " " + F(Y) + " m " + F(cx + r) + " " + F(Y + k) + " " + F(cx + k) + " " + F(Y + r) + " " + F(cx) + " " + F(Y + r) + " c " +
               F(cx - k) + " " + F(Y + r) + " " + F(cx - r) + " " + F(Y + k) + " " + F(cx - r) + " " + F(Y) + " c " +
               F(cx - r) + " " + F(Y - k) + " " + F(cx - k) + " " + F(Y - r) + " " + F(cx) + " " + F(Y - r) + " c " +
               F(cx + k) + " " + F(Y - r) + " " + F(cx + r) + " " + F(Y - k) + " " + F(cx + r) + " " + F(Y) + " c ";
    }
    // 1.33.0: znak sektora u krugu (x, y gore lijevo, precnik dia); bg = boja kruga, fg = boja linija
    static void Badge(StringBuilder sb, string path, double x, double y, double dia, double ph, string bg, string fg, double stroke) {
        sb.Append(Rgb(bg)).Append(" rg ").Append(Circle(x + dia / 2, y + dia / 2, dia / 2, ph)).Append("f\n");
        double isz = dia * 0.6;
        sb.Append(CerIcon.Pdf(path, x + (dia - isz) / 2, y + (dia - isz) / 2, isz, ph, Rgb(fg), stroke));
    }
    // podrazumijevana paleta (Cerovo narandzasta, kao 1.31.0): Base, Deep, OnLbl, OnSub, OnBadge, Light, Dark, Line, Mark, MarkOff, Text, Border, Mid
    static readonly string[] DefPal = { "#F7931D", "#D4570A", "#FFF4E6", "#FFE9CF", "#C25A07", "#FFF3E6", "#B35C00", "#F2DCC4", "#FFE3C2", "#E9B985", "#B35C00", "#E6DFD7", "#E8740F" };
    static string[] PalOf(string[] p) { return (p != null && p.Length >= 13) ? p : null; }
    // prelaz (od, do) -> indeks /ShN (isti prelaz se koristi vise puta)
    static int ShadeId(List<string[]> shades, string a, string b) {
        for (int i = 0; i < shades.Count; i++) { if (shades[i][0] == a && shades[i][1] == b) { return i; } }
        shades.Add(new string[] { a, b });
        return shades.Count - 1;
    }
    static void ShadeFill(StringBuilder sb, string path, int si, double x, double yTop, double w, double h, double ph) {
        sb.Append("q ").Append(path).Append("W n ").Append(F(w)).Append(" 0 0 ").Append(F(h)).Append(' ').Append(F(x)).Append(' ').Append(F(ph - yTop - h))
          .Append(" cm /Sh").Append(si.ToString(Inv)).Append(" sh Q\n");
    }
    // 1.32.0: traka ispod naslova prve strane (zarada): kartica sa paletom u boji (prelaz), ostale svijetle. Vraca y ispod trake.
    static double StripDraw(StringBuilder sb, CerPdfKpi[] ks, double ph, double mg, double avail, double y, List<string[]> shades) {
        int n = 0; foreach (CerPdfKpi k in ks) { if (k != null) { n++; } }
        if (n == 0) { return y - 9; }
        double gap = 7, h = 31, w = Math.Min(176, (avail - gap * (n - 1)) / n);
        int c = 0;
        foreach (CerPdfKpi k in ks) {
            if (k == null) { continue; }
            double x = mg + c * (w + gap);
            string[] pal = PalOf(k.Pal);
            string path = RRect(x, y, w, h, 6, ph);
            string lc = "#6B7785", vc = "#1F2328", bbg = "#EEF1F4", bfg = "#33393F", sc = "#8A949E";
            if (pal != null) {
                ShadeFill(sb, path, ShadeId(shades, pal[0], pal[1]), x, y, w, h, ph);
                lc = pal[2]; vc = "#FFFFFF"; bbg = "#FFFFFF"; bfg = pal[4]; sc = pal[3];
            } else {
                sb.Append(Rgb("#F7F8FA")).Append(" rg ").Append(Rgb("#E3E7EB")).Append(" RG 0.7 w ").Append(path).Append("B\n");
            }
            Txt(sb, ph, true, 6.4, lc, x + 8, y + 10.5, Fit(k.Label ?? "", true, 6.4, w - 16));
            double vs = 11.5;
            string v = k.Value ?? "";
            double bw = Has(k.Badge) ? TextW(k.Badge, true, 6.2) + 8 : 0;
            double sw = Has(k.Badge) && Has(k.Sub) ? Math.Min(TextW(k.Sub, false, 6.2), 60) + 4 : 0;
            while (vs > 7.5 && TextW(v, true, vs) + (bw > 0 ? bw + 6 + sw : 0) > w - 16) { vs -= 0.5; }
            Txt(sb, ph, true, vs, vc, x + 8, y + 25, v);
            if (bw > 0) {
                double bx = x + 8 + TextW(v, true, vs) + 6;
                sb.Append(Rgb(bbg)).Append(" rg ").Append(RRect(bx, y + 17.6, bw, 9.4, 4.7, ph)).Append("f\n");
                Txt(sb, ph, true, 6.2, bfg, bx + 4, y + 24.4, k.Badge);
                if (sw > 0) { Txt(sb, ph, false, 6.2, sc, bx + bw + 4, y + 24.4, Fit(k.Sub, false, 6.2, x + w - 6 - (bx + bw + 4))); }
            }
            c++;
        }
        return y + h;
    }
    // Analitika: naslov, kartice (prva istaknuta; kartica sa paletom - Zarada - svojom bojom), grafikoni po dva u redu; nove strane po potrebi.
    static void AnaDraw(CerPdfAna a, Func<Pg> newPage, double ph, double mg, double avail, double bottom, string accent, List<string[]> shades, out double yEnd) {
        Pg p = newPage();
        StringBuilder sb = p.Sb; double y = p.Y + 2;
        string head = Has(a.Bar) ? a.Bar : accent;
        sb.Append(Rgb(head)).Append(" rg ").Append(F(mg)).Append(' ').Append(F(ph - y - 15)).Append(" 3 15 re f\n");
        Txt(sb, ph, true, 12, "#1F2328", mg + 9, y + 11, "Analitika");
        bool am = Has(a.MarkPath) && Has(a.MarkColor) && a.MarkStyle != "BEZ";
        double pillW = 0;
        if (am && Has(a.MarkName)) {
            // 1.33.0: znak i naziv sektora desno u naslovu Analitike
            pillW = TextW(a.MarkName, true, 7.5) + 30;
            double px0 = mg + avail - pillW;
            sb.Append(Rgb("#FFFFFF")).Append(" rg ").Append(Rgb(a.MarkColor)).Append(" RG 0.8 w ").Append(RRect(px0, y - 1, pillW, 17, 8.5, ph)).Append("B\n");
            Badge(sb, a.MarkPath, px0 + 2.5, y + 1.5, 12, ph, a.MarkColor, "#FFFFFF", 2.3);
            Txt(sb, ph, true, 7.5, a.MarkColor, px0 + 19, y + 10.6, a.MarkName);
        }
        if (Has(a.Sub)) {
            double sx = mg + 9 + TextW("Analitika", true, 12) + 10;
            Txt(sb, ph, false, 8, "#6B7785", sx, y + 11, Fit(a.Sub, false, 8, mg + avail - sx - (pillW > 0 ? pillW + 8 : 0)));
        }
        y += 26;
        // kartice
        CerPdfKpi[] ks = a.Kpis ?? new CerPdfKpi[0];
        string[] tp = PalOf(a.Pal) ?? DefPal;
        string style = Has(a.Style) ? a.Style.ToUpperInvariant() : "ISTAKNUTA";
        double rad = a.Radius > 0 ? Math.Max(2.0, Math.Min(12.0, a.Radius * 0.57)) : 8;
        int per = avail > 700 ? 5 : 4;
        double gap = 8, cw = (avail - gap * (per - 1)) / per;
        bool anyBadge = false; foreach (CerPdfKpi k in ks) { if (k != null && Has(k.Badge)) { anyBadge = true; } }
        double chh = anyBadge ? 66 : 54;
        for (int i = 0; i < ks.Length; i++) {
            CerPdfKpi k = ks[i];
            if (k == null) { continue; }
            int c = i % per;
            if (c == 0 && i > 0) { y += chh + gap; }
            if (c == 0 && y + chh > bottom) { p = newPage(); sb = p.Sb; y = p.Y + 4; }
            double x = mg + c * (cw + gap);
            string[] own = PalOf(k.Pal);
            bool prof = own != null;
            string[] pal = own ?? tp;
            bool filled = style != "MINIMAL" && (i == 0 || prof || style == "SVE");
            string path = RRect(x, y, cw, chh, rad, ph);
            string lc, vc, sc, bbg, bfg, mk;
            if (filled) {
                ShadeFill(sb, path, ShadeId(shades, pal[0], pal[1]), x, y, cw, chh, ph);
                lc = pal[2]; vc = "#FFFFFF"; sc = pal[3]; bbg = "#FFFFFF"; bfg = pal[4]; mk = pal[8];
            } else {
                string bg = "#FFFFFF", bd = tp[11], bar = null; bool top = false;
                if (style == "MINIMAL") { if (prof) { bg = pal[5]; bd = pal[7]; } bar = (i == 0 || prof) ? pal[12] : tp[7]; }
                else if (style == "TONIRANE") { bg = tp[5]; bd = tp[7]; bar = tp[0]; top = true; }
                sb.Append(Rgb(bg)).Append(" rg ").Append(Rgb(bd)).Append(" RG 0.8 w ").Append(path).Append("B\n");
                if (bar != null) {
                    // traka u boji (gore / lijevo), odsjecena zaobljenim okvirom
                    sb.Append("q ").Append(path).Append("W n ").Append(Rgb(bar)).Append(" rg ");
                    if (top) { sb.Append(F(x)).Append(' ').Append(F(ph - y - 2.4)).Append(' ').Append(F(cw)).Append(" 2.4 re f Q\n"); }
                    else { sb.Append(F(x)).Append(' ').Append(F(ph - y - chh)).Append(" 2.8 ").Append(F(chh)).Append(" re f Q\n"); }
                }
                lc = "#6B7785"; sc = "#8A949E"; bfg = pal[6]; mk = pal[9];
                vc = (style == "MINIMAL" && (i == 0 || prof)) ? pal[10] : "#1F2328";
                bbg = (style == "TONIRANE" || (style == "MINIMAL" && prof)) ? "#FFFFFF" : pal[5];
            }
            // 1.33.0: znak sektora na kartici (BEDZ u uglu umjesto natpisa, VODENI dolje desno, UZ_NAZIV ispred naziva)
            string ms = am ? (a.MarkStyle ?? "BEDZ") : "";
            if (ms == "VODENI") {
                double ws = chh * 0.95;
                sb.Append("q ").Append(path).Append("W n ").Append(filled ? "/GC gs\n" : "/GD gs\n")
                  .Append(CerIcon.Pdf(a.MarkPath, x + cw - ws * 0.78, y + chh - ws * 0.8, ws, ph, Rgb(filled ? "#FFFFFF" : a.MarkColor), 1.7)).Append("Q\n");
            }
            // natpis CEROVO u uglu (razmak slova)
            double mw = 0;
            if (ms == "BEDZ") {
                mw = 15;
                Badge(sb, a.MarkPath, x + cw - 8 - mw, y + 5, mw, ph, filled ? "#FFFFFF" : a.MarkColor, filled ? a.MarkColor : "#FFFFFF", 2.3);
            } else if (!a.NoMark) {
                mw = TextW("CEROVO", true, 5.2) + 0.9 * 5;
                sb.Append("BT /F2 5.2 Tf 0.9 Tc ").Append(Rgb(mk)).Append(" rg 1 0 0 1 ").Append(F(x + cw - 8 - mw)).Append(' ').Append(F(ph - y - 12)).Append(" Tm (CEROVO) Tj 0 Tc ET\n");
            }
            double lx = x + 9;
            if (ms == "UZ_NAZIV") { sb.Append(CerIcon.Pdf(a.MarkPath, x + 9, y + 6.6, 8.4, ph, Rgb(filled ? "#FFFFFF" : a.MarkColor), 2.2)); lx = x + 20; }
            string[] ll = SplitLines(k.Label ?? "", true, 7, cw - 16 - (lx - x - 9) - (mw > 0 ? mw + 6 : 0), 2);
            for (int li = 0; li < ll.Length; li++) { Txt(sb, ph, true, 7, lc, li == 0 ? lx : x + 9, y + 13 + li * 8.6, ll[li]); }
            double vs = 15;
            while (vs > 8.5 && TextW(k.Value ?? "", true, vs) > cw - 18) { vs -= 0.5; }
            Txt(sb, ph, true, vs, vc, x + 9, y + 39, k.Value ?? "");
            if (Has(k.Badge)) {
                double bw = TextW(k.Badge, true, 6.3) + 8;
                sb.Append(Rgb(bbg)).Append(" rg ").Append(RRect(x + 9, y + chh - 17, bw, 9.5, 4.75, ph)).Append("f\n");
                Txt(sb, ph, true, 6.3, bfg, x + 13, y + chh - 10.3, k.Badge);
                Txt(sb, ph, false, 6.3, sc, x + 9 + bw + 4, y + chh - 10.3, Fit(k.Sub, false, 6.3, cw - bw - 24));
            }
        }
        if (ks.Length > 0) { y += chh + 14; }
        // grafikoni: dva u redu
        CerPdfChart[] chs = a.Charts ?? new CerPdfChart[0];
        double gw = (avail - 12) / 2, gh = 172;
        int ci = 0;
        foreach (CerPdfChart ch in chs) {
            if (ch == null || ch.Vals == null || ch.Vals.Length == 0) { continue; }
            int c = ci % 2;
            if (c == 0 && ci > 0) { y += gh + 10; }
            if (c == 0 && y + gh > bottom) { p = newPage(); sb = p.Sb; y = p.Y + 4; }
            string bc = ch.Profit ? (Has(a.ProfitBar) ? a.ProfitBar : "#14A06F") : head;
            Chart(sb, ch, a, mg + c * (gw + 12), y, gw, gh, ph, bc);
            ci++;
        }
        if (ci > 0) { y += gh + 14; }
        yEnd = y;
    }
    static void Chart(StringBuilder sb, CerPdfChart ch, CerPdfAna a, double x, double y, double w, double h, double ph, string accent) {
        sb.Append("1 1 1 rg ").Append(Rgb("#E3E7EB")).Append(" RG 0.7 w ").Append(RRect(x, y, w, h, 6, ph)).Append("B\n");
        Txt(sb, ph, true, 8.2, "#33393F", x + 10, y + 15, Fit(ch.Title ?? "", true, 8.2, w - 20));
        double ix = x + 10, iy = y + 24, iw = w - 20, ih = h - 32;
        int n = ch.Vals.Length;
        string[] cats = ch.Cats ?? new string[0];
        string[] lbl = ch.Labels ?? new string[0];
        Func<int, string> cat = delegate(int i) { return i < cats.Length ? (cats[i] ?? "") : ""; };
        Func<int, string> lab = delegate(int i) { return i < lbl.Length ? (lbl[i] ?? "") : ch.Vals[i].ToString("0.##", Inv); };
        double max = 0, sum = 0;
        for (int i = 0; i < n; i++) { max = Math.Max(max, ch.Vals[i]); sum += Math.Max(0, ch.Vals[i]); }
        string t = (ch.Type ?? "bar").ToLowerInvariant();
        if (t == "pie" || t == "doughnut") {
            if (sum <= 0) { return; }
            double r = Math.Min(ih / 2 - 2, iw * 0.21);
            double cx = ix + r + 4, cy = ph - (iy + ih / 2);
            double ang = Math.PI / 2;
            for (int i = 0; i < n; i++) {
                double v = Math.Max(0, ch.Vals[i]);
                if (v <= 0) { continue; }
                double d = -2 * Math.PI * v / sum;
                sb.Append(Rgb(Col(a, i, accent))).Append(" rg ");
                if (Math.Abs(d) >= 2 * Math.PI - 1e-6) {
                    sb.Append(F(cx + r)).Append(' ').Append(F(cy)).Append(" m "); Arc(sb, cx, cy, r, 0, 2 * Math.PI); sb.Append("h f\n");
                } else {
                    sb.Append(F(cx)).Append(' ').Append(F(cy)).Append(" m ").Append(F(cx + r * Math.Cos(ang))).Append(' ').Append(F(cy + r * Math.Sin(ang))).Append(" l ");
                    Arc(sb, cx, cy, r, ang, ang + d); sb.Append("h f\n");
                }
                ang += d;
            }
            // tanke bijele linije izmedju dijelova
            if (n > 1) {
                sb.Append("1 1 1 RG 0.8 w ");
                ang = Math.PI / 2;
                for (int i = 0; i < n; i++) {
                    double v = Math.Max(0, ch.Vals[i]); if (v <= 0) { continue; }
                    sb.Append(F(cx)).Append(' ').Append(F(cy)).Append(" m ").Append(F(cx + r * Math.Cos(ang))).Append(' ').Append(F(cy + r * Math.Sin(ang))).Append(" l S ");
                    ang += -2 * Math.PI * v / sum;
                }
                sb.Append('\n');
            }
            if (t == "doughnut" || t == "pie") {
                double hr = t == "doughnut" ? r * 0.58 : r * 0.42;
                sb.Append("1 1 1 rg ").Append(F(cx + hr)).Append(' ').Append(F(cy)).Append(" m "); Arc(sb, cx, cy, hr, 0, 2 * Math.PI); sb.Append("h f\n");
            }
            // legenda
            double lx = ix + 2 * r + 18, lw = ix + iw - lx;
            double rowh = Math.Min(13, ih / Math.Max(1, n));
            double ly = iy + (ih - rowh * n) / 2;
            for (int i = 0; i < n; i++) {
                double yy = ly + i * rowh;
                sb.Append(Rgb(Col(a, i, accent))).Append(" rg ").Append(RRect(lx, yy + rowh / 2 - 3.2, 6.4, 6.4, 1.6, ph)).Append("f\n");
                string pl = lab(i);
                double pw2 = TextW(pl, true, 7);
                Txt(sb, ph, true, 7, "#1F2328", ix + iw - pw2, yy + rowh / 2 + 2.5, pl);
                Txt(sb, ph, false, 7, "#33393F", lx + 11, yy + rowh / 2 + 2.5, Fit(cat(i), false, 7, lw - 11 - pw2 - 8));
            }
            return;
        }
        if (t == "bar") {
            double rowh = Math.Min(15, ih / Math.Max(1, n));
            double lw = 0, vw = 0;
            for (int i = 0; i < n; i++) { lw = Math.Max(lw, TextW(cat(i), false, 7)); vw = Math.Max(vw, TextW(lab(i), true, 7)); }
            lw = Math.Min(lw, iw * 0.36); vw = Math.Min(vw, iw * 0.24);
            double bx = ix + lw + 8, bw = iw - lw - 8 - vw - 8;
            for (int i = 0; i < n; i++) {
                double yy = iy + i * rowh, mid = yy + rowh / 2;
                Txt(sb, ph, false, 7, "#33393F", ix, mid + 2.5, Fit(cat(i), false, 7, lw));
                sb.Append(Rgb("#EEF1F4")).Append(" rg ").Append(RRect(bx, mid - 3, bw, 6, 3, ph)).Append("f\n");
                double fw = max > 0 ? Math.Max(1.5, bw * Math.Max(0, ch.Vals[i]) / max) : 1.5;
                sb.Append(Rgb(accent)).Append(" rg ").Append(RRect(bx, mid - 3, fw, 6, 3, ph)).Append("f\n");
                string vl = lab(i);
                Txt(sb, ph, true, 7, "#1F2328", ix + iw - TextW(vl, true, 7), mid + 2.5, vl);
            }
            return;
        }
        // col / line: osnova i vrh, oznake ispod (svaka k-ta kad ih je mnogo)
        double py = iy + 8, phh = ih - 24, base0 = py + phh;
        if (max <= 0) { max = 1; }
        sb.Append(Rgb("#D5DBE0")).Append(" RG 0.5 w ").Append(F(ix)).Append(' ').Append(F(ph - base0)).Append(" m ").Append(F(ix + iw)).Append(' ').Append(F(ph - base0)).Append(" l S\n");
        sb.Append(Rgb("#EEF1F4")).Append(" RG 0.5 w ").Append(F(ix)).Append(' ').Append(F(ph - py)).Append(" m ").Append(F(ix + iw)).Append(' ').Append(F(ph - py)).Append(" l S\n");
        double slot = iw / n;
        int every = 1;
        double catW = 0; for (int i = 0; i < n; i++) { catW = Math.Max(catW, TextW(cat(i), false, 6)); }
        while (every < n && catW + 4 > slot * every) { every++; }
        if (t == "line") {
            StringBuilder ln = new StringBuilder(); StringBuilder ar = new StringBuilder();
            for (int i = 0; i < n; i++) {
                double px = ix + slot * (i + 0.5), pyv = base0 - phh * Math.Max(0, ch.Vals[i]) / max;
                ln.Append(F(px)).Append(' ').Append(F(ph - pyv)).Append(i == 0 ? " m " : " l ");
                if (i == 0) { ar.Append(F(px)).Append(' ').Append(F(ph - base0)).Append(" m "); }
                ar.Append(F(px)).Append(' ').Append(F(ph - pyv)).Append(" l ");
                if (i == n - 1) { ar.Append(F(px)).Append(' ').Append(F(ph - base0)).Append(" l h "); }
            }
            sb.Append(Tint(accent, 0.14)).Append(" rg ").Append(ar.ToString()).Append("f\n");
            sb.Append(Rgb(accent)).Append(" RG 1.3 w 1 J 1 j ").Append(ln.ToString()).Append("S 0 J 0 j\n");
            if (n <= 31) {
                for (int i = 0; i < n; i++) {
                    double px = ix + slot * (i + 0.5), pyv = base0 - phh * Math.Max(0, ch.Vals[i]) / max;
                    sb.Append(Rgb(accent)).Append(" rg ").Append(F(px + 1.6)).Append(' ').Append(F(ph - pyv)).Append(" m "); Arc(sb, px, ph - pyv, 1.6, 0, 2 * Math.PI); sb.Append("h f\n");
                }
            }
            // najveca vrijednost (oznaka iznad tacke)
            int im = 0; for (int i = 1; i < n; i++) { if (ch.Vals[i] > ch.Vals[im]) { im = i; } }
            string ml = lab(im); double mlw = TextW(ml, true, 6.3);
            double mx = Math.Max(ix, Math.Min(ix + iw - mlw, ix + slot * (im + 0.5) - mlw / 2));
            Txt(sb, ph, true, 6.3, "#1F2328", mx, base0 - phh * Math.Max(0, ch.Vals[im]) / max - 4, ml);
        } else {
            double bwc = Math.Min(28, slot * 0.62);
            for (int i = 0; i < n; i++) {
                double v = Math.Max(0, ch.Vals[i]), bh = phh * v / max;
                double bx = ix + slot * i + (slot - bwc) / 2;
                if (bh > 0.5) { sb.Append(Rgb(accent)).Append(" rg ").Append(RRect(bx, base0 - bh, bwc, bh, Math.Min(2.5, bh / 2), ph)).Append("f\n"); }
                if (n <= 14) {
                    string vl = lab(i); double vlw = TextW(vl, true, 6);
                    if (vlw <= slot + 6) { Txt(sb, ph, true, 6, "#1F2328", ix + slot * i + (slot - vlw) / 2, base0 - bh - 3, vl); }
                }
            }
        }
        for (int i = 0; i < n; i += every) {
            string cl = Fit(cat(i), false, 6, slot * every - 3);
            double cw = TextW(cl, false, 6);
            double cx = Math.Max(ix, Math.Min(ix + iw - cw, ix + slot * (i + 0.5) - cw / 2));
            Txt(sb, ph, false, 6, "#6B7785", cx, base0 + 9, cl);
        }
    }
    static string HexU(string s) {
        StringBuilder sb = new StringBuilder("<FEFF");
        foreach (byte b in Encoding.BigEndianUnicode.GetBytes(s ?? "")) { sb.Append(b.ToString("X2")); }
        return sb.Append('>').ToString();
    }
}
// 1.33.0 / Cer IT 3.67.0: obiljezja sektora - vektorske ikonice (SVG putanja, 24 x 24) za mejl (PNG sa providnoscu, bez
// System.Drawing: linije se crtaju po udaljenosti od duzi, glatke ivice i okrugli krajevi), PDF (iste linije kao PDF operatori)
// i Excel (PNG). Putanja: M L H V C S Q T A Z (velika = apsolutno, mala = relativno).
public static class CerIcon {
    static readonly CultureInfo Inv = CultureInfo.InvariantCulture;
    // putanja -> potputevi (x0, y0, x1, y1, ...) u jedinicama 24 x 24
    public static List<double[]> Flatten(string d) {
        List<double[]> res = new List<double[]>();
        List<double> cur = null;
        if (string.IsNullOrEmpty(d)) { return res; }
        List<string> tk = new List<string>();
        MatchCollection mc = Regex.Matches(d, @"[MmLlHhVvCcSsQqTtAaZz]|[-+]?(?:\d+\.?\d*|\.\d+)(?:[eE][-+]?\d+)?");
        foreach (Match m in mc) { tk.Add(m.Value); }
        int i = 0; char cmd = 'M';
        double x = 0, y = 0, sx = 0, sy = 0, lcx = 0, lcy = 0; char last = ' ';
        while (i < tk.Count) {
            if (char.IsLetter(tk[i][0])) { cmd = tk[i][0]; i++; }
            bool rel = char.IsLower(cmd);
            char up = char.ToUpperInvariant(cmd);
            if (up == 'Z') {
                if (cur != null && cur.Count >= 2) { cur.Add(sx); cur.Add(sy); res.Add(cur.ToArray()); }
                cur = null; x = sx; y = sy; last = 'Z';
                continue;
            }
            int need = up == 'H' || up == 'V' ? 1 : up == 'M' || up == 'L' || up == 'T' ? 2 : up == 'S' || up == 'Q' ? 4 : up == 'C' ? 6 : up == 'A' ? 7 : 0;
            if (need == 0 || i + need > tk.Count) { break; }
            double[] a = new double[need];
            bool bad = false;
            for (int k = 0; k < need; k++) { if (char.IsLetter(tk[i + k][0])) { bad = true; break; } a[k] = double.Parse(tk[i + k], Inv); }
            if (bad) { break; }
            i += need;
            double ox = rel ? x : 0, oy = rel ? y : 0;
            if (up == 'M') {
                if (cur != null && cur.Count >= 4) { res.Add(cur.ToArray()); }
                x = ox + a[0]; y = oy + a[1]; sx = x; sy = y;
                cur = new List<double>(); cur.Add(x); cur.Add(y);
                cmd = rel ? 'l' : 'L';                               // sljedeci parovi su linije
                last = 'M'; continue;
            }
            if (cur == null) { cur = new List<double>(); cur.Add(x); cur.Add(y); sx = x; sy = y; }
            if (up == 'L') { x = ox + a[0]; y = oy + a[1]; cur.Add(x); cur.Add(y); }
            else if (up == 'H') { x = (rel ? x : 0) + a[0]; cur.Add(x); cur.Add(y); }
            else if (up == 'V') { y = (rel ? y : 0) + a[0]; cur.Add(x); cur.Add(y); }
            else if (up == 'C' || up == 'S') {
                double c1x, c1y, c2x, c2y, ex, ey;
                if (up == 'C') { c1x = ox + a[0]; c1y = oy + a[1]; c2x = ox + a[2]; c2y = oy + a[3]; ex = ox + a[4]; ey = oy + a[5]; }
                else {
                    if (last == 'C' || last == 'S') { c1x = 2 * x - lcx; c1y = 2 * y - lcy; } else { c1x = x; c1y = y; }
                    c2x = ox + a[0]; c2y = oy + a[1]; ex = ox + a[2]; ey = oy + a[3];
                }
                Cubic(cur, x, y, c1x, c1y, c2x, c2y, ex, ey);
                lcx = c2x; lcy = c2y; x = ex; y = ey;
            } else if (up == 'Q' || up == 'T') {
                double qx, qy, ex, ey;
                if (up == 'Q') { qx = ox + a[0]; qy = oy + a[1]; ex = ox + a[2]; ey = oy + a[3]; }
                else {
                    if (last == 'Q' || last == 'T') { qx = 2 * x - lcx; qy = 2 * y - lcy; } else { qx = x; qy = y; }
                    ex = ox + a[0]; ey = oy + a[1];
                }
                Cubic(cur, x, y, x + 2.0 / 3 * (qx - x), y + 2.0 / 3 * (qy - y), ex + 2.0 / 3 * (qx - ex), ey + 2.0 / 3 * (qy - ey), ex, ey);
                lcx = qx; lcy = qy; x = ex; y = ey;
            } else if (up == 'A') {
                double ex = ox + a[5], ey = oy + a[6];
                Arc(cur, x, y, a[0], a[1], a[2], a[3] != 0, a[4] != 0, ex, ey);
                x = ex; y = ey;
            }
            last = up;
        }
        if (cur != null && cur.Count >= 4) { res.Add(cur.ToArray()); }
        return res;
    }
    static void Cubic(List<double> c, double x0, double y0, double x1, double y1, double x2, double y2, double x3, double y3) {
        int n = 14;
        for (int k = 1; k <= n; k++) {
            double t = (double)k / n, u = 1 - t;
            c.Add(u * u * u * x0 + 3 * u * u * t * x1 + 3 * u * t * t * x2 + t * t * t * x3);
            c.Add(u * u * u * y0 + 3 * u * u * t * y1 + 3 * u * t * t * y2 + t * t * t * y3);
        }
    }
    // SVG luk (krajnje tacke) -> tacke na elipsi
    static void Arc(List<double> c, double x1, double y1, double rx, double ry, double phiDeg, bool large, bool sweep, double x2, double y2) {
        if (rx == 0 || ry == 0) { c.Add(x2); c.Add(y2); return; }
        rx = Math.Abs(rx); ry = Math.Abs(ry);
        double phi = phiDeg * Math.PI / 180, cp = Math.Cos(phi), sp = Math.Sin(phi);
        double dx = (x1 - x2) / 2, dy = (y1 - y2) / 2;
        double x1p = cp * dx + sp * dy, y1p = -sp * dx + cp * dy;
        double lam = x1p * x1p / (rx * rx) + y1p * y1p / (ry * ry);
        if (lam > 1) { double s = Math.Sqrt(lam); rx *= s; ry *= s; }
        double num = rx * rx * ry * ry - rx * rx * y1p * y1p - ry * ry * x1p * x1p;
        double den = rx * rx * y1p * y1p + ry * ry * x1p * x1p;
        double co = den == 0 ? 0 : Math.Sqrt(Math.Max(0, num / den));
        if (large == sweep) { co = -co; }
        double cxp = co * rx * y1p / ry, cyp = -co * ry * x1p / rx;
        double cx = cp * cxp - sp * cyp + (x1 + x2) / 2, cy = sp * cxp + cp * cyp + (y1 + y2) / 2;
        double th1 = Math.Atan2((y1p - cyp) / ry, (x1p - cxp) / rx);
        double th2 = Math.Atan2((-y1p - cyp) / ry, (-x1p - cxp) / rx);
        double dth = th2 - th1;
        if (sweep && dth < 0) { dth += 2 * Math.PI; }
        if (!sweep && dth > 0) { dth -= 2 * Math.PI; }
        int n = Math.Max(4, (int)Math.Ceiling(Math.Abs(dth) / (Math.PI / 18)));
        for (int k = 1; k <= n; k++) {
            double t = th1 + dth * k / n;
            double px = rx * Math.Cos(t), py = ry * Math.Sin(t);
            c.Add(cp * px - sp * py + cx); c.Add(sp * px + cp * py + cy);
        }
    }
    static void Hex(string h, out int r, out int g, out int b) {
        h = (h ?? "").TrimStart('#');
        if (h.Length == 8) { h = h.Substring(2); }
        if (h.Length != 6) { r = g = b = 0; return; }
        r = Convert.ToInt32(h.Substring(0, 2), 16); g = Convert.ToInt32(h.Substring(2, 2), 16); b = Convert.ToInt32(h.Substring(4, 2), 16);
    }
    // PNG (RGBA, providno): ikonica velicine size * iconFrac na sredini; stroke = debljina linije u jedinicama 24;
    // bg = boja kruga ispod (null = bez kruga), bgAlpha providnost kruga.
    public static byte[] Png(string d, int size, string color, double alpha, double stroke, string bg, double bgAlpha, double iconFrac) {
        int n = Math.Max(4, Math.Min(1024, size));
        double isz = n * iconFrac, ox = (n - isz) / 2, oy = (n - isz) / 2, k = isz / 24.0;
        List<double[]> paths = Flatten(d);
        List<double> seg = new List<double>();
        foreach (double[] p in paths) { for (int i = 0; i + 3 < p.Length; i += 2) { seg.Add(ox + p[i] * k); seg.Add(oy + p[i + 1] * k); seg.Add(ox + p[i + 2] * k); seg.Add(oy + p[i + 3] * k); } }
        double[] s = seg.ToArray();
        double hw = stroke * k / 2;
        int cr, cg, cb, br = 0, bgc = 0, bb = 0;
        Hex(color, out cr, out cg, out cb);
        bool hasBg = !string.IsNullOrEmpty(bg);
        if (hasBg) { Hex(bg, out br, out bgc, out bb); }
        double R = n / 2.0, cx = n / 2.0, cy = n / 2.0;
        byte[] raw = new byte[n * (n * 4 + 1)];
        for (int py = 0; py < n; py++) {
            int row = py * (n * 4 + 1); raw[row] = 0;
            for (int px = 0; px < n; px++) {
                double fx = px + 0.5, fy = py + 0.5;
                double ar = 0, ag = 0, ab = 0, aa = 0;                          // predmnozeno
                if (hasBg) {
                    double dc = Math.Sqrt((fx - cx) * (fx - cx) + (fy - cy) * (fy - cy));
                    double cov = Math.Max(0, Math.Min(1, R - 0.25 - dc + 0.5)) * bgAlpha;
                    ar = br * cov; ag = bgc * cov; ab = bb * cov; aa = cov;
                }
                double md = double.MaxValue;
                for (int j = 0; j < s.Length; j += 4) {
                    double x0 = s[j], y0 = s[j + 1], vx = s[j + 2] - x0, vy = s[j + 3] - y0;
                    double ll = vx * vx + vy * vy, t = 0;
                    if (ll > 0) { t = ((fx - x0) * vx + (fy - y0) * vy) / ll; if (t < 0) { t = 0; } else if (t > 1) { t = 1; } }
                    double qx = x0 + t * vx - fx, qy = y0 + t * vy - fy, dd = qx * qx + qy * qy;
                    if (dd < md) { md = dd; }
                }
                double ic = s.Length == 0 ? 0 : Math.Max(0, Math.Min(1, hw + 0.5 - Math.Sqrt(md))) * alpha;
                ar = cr * ic + ar * (1 - ic); ag = cg * ic + ag * (1 - ic); ab = cb * ic + ab * (1 - ic); aa = ic + aa * (1 - ic);
                int o = row + 1 + px * 4;
                if (aa > 0) { raw[o] = (byte)Math.Round(ar / aa); raw[o + 1] = (byte)Math.Round(ag / aa); raw[o + 2] = (byte)Math.Round(ab / aa); }
                raw[o + 3] = (byte)Math.Round(aa * 255);
            }
        }
        return Encode(n, n, raw);
    }
    static readonly uint[] CrcT = MakeCrc();
    static uint[] MakeCrc() {
        uint[] t = new uint[256];
        for (uint n = 0; n < 256; n++) { uint c = n; for (int k = 0; k < 8; k++) { c = (c & 1) != 0 ? 0xEDB88320u ^ (c >> 1) : c >> 1; } t[n] = c; }
        return t;
    }
    static void Chunk(Stream o, string type, byte[] data) {
        byte[] len = BitConverter.GetBytes(data.Length); Array.Reverse(len); o.Write(len, 0, 4);
        byte[] tb = Encoding.ASCII.GetBytes(type); o.Write(tb, 0, 4); o.Write(data, 0, data.Length);
        uint c = 0xFFFFFFFFu;
        foreach (byte b in tb) { c = CrcT[(c ^ b) & 0xFF] ^ (c >> 8); }
        foreach (byte b in data) { c = CrcT[(c ^ b) & 0xFF] ^ (c >> 8); }
        byte[] cb = BitConverter.GetBytes(c ^ 0xFFFFFFFFu); Array.Reverse(cb); o.Write(cb, 0, 4);
    }
    static byte[] Encode(int w, int h, byte[] raw) {
        MemoryStream o = new MemoryStream();
        o.Write(new byte[] { 0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A }, 0, 8);
        byte[] ih = new byte[13];
        byte[] wb = BitConverter.GetBytes(w); Array.Reverse(wb); Array.Copy(wb, 0, ih, 0, 4);
        byte[] hb = BitConverter.GetBytes(h); Array.Reverse(hb); Array.Copy(hb, 0, ih, 4, 4);
        ih[8] = 8; ih[9] = 6; ih[10] = 0; ih[11] = 0; ih[12] = 0;
        Chunk(o, "IHDR", ih);
        MemoryStream z = new MemoryStream();
        z.WriteByte(0x78); z.WriteByte(0x9C);
        using (DeflateStream ds = new DeflateStream(z, CompressionMode.Compress, true)) { ds.Write(raw, 0, raw.Length); }
        uint a = 1, b2 = 0;
        foreach (byte v in raw) { a = (a + v) % 65521; b2 = (b2 + a) % 65521; }
        uint ad = (b2 << 16) | a;
        byte[] adb = BitConverter.GetBytes(ad); Array.Reverse(adb); z.Write(adb, 0, 4);
        Chunk(o, "IDAT", z.ToArray());
        Chunk(o, "IEND", new byte[0]);
        return o.ToArray();
    }
    // PDF operatori: ikonica u kvadratu (x, y) gore lijevo, stranica size (tacke), visina strane ph; linija u boji (r g b), okrugli krajevi
    public static string Pdf(string d, double x, double y, double size, double ph, string rgb, double stroke) {
        StringBuilder sb = new StringBuilder();
        double k = size / 24.0;
        sb.Append("q ").Append(rgb).Append(" RG ").Append((stroke * k).ToString("0.###", Inv)).Append(" w 1 J 1 j\n");
        foreach (double[] p in Flatten(d)) {
            for (int i = 0; i + 1 < p.Length; i += 2) {
                sb.Append((x + p[i] * k).ToString("0.###", Inv)).Append(' ').Append((ph - y - p[i + 1] * k).ToString("0.###", Inv)).Append(i == 0 ? " m " : " l ");
            }
            sb.Append("S\n");
        }
        sb.Append("Q\n");
        return sb.ToString();
    }
}
'@
}
$PdfExtFlat = New-Object System.Collections.Generic.List[int]
foreach ($k in $PdfExt.Keys) { $PdfExtFlat.Add([int]$k); foreach ($x in $PdfExt[$k]) { $PdfExtFlat.Add([int]$x) } }
[CerPdf]::Init([int[]]$PdfWR, [int[]]$PdfWB, $PdfExtFlat.ToArray(), $PdfEncDiff)

# Tabela u PDF. $cols: lista @{ Head; Align = L / R / C; Pic = $true (slika artikla); Wrap = $true (smije se lomiti u vise redova) }
# $rows: lista @{ Cells = string[] (kod slike: kljuc slike ili '') ; Bold; Colors } ili @{ Band = tekst trake; Color = '#RRGGBB' } (naslov grupe)
# $o: Title, Sub, Firm (desno gore), Right, Footer (lijevo dole), Landscape, Font (pt), PicPt (velicina slike u pt), Pics (kljuc -> @{ Bytes }), Accent.
# Vraca broj strana.
# Analitika (@{ Title; Subtitle; Kpis; Charts }) -> CerPdfAna za prvu stranu PDF-a (1.31.0 / Cer IT 3.64.0). Brojevi kao u tabeli
# (1.234,56); udio (pie / doughnut) u %, bar najveci prvi. Isti kod je u Posalji-Izvjestaje.ps1 i u Cer IT-u.
# 1.32.0 / Cer IT 3.66.0: $look (Get-AnaLook u skripti) = tema, stil, zaobljenje, natpis CEROVO, boje grafikona; kartica Zarada
# (Profit) svojom paletom. Bez $look izgled je kao 1.31.0.
function ConvertTo-PdfPal($p) {
    if ($null -eq $p) { return $null }
    return [string[]]@($p.Base, $p.Deep, $p.OnLbl, $p.OnSub, $p.OnBadge, $p.Light, $p.Dark, $p.Line, $p.Mark, $p.MarkOff, $p.Text, $p.Border, $p.Mid)
}
function ConvertTo-PdfAna($ana, $look = $null) {
    if ($null -eq $ana) { return $null }
    $cul = [Globalization.CultureInfo]::GetCultureInfo('de-DE')
    $a = New-Object CerPdfAna
    $a.Title = [string]$ana.Title; $a.Sub = [string]$ana.Subtitle
    $kl = New-Object 'System.Collections.Generic.List[CerPdfKpi]'
    foreach ($k in @($ana.Kpis)) {
        if ($null -eq $k) { continue }
        if ($k.Profit -and $null -ne $look -and -not $look.Zarada) { continue }
        $x = New-Object CerPdfKpi
        $x.Label = [string]$k.Label
        $x.Value = $(if ($k.Int) { ([decimal]$k.Value).ToString('N0', $cul) } else { ([decimal]$k.Value).ToString('N2', $cul) })
        if ($null -ne $k.SubPct -and $k.SubText) { $x.Badge = ([decimal]$k.SubPct).ToString('0.0', $cul) + ' %'; $x.Sub = [string]$k.SubText }
        if ($k.Profit -and $null -ne $look) { $x.Pal = ConvertTo-PdfPal $(if ([decimal]$k.Value -lt 0) { $look.Loss } else { $look.P }) }
        $kl.Add($x)
    }
    $a.Kpis = $kl.ToArray()
    $cl = New-Object 'System.Collections.Generic.List[CerPdfChart]'
    foreach ($ch in @($ana.Charts)) {
        if ($null -eq $ch) { continue }
        if ($ch.Profit -and $null -ne $look -and -not $look.Zarada) { continue }
        $vals = [double[]]@(@($ch.Vals) | ForEach-Object { [double]$_ })
        $cats = [string[]]@(@($ch.Cats) | ForEach-Object { [string]$_ })
        if ($vals.Count -eq 0) { continue }
        if ([string]$ch.Type -eq 'bar') { [array]::Reverse($vals); [array]::Reverse($cats) }       # u Excelu obrnutim redom, ovdje najveci prvi
        $pct = (@('pie', 'doughnut') -contains [string]$ch.Type)
        $sum = [double]0; $int = $true
        foreach ($v in $vals) { $sum += [Math]::Max(0, $v); if ($v -ne [Math]::Truncate($v)) { $int = $false } }
        $lb = New-Object 'string[]' $vals.Count
        for ($i = 0; $i -lt $vals.Count; $i++) {
            $lb[$i] = $(if ($pct) { $(if ($sum -gt 0) { ([Math]::Round($vals[$i] / $sum * 100, 1)).ToString('0.0', $cul) + ' %' } else { '' }) }
                        elseif ($int) { ([decimal]$vals[$i]).ToString('N0', $cul) } else { ([decimal]$vals[$i]).ToString('N2', $cul) })
        }
        $x = New-Object CerPdfChart
        $x.Type = [string]$ch.Type; $x.Title = [string]$ch.Title; $x.Cats = $cats; $x.Vals = $vals; $x.Labels = $lb; $x.Profit = [bool]$ch.Profit
        $cl.Add($x)
    }
    $a.Charts = $cl.ToArray()
    $a.Colors = [string[]]@($ChartColors | ForEach-Object { '#' + ([string]$_).TrimStart('#') })
    if ($null -ne $look) {
        $a.Pal = ConvertTo-PdfPal $look.T; $a.Style = [string]$look.Stil; $a.Radius = [double]$look.Ugao; $a.NoMark = -not $look.Logo
        $a.ProfitBar = [string]$look.P.Mid
        if ($look.Explicit) { $a.Bar = [string]$look.T.Solid; $a.Colors = [string[]]@($look.T.Chart | ForEach-Object { '#' + ([string]$_).TrimStart('#') }) }
        if ($null -ne $look.Sek) { $a.MarkPath = [string]$look.Sek.Path; $a.MarkColor = [string]$look.MarkCol; $a.MarkName = [string]$look.Sek.Name; $a.MarkStyle = [string]$look.Ikona }   # 1.33.0
    }
    return $a
}
# 1.32.0: traka sa zaradom ispod naslova prve strane PDF-a ($pi = Get-ProfitInfo): Zarada (RUC) sa marzom u boji zarade, nabavna
# vrijednost (RUC na nabavnu) i prodaja bez PDV
function ConvertTo-PdfStrip($pi, $look) {
    if ($null -eq $pi) { return $null }
    $cul = [Globalization.CultureInfo]::GetCultureInfo('de-DE')
    $l = $(if ($null -ne $look) { $look } else { Get-AnaLook $null })
    $list = New-Object 'System.Collections.Generic.List[CerPdfKpi]'
    $z = New-Object CerPdfKpi
    $z.Label = $(if ($pi.Ruc -lt 0) { 'Ukupan gubitak (RUC)' } else { 'Ukupna zarada (RUC)' }); $z.Value = ([decimal]$pi.Ruc).ToString('N2', $cul)
    if ($null -ne $pi.Marza) { $z.Badge = ([decimal]$pi.Marza).ToString('0.0', $cul) + ' %'; $z.Sub = 'marža' }
    $z.Pal = ConvertTo-PdfPal $(if ($pi.Ruc -lt 0) { $l.Loss } else { $l.P })
    $list.Add($z)
    $n = New-Object CerPdfKpi
    $n.Label = 'Nabavna vrijednost'; $n.Value = ([decimal]$pi.Nab).ToString('N2', $cul)
    if ($null -ne $pi.NaNab) { $n.Badge = ([decimal]$pi.NaNab).ToString('0.0', $cul) + ' %'; $n.Sub = 'RUC na nabavnu' }
    $list.Add($n)
    $b = New-Object CerPdfKpi
    $b.Label = 'Prodaja bez PDV'; $b.Value = ([decimal]$pi.Bez).ToString('N2', $cul)
    $list.Add($b)
    return $list.ToArray()
}
function Write-CerPdf([string]$path, $cols, $rows, $o) {
    $mkC = { param($cc)
        $cl = New-Object 'System.Collections.Generic.List[CerPdfCol]'
        foreach ($c in @($cc)) {
            $x = New-Object CerPdfCol
            $x.Head = [string]$c.Head; $x.Align = [string]$c.Align; $x.Pic = [bool]$c.Pic; $x.Wrap = [bool]$c.Wrap; $x.Hex = [string]$c.Hex
            $cl.Add($x)
        }
        return , $cl }
    $mkR = { param($rr)
    $rl = New-Object 'System.Collections.Generic.List[CerPdfRow]'
    foreach ($r in $rr) {
        $x = New-Object CerPdfRow
        if ($null -ne $r.Band) { $x.Band = [string]$r.Band; $x.Color = [string]$r.Color }
        else {
            $x.Cells = [string[]]@($r.Cells)
            if ($r.Bold) { $x.Bold = [bool[]]@($r.Bold) }
            if ($r.Colors) { $x.Colors = [string[]]@($r.Colors) }
        }
        $rl.Add($x)
    }
    return , $rl }
    $cl = & $mkC $cols; $rl = & $mkR $rows
    $po = New-Object CerPdfOpt
    if ($null -ne $o.Next) { $po.Cols2 = & $mkC $o.Next.Cols; $po.Rows2 = & $mkR $o.Next.Rows; $po.Title2 = [string]$o.Next.Title }      # 1.44.0
    $po.Title = [string]$o.Title; $po.Sub = [string]$o.Sub; $po.Firm = [string]$o.Firm; $po.Right = [string]$o.Right; $po.Footer = [string]$o.Footer
    $po.Accent = [string]$o.Accent; $po.Created = [string]$o.Created; $po.Landscape = [bool]$o.Landscape
    $tl = $(if ($null -ne $o.Tbl) { $o.Tbl } else { $TblLook })                       # 3.72.0 / 1.37.0: izgled tabele
    if ($null -ne $tl) {
        $po.Accent = [string]$tl.Base; $po.HeadBg = [string]$tl.HeadBg; $po.HeadFg = [string]$tl.HeadFg; $po.HeadLine = [string]$tl.HeadLine; $po.HeadLineW = [double]$tl.HeadLineW
        $po.ZebraBg = $(if ($tl.Zebra) { [string]$tl.ZebraBg } else { '' }); $po.GridColor = [string]$tl.Grid
        $po.Grid = $(if ($tl.Linije -eq 'MREZA') { 2 } elseif ($tl.Linije -eq 'REDOVI') { 1 } else { 0 })
        $po.HeadBox = [bool]$tl.HeadBox                                                  # 3.74.0 / 1.38.0: okvir zaglavlja, gustina
        if ($tl.PdfFont -gt 0) { $po.Font = [double]$tl.PdfFont; $po.Pad = [double]$tl.PdfPad }
    }
    $fh = $(if ($null -ne $o.FirmHead) { $o.FirmHead } else { $FirmHead })            # 3.74.0 / 1.38.0: zaglavlje firme
    if ($null -ne $fh -and [int]$fh.Mode -gt 0) {
        $po.FirmHead = [int]$fh.Mode; $po.FirmTextA = [string]$fh.TextA; $po.FirmTextB = [string]$fh.TextB
        if ($null -ne $fh.Jpg -and $fh.Jpg.Bytes -is [byte[]]) { $po.FirmLogo = $fh.Jpg.Bytes }
    }
    if ($null -ne $o.Ana) { $po.Ana = ConvertTo-PdfAna $o.Ana $o.Look }               # 1.31.0: strana Analitika (1.32.0: izgled iz pravila)
    if ($null -ne $o.Strip) { $po.Strip = ConvertTo-PdfStrip $o.Strip $o.Look }       # 1.32.0: traka sa zaradom ispod naslova
    if ($null -ne $o.Look -and $null -ne $o.Look.Sek) {                                 # 1.33.0: obiljezje sektora (i vodeni zig uz VODENI)
        $po.MarkPath = [string]$o.Look.Sek.Path; $po.MarkColor = [string]$o.Look.MarkCol; $po.MarkName = [string]$o.Look.Sek.Name; $po.MarkWater = ($o.Look.Ikona -eq 'VODENI')
    }
    if ($o.Font) { $po.Font = [double]$o.Font }
    if ($o.PicPt) { $po.PicPt = [double]$o.PicPt }
    if ($null -ne $o.Pics) {
        $keys = @($o.Pics.Keys)
        $po.PicKeys = [string[]]$keys
        $po.PicBytes = New-Object 'byte[][]' $keys.Count
        for ($i = 0; $i -lt $keys.Count; $i++) {                               # bez $( ) - niz bajtova se ne razvija u PowerShell objekte
            $pb = $o.Pics[$keys[$i]]
            if ($pb -is [byte[]]) { $po.PicBytes[$i] = $pb } elseif ($null -ne $pb -and $pb.Bytes -is [byte[]]) { $po.PicBytes[$i] = $pb.Bytes }
        }
    }
    return [CerPdf]::Write($path, $cl, $rl, $po)
}

# =====================================================================
#  PRATI ARTIKAL (acTip = PRATI) - 1.26.0, Cer IT 3.58.0
# =====================================================================
# Prate se izabrani artikli (acParametri.identi) i artikli klasifikacija pravila (acKlasifikacije; Samo aktivni / Samo webshop
# vaze za artikle iz klasifikacija). Svaki izvjestaj donosi promjene od prethodnog poslatog izvjestaja:
#   - dogadjaji iz dokumenata (stavke poslije oznake anQId): PRODAJA (izdavalac = objekat, vrste prodaje), ULAZ (primalac =
#     objekat, ostale vrste: prijem, kalkulacija, prenos...), NARUDZBA (stavke narudzbenica skladista = objekat);
#   - promjene stanja (poredjenje sa snimkom iz zadnjeg poslatog izvjestaja, dbo._Izvjestaji_Pracenje): ZALIHA (po objektu
#     ili zbir; opciono samo prelaz granice), CIJENA (sa PDV po objektu; opciono najmanja promjena u %), AKCIJA (akcijski
#     popust i trajanje), ARTIKAL (naziv, klasifikacija, aktivan, webshop, zakljucana cijena, slika).
# Prvi izvjestaj (i artikal tek dodat u pracenje) = Pocetno stanje; dogadjaji iz dokumenata od danas.
# Snimak i oznake se upisuju TEK poslije uspjesnog slanja po rasporedu ili "Posalji odmah" primaocima pravila (Save-WatchState);
# Pregled, -DryRun i slanje na drugu adresu ne pomjeraju praćenje. Tabele pravi SETUP - Cer IT pracenje artikala.
# Prilog: PDF (Write-CerPdf, bez stampaca), Excel ili oba; kolone po izboru (i Slika artikla).
$WatchEvents = [ordered]@{
    'POCETNO'  = @{ Label = 'Početno stanje';  Color = '#0F7B8A' }
    'PRODAJA'  = @{ Label = 'Prodaja';         Color = '#1D9E75' }
    'ULAZ'     = @{ Label = 'Ulaz na zalihu';  Color = '#378ADD' }
    'NARUDZBA' = @{ Label = 'Narudžba';        Color = '#7F77DD' }
    'ZALIHA'   = @{ Label = 'Promjena zalihe'; Color = '#C77C12' }
    'CIJENA'   = @{ Label = 'Promjena cijene'; Color = '#D85A30' }
    'AKCIJA'   = @{ Label = 'Akcija';          Color = '#C2185B' }
    'ARTIKAL'  = @{ Label = 'Izmjena artikla'; Color = '#5B6B7F' }
}
# kolone priloga: kljuc -> @(zaglavlje, vrsta); isti kljucevi kao $RepWatchCols u Cer IT (acKolone)
$WatchCols = [ordered]@{
    'Dogadjaj'      = @('Događaj', 'text')
    'Ident'         = @('Ident', 'text')
    'Slika'         = @('Slika', 'pic')
    'Naziv'         = @('Naziv', 'wrap')
    'Klasifikacija' = @('Klasifikacija', 'text')
    'JM'            = @('JM', 'text')
    'Objekat'       = @('Objekat', 'wrap')
    'Opis'          = @('Opis promjene', 'wrap')
    'Staro'         = @('Staro', 'mixed')
    'Novo'          = @('Novo', 'mixed')
    'Razlika'       = @('Razlika', 'num')
    'RazlikaPct'    = @('Promjena %', 'pct')
    'Dokument'      = @('Dokument', 'text')
    'Vrsta'         = @('Vrsta dokumenta', 'wrap')
    'Datum'         = @('Datum dokumenta', 'date')
    'Partner'       = @('Kupac / dobavljač', 'wrap')
    'Kolicina'      = @('Količina', 'num')
    'Cijena'        = @('Cijena (sa PDV)', 'money')
    'Vrijednost'    = @('Vrijednost (sa PDV)', 'money')
    'ZalihaSada'    = @('Zaliha sada', 'num')
    'CijenaSada'    = @('Cijena sada (sa PDV)', 'money')
    'Brend'         = @('Brend', 'text')
    'Proizvodjac'   = @('Proizvođač', 'text')
    'Dobavljac'     = @('Primarni dobavljač', 'wrap')
    'Barkod'        = @('Barkod', 'text')
    'Korisnik'      = @('Korisnik', 'text')
    'Vrijeme'       = @('Vrijeme promjene', 'datetime')
}
$WatchDefaultCols = @('Dogadjaj', 'Ident', 'Slika', 'Naziv', 'Objekat', 'Opis', 'Staro', 'Novo', 'Dokument', 'Partner', 'Kolicina', 'Vrijednost', 'Vrijeme')
$WatchMaxArt = 5000                         # najvise artikala u pracenju (izabrani + iz klasifikacija)
$WatchMaxRows = 5000                        # najvise redova dogadjaja iz dokumenata po vrsti (ostatak u sljedecem izvjestaju)
$WatchCul = [Globalization.CultureInfo]::GetCultureInfo('de-DE')            # 1.234,56 - brojevi u PDF-u i tekstu
$WatchInv = [Globalization.CultureInfo]::InvariantCulture

$sqlWatch = @'
SET NOCOUNT ON;
-- Prati artikal (1.26.0): artikli u pracenju, trenutno stanje po objektima, snimak iz zadnjeg poslatog izvjestaja i stavke
-- dokumenata / narudzbenica poslije oznake (anQId). Samo citanje.
DECLARE @w TABLE (w varchar(30) COLLATE DATABASE_DEFAULT PRIMARY KEY);
INSERT INTO @w (w)
SELECT DISTINCT LTRIM(RTRIM(x.i.value('.', 'varchar(30)'))) FROM @skl.nodes('/r/i') x(i)
WHERE LTRIM(RTRIM(x.i.value('.', 'varchar(30)'))) <> '';
DECLARE @v TABLE (v varchar(4) COLLATE DATABASE_DEFAULT PRIMARY KEY);
INSERT INTO @v (v)
SELECT DISTINCT LTRIM(RTRIM(x.i.value('.', 'varchar(4)'))) FROM @vrs.nodes('/r/i') x(i)
WHERE LTRIM(RTRIM(x.i.value('.', 'varchar(4)'))) <> '';
DECLARE @a TABLE (i varchar(30) COLLATE DATABASE_DEFAULT PRIMARY KEY, izbor bit NOT NULL);
INSERT INTO @a (i, izbor)
SELECT si.acIdent, 1 FROM dbo.tHE_SetItem si
WHERE si.acIdent IN (SELECT LTRIM(RTRIM(x.i.value('.', 'varchar(30)'))) FROM @ids.nodes('/r/i') x(i));
INSERT INTO @a (i, izbor)
SELECT si.acIdent, 0 FROM dbo.tHE_SetItem si
WHERE (si.acClassif IN (SELECT LTRIM(RTRIM(x.i.value('.', 'varchar(60)'))) FROM @cle.nodes('/r/i') x(i))
       OR EXISTS (SELECT 1 FROM @clp.nodes('/r/i') y(i) WHERE si.acClassif LIKE LTRIM(RTRIM(y.i.value('.', 'varchar(60)')))))
  AND (@akt = 0 OR si.acActive = 'T')
  AND (@web = 0 OR si.acWebShopItem = 'T')
  AND NOT EXISTS (SELECT 1 FROM @a a WHERE a.i = si.acIdent);
DECLARE @n int = (SELECT COUNT(*) FROM @a);
DECLARE @mm int = (SELECT MAX(anQId) FROM dbo.tHE_MoveItem);
DECLARE @mo int = (SELECT MAX(anQId) FROM dbo.tHE_OrderItem);
DECLARE @dan date = CAST(GETDATE() AS date);
DECLARE @mvq int = NULL, @ovq int = NULL, @prov datetime = NULL, @poc datetime = NULL;
SELECT @mvq = anMoveQId, @ovq = anOrderQId, @prov = adProvjera, @poc = adPocetak FROM dbo._Izvjestaji_PracenjeOznake WHERE anPravilo = @pr;
IF @mvq > @mm SET @mvq = NULL;                                  -- oznaka veca od zadnje stavke (vracena baza): ponovo od danas
IF @ovq > @mo SET @ovq = NULL;
-- 0) pregled
SELECT @n AS Artikala, (SELECT COUNT(*) FROM @a WHERE izbor = 1) AS Izabrano, ISNULL(@mm, 0) AS MaxMove, ISNULL(@mo, 0) AS MaxOrder,
       GETDATE() AS Sada, (SELECT COUNT(*) FROM @w) AS Objekata, @prov AS Provjera, @poc AS Pocetak,
       CAST(CASE WHEN @prov IS NULL THEN 1 ELSE 0 END AS bit) AS Prvi;
IF @n > @maxArt RETURN;
DECLARE @u TABLE (id int PRIMARY KEY, n nvarchar(300));
INSERT INTO @u (id, n)
SELECT x.anUserId, MIN(CAST(ISNULL(NULLIF(LTRIM(RTRIM(x.acSubject)), ''), x.acUserId) AS nvarchar(300))) FROM dbo.tPA_User x GROUP BY x.anUserId;
-- 1) artikli
SELECT si.acIdent AS Ident, ISNULL(si.acName, '') AS Naziv, LTRIM(RTRIM(ISNULL(si.acClassif, ''))) AS Klasifikacija, ISNULL(si.acUM, '') AS JM,
       CAST(ISNULL(DATALENGTH(si.acPicture), 0) AS int) AS SlikaB,
       ISNULL(br.acValue, N'') AS Brend, LTRIM(RTRIM(ISNULL(si.acFieldSA, ''))) AS Proizvodjac,
       CAST(CASE WHEN LTRIM(RTRIM(ISNULL(si.acSupplier, ''))) = '' THEN N''
                 ELSE LTRIM(RTRIM(si.acSupplier)) + ISNULL(N' - ' + NULLIF(LTRIM(RTRIM(sd.acName2)), ''), N'') END AS nvarchar(300)) AS Dobavljac,
       ISNULL(bc.acCode, '') AS Barkod,
       ISNULL(si.acActive, '') AS Aktivan, ISNULL(si.acWebShopItem, '') AS Webshop,
       CAST(CASE WHEN si.anMaxRebate = 0 THEN 1 ELSE 0 END AS bit) AS Zakljucana,
       CAST(NULLIF(si.anSalePrice, 0) AS decimal(19, 4)) AS CijenaSa, CAST(NULLIF(si.anRTPrice, 0) AS decimal(19, 4)) AS CijenaBez,
       CAST(CASE WHEN si.anDiscount > 0 THEN si.anDiscount END AS decimal(9, 4)) AS Popust,
       CAST(CASE WHEN si.anDiscount > 0 THEN si.adDiscountBegin END AS date) AS PopustOd,
       CAST(CASE WHEN si.anDiscount > 0 THEN si.adDiscountEnd END AS date) AS PopustDo,
       si.adTimeChg AS Vrijeme, ISNULL(u.n, N'') AS Korisnik, a.izbor AS Izabran
FROM @a a
    JOIN dbo.tHE_SetItem si ON si.acIdent = a.i
    LEFT JOIN (SELECT ai.acIdent, MAX(CAST(ai.acValue AS nvarchar(200))) AS acValue
               FROM dbo._atributi_identi ai JOIN dbo._atributi_sifarnik s ON s.anQid = ai.anQidAtributa
               WHERE s.acName = 'Brend' AND ai.acIdent IN (SELECT i FROM @a)
               GROUP BY ai.acIdent) br ON br.acIdent = si.acIdent
    LEFT JOIN (SELECT b.acIdent, MIN(b.acCode) AS acCode FROM dbo.tHE_SetItemExtItemSubj b
               WHERE b.acIdent IN (SELECT i FROM @a) GROUP BY b.acIdent) bc ON bc.acIdent = si.acIdent
    LEFT JOIN dbo.tHE_SetSubj sd ON sd.acSubject = si.acSupplier
    LEFT JOIN @u u ON u.id = si.anUserChg
ORDER BY si.acIdent;
-- 2) trenutno stanje po objektima: zaliha, cijena (0 = bez cijene), akcijski popust
SELECT a.i AS Ident, w.w AS Objekat,
       CAST(s.anStock AS decimal(19, 6)) AS Zaliha, s.adTimeChg AS VrijemeZal, ISNULL(us.n, N'') AS KorisnikZal,
       CAST(NULLIF(p.anSalePrice, 0) AS decimal(19, 4)) AS CijenaSa, CAST(NULLIF(p.anRTPrice, 0) AS decimal(19, 4)) AS CijenaBez,
       CAST(CASE WHEN p.anDiscount > 0 THEN p.anDiscount END AS decimal(9, 4)) AS Popust,
       CAST(CASE WHEN p.anDiscount > 0 THEN p.adDiscountBegin END AS date) AS PopustOd,
       CAST(CASE WHEN p.anDiscount > 0 THEN p.adDiscountEnd END AS date) AS PopustDo,
       p.adTimeChg AS VrijemeCij, ISNULL(up.n, N'') AS KorisnikCij
FROM @a a
    CROSS JOIN @w w
    LEFT JOIN dbo.tHE_Stock s ON s.acIdent = a.i AND s.acWarehouse = w.w
    LEFT JOIN dbo.tHE_SetItemPriceForWrh p ON p.acIdent = a.i AND p.acWarehouse = w.w
    LEFT JOIN @u us ON us.id = s.anUserChg
    LEFT JOIN @u up ON up.id = p.anUserChg
WHERE s.acIdent IS NOT NULL OR p.acIdent IS NOT NULL
ORDER BY a.i, w.w;
-- 3) snimak iz zadnjeg poslatog izvjestaja (acObjekat '' = artikal: zbir zalihe, cijena iz sifarnika, osobine)
SELECT acIdent AS Ident, acObjekat AS Objekat, anZaliha AS Zaliha, anCijenaSa AS CijenaSa, anCijenaBez AS CijenaBez, anPopust AS Popust,
       adPopustOd AS PopustOd, adPopustDo AS PopustDo, acNaziv AS Naziv, acKlasif AS Klasifikacija, acAktivan AS Aktivan, acWebshop AS Webshop,
       anZakljucana AS Zakljucana, anSlikaB AS SlikaB
FROM dbo._Izvjestaji_Pracenje
WHERE anPravilo = @pr;
-- 4) stavke dokumenata: prodaja (izdavalac = objekat, vrste prodaje) i ulaz (primalac = objekat, ostale vrste)
SELECT TOP (@top)
       e.Ev AS Dogadjaj, mi.acIdent AS Ident, CASE WHEN e.Ev = 'PRODAJA' THEN m.acIssuer ELSE m.acReceiver END AS Objekat,
       ISNULL(NULLIF(LTRIM(RTRIM(m.acKeyView)), ''), m.acKey) AS Dokument, m.acDocType AS VrstaKod, ISNULL(dt.acName, '') AS VrstaNaziv,
       m.adDate AS Datum, x.p AS Partner, ISNULL(sp.acName2, '') AS PartnerNaziv,
       CAST(mi.anQty AS decimal(19, 4)) AS Kolicina, CAST(mi.anPVForPay AS decimal(19, 2)) AS Vrijednost,
       CAST(mi.anPVVATBase AS decimal(19, 2)) AS BezPDV, mi.adTimeIns AS Vrijeme, ISNULL(u.n, N'') AS Korisnik, mi.anQId AS QId
FROM dbo.tHE_MoveItem mi
    JOIN dbo.tHE_Move m ON m.acKey = mi.acKey
    CROSS APPLY (SELECT CASE WHEN @evD = 1 AND m.acIssuer IN (SELECT w FROM @w) AND m.acDocType IN (SELECT v FROM @v)
                                  AND (@fisk = 0 OR ISNULL(m.acFiskPrintNo, '') <> '') THEN 'PRODAJA'
                             WHEN @evU = 1 AND m.acReceiver IN (SELECT w FROM @w) AND m.acDocType NOT IN (SELECT v FROM @v) THEN 'ULAZ'
                        END AS Ev) e
    CROSS APPLY (SELECT CASE WHEN e.Ev = 'PRODAJA' THEN m.acReceiver ELSE m.acIssuer END AS p) x
    LEFT JOIN dbo.tPA_SetDocType dt ON dt.acDocType = m.acDocType
    LEFT JOIN dbo.tHE_SetSubj sp ON sp.acSubject = x.p
    LEFT JOIN @u u ON u.id = mi.anUserIns
WHERE (@evD = 1 OR @evU = 1)
  AND mi.acIdent IN (SELECT i FROM @a)
  AND mi.anQId <= @mm
  AND ((@mvq IS NOT NULL AND mi.anQId > @mvq) OR (@mvq IS NULL AND m.adDate >= @dan)
       -- 1.41.0: Fiskalizovan DA - racun fiskalizovan poslije zadnjeg izvjestaja (stavka je od ranije, pa je oznaka vec prosla)
       OR (@fisk = 1 AND e.Ev = 'PRODAJA' AND @mvq IS NOT NULL AND @prov IS NOT NULL AND mi.anQId <= @mvq
           AND m.adDate >= DATEADD(day, -45, @prov) AND COALESCE(m.adTimeFiscal, m.adTimeChg) > @prov))
  AND e.Ev IS NOT NULL
ORDER BY mi.anQId
OPTION (RECOMPILE);
-- 5) stavke narudzbenica (skladiste narudzbenice = objekat)
SELECT TOP (@top)
       'NARUDZBA' AS Dogadjaj, oi.acIdent AS Ident, o.acWarehouse AS Objekat,
       ISNULL(NULLIF(LTRIM(RTRIM(o.acKeyView)), ''), o.acKey) AS Dokument, o.acDocType AS VrstaKod, ISNULL(dt.acName, '') AS VrstaNaziv,
       o.adDate AS Datum, o.acReceiver AS Partner, ISNULL(sp.acName2, '') AS PartnerNaziv,
       CAST(oi.anQty AS decimal(19, 4)) AS Kolicina, CAST(oi.anPVForPay AS decimal(19, 2)) AS Vrijednost,
       CAST(oi.anPVVATBase AS decimal(19, 2)) AS BezPDV, oi.adTimeIns AS Vrijeme, ISNULL(u.n, N'') AS Korisnik, oi.anQId AS QId
FROM dbo.tHE_OrderItem oi
    JOIN dbo.tHE_Order o ON o.acKey = oi.acKey
    LEFT JOIN dbo.tPA_SetDocType dt ON dt.acDocType = o.acDocType
    LEFT JOIN dbo.tHE_SetSubj sp ON sp.acSubject = o.acReceiver
    LEFT JOIN @u u ON u.id = oi.anUserIns
WHERE @evN = 1
  AND oi.acIdent IN (SELECT i FROM @a)
  AND o.acWarehouse IN (SELECT w FROM @w)
  AND oi.anQId <= @mo
  AND ((@ovq IS NOT NULL AND oi.anQId > @ovq) OR (@ovq IS NULL AND o.adDate >= @dan))
ORDER BY oi.anQId
OPTION (RECOMPILE);
'@

# snimak i oznake poslije uspjesnog slanja (bez transakcije: azuriraj postojece, dodaj nove, obrisi visak - svaka naredba za sebe)
$sqlWatchSave = @'
SET NOCOUNT ON;
DECLARE @t TABLE (i varchar(30) COLLATE DATABASE_DEFAULT NOT NULL, o varchar(30) COLLATE DATABASE_DEFAULT NOT NULL,
                  z decimal(19, 6) NULL, cs decimal(19, 4) NULL, cb decimal(19, 4) NULL, p decimal(9, 4) NULL, po date NULL, pd date NULL,
                  n nvarchar(200) NULL, k varchar(60) NULL, a char(1) NULL, w char(1) NULL, l bit NULL, s int NULL, PRIMARY KEY (i, o));
INSERT INTO @t (i, o, z, cs, cb, p, po, pd, n, k, a, w, l, s)
SELECT x.r.value('@i', 'varchar(30)'), ISNULL(x.r.value('@o', 'varchar(30)'), ''), x.r.value('@z', 'decimal(19, 6)'),
       x.r.value('@cs', 'decimal(19, 4)'), x.r.value('@cb', 'decimal(19, 4)'), x.r.value('@p', 'decimal(9, 4)'),
       x.r.value('@po', 'date'), x.r.value('@pd', 'date'), x.r.value('@n', 'nvarchar(200)'), x.r.value('@k', 'varchar(60)'),
       x.r.value('@a', 'char(1)'), x.r.value('@w', 'char(1)'), x.r.value('@l', 'bit'), x.r.value('@s', 'int')
FROM @x.nodes('/r/s') x(r);
UPDATE s
SET s.anZaliha = t.z, s.anCijenaSa = t.cs, s.anCijenaBez = t.cb, s.anPopust = t.p, s.adPopustOd = t.po, s.adPopustDo = t.pd,
    s.acNaziv = t.n, s.acKlasif = t.k, s.acAktivan = t.a, s.acWebshop = t.w, s.anZakljucana = t.l, s.anSlikaB = t.s, s.adTimeChg = GETDATE()
FROM dbo._Izvjestaji_Pracenje s
    JOIN @t t ON t.i = s.acIdent AND t.o = s.acObjekat
WHERE s.anPravilo = @pr;
INSERT INTO dbo._Izvjestaji_Pracenje (anPravilo, acIdent, acObjekat, anZaliha, anCijenaSa, anCijenaBez, anPopust, adPopustOd, adPopustDo,
                                      acNaziv, acKlasif, acAktivan, acWebshop, anZakljucana, anSlikaB)
SELECT @pr, t.i, t.o, t.z, t.cs, t.cb, t.p, t.po, t.pd, t.n, t.k, t.a, t.w, t.l, t.s
FROM @t t
WHERE NOT EXISTS (SELECT 1 FROM dbo._Izvjestaji_Pracenje s WHERE s.anPravilo = @pr AND s.acIdent = t.i AND s.acObjekat = t.o);
DELETE s
FROM dbo._Izvjestaji_Pracenje s
WHERE s.anPravilo = @pr AND NOT EXISTS (SELECT 1 FROM @t t WHERE t.i = s.acIdent AND t.o = s.acObjekat);
UPDATE dbo._Izvjestaji_PracenjeOznake
SET anMoveQId = @mq, anOrderQId = @oq, adProvjera = @sada, anArtikala = @n, adTimeChg = GETDATE()
WHERE anPravilo = @pr;
IF @@ROWCOUNT = 0
    INSERT INTO dbo._Izvjestaji_PracenjeOznake (anPravilo, anMoveQId, anOrderQId, adProvjera, adPocetak, anArtikala)
    VALUES (@pr, @mq, @oq, @sada, @sada, @n);
-- pracenje obrisanih pravila
DELETE s FROM dbo._Izvjestaji_Pracenje s WHERE NOT EXISTS (SELECT 1 FROM dbo._Izvjestaji_Pravila p WHERE p.anId = s.anPravilo);
DELETE o FROM dbo._Izvjestaji_PracenjeOznake o WHERE NOT EXISTS (SELECT 1 FROM dbo._Izvjestaji_Pravila p WHERE p.anId = o.anPravilo);
SELECT (SELECT COUNT(*) FROM @t) AS Redova;
'@

function Get-WatchParams($rule) {
    $p = $null
    if ($rule.Table.Columns.Contains('acParametri')) {
        $j = Get-Str $rule['acParametri']
        if ($j) { try { $p = $j | ConvertFrom-Json } catch { $p = $null } }
    }
    $script:TblLook = Get-RuleTblLook $p                                         # 1.37.0
    $script:FirmHead = Get-RuleFirmHead $p                                       # 1.38.0
    $w = @{ Identi = @(); Dog = @('PRODAJA', 'ZALIHA', 'CIJENA'); Objekti = @(); Vrste = @(); ZalPo = 'OBJEKAT'; ZalGr = $null; CijPrag = [decimal]0
            Format = 'PDF'; Polozeno = $true; Izgled = 'DOGADJAJ'; SlikaPx = 40; Prazno = $false; Naslov = ''; Cc = @(); Raw = $p }
    if ($null -eq $p) { return $w }
    if ($p.identi) { $w.Identi = @($p.identi | ForEach-Object { ([string]$_).Trim() } | Where-Object { $_ } | Select-Object -Unique) }
    if ($p.dogadjaji) {
        $d = @($p.dogadjaji | ForEach-Object { ([string]$_).Trim().ToUpperInvariant() } | Where-Object { $WatchEvents.Contains($_) -and $_ -ne 'POCETNO' } | Select-Object -Unique)
        if ($d.Count -gt 0) { $w.Dog = $d }
    }
    if ($p.objekti) { $w.Objekti = @($p.objekti | ForEach-Object { ([string]$_).Trim() } | Where-Object { $_ }) }
    if ($p.vrste) { $w.Vrste = @($p.vrste | ForEach-Object { ([string]$_).Trim().ToUpperInvariant() } | Where-Object { $_ }) }
    if ([string]$p.zalihaPo -eq 'UKUPNO') { $w.ZalPo = 'UKUPNO' }
    if ($null -ne $p.zalihaGranica -and "$($p.zalihaGranica)" -ne '') { try { $w.ZalGr = [decimal]$p.zalihaGranica } catch { $w.ZalGr = $null } }
    if ($p.cijenaPrag) { try { $w.CijPrag = [Math]::Abs([decimal]$p.cijenaPrag) } catch { } }
    if (@('PDF', 'XLSX', 'OBA') -contains [string]$p.format) { $w.Format = [string]$p.format }
    if ([string]$p.orijentacija -eq 'USPRAVNO') { $w.Polozeno = $false }
    if (@('DOGADJAJ', 'ARTIKAL', 'OBICNA') -contains [string]$p.izgled) { $w.Izgled = [string]$p.izgled }
    if ($p.slikaPx) { try { $w.SlikaPx = [Math]::Max(24, [Math]::Min(200, [int]$p.slikaPx)) } catch { } }
    if ($p.bezPromjena) { $w.Prazno = $true }
    if ($p.naslov) { $w.Naslov = ([string]$p.naslov).Trim() }
    if ($p.cc) { $w.Cc = @(Get-Recipients ([string]$p.cc)) }
    return $w
}
# broj kao kod nas (1.234,5): do $dec decimala, bez nula na kraju
function Format-WNum($v, [int]$dec = 3) {
    if ($null -eq $v -or $v -is [DBNull]) { return '' }
    $s = ([decimal]$v).ToString('N' + $dec, $WatchCul)
    if ($dec -gt 0) { $s = $s.TrimEnd('0').TrimEnd(',') }
    return $s
}
function Format-WMoney($v) { if ($null -eq $v -or $v -is [DBNull]) { return '' }; return ([decimal]$v).ToString('N2', $WatchCul) }
function Get-WVal($row, [string]$col) { if ($null -eq $row) { return $null }; $v = $row[$col]; if ($v -is [DBNull]) { return $null }; return $v }
function Get-WDec($row, [string]$col) { $v = Get-WVal $row $col; if ($null -eq $v) { return $null }; return [decimal]$v }
function Format-WAkc($p, $od, $do) {
    if ($null -eq $p) { return 'bez akcije' }
    $t = (Format-WNum $p 2) + ' %'
    if ($null -ne $od -and $null -ne $do) { $t += " ($(([datetime]$od).ToString('dd.MM.')) - $(([datetime]$do).ToString('dd.MM.yyyy')))" }
    elseif ($null -ne $do) { $t += " (do $(([datetime]$do).ToString('dd.MM.yyyy')))" }
    return $t
}
function Get-WatchWord([int]$n) { if (($n % 10) -in 2..4 -and ($n % 100) -notin 12..14) { return 'promjene' } return 'promjena' }
function Get-WatchArtWord([int]$n) { if (($n % 10) -eq 1 -and ($n % 100) -ne 11) { return 'artikal' } if (($n % 10) -in 2..4 -and ($n % 100) -notin 12..14) { return 'artikla' } return 'artikala' }
function Format-WDa($v) { if ($v -eq 'T' -or $v -eq $true -or $v -eq 1) { return 'DA' } return 'NE' }
# dogadjaji sa istom promjenom u vise objekata (cijena, akcija) -> jedan red, objekti nabrojani ("svi objekti (16)")
function Merge-WatchRows($list, [int]$nObj) {
    $out = New-Object System.Collections.ArrayList
    $by = @{}
    foreach ($e in $list) {
        $k = "$($e.Ev)|$($e.Ident)|$($e.StaroT)|$($e.NovoT)|$($e.Opis)"
        if ($by.ContainsKey($k)) { [void]$by[$k].Objs.Add($e.Obj); if ($e.Vrijeme -is [datetime] -and ($by[$k].Vrijeme -isnot [datetime] -or $e.Vrijeme -gt $by[$k].Vrijeme)) { $by[$k].Vrijeme = $e.Vrijeme; $by[$k].Korisnik = $e.Korisnik } ; continue }
        $e.Objs = New-Object System.Collections.ArrayList
        [void]$e.Objs.Add($e.Obj)
        $by[$k] = $e
        [void]$out.Add($e)
    }
    foreach ($e in $out) {
        $o = @($e.Objs | Where-Object { $_ })
        if ($o.Count -gt 1) { $e.Obj = $(if ($nObj -gt 1 -and $o.Count -ge $nObj) { "svi objekti ($($o.Count))" } else { ($o | Sort-Object) -join ', ' }) }
    }
    return , $out
}

function Invoke-WatchReport($conn, $set, $rule, [string[]]$to, [string]$folder) {
    $naziv = Get-Str $rule['acNaziv']
    $ruleId = [int]$rule['anId']
    $wp = Get-WatchParams $rule
    $prm0 = Get-RuleParams $rule
    $tipLabel = Get-RuleTypeLabel $prm0 'PRATI' 'Prati artikal'
    $ok = Get-Table $conn "SELECT CASE WHEN OBJECT_ID('dbo._Izvjestaji_Pracenje', 'U') IS NOT NULL AND OBJECT_ID('dbo._Izvjestaji_PracenjeOznake', 'U') IS NOT NULL THEN 1 ELSE 0 END;"
    if ([int]$ok.Rows[0][0] -ne 1) { throw 'Za Prati artikal u bazi nema tabela praćenja - pokreni SETUP - Cer IT pracenje artikala.sql (jednom, u Pantheon bazi).' }
    $klas = Get-Str $rule['acKlasifikacije']
    $exact = New-Object System.Collections.ArrayList; $pats = New-Object System.Collections.ArrayList
    foreach ($v in ($klas -split '[,;\r\n]+')) {
        $v = $v.Trim(); if (-not $v) { continue }
        if ($v.Contains('%')) { [void]$pats.Add(($v -replace '\[', '[[]' -replace '_', '[_]')) } else { [void]$exact.Add($v) }
    }
    if ($wp.Identi.Count -eq 0 -and $exact.Count + $pats.Count -eq 0) { throw 'Pravilo nema nijedan artikal ni klasifikaciju za praćenje.' }
    $objekti = @($wp.Objekti)
    if ($objekti.Count -eq 0) { $objekti = @((Get-Str $set['acObjekti']) -split '[,;\r\n]+' | ForEach-Object { $_.Trim() } | Where-Object { $_ }) }
    if ($objekti.Count -eq 0) { throw 'U podešavanjima nema objekata (_Izvjestaji_Postavke.acObjekti).' }
    $vrste = @($wp.Vrste); if ($vrste.Count -eq 0) { $vrste = $SalesDocTypes }
    $dog = @($wp.Dog)
    $evD = ($dog -contains 'PRODAJA'); $evU = ($dog -contains 'ULAZ'); $evN = ($dog -contains 'NARUDZBA')
    $ds = Get-DataSet $conn $sqlWatch @{
        '@pr' = $ruleId; '@ids' = (ConvertTo-XmlList $wp.Identi); '@cle' = (ConvertTo-XmlList $exact); '@clp' = (ConvertTo-XmlList $pats)
        '@akt' = [int](Get-RuleFlag $rule 'anSamoAktivni'); '@web' = [int](Get-RuleFlag $rule 'anSamoWebshop')
        '@skl' = (ConvertTo-XmlList $objekti); '@vrs' = (ConvertTo-XmlList $vrste)
        '@evD' = [int]$evD; '@evU' = [int]$evU; '@evN' = [int]$evN; '@maxArt' = $WatchMaxArt; '@top' = $WatchMaxRows; '@fisk' = (Get-RuleFisk $wp.Raw) }
    $info = $ds.Tables[0].Rows[0]
    $nArt = [int]$info['Artikala']
    if ($nArt -gt $WatchMaxArt) { throw "U praćenju bi bilo $nArt artikala (najviše $WatchMaxArt) - suzi klasifikacije ili izaberi artikle." }
    if ($nArt -eq 0) { throw 'Nijedan artikal iz pravila ne postoji (ili nijedan ne zadovoljava Samo aktivni / Samo webshop).' }
    $first = [bool]$info['Prvi']
    $sada = [datetime]$info['Sada']
    $prov = Get-WVal $info 'Provjera'
    $tArt = $ds.Tables[1]; $tCur = $ds.Tables[2]; $tPrev = $ds.Tables[3]; $tDoc = $ds.Tables[4]; $tOrd = $ds.Tables[5]
    $artMap = [ordered]@{}; foreach ($r in $tArt.Rows) { $artMap[(Get-Str $r['Ident'])] = $r }
    $curMap = @{}; $curObjs = @{}
    foreach ($r in $tCur.Rows) {
        $id = Get-Str $r['Ident']; $ob = Get-Str $r['Objekat']
        $curMap["$id|$ob"] = $r
        if (-not $curObjs.ContainsKey($id)) { $curObjs[$id] = New-Object System.Collections.ArrayList }
        [void]$curObjs[$id].Add($ob)
    }
    $prevMap = @{}; $prevObjs = @{}                                                       # $prevObjs: artikal je u snimku -> objekti iz snimka
    foreach ($r in $tPrev.Rows) {
        $id = Get-Str $r['Ident']; $ob = Get-Str $r['Objekat']
        $prevMap["$id|$ob"] = $r
        if (-not $prevObjs.ContainsKey($id)) { $prevObjs[$id] = New-Object System.Collections.ArrayList }
        if ($ob) { [void]$prevObjs[$id].Add($ob) }
    }
    # trenutno stanje artikla: zbir zalihe objekata, cijena sada (najcesca cijena u objektima, inace sifarnik)
    $tot = @{}; $priceNow = @{}
    foreach ($id in $artMap.Keys) {
        $z = [decimal]0; $pc = @{}
        foreach ($ob in @($curObjs[$id])) {
            if (-not $ob) { continue }
            $cr = $curMap["$id|$ob"]
            $zz = Get-WDec $cr 'Zaliha'; if ($null -ne $zz) { $z += $zz }
            $cs = Get-WDec $cr 'CijenaSa'; if ($null -ne $cs) { $pc[[string]$cs] = 1 + [int]$pc[[string]$cs] }
        }
        $tot[$id] = $z
        $priceNow[$id] = $(if ($pc.Count -gt 0) { [decimal](@($pc.Keys | Sort-Object { $pc[$_] } -Descending)[0]) } else { Get-WDec $artMap[$id] 'CijenaSa' })
    }
    $ev = New-Object System.Collections.ArrayList
    $mk = { param($k, $id) @{ Ev = $k; Ident = $id; Obj = ''; Opis = ''; Staro = $null; Novo = $null; StaroT = ''; NovoT = ''; Kind = 'text'; Razlika = $null; Pct = $null
                              Dok = ''; Vrsta = ''; Datum = $null; Partner = ''; Kol = $null; Cijena = $null; Vrij = $null; Korisnik = ''; Vrijeme = $null; Q = 0 } }
    $nObj = $objekti.Count
    foreach ($id in $artMap.Keys) {
        $ar = $artMap[$id]
        if (-not $prevObjs.ContainsKey($id)) {
            # pocetno stanje (prvi izvjestaj ili artikal tek dodat u pracenje)
            $e = & $mk 'POCETNO' $id
            $pn = $priceNow[$id]
            $e.Opis = "Početak praćenja: zaliha $(Format-WNum $tot[$id])$(if ($null -ne $pn) { ', cijena ' + (Format-WMoney $pn) })"
            $e.Novo = $tot[$id]; $e.NovoT = Format-WNum $tot[$id]; $e.Kind = 'qty'
            $e.Vrijeme = $sada
            [void]$ev.Add($e)
            continue
        }
        $pItem = $prevMap["$id|"]
        # zaliha
        if ($dog -contains 'ZALIHA') {
            $pairs = @()
            if ($wp.ZalPo -eq 'UKUPNO') {
                $old = Get-WDec $pItem 'Zaliha'; if ($null -eq $old) { $old = [decimal]0 }
                $last = $null; $who = ''
                foreach ($ob in @($curObjs[$id])) { $cr = $curMap["$id|$ob"]; $tz = Get-WVal $cr 'VrijemeZal'; if ($tz -is [datetime] -and ($null -eq $last -or $tz -gt $last)) { $last = $tz; $who = Get-Str $cr['KorisnikZal'] } }
                $pairs += , @('', $old, [decimal]$tot[$id], $last, $who)
            } else {
                $objs = @(@($prevObjs[$id]) + @($curObjs[$id]) | Where-Object { $_ } | Select-Object -Unique)
                foreach ($ob in $objs) {
                    $pr = $prevMap["$id|$ob"]; $cr = $curMap["$id|$ob"]
                    $old = Get-WDec $pr 'Zaliha'; if ($null -eq $old) { $old = [decimal]0 }
                    $new = Get-WDec $cr 'Zaliha'; if ($null -eq $new) { $new = [decimal]0 }
                    $pairs += , @($ob, $old, $new, (Get-WVal $cr 'VrijemeZal'), $(if ($null -ne $cr) { Get-Str $cr['KorisnikZal'] } else { '' }))
                }
            }
            foreach ($pp in $pairs) {
                $old = [decimal]$pp[1]; $new = [decimal]$pp[2]
                if ([Math]::Round($new - $old, 4) -eq 0) { continue }
                $op = ''
                if ($null -ne $wp.ZalGr) {
                    $g = [decimal]$wp.ZalGr
                    if ($old -gt $g -and $new -le $g) { $op = "Pala na ili ispod $(Format-WNum $g)" }
                    elseif ($old -le $g -and $new -gt $g) { $op = "Ponovo iznad $(Format-WNum $g)" }
                    else { continue }
                } elseif ($old -gt 0 -and $new -le 0) { $op = 'Nestalo sa zalihe' }
                elseif ($old -le 0 -and $new -gt 0) { $op = 'Ponovo na zalihi' }
                else { $op = $(if ($new -gt $old) { 'Povećanje +' } else { 'Smanjenje -' }) + (Format-WNum ([Math]::Abs($new - $old))) }
                $e = & $mk 'ZALIHA' $id
                $e.Obj = $(if ($pp[0]) { [string]$pp[0] } else { "zbir objekata ($nObj)" })
                $e.Opis = $op; $e.Staro = $old; $e.Novo = $new; $e.StaroT = Format-WNum $old; $e.NovoT = Format-WNum $new; $e.Kind = 'qty'
                $e.Razlika = $new - $old; if ($old -ne 0) { $e.Pct = [Math]::Round(($new - $old) / [Math]::Abs($old) * 100, 2) }
                if ($pp[3] -is [datetime]) { $e.Vrijeme = $pp[3] }; $e.Korisnik = [string]$pp[4]
                [void]$ev.Add($e)
            }
        }
        # cijena i akcija: po objektu; sifarnik artikla samo kad ni prije ni sada nema cijene u objektima
        if ($dog -contains 'CIJENA' -or $dog -contains 'AKCIJA') {
            $objs = @(@($prevObjs[$id]) + @($curObjs[$id]) | Where-Object { $_ } | Select-Object -Unique)
            $hasObjPrice = $false
            foreach ($ob in $objs) { if ($null -ne (Get-WDec $curMap["$id|$ob"] 'CijenaSa') -or $null -ne (Get-WDec $prevMap["$id|$ob"] 'CijenaSa')) { $hasObjPrice = $true; break } }
            $cmp = New-Object System.Collections.ArrayList
            foreach ($ob in $objs) { [void]$cmp.Add(@($ob, $prevMap["$id|$ob"], $curMap["$id|$ob"], 'VrijemeCij', 'KorisnikCij')) }
            if (-not $hasObjPrice) { [void]$cmp.Add(@('', $pItem, $ar, 'Vrijeme', 'Korisnik')) }
            $cijList = New-Object System.Collections.ArrayList; $akcList = New-Object System.Collections.ArrayList
            foreach ($cc in $cmp) {
                $ob = [string]$cc[0]; $pr = $cc[1]; $cr = $cc[2]
                if ($null -eq $pr -and $ob) { continue }                         # objekat bez snimka (tek dodat): nema poredjenja
                $when = Get-WVal $cr $cc[3]; $who = $(if ($null -ne $cr) { Get-Str $cr[$cc[4]] } else { '' })
                $objTxt = $(if ($ob) { $ob } else { 'šifarnik artikla' })
                if ($dog -contains 'CIJENA') {
                    $o1 = Get-WDec $pr 'CijenaSa'; $n1 = Get-WDec $cr 'CijenaSa'
                    $ob1 = Get-WDec $pr 'CijenaBez'; $nb1 = Get-WDec $cr 'CijenaBez'
                    $e = $null
                    if ($null -eq $o1 -and $null -ne $n1) { $e = & $mk 'CIJENA' $id; $e.Opis = 'Nova cijena' }
                    elseif ($null -ne $o1 -and $null -eq $n1) { $e = & $mk 'CIJENA' $id; $e.Opis = 'Cijena uklonjena' }
                    elseif ($null -ne $o1 -and $null -ne $n1 -and [Math]::Round($n1 - $o1, 4) -ne 0) {
                        $pct = $(if ($o1 -ne 0) { [Math]::Round(($n1 - $o1) / $o1 * 100, 2) } else { $null })
                        if ($null -eq $pct -or $wp.CijPrag -le 0 -or [Math]::Abs($pct) -ge $wp.CijPrag) {
                            $e = & $mk 'CIJENA' $id
                            $e.Opis = $(if ($n1 -lt $o1) { 'Sniženje' } else { 'Poskupljenje' }) + $(if ($null -ne $pct) { ' ' + (Format-WNum ([Math]::Abs($pct)) 1) + ' %' } else { '' })
                            $e.Pct = $pct; $e.Razlika = $n1 - $o1
                        }
                    } elseif ($null -ne $o1 -and $null -ne $n1 -and $null -ne $ob1 -and $null -ne $nb1 -and [Math]::Round($nb1 - $ob1, 4) -ne 0) {
                        $e = & $mk 'CIJENA' $id; $e.Opis = "Cijena bez PDV: $(Format-WMoney $ob1) -> $(Format-WMoney $nb1)"
                    }
                    if ($null -ne $e) {
                        $e.Obj = $objTxt; $e.Staro = $o1; $e.Novo = $n1; $e.StaroT = Format-WMoney $o1; $e.NovoT = Format-WMoney $n1; $e.Kind = 'money'
                        if ($when -is [datetime]) { $e.Vrijeme = $when }; $e.Korisnik = $who
                        [void]$cijList.Add($e)
                    }
                }
                if ($dog -contains 'AKCIJA') {
                    $op_ = Get-WDec $pr 'Popust'; $np_ = Get-WDec $cr 'Popust'
                    $od1 = Get-WVal $pr 'PopustOd'; $do1 = Get-WVal $pr 'PopustDo'; $od2 = Get-WVal $cr 'PopustOd'; $do2 = Get-WVal $cr 'PopustDo'
                    $s1 = Format-WAkc $op_ $od1 $do1; $s2 = Format-WAkc $np_ $od2 $do2
                    if ($s1 -ne $s2) {
                        $e = & $mk 'AKCIJA' $id
                        $e.Opis = $(if ($null -eq $op_) { 'Nova akcija ' + (Format-WNum $np_ 2) + ' %' } elseif ($null -eq $np_) { 'Akcija uklonjena' }
                                    elseif ([Math]::Round($np_ - $op_, 4) -ne 0) { 'Akcijski popust promijenjen' } else { 'Promijenjeno trajanje akcije' })
                        $e.Obj = $objTxt; $e.StaroT = $s1; $e.NovoT = $s2; $e.Staro = $s1; $e.Novo = $s2; $e.Kind = 'text'
                        if ($null -ne $op_ -and $null -ne $np_) { $e.Razlika = $np_ - $op_ }
                        if ($when -is [datetime]) { $e.Vrijeme = $when }; $e.Korisnik = $who
                        [void]$akcList.Add($e)
                    }
                }
            }
            foreach ($e in (Merge-WatchRows $cijList $nObj)) { [void]$ev.Add($e) }
            foreach ($e in (Merge-WatchRows $akcList $nObj)) { [void]$ev.Add($e) }
        }
        # izmjene artikla
        if ($dog -contains 'ARTIKAL' -and $null -ne $pItem) {
            $who = Get-Str $ar['Korisnik']; $when = Get-WVal $ar 'Vrijeme'
            $chk = @(
                @('Naziv', 'Naziv promijenjen', (Get-Str $pItem['Naziv']), (Get-Str $ar['Naziv'])),
                @('Klasifikacija', 'Klasifikacija promijenjena', (Get-Str $pItem['Klasifikacija']), (Get-Str $ar['Klasifikacija'])),
                @('Aktivan', 'Aktivan', $(if ((Get-Str $pItem['Aktivan'])) { Format-WDa (Get-Str $pItem['Aktivan']) } else { '' }), (Format-WDa (Get-Str $ar['Aktivan']))),
                @('Webshop', 'Webshop', $(if ((Get-Str $pItem['Webshop'])) { Format-WDa (Get-Str $pItem['Webshop']) } else { '' }), (Format-WDa (Get-Str $ar['Webshop']))),
                @('Zakljucana', 'Zaključana cijena', $(if ($null -ne (Get-WVal $pItem 'Zakljucana')) { Format-WDa ([bool]$pItem['Zakljucana']) } else { '' }), (Format-WDa ([bool]$ar['Zakljucana']))))
            foreach ($c in $chk) {
                if (-not $c[2] -or $c[2] -ceq $c[3]) { continue }                  # bez snimka tog polja (stariji snimak) ili isto
                $e = & $mk 'ARTIKAL' $id
                $e.Opis = $(if (@('Aktivan', 'Webshop', 'Zakljucana') -contains $c[0]) { "$($c[1]): $($c[2]) -> $($c[3])" } else { $c[1] })
                $e.Staro = $c[2]; $e.Novo = $c[3]; $e.StaroT = $c[2]; $e.NovoT = $c[3]
                if ($when -is [datetime]) { $e.Vrijeme = $when }; $e.Korisnik = $who
                [void]$ev.Add($e)
            }
            $s1 = Get-WVal $pItem 'SlikaB'; $s2 = [int]$ar['SlikaB']
            if ($null -ne $s1 -and [int]$s1 -ne $s2) {
                $e = & $mk 'ARTIKAL' $id
                $e.Opis = $(if ([int]$s1 -le 0) { 'Dodata slika' } elseif ($s2 -le 0) { 'Slika uklonjena' } else { 'Nova slika' })
                $e.StaroT = $(if ([int]$s1 -gt 0) { 'ima' } else { 'nema' }); $e.NovoT = $(if ($s2 -gt 0) { 'ima' } else { 'nema' }); $e.Staro = $e.StaroT; $e.Novo = $e.NovoT
                if ($when -is [datetime]) { $e.Vrijeme = $when }; $e.Korisnik = $who
                [void]$ev.Add($e)
            }
        }
    }
    # dogadjaji iz dokumenata i narudzbenica
    $maxMove = [int]$info['MaxMove']; $maxOrder = [int]$info['MaxOrder']
    foreach ($tt in @(@($tDoc, 'M'), @($tOrd, 'O'))) {
        $t = $tt[0]
        if ($t.Rows.Count -ge $WatchMaxRows) {                                    # skraceno: ostatak ide u sljedeci izvjestaj
            $lastQ = [int]$t.Rows[$t.Rows.Count - 1]['QId']
            if ($tt[1] -eq 'M') { $maxMove = $lastQ } else { $maxOrder = $lastQ }
        }
        foreach ($r in $t.Rows) {
            $k = Get-Str $r['Dogadjaj']; $id = Get-Str $r['Ident']
            if (-not $artMap.Contains($id) -or $dog -notcontains $k) { continue }
            $e = & $mk $k $id
            $q = Get-WDec $r 'Kolicina'; $vr = Get-WDec $r 'Vrijednost'
            $jm = Get-Str $artMap[$id]['JM']
            $e.Opis = $(switch ($k) {
                'PRODAJA' { if ($null -ne $q -and $q -lt 0) { "Povrat $(Format-WNum ([Math]::Abs($q))) $jm" } else { "Prodato $(Format-WNum $q) $jm" } }
                'ULAZ'    { "Ulaz $(Format-WNum $q) $jm" }
                default   { "Naručeno $(Format-WNum $q) $jm" } }).Trim()
            $e.Obj = Get-Str $r['Objekat']; $e.Dok = Get-Str $r['Dokument']
            $e.Vrsta = ((Get-Str $r['VrstaKod']) + ' - ' + (Get-Str $r['VrstaNaziv'])).Trim(' ', '-')
            $dd = Get-WVal $r 'Datum'; if ($dd -is [datetime]) { $e.Datum = $dd.Date }
            $pn = Get-Str $r['PartnerNaziv']; $e.Partner = (Get-Str $r['Partner']) + $(if ($pn) { " - $pn" } else { '' })
            $e.Kol = $q; $e.Vrij = $vr
            if ($null -ne $q -and $q -ne 0 -and $null -ne $vr) { $e.Cijena = [decimal][Math]::Round($vr / $q, 2) }
            $tv = Get-WVal $r 'Vrijeme'; if ($tv -is [datetime]) { $e.Vrijeme = $tv }
            $e.Korisnik = Get-Str $r['Korisnik']; $e.Q = [int]$r['QId']
            [void]$ev.Add($e)
        }
    }
    # snimak za sljedeci izvjestaj (upisuje se poslije slanja: Save-WatchState)
    $snap = New-Object System.Collections.ArrayList
    foreach ($id in $artMap.Keys) {
        $ar = $artMap[$id]
        [void]$snap.Add(@{ i = $id; o = ''; z = $tot[$id]; cs = (Get-WDec $ar 'CijenaSa'); cb = (Get-WDec $ar 'CijenaBez'); p = (Get-WDec $ar 'Popust')
                           po = (Get-WVal $ar 'PopustOd'); pd = (Get-WVal $ar 'PopustDo'); n = (Get-Str $ar['Naziv']); k = (Get-Str $ar['Klasifikacija'])
                           a = (Get-Str $ar['Aktivan']); w = (Get-Str $ar['Webshop']); l = [bool]$ar['Zakljucana']; s = [int]$ar['SlikaB'] })
        foreach ($ob in @($curObjs[$id])) {
            if (-not $ob) { continue }
            $cr = $curMap["$id|$ob"]
            [void]$snap.Add(@{ i = $id; o = $ob; z = (Get-WDec $cr 'Zaliha'); cs = (Get-WDec $cr 'CijenaSa'); cb = (Get-WDec $cr 'CijenaBez'); p = (Get-WDec $cr 'Popust')
                               po = (Get-WVal $cr 'PopustOd'); pd = (Get-WVal $cr 'PopustDo') })
        }
    }
    $watch = @{ Rule = $ruleId; Snap = $snap; MoveQ = $maxMove; OrderQ = $maxOrder; N = $nArt; Sada = $sada }
    $nIzb = [int]$info['Izabrano']
    $artTxt = "$nArt $(Get-WatchArtWord $nArt)$(if ($nIzb -gt 0 -and $nIzb -lt $nArt) { " (izabrano $nIzb, iz klasifikacija $($nArt - $nIzb))" } elseif ($nIzb -eq 0) { ' iz klasifikacija' })"
    $perTxt = $(if ($first -or $null -eq $prov) { "početak praćenja ($($sada.ToString('dd.MM.yyyy HH:mm')))" } else { "od $(([datetime]$prov).ToString('dd.MM.yyyy HH:mm')) do $($sada.ToString('dd.MM.yyyy HH:mm'))" })
    if ($ev.Count -eq 0 -and -not $wp.Prazno) {
        return @{ Count = 0; Skipped = $true; File = $null; Msg = "nema promjena za $artTxt ($perTxt) - izvještaj nije poslat"; Watch = $watch }
    }
    # redoslijed: po dogadjaju (ili po artiklu), pa ident, pa vrijeme
    $evOrder = @{}; $i = 0; foreach ($k in $WatchEvents.Keys) { $evOrder[$k] = $i++ }
    $identOrder = @{}; $i = 0; foreach ($k in $artMap.Keys) { $identOrder[$k] = $i++ }
    $sorted = @($ev | Sort-Object @{ Expression = { if ($wp.Izgled -eq 'ARTIKAL') { $identOrder[$_.Ident] } else { $evOrder[$_.Ev] } } },
                                  @{ Expression = { if ($wp.Izgled -eq 'ARTIKAL') { $evOrder[$_.Ev] } else { $identOrder[$_.Ident] } } },
                                  @{ Expression = { $_.Q } }, @{ Expression = { $_.Obj } })
    # kolone
    $keys = @()
    if ($rule.Table.Columns.Contains('acKolone')) { $keys = @((Get-Str $rule['acKolone']) -split '[,;\s]+' | Where-Object { $WatchCols.Contains($_) }) }
    if ($keys.Count -eq 0) { $keys = $WatchDefaultCols }
    if ($keys -notcontains 'Ident') { $keys = @('Ident') + $keys }
    $keys = @($keys | Select-Object -Unique)
    $heads = [string[]]@($keys | ForEach-Object { $WatchCols[$_][0] })
    $px = [int]$wp.SlikaPx
    $mkImg = [string][char]1 + 'IMG:'
    $picKeys = New-Object System.Collections.ArrayList; $seen = @{}
    $xRows = New-Object System.Collections.ArrayList                              # Excel: brojevi i datumi
    $pRows = New-Object System.Collections.ArrayList                              # PDF: tekst
    foreach ($e in $sorted) {
        $ar = $artMap[$e.Ident]
        $sb = [int]$ar['SlikaB']; $pk = $(if ($sb -gt 0) { $e.Ident.ToUpperInvariant() + '|' + $sb } else { '' })
        if ($pk -and $keys -contains 'Slika' -and -not $seen.ContainsKey($pk)) { $seen[$pk] = 1; [void]$picKeys.Add($pk) }
        $xv = New-Object 'object[]' $keys.Count; $pv = New-Object 'string[]' $keys.Count
        for ($c = 0; $c -lt $keys.Count; $c++) {
            $x = $null; $s = ''
            switch ($keys[$c]) {
                'Dogadjaj'      { $x = $WatchEvents[$e.Ev].Label; $s = $x }
                'Ident'         { $x = $e.Ident; $s = $x }
                'Slika'         { $x = $(if ($pk) { $mkImg + $pk } else { '' }); $s = $pk }
                'Naziv'         { $x = Get-Str $ar['Naziv']; $s = $x }
                'Klasifikacija' { $x = Get-Str $ar['Klasifikacija']; $s = $x }
                'JM'            { $x = Get-Str $ar['JM']; $s = $x }
                'Objekat'       { $x = $e.Obj; $s = $x }
                'Opis'          { $x = $e.Opis; $s = $x }
                'Staro'         { $x = $(if ($e.Kind -ne 'text' -and $null -ne $e.Staro) { [decimal]$e.Staro } else { $e.StaroT }); $s = $e.StaroT }
                'Novo'          { $x = $(if ($e.Kind -ne 'text' -and $null -ne $e.Novo) { [decimal]$e.Novo } else { $e.NovoT }); $s = $e.NovoT }
                'Razlika'       { if ($null -ne $e.Razlika) { $x = [decimal]$e.Razlika; $s = $(if ($e.Kind -eq 'money') { Format-WMoney $x } else { Format-WNum $x }); if ($x -gt 0) { $s = '+' + $s } } }
                'RazlikaPct'    { if ($null -ne $e.Pct) { $x = [decimal]$e.Pct; $s = $(if ($x -gt 0) { '+' } else { '' }) + (Format-WNum $x 1) + ' %' } }
                'Dokument'      { $x = $e.Dok; $s = $x }
                'Vrsta'         { $x = $e.Vrsta; $s = $x }
                'Datum'         { if ($e.Datum -is [datetime]) { $x = $e.Datum; $s = $x.ToString('dd.MM.yyyy') } }
                'Partner'       { $x = $e.Partner; $s = $x }
                'Kolicina'      { if ($null -ne $e.Kol) { $x = [decimal]$e.Kol; $s = Format-WNum $x } }
                'Cijena'        { if ($null -ne $e.Cijena) { $x = [decimal]$e.Cijena; $s = Format-WMoney $x } }
                'Vrijednost'    { if ($null -ne $e.Vrij) { $x = [decimal]$e.Vrij; $s = Format-WMoney $x } }
                'ZalihaSada'    { $x = [decimal]$tot[$e.Ident]; $s = Format-WNum $x }
                'CijenaSada'    { if ($null -ne $priceNow[$e.Ident]) { $x = [decimal]$priceNow[$e.Ident]; $s = Format-WMoney $x } }
                'Brend'         { $x = Get-Str $ar['Brend']; $s = $x }
                'Proizvodjac'   { $x = Get-Str $ar['Proizvodjac']; $s = $x }
                'Dobavljac'     { $x = Get-Str $ar['Dobavljac']; $s = $x }
                'Barkod'        { $x = Get-Str $ar['Barkod']; $s = $x }
                'Korisnik'      { $x = $e.Korisnik; $s = $x }
                'Vrijeme'       { if ($e.Vrijeme -is [datetime]) { $x = $e.Vrijeme; $s = $x.ToString('dd.MM.yyyy HH:mm') } }
            }
            $xv[$c] = $x; $pv[$c] = [string]$s
        }
        [void]$xRows.Add($xv); [void]$pRows.Add(@{ Cells = $pv; Ev = $e.Ev; Ident = $e.Ident })
    }
    # grupe: po dogadjaju ili po artiklu (naslov grupe sa brojem promjena)
    $groups = $null
    if ($wp.Izgled -ne 'OBICNA' -and $sorted.Count -gt 0) {
        $groups = New-Object System.Collections.ArrayList
        $curKey = $null; $g = $null
        for ($ri = 0; $ri -lt $sorted.Count; $ri++) {
            $e = $sorted[$ri]
            $gk = $(if ($wp.Izgled -eq 'ARTIKAL') { $e.Ident } else { $e.Ev })
            if ($gk -ne $curKey) {
                $curKey = $gk
                $g = @{ Key = $gk; Rows = New-Object System.Collections.ArrayList; PRows = New-Object System.Collections.ArrayList
                        Color = $(if ($wp.Izgled -eq 'ARTIKAL') { '#0F7B8A' } else { $WatchEvents[$e.Ev].Color })
                        Name = $(if ($wp.Izgled -eq 'ARTIKAL') { "$($e.Ident)  ·  $(Get-Str $artMap[$e.Ident]['Naziv'])" } else { $WatchEvents[$e.Ev].Label }) }
                [void]$groups.Add($g)
            }
            [void]$g.Rows.Add($xRows[$ri]); [void]$g.PRows.Add($pRows[$ri])
        }
        foreach ($g in $groups) { $nn = $g.Rows.Count; $g.Title = "$($g.Name)  ·  $nn " + (Get-WatchWord $nn) }
    }
    # slike artikala
    $pics = $null; $picNote = ''
    if ($keys -contains 'Slika' -and $picKeys.Count -gt 0) {
        try { $pics = Get-ReportPics $conn ([string[]]$picKeys) $px }
        catch { Write-FileLog "Slike artikala ($naziv): $($_.Exception.Message) - prilog bez slika."; $picNote = ' Slike artikala nisu u prilogu (greška pri čitanju slika).' }
    }
    # prilozi
    $now = Get-Date
    $rf = Get-ReportFile $rule $naziv $folder 'Pracenje' $now
    $prefix = $rf.Prefix
    $files = New-Object System.Collections.ArrayList
    $title = "$tipLabel - $naziv"
    $noAtt = Test-NoAttach $wp                                                    # 1.46.0: samo mejl
    if ($ev.Count -gt 0 -and -not $noAtt) {
        if ($wp.Format -ne 'PDF') {
            $xf = $rf.File
            $layout = $null
            if ($null -ne $groups) { $layout = @{ Groups = @($groups | ForEach-Object { @{ Key = $_.Name; Title = $_.Title; Rows = $_.Rows } }); Gap = 1; TitleRow = $true; Sheets = $false } }
            $xp = $(if ($null -ne $pics) { @{ Px = $px; Data = $pics } } else { $null })
            Write-Xlsx $xf 'Praćenje' $heads $xRows $layout $null $xp
            if ($null -ne $xp -and (Get-Item -LiteralPath $xf).Length -gt 18MB) {
                $mb = [Math]::Round((Get-Item -LiteralPath $xf).Length / 1MB, 1)
                Write-Xlsx $xf 'Praćenje' $heads $xRows $layout $null $null
                $picNote = " Slike artikala nisu u Excelu: sa slikama bi prilog imao $mb MB (najviše 18 MB)."
            }
            [void]$files.Add($xf)
        }
        if ($wp.Format -ne 'XLSX') {
            $pf = [IO.Path]::ChangeExtension($rf.File, '.pdf')
            $pcols = @(for ($c = 0; $c -lt $keys.Count; $c++) {
                $kd = $WatchCols[$keys[$c]][1]
                @{ Head = $heads[$c]; Pic = ($kd -eq 'pic'); Wrap = ($kd -eq 'wrap' -or $kd -eq 'mixed'); Align = $(if (@('num', 'money', 'pct', 'mixed') -contains $kd) { 'R' } elseif ($kd -eq 'pic') { 'C' } else { 'L' }) }
            })
            $prRows = New-Object System.Collections.ArrayList
            $evColIdx = [array]::IndexOf([string[]]$keys, 'Dogadjaj')
            if ($null -ne $groups) {
                foreach ($g in $groups) { [void]$prRows.Add(@{ Band = $g.Title; Color = $g.Color }); foreach ($pr in $g.PRows) { [void]$prRows.Add($pr) } }
            } else { foreach ($pr in $pRows) { [void]$prRows.Add($pr) } }
            if ($evColIdx -ge 0) {                                                # naziv dogadjaja u boji dogadjaja
                foreach ($pr in $prRows) { if ($null -eq $pr.Band) { $cl = New-Object 'string[]' $keys.Count; $cl[$evColIdx] = $WatchEvents[$pr.Ev].Color; $pr.Colors = $cl; $bd = New-Object 'bool[]' $keys.Count; $bd[$evColIdx] = $true; $pr.Bold = $bd } }
            }
            $po = @{ Title = $title; Sub = "Promjene: $perTxt  ·  $artTxt  ·  objekti: $($objekti.Count)"; Firm = (Get-Str $set['acPosiljalacNaziv'])
                     Right = "Napravljeno $($now.ToString('dd.MM.yyyy HH:mm'))"; Footer = "Cer IT  ·  $DocOrg  ·  $naziv"
                     Landscape = $wp.Polozeno; Font = $(if ($wp.Polozeno) { 7.5 } else { 7 }); PicPt = [Math]::Round($px * 0.75, 1); Pics = $pics }
            [void](Write-CerPdf $pf $pcols $prRows $po)
            if ($null -ne $pics -and (Get-Item -LiteralPath $pf).Length -gt 18MB) {
                $mb = [Math]::Round((Get-Item -LiteralPath $pf).Length / 1MB, 1)
                $po.Pics = $null
                [void](Write-CerPdf $pf $pcols $prRows $po)
                $picNote = " Slike artikala nisu u PDF-u: sa slikama bi prilog imao $mb MB (najviše 18 MB)."
            }
            if ($wp.Format -eq 'OBA') { [void]$files.Add($pf) } else { [void]$files.Insert(0, $pf) }
        }
    }
    # tekst mejla: broj promjena po dogadjaju (u boji) i prvih 15 redova
    $cnt = [ordered]@{}
    foreach ($k in $WatchEvents.Keys) { $n0 = @($ev | Where-Object { $_.Ev -eq $k }).Count; if ($n0 -gt 0) { $cnt[$k] = $n0 } }
    $chips = (@($cnt.Keys | ForEach-Object {
        '<span style="display:inline-block;margin:0 6px 6px 0;padding:3px 10px;border-radius:11px;background:' + $WatchEvents[$_].Color + ';color:#fff;font-size:12px">' +
        (Format-Html $WatchEvents[$_].Label) + ': <b>' + $cnt[$_] + '</b></span>' })) -join ''
    $top = @($sorted | Select-Object -First 15)
    $trs = (@($top | ForEach-Object {
        $e = $_
        $doc = $(if ($e.Dok) { Format-Html ($e.Dok + $(if ($e.Partner) { ' · ' + $e.Partner } else { '' })) } elseif ($e.StaroT -or $e.NovoT) { Format-Html ($e.StaroT + ' -> ' + $e.NovoT) } else { '' })
        '<tr><td style="padding:4px 10px 4px 0;white-space:nowrap"><span style="color:' + $WatchEvents[$e.Ev].Color + ';font-weight:600">' + (Format-Html $WatchEvents[$e.Ev].Label) + '</span></td>' +
        '<td style="padding:4px 10px 4px 0"><b>' + (Format-Html $e.Ident) + '</b> ' + (Format-Html (Get-Str $artMap[$e.Ident]['Naziv'])) + '</td>' +
        '<td style="padding:4px 10px 4px 0;color:#555">' + (Format-Html $e.Obj) + '</td><td style="padding:4px 10px 4px 0">' + (Format-Html $e.Opis) + '</td>' +
        '<td style="padding:4px 0;color:#555">' + $doc + '</td></tr>' })) -join "`n"
    $fileTxt = $(if ($files.Count -eq 0) { 'Bez priloga.' } else { 'U prilogu: ' + ((@($files | ForEach-Object { [IO.Path]::GetExtension($_).TrimStart('.').ToUpper() })) -join ' i ') + " sa svim promjenama ($($ev.Count))." })
    $nTxt = $(if ($ev.Count -eq 0) { 'nema promjena' } else { "$($ev.Count) " + (Get-WatchWord $ev.Count) })
    $tblHtml = ''
    if ($trs) {
        $tblHtml = '<table style="border-collapse:collapse;font-size:13px">' + $trs + '</table>'
        if ($ev.Count -gt 15) { $tblHtml += '<p style="color:#666;font-size:12px">... i još ' + ($ev.Count - 15) + ' u prilogu.</p>' }
    }
    if ($noAtt -and $ev.Count -gt 0) {
        $layM = $(if ($null -ne $groups) { @{ Groups = @($groups | ForEach-Object { @{ Key = $_.Name; Title = $_.Title; Hex = $_.Color; Rows = $_.Rows } }) } } else { $null })
        $tblHtml = Get-MailTableHtml $heads $xRows $layM $wp $null $false
    }
    $chipHtml = $(if ($chips) { '<p>' + $chips + '</p>' } else { '' })
    $firstTxt = $(if ($first) { ' Ovo je prvi izvještaj: početno stanje (i dokumenti od danas); sljedeći izvještaji donose promjene od prethodnog.' } else { '' })
    $html = '<div style="font-family:Segoe UI,Arial,sans-serif;font-size:14px;color:#222">' + "`n" +
            '<p>Poštovani,</p>' + "`n" +
            '<p><b>' + (Format-Html $tipLabel) + '</b> - <b>' + (Format-Html $naziv) + '</b>: ' + $nTxt + ' (' + (Format-Html $perTxt) + ').</p>' + "`n" +
            $chipHtml + "`n" + $tblHtml + "`n" +
            '<p style="color:#666;font-size:12px">' + (Format-Html $fileTxt) + ' Prati se ' + (Format-Html $artTxt) + '; objekti: ' + (Format-Html ($objekti -join ', ')) + '.' +
            (Format-Html $firstTxt) + (Format-Html $picNote) + '</p>' + "`n" + '</div>'
    $subject = Format-Subject $wp.Naslov '{prefiks} - {naziv} - {datum} {vrijeme}' $prefix $naziv $now ''
    $main = $(if ($files.Count -gt 0) { [string]$files[0] } else { $null })
    $more = @($files | Select-Object -Skip 1)
    if (-not $DryRun) {
        try { Send-Report $set $to $subject $html $main $wp.Cc @() ([string[]]$more) }
        finally { foreach ($x in $more) { Remove-Item -LiteralPath $x -ErrorAction SilentlyContinue } }
    }
    $ccTxt = $(if ($wp.Cc.Count -gt 0) { ", cc: $($wp.Cc -join ', ')" } else { '' })
    $parts = @($cnt.Keys | ForEach-Object { "$($WatchEvents[$_].Label.ToLower()) $($cnt[$_])" })
    return @{ Count = $ev.Count; File = $main; More = $more; Watch = $watch
              Msg = "$($ev.Count) $(Get-WatchWord $ev.Count) ($($parts -join ', ')), $artTxt$(if ($files.Count) { ', ' + ((@($files | ForEach-Object { [IO.Path]::GetExtension($_).TrimStart('.').ToUpper() })) -join ' + ') })$ccTxt" }
}

# poslije uspjesnog slanja: snimak stanja i oznake dogadjaja (greska se samo upise u log fajla - mejl je vec poslat)
function Save-WatchState($conn, $w) {
    if ($null -eq $w) { return }
    try {
        $sb = New-Object System.Text.StringBuilder
        [void]$sb.Append('<r>')
        $esc = { param($s) [System.Security.SecurityElement]::Escape([string]$s) }
        foreach ($s in $w.Snap) {
            [void]$sb.Append('<s i="').Append((& $esc $s.i)).Append('"')
            if ($s.o) { [void]$sb.Append(' o="').Append((& $esc $s.o)).Append('"') }
            foreach ($k in @('z', 'cs', 'cb', 'p')) { if ($null -ne $s[$k]) { [void]$sb.Append(" $k=`"").Append(([decimal]$s[$k]).ToString($WatchInv)).Append('"') } }
            foreach ($k in @('po', 'pd')) { if ($s[$k] -is [datetime]) { [void]$sb.Append(" $k=`"").Append(([datetime]$s[$k]).ToString('yyyy-MM-dd')).Append('"') } }
            if (-not $s.o) {
                $nm = [string]$s.n; if ($nm.Length -gt 200) { $nm = $nm.Substring(0, 200) }
                [void]$sb.Append(' n="').Append((& $esc $nm)).Append('" k="').Append((& $esc $s.k)).Append('" a="').Append((& $esc $s.a)).Append('" w="').Append((& $esc $s.w)).Append('"')
                [void]$sb.Append(' l="').Append($(if ($s.l) { '1' } else { '0' })).Append('" s="').Append([int]$s.s).Append('"')
            }
            [void]$sb.Append('/>')
        }
        [void]$sb.Append('</r>')
        $t = Get-Table $conn $sqlWatchSave @{ '@pr' = [int]$w.Rule; '@x' = @{ Type = [System.Data.SqlDbType]::Xml; Value = $sb.ToString() }
                                             '@mq' = [int]$w.MoveQ; '@oq' = [int]$w.OrderQ; '@sada' = [datetime]$w.Sada; '@n' = [int]$w.N }
        Write-FileLog "Pracenje pravila $($w.Rule): snimak $($t.Rows[0][0]) redova, oznake $($w.MoveQ) / $($w.OrderQ)."
    } catch { Write-FileLog "Pracenje pravila $($w.Rule): snimak NIJE upisan ($($_.Exception.Message)) - sljedeci izvjestaj ponavlja ove promjene." }
}

function Write-DbLog($conn, $ruleId, [string]$naziv, [string]$to, $count, [string]$status, [string]$poruka, [bool]$rucno, $cap = $null) {
    $logId = $null
    try {
        $t = Get-Table $conn 'INSERT INTO dbo._Izvjestaji_Log (adVrijeme, anPravilo, acNaziv, acPrimaoci, anArtikala, acStatus, acPoruka, anRucno)
                              OUTPUT inserted.anId VALUES (GETDATE(), @p, @n, @t, @c, @s, @m, @r);' @{
            '@p' = $ruleId; '@n' = $naziv; '@t' = $to; '@c' = $count; '@s' = $status; '@m' = $poruka; '@r' = [int]$rucno }
        if ($t.Rows.Count -gt 0 -and $t.Rows[0][0] -isnot [DBNull]) { $logId = [int]$t.Rows[0][0] }
    } catch { Write-FileLog "Log u bazu nije upisan: $($_.Exception.Message)"; return }
    if ($null -ne $cap -and $null -ne $logId) { Write-DbLogDetail $conn $logId $cap }
}

# Je li pravilo na redu: danas je izabran dan, a zadnje izabrano vrijeme <= sada jos nije poslato.
# 1.33.0 (Cer IT 3.67.0): i tacni datumi iz kalendara (acParametri.datumi = 'yyyy-MM-dd HH:mm') - salje se i kad taj dan u sedmici
# nije izabran; termin za danas <= sada koji jos nije poslat.
function Get-DueTime($rule, [datetime]$now) {
    $days = Get-Str $rule['acDani']
    $idx = [int]$now.DayOfWeek - 1
    if ($idx -lt 0) { $idx = 6 }                                   # 1111100 = pon..ned
    $due = $null
    if ($days.Length -ge 7 -and $days[$idx] -eq '1') {
        foreach ($t in ((Get-Str $rule['acVrijeme']) -split '[,;\s]+')) {
            $ts = [TimeSpan]::Zero
            if ($t -match '^\d{1,2}:\d{2}$' -and [TimeSpan]::TryParse($t, [ref]$ts)) {
                $at = $now.Date.Add($ts)
                if ($at -le $now -and ($null -eq $due -or $at -gt $due)) { $due = $at }
            }
        }
    }
    foreach ($at in (Get-RuleDates $rule)) {
        if ($at.Date -eq $now.Date -and $at -le $now -and ($null -eq $due -or $at -gt $due)) { $due = $at }
    }
    return $due
}
# Tacni datumi i vremena pravila (acParametri.datumi); prazno ako ih nema
function Get-RuleDates($rule) {
    $raw = ''
    if ($rule.Table.Columns.Contains('acParametri')) { $raw = Get-Str $rule['acParametri'] }
    if ($raw.IndexOf('datumi', [StringComparison]::Ordinal) -lt 0) { return , @() }
    $p = $null
    try { $p = $raw | ConvertFrom-Json } catch { return , @() }
    $l = New-Object System.Collections.ArrayList
    foreach ($x in @($p.datumi)) {
        $d = [datetime]::MinValue
        if ([datetime]::TryParseExact(([string]$x).Trim(), 'yyyy-MM-dd HH:mm', [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::None, [ref]$d)) { [void]$l.Add($d) }
    }
    return , $l.ToArray()
}

# =====================================================================
#  GLAVNI KRUG
# =====================================================================
$exit = 0
$conn = $null
try {
    $conn = New-Conn
    $set = (Get-Table $conn 'SELECT TOP 1 * FROM dbo._Izvjestaji_Postavke ORDER BY anId;')
    if ($set.Rows.Count -eq 0) { throw 'Nema podešavanja (dbo._Izvjestaji_Postavke) - pokreni SETUP skriptu.' }
    $set = $set.Rows[0]
    # verzija skripte u bazi: Cer IT po njoj zna da li server salje CC / BCC (1.11.0+)
    if ($set.Table.Columns.Contains('acVerzijaSkripte') -and (Get-Str $set['acVerzijaSkripte']) -ne $Version) {
        [void](Invoke-Exec $conn 'UPDATE dbo._Izvjestaji_Postavke SET acVerzijaSkripte = @v;' @{ '@v' = $Version })
    }
    $script:Signature = Get-Signature $conn $set
    $script:BrandLogo = Get-BrandLogo $conn                                  # 1.30.0: logo na karticama analitike
    $script:SetRow = $set
    $script:ResendOn = ($set.Table.Columns.Contains('anPonovi') -and $set['anPonovi'] -isnot [DBNull] -and [bool]$set['anPonovi'])      # 1.27.0
    Read-TypeNames $conn
    Read-Sectors $conn                                                       # 1.34.0: sektori iz baze (Cer IT - Sektori...)
    if ($set.Table.Columns.Contains('anNapomena')) { $script:NoteOn = [bool]$set['anNapomena'] }
    if ($set.Table.Columns.Contains('acNapomena')) { $script:NoteText = Get-Str $set['acNapomena'] }
    if ($set.Table.Columns.Contains('anDanaPriloga') -and $set['anDanaPriloga'] -isnot [DBNull]) { $script:LogDays = [Math]::Max(0, [int]$set['anDanaPriloga']) }   # 1.25.0
    if ($script:Signature.On) { Write-FileLog "Potpis u mejlovima: ukljucen ($($script:Signature.Images.Count) slika)." }
    $folder = Join-Path $Here $(if ($DryRun) { 'Proba' } else { 'Prilozi' })
    if (-not (Test-Path $folder)) { [void](New-Item -ItemType Directory -Path $folder) }
    $now = Get-Date
    $done = 0; $errs = 0

    # 1) zahtjevi iz aplikacije (Posalji odmah, Test mejl, Posalji na e-mail, Pregled) - isti blok se pokrece i poslije pravila (1.17.0)
    $reqPass = {
        $req = Get-Table $conn 'SELECT z.* FROM dbo._Izvjestaji_Zahtjevi z WHERE z.adObradjeno IS NULL ORDER BY z.anId;'
        foreach ($q in $req.Rows) {
            $status = 'OK'; $poruka = ''; $ruleId = $null; $naziv = ''; $toText = ''; $cnt = $null; $isPreview = $false
            $lc = $null; $who = $(if ($q.Table.Columns.Contains('acUserIns')) { Get-Str $q['acUserIns'] } else { '' })
            $swq = [Diagnostics.Stopwatch]::StartNew()                                     # 1.28.0: trajanje u logu
            $tipQ = Get-Str $q['acTip']
            $what = $(switch ($tipQ) { 'PREGLED' { 'pregled mejla' } 'PRILOG' { 'slanje tabele iz aplikacije' } 'IMAP' { 'provjera prijema (IMAP)' } 'TEST' { 'test mejl' } default { 'slanje izvještaja' } })
            if ($q['anPravilo'] -isnot [DBNull]) {
                try { $nm = Get-Table $conn 'SELECT acNaziv FROM dbo._Izvjestaji_Pravila WHERE anId = @id;' @{ '@id' = [int]$q['anPravilo'] }; if ($nm.Rows.Count) { $what += " '$(Get-Str $nm.Rows[0]['acNaziv'])'" } } catch { }
            }
            Set-ReqProgress $conn $q['anId'] $what
            try {
                if ((Get-Str $q['acTip']) -eq 'PREGLED') {
                    # Pregled (1.17.0): izvjestaj kao za slanje, ali se NE salje; naslov, primaoci, tekst mejla i prilog idu nazad u zahtjev
                    $isPreview = $true
                    $ruleId = [int]$q['anPravilo']
                    $rt = Get-Table $conn 'SELECT * FROM dbo._Izvjestaji_Pravila WHERE anId = @id;' @{ '@id' = $ruleId }
                    if ($rt.Rows.Count -eq 0) { throw "Pravilo $ruleId ne postoji (obrisano?)." }
                    $rule = $rt.Rows[0]
                    $naziv = 'Pregled: ' + (Get-Str $rule['acNaziv'])
                    $to = Get-Recipients (Get-Str $rule['acPrimaoci'])
                    $toText = $to -join ', '
                    $script:Capture = @{ To = @(); Cc = @(); Bcc = @(); Subject = ''; Html = ''; File = ''; Bytes = $null }
                    try { $res = Invoke-Report $conn $set $rule ([string[]]$to) $folder $true }
                    finally { $cap = $script:Capture; $script:Capture = $null }
                    $cnt = $res.Count
                    if ($res.Skipped) {
                        $status = 'PRESKOČENO'; $poruka = "Ne bi bilo poslato: $($res.Msg)."
                    } else {
                        $poruka = "Pregled: $($res.Msg)."
                        $subjP = [string]$cap.Subject; if ($subjP.Length -gt 200) { $subjP = $subjP.Substring(0, 200) }
                        $fn = $(if ($cap.File) { [IO.Path]::GetFileName([string]$cap.File) } else { '' })
                        $cut = { param($t, $n) $t = [string]$t; if ($t.Length -gt $n) { $t.Substring(0, $n) } else { $t } }
                        $up = @{ '@id' = [int]$q['anId']; '@s' = $subjP; '@t' = [string]$cap.Html; '@f' = (& $cut $fn 200); '@to' = (& $cut (@($cap.To) -join '; ') 1000)
                                 '@p' = @{ Type = [System.Data.SqlDbType]::VarBinary; Value = $null } }
                        if ($cap.Bytes -is [byte[]]) { $up['@p'].Value = $cap.Bytes }
                        $sqlUp = 'UPDATE dbo._Izvjestaji_Zahtjevi SET acNaslov = @s, acTekst = @t, acPrilogNaziv = @f, acPrilog = @p, acPrimaoci = @to'
                        if ($req.Columns.Contains('acCc')) { $sqlUp += ', acCc = NULLIF(@cc, N''''), acBcc = NULLIF(@bcc, N'''')'; $up['@cc'] = (& $cut (@($cap.Cc) -join '; ') 1000); $up['@bcc'] = (& $cut (@($cap.Bcc) -join '; ') 1000) }
                        [void](Invoke-Exec $conn ($sqlUp + ' WHERE anId = @id;') $up)
                        if ($res.File) { Remove-Item $res.File -ErrorAction SilentlyContinue }
                    }
                } elseif ((Get-Str $q['acTip']) -eq 'PRILOG') {
                    # "Posalji na e-mail" iz aplikacije: tabela kao Excel prilog
                    $lc = New-LogCap 'EMAIL' $null $who; $lc.Tip = 'TABELA'; $script:LogCap = $lc
                    $to = Get-Recipients (Get-Str $q['acPrimaoci'])
                    if ($to.Count -eq 0) { throw 'Nema ispravne adrese primaoca.' }
                    # kopija i skrivena kopija (1.11.0; kolone dodaje SETUP)
                    $cc = $(if ($q.Table.Columns.Contains('acCc')) { Get-Recipients (Get-Str $q['acCc']) } else { @() })
                    $bcc = $(if ($q.Table.Columns.Contains('acBcc')) { Get-Recipients (Get-Str $q['acBcc']) } else { @() })
                    $toText = ($to -join ', ') + $(if ($cc.Count) { '; CC: ' + ($cc -join ', ') }) + $(if ($bcc.Count) { '; BCC: ' + ($bcc -join ', ') })
                    $subj = Get-Str $q['acNaslov']
                    if (-not $subj) { $subj = 'Tabela iz Cer IT' }
                    $naziv = "E-mail: $subj"
                    $bytes = $q['acPrilog']
                    if ($bytes -isnot [byte[]] -or $bytes.Length -eq 0) { throw 'Zahtjev nema prilog.' }
                    $fname = ((Get-Str $q['acPrilogNaziv']) -replace '[\\/:\*\?"<>\|]', '_').Trim()
                    if (-not $fname) { $fname = 'Tabela.xlsx' }
                    $parts = @()
                    if ($fname -match '(?i)\.zip$') {
                        # 1.23.0: vise priloga (Cer IT 3.46.0) - zip se raspakuje, svaki Excel / PDF je poseban prilog
                        $parts = @(Expand-MailParts $bytes $folder)
                        if ($parts.Count -eq 0) { throw 'Zip prilog nema Excel / PDF fajlova.' }
                        $file = $parts[0]; $more = @($parts | Select-Object -Skip 1)
                    } else {
                        if ($fname -notmatch '\.(xlsx|pdf)$') { $fname += '.xlsx' }
                        $file = Join-Path $folder $fname
                        [IO.File]::WriteAllBytes($file, $bytes)
                        $more = @()
                    }
                    $txt = (Get-Str $q['acTekst']) -replace "`r`n", "`n"
                    $who = Get-Str $q['acUserIns']
                    $html = '<div style="font-family:Segoe UI,Arial,sans-serif;font-size:14px;color:#222">' +
                            $(if ($txt) { '<p>' + ((Format-Html $txt) -replace "`n", '<br>') + '</p>' } else { '' }) +
                            '<p style="color:#999;font-size:11px">Poslato iz Cer IT' + $(if ($who) { ' (' + (Format-Html $who) + ')' } else { '' }) + '.</p></div>'
                    try { Send-Report $set ([string[]]$to) $subj $html $file ([string[]]$cc) ([string[]]$bcc) ([string[]]$more) }
                    finally {
                        Remove-Item -LiteralPath $file -ErrorAction SilentlyContinue
                        foreach ($x in $more) { Remove-Item -LiteralPath $x -ErrorAction SilentlyContinue }
                        if ($parts.Count) { Remove-Item -LiteralPath (Split-Path -Parent $file) -Recurse -Force -ErrorAction SilentlyContinue }
                    }
                    $poruka = $(if ($parts.Count) { "Poslato priloga: $($parts.Count) ($([Math]::Round($bytes.Length / 1KB)) KB): " + ((@($parts | ForEach-Object { [IO.Path]::GetFileName($_) } | Select-Object -First 5)) -join ', ') + $(if ($parts.Count -gt 5) { ', ...' } else { '' }) + '.' }
                               else { "Poslat prilog $fname ($([Math]::Round($bytes.Length / 1KB)) KB)." })
                } elseif ((Get-Str $q['acTip']) -eq 'IMAP') {
                    # 1.27.0: provjera prijema zahtjeva iz mejla (Cer IT - Podesavanja slanja - Provjeri prijem)
                    $isPreview = $true                                         # ne ide u log slanja ni u broj gresaka (kao pregled)
                    $naziv = 'Provjera prijema (IMAP)'
                    $is = Get-ImapSettings $set
                    $toText = "$($is.Host):$($is.Port)"
                    $im = Open-Imap $set
                    try {
                        $sel = $im.Command('SELECT INBOX', $null)
                        $nAll = 0; foreach ($l in $sel) { if ($l -match '^\*\s+(\d+)\s+EXISTS') { $nAll = [int]$Matches[1] } }
                        $nReq = 0; foreach ($l in $im.Command('UID SEARCH UNSEEN SUBJECT "CERIT-R"', $null)) { if ($l -match '^\*\s+SEARCH\b(.*)$') { $nReq = @($Matches[1].Trim() -split '\s+' | Where-Object { $_ }).Count } }
                    } finally { $im.Dispose() }
                    $poruka = "IMAP radi: prijava na $toText uspjela, u sandučetu $nAll poruka, novih zahtjeva $nReq.$(if (-not $script:ResendOn) { ' Dugme u mejlovima još nije uključeno.' })"
                } elseif ((Get-Str $q['acTip']) -eq 'TEST') {
                    $lc = New-LogCap 'TEST' $null $who; $lc.Tip = 'TEST'; $script:LogCap = $lc
                    $naziv = 'Test mejl'
                    $to = Get-Recipients (Get-Str $q['acPrimaoci'])
                    if ($to.Count -eq 0) { throw 'Neispravna adresa za test mejl.' }
                    $toText = $to -join ', '
                    Send-Report $set ([string[]]$to) 'Test - CEROVO izvještaji' ('<div style="font-family:Segoe UI,Arial;font-size:14px">Test poruka iz CEROVO izvještaja. Slanje mejlova sa servera radi.<br><span style="color:#999;font-size:11px">' + (Get-Date).ToString('dd.MM.yyyy HH:mm') + '</span></div>') $null
                    $poruka = 'Test mejl poslat.'
                } else {
                    $ruleId = [int]$q['anPravilo']
                    $rt = Get-Table $conn 'SELECT * FROM dbo._Izvjestaji_Pravila WHERE anId = @id;' @{ '@id' = $ruleId }
                    if ($rt.Rows.Count -eq 0) { throw "Pravilo $ruleId ne postoji (obrisano?)." }
                    $rule = $rt.Rows[0]
                    $lc = New-LogCap 'RUCNO' $rule $who; $script:LogCap = $lc
                    $naziv = Get-Str $rule['acNaziv']
                    $ov = Get-Str $q['acPrimaoci']
                    $to = Get-Recipients $(if ($ov) { $ov } else { Get-Str $rule['acPrimaoci'] })
                    if ($to.Count -eq 0) { throw 'Pravilo nema ispravnu adresu primaoca.' }
                    $toText = $to -join ', '
                    $fromMail = ($who -like 'Mejl:*')                                  # 1.27.0: zahtjev iz mejla (dugme Ponovo mi posalji)
                    if ($fromMail) { $script:ReqNote = "Osvježen izvještaj - poslat na tvoj zahtjev iz mejla ($((Get-Date).ToString('dd.MM.yyyy. HH:mm')))." }
                    try { $res = Invoke-Report $conn $set $rule ([string[]]$to) $folder ((-not $ov) -or $fromMail) }
                    finally { $script:ReqNote = '' }
                    $cnt = $res.Count
                    if (-not $ov -and -not $DryRun -and $res.Watch) { Save-WatchState $conn $res.Watch }      # Prati artikal (1.26.0): samo primaocima pravila
                    if ($res.Skipped) {
                        $status = 'PRESKOČENO'; $poruka = "Nije poslato: $($res.Msg)."; $lc.Stage = 'PRESKOCENO'
                    } else {
                        $poruka = $(if ($fromMail) { "Poslato na zahtjev iz mejla: $($res.Msg)." } else { "Poslato ručno: $($res.Msg)." })
                        if (-not $ov) { [void](Invoke-Exec $conn 'UPDATE dbo._Izvjestaji_Pravila SET adZadnjeSlanje = GETDATE() WHERE anId = @id;' @{ '@id' = $ruleId }) }
                        if ($res.File) { Remove-Item $res.File -ErrorAction SilentlyContinue }      # 1.46.0: i bez priloga
                    }
                }
                if (-not $isPreview) { $done++ }
            }
            catch {
                $status = 'GREŠKA'; $poruka = $_.Exception.Message; if (-not $isPreview) { $errs++ }
                if ($null -ne $lc) { $lc.Error = Get-ErrText $_ }
            }
            finally { $script:Capture = $null; $script:LogCap = $null }
            [void](Invoke-Exec $conn 'UPDATE dbo._Izvjestaji_Zahtjevi SET adObradjeno = GETDATE(), acStatus = @s, acPoruka = @m WHERE anId = @id;' @{
                '@s' = $status; '@m' = $poruka; '@id' = [int]$q['anId'] })
            if ($req.Columns.Contains('acPrilog') -and $q['acPrilog'] -is [byte[]]) {          # prilog se ne cuva u bazi poslije slanja
                [void](Invoke-Exec $conn 'UPDATE dbo._Izvjestaji_Zahtjevi SET acPrilog = NULL WHERE anId = @id;' @{ '@id' = [int]$q['anId'] })
            }
            if (-not $isPreview) { Write-DbLog $conn $ruleId $naziv $toText $cnt $status $poruka $true $lc }      # pregled ne ide u log slanja
            Write-FileLog "Zahtjev $($q['anId']) ($naziv -> $toText): $status $poruka (trajalo $([Math]::Round($swq.Elapsed.TotalSeconds, 1)) s)"
            Close-ReqPhase
        }
    }
    # 1.28.0: zahtjev koji je ostao "u obradi" iz prethodnog kruga (job prekinut usred izvjestaja) -> greska, ne pokusava se
    # beskonacno (samo jedan krug radi u isto vrijeme - SQL Agent ne pokrece isti job dvaput)
    if (-not $DryRun) {
        try {
            $st = Invoke-Exec $conn ("UPDATE dbo._Izvjestaji_Zahtjevi SET adObradjeno = GETDATE(), acStatus = N'GREŠKA', " +
                                     "acPoruka = N'Obrada je prekinuta - server je prestao sa radom usred ovog zahtjeva (npr. vremensko ograničenje joba). Pokušaj ponovo; ako se ponovi, pogledaj izvjestaji.log na serveru.' " +
                                     "WHERE adObradjeno IS NULL AND acStatus = N'RADI';")
            if ($st -gt 0) { Write-FileLog "Prekinutih zahtjeva iz prethodnog kruga: $st (oznaceni kao GRESKA)." }
        } catch { Write-FileLog "Provjera prekinutih zahtjeva: $($_.Exception.Message)" }
    }
    # 1.27.0: zahtjevi iz mejla (dugme Ponovo mi posalji) -> _Izvjestaji_Zahtjevi, pa ih $reqPass odmah obradi
    if (-not $DryRun -and $script:ResendOn) {
        try {
            $mr = Invoke-MailRequests $conn $set
            Set-ResendStatus $conn $(if ($mr.Seen -eq 0) { 'OK - nema novih zahtjeva' } else { "OK - zahtjeva: $($mr.Seen), prihvaćeno: $($mr.Accepted)$(if ($mr.Rejected) { ", odbijeno: $($mr.Rejected) (razlog u izvjestaji.log)" })" })
        } catch {
            # 1.28.0: dok prijem ne radi, dugme se ne stavlja u mejlove (klik ne bi nista uradio)
            $script:ResendOn = $false
            Write-FileLog "Ponovno slanje: sanduce se ne moze procitati - $(Get-InnerErr $_). Dugme u mejlovima je iskljuceno dok prijem ne proradi."
            Set-ResendStatus $conn ("GREŠKA - $(Get-InnerErr $_). Dugme se ne prikazuje u mejlovima dok prijem ne proradi.")
        }
    }
    if (-not $DryRun) { . $reqPass }

    # 2) pravila po rasporedu
    $rules = Get-Table $conn 'SELECT * FROM dbo._Izvjestaji_Pravila WHERE anUkljuceno = 1 ORDER BY anId;'
    foreach ($rule in $rules.Rows) {
        $id = [int]$rule['anId']
        $naziv = Get-Str $rule['acNaziv']
        if (-not ($DryRun -and $Sve)) {
            $due = Get-DueTime $rule $now
            if ($null -eq $due) { continue }
            $last = $rule['adZadnjeSlanje']
            if ($last -isnot [DBNull] -and [datetime]$last -ge $due) { continue }              # vec poslato za ovo vrijeme
            $try = $rule['adZadnjiPokusaj']
            if ($try -isnot [DBNull] -and [datetime]$try -ge $due -and ($now - [datetime]$try).TotalMinutes -lt 60) { continue }   # greska: ponovo za sat
        }
        $to = Get-Recipients (Get-Str $rule['acPrimaoci'])
        $toText = $to -join ', '
        $cnt = $null
        $cap = $(if ($DryRun) { $null } else { New-LogCap 'RASPORED' $rule })          # 1.25.0: detalji slanja
        $script:LogCap = $cap
        $swr = [Diagnostics.Stopwatch]::StartNew()                                     # 1.28.0: trajanje u logu
        Set-ReqProgress $conn $null "'$naziv'"
        try {
            if ($to.Count -eq 0) { throw 'Pravilo nema ispravnu adresu primaoca.' }
            if (-not $DryRun) { [void](Invoke-Exec $conn 'UPDATE dbo._Izvjestaji_Pravila SET adZadnjiPokusaj = GETDATE() WHERE anId = @id;' @{ '@id' = $id }) }
            $res = Invoke-Report $conn $set $rule ([string[]]$to) $folder
            $cnt = $res.Count
            if (-not $DryRun -and $res.Watch) { Save-WatchState $conn $res.Watch }       # Prati artikal (1.26.0): snimak poslije slanja
            if ($res.Skipped) {
                # prazan izvjestaj: ne salje se; termin se smatra obradjenim (da se ne pokusava svaki sat)
                if ($DryRun) { Write-Host "PROBA  $naziv : PRESKOČENO - $($res.Msg)" }
                else {
                    [void](Invoke-Exec $conn 'UPDATE dbo._Izvjestaji_Pravila SET adZadnjeSlanje = GETDATE() WHERE anId = @id;' @{ '@id' = $id })
                    $cap.Stage = 'PRESKOCENO'
                    Write-DbLog $conn $id $naziv $toText 0 'PRESKOČENO' "Nije poslato: $($res.Msg)." $false $cap
                    Write-FileLog "Pravilo $id ($naziv): PRESKOČENO, $($res.Msg)"
                }
                $done++
                continue
            }
            if ($DryRun) {
                Write-Host "PROBA  $naziv -> $toText : $($res.Msg), fajl $($res.File)"
            } else {
                [void](Invoke-Exec $conn 'UPDATE dbo._Izvjestaji_Pravila SET adZadnjeSlanje = GETDATE() WHERE anId = @id;' @{ '@id' = $id })
                Write-DbLog $conn $id $naziv $toText $cnt 'OK' "Poslato: $($res.Msg)." $false $cap
                Write-FileLog "Pravilo $id ($naziv -> $toText): OK, $($res.Msg) (trajalo $([Math]::Round($swr.Elapsed.TotalSeconds, 1)) s)"
                if ($res.File) { Remove-Item $res.File -ErrorAction SilentlyContinue }      # 1.46.0: i bez priloga
            }
            $done++
        }
        catch {
            $errs++
            $m = $_.Exception.Message
            if ($DryRun) { Write-Host "PROBA  $naziv : GREŠKA $m" }
            else {
                if ($null -ne $cap) { $cap.Error = Get-ErrText $_ }
                Write-DbLog $conn $id $naziv $toText $cnt 'GREŠKA' $m $false $cap
                Write-FileLog "Pravilo $id ($naziv): GREŠKA $m (trajalo $([Math]::Round($swr.Elapsed.TotalSeconds, 1)) s)"
            }
        }
        finally { $script:LogCap = $null; Close-ReqPhase }
    }

    # 2b) zahtjevi upisani dok su se slala pravila (npr. job je vec radio kad je aplikacija trazila slanje): u istom krugu (1.17.0)
    if (-not $DryRun) { . $reqPass }

    # 2c) pregledi koje aplikacija nije preuzela (prekinuto cekanje): prilog i tekst se ne cuvaju u bazi duze od 6 sati (1.17.0)
    if (-not $DryRun) {
        try { [void](Invoke-Exec $conn "UPDATE dbo._Izvjestaji_Zahtjevi SET acPrilog = NULL, acTekst = NULL WHERE acTip = 'PREGLED' AND adObradjeno < DATEADD(HOUR, -6, GETDATE()) AND (acPrilog IS NOT NULL OR acTekst IS NOT NULL);") }
        catch { Write-FileLog "Brisanje starih pregleda: $($_.Exception.Message)" }
        # 1.25.0: prilog i tekst mejla (sa slikama potpisa) u logu slanja se cuvaju anDanaPriloga dana; ostali detalji ostaju
        try {
            if (Test-LogDet $conn) {
                [void](Invoke-Exec $conn 'UPDATE dbo._Izvjestaji_LogDetalji SET acPrilog = NULL, acTekst = NULL, adPrilogUklonjen = GETDATE() WHERE (acPrilog IS NOT NULL OR acTekst IS NOT NULL) AND adVrijeme < DATEADD(DAY, -@d, GETDATE());' @{
                    '@d' = [Math]::Max(0, [int]$script:LogDays) })
            }
        } catch { Write-FileLog "Brisanje starih priloga iz loga slanja: $($_.Exception.Message)" }
    }

    # 3) vrijeme kruga (aplikacija po njemu vidi da job radi)
    if (-not $DryRun) {
        [void](Invoke-Exec $conn 'UPDATE dbo._Izvjestaji_Postavke SET adZadnjiKrug = GETDATE(), acZadnjiKrug = @m;' @{
            '@m' = "Poslato: $done, greške: $errs (skripta $Version)" })
    }
    if ($errs -gt 0) { $exit = 1 }
}
catch {
    $exit = 2
    Write-FileLog "KRUG NIJE IZVRŠEN: $($_.Exception.Message)"
    if ($DryRun) { Write-Host "GREŠKA: $($_.Exception.Message)" }
}
finally {
    if ($conn) { $conn.Dispose() }
}
exit $exit
