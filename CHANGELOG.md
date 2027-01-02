# Cer IT - istorija verzija

Svaka verzija je opisana i u zaglavlju aplikacije (`src/00-Zaglavlje.ps1`). Najnovija je prva.

## 4.22.0

- **Načini dostave: promjena šifre** (`acDelivery`) - u prozoru stavke *Promijeni...* ili desni klik. Mijenja se i u dokumentima, narudžbama, subjektima i ostalim zapisima koji je koriste.
- Isti postupak kao za šifru kupca: prvo *Provjeri* (spisak tabela i broj zapisa, bez izmjena), pa potvrda. Ako nešto ne uspije, vraća se stara šifra. `_Undo` tabele se ne diraju.

## 4.21.0

- **Šifarnici: Načini dostave** (`tHE_SetDelMet`, Ctrl+6) - unos novog, izmjena (naziv, aktivan, transport, ATENA), izmjena više označenih, izvoz.
- Brisanje samo ako se način nigdje ne koristi (provjeravaju se sve tabele sa šifrom dostave i strani ključevi); inače se vidi gdje se koristi i nudi se deaktiviranje.
- U prozoru stavke kartica *Korišćenje*: broj dokumenata, narudžbi, kupaca i dobavljača. Šifra se poslije unosa ne mijenja.

## 4.20.1

- **Računari na mreži: poseban nalog za radnje** (*Mreže... - Nalog za radnje*): nalog koji je administrator na računarima, a ne mora imati pravo na serveru. Za vezu sa serverom i skeniranje ostaje nalog servera. Lokalni nalog na računarima se upisuje kao `.\korisnik`.
- Poruka o nedovoljnim pravima navodi koji nalog je korišten.

## 4.20.0

- **Računari na mreži: radnje na desni klik** (jedan ili više označenih, samo administrator): *Ugasi*, *Restartuj* (odmah ili za 1 - 60 minuta, sa porukom korisniku), *Otkaži zakazano gašenje*, *Upali* (Wake-on-LAN), *Pošalji poruku*, *Podaci o računaru* (ko je prijavljen, od kad je upaljen, model, serijski broj, RAM, diskovi, MAC), *Udaljena radna površina*.
- **Prikaz Ugašeni**: računari koji su ranije bili upaljeni, a na zadnjem skeniranju se nisu javili, sa vremenom kad su zadnji put viđeni. Pamte se 180 dana (`mreza-racunari.json` u folderu podataka).
- **Rezervni server** za skeniranje i radnje: koristi se kad se prvi ne javi. Može imati svoj nalog.
- Zaštita: prije gašenja se provjerava naziv računara na toj adresi; ovaj računar, server baze i serveri za skeniranje se ne mogu ugasiti; ostali serveri samo pojedinačno, uz upisan naziv. Prozor upozorava ko trenutno radi u Pantheonu. Sve ide u audit log.

## 4.19.0

- **Računari na mreži: skeniranje preko servera.** Lokacije do kojih ovaj računar ne može direktno (npr. preko VPN-a) skenira server na kome je uključen PowerShell Remoting. Uključuje se u *Mreže...*: server, nalog i lozinka (čuva se šifrovana), dugme *Provjeri vezu*.
- Mreža u kojoj je ovaj računar skenira se i dalje direktno, istovremeno sa ostalima. Na serveru se ništa ne instalira i ne upisuje.
- Kad Windows ne dozvoljava prijavu na server (TrustedHosts), prozor ispisuje tačnu komandu.
- Velika mreža: pamte se i segmenti koje prijave Active Directory i Pantheon.

## 4.18.0

- **Nova stranica: Računari na mreži** (Tim i alati) - koji su računari upaljeni, po lokacijama, sa nazivom računara i ko na njemu radi u Pantheonu.
- Lokacije i mreže se unose dugmetom *Mreže...* (jedna u redu, može i lijepljenje iz Excela; `192.168.1.0/24` ili `10.1.x.x`, od /16 do /32). Čuvaju se samo u `config.ini` (`[Mreze]`).
- Upaljen = odgovara na ping, ili upravo radi u bazi Pantheona, ili se vidi u ARP tabeli (samo mreža u kojoj je i ovaj računar).
- Naziv: NetBIOS, sesija u bazi Pantheona, DNS, Active Directory (kolona *Naziv iz*). Iz Active Directoryja i sistem i opis računara.
- Prikaz *Računari* ili *Svi uređaji* (štampači, kamere, ruteri...), kartice lokacija sa brojem upaljenih, pretraga, osvježavanje na 5 / 15 / 30 minuta, izvoz u Excel i PDF.
- Velika mreža (/16): cijeli opseg se provjeri jednom, poslije samo segmenti u kojima je nešto nađeno; *Cijeli opseg* ponavlja sve.
- Skeniranje radi u pozadini i kad se pređe na drugu stranicu; *Prekini* ili Esc ga zaustavlja. Samo čita: ništa se ne upisuje ni na računare ni u bazu.
- Vide je administrator i moderator. Skripta na serveru se ne mijenja (1.49.0).

## 4.17.1

- **Uvoz slika (Artikli, Slike): ident je uvijek naziv fajla.** Jedna slika prevučena na red tabele je do sada išla artiklu iz tog reda (od 3.66.0), pa je npr. `837218.jpg` mogla otići artiklu 837219. Sada red ispod miša nije bitan. Ako artikla sa tim identom nema, slika se ne uvozi.
- Dok se slika prevlači, piše kom identu ide (iz naziva fajla).
- Ispravka: u prozoru *Uvoz slika artikala* sličica je bila prazan bijeli kvadrat, sada se vidi.
- Skripta na serveru se ne mijenja (1.49.0).

## 4.17.0

- **Analitika u tekstu mejla: Po načinu plaćanja** (prodaja i obračun) - virman, kredit, gotovina, kartice po bankama..., nazivi iz Pantheonovog šifarnika načina plaćanja, sa iznosom, udjelom i redom UKUPNO.
  - Račun plaćen na više načina dijeli se srazmjerno plaćanjima, povrat se oduzima. Račun bez upisanih plaćanja, i neplaćeni dio, idu na način plaćanja sa računa.
- Nazivi stavki analitike su u jednom redu kad u prozoru ima mjesta.
- Potrebna skripta na serveru: `Posalji-Izvjestaje.ps1` **1.49.0**.

## 4.16.1

- **Tabele u mejlu, Outlook za Windows**: uklonjen uzrok bijele linije ispod brojeva i viška prostora iznad teksta u ćelijama. Redovi su sada niži, a tekst je po sredini. Važi za sve stilove tabele.
- Potrebna skripta na serveru: `Posalji-Izvjestaje.ps1` **1.48.1**.

## 4.16.0

- **Izvještaji: Analitika u tekstu mejla po izboru** (ispod *Kartice pokazatelja u tekstu mejla*). Svaka izabrana stavka je tabela u mejlu, i kad se šalje bez priloga.
  - Prodaja i obračun: top artikli, kupci, sekundarne klasifikacije, brendovi, proizvođači, dobavljači i korisnici; **sve primarne klasifikacije** (P01, P02...) sa nazivom i redom UKUPNO; po objektima, vrsti dokumenta, danima i mjesecima. Uz *Zarada (RUC) i marža*: kolone RUC i marža, i top artikli i kupci po zaradi.
  - Zalihe i artikli bez prodaje: top artikli, klasifikacije, brendovi, proizvođači i dobavljači po vrijednosti zalihe.
  - *Broj redova za Top liste*: 5 do 50.
- Kartice pokazatelja su i dalje poseban izbor. Kad su izabrane stavke, dva dosadašnja grafikona se ne ponavljaju; bez izbora mejl je isti kao do sada. Prilog se ne mijenja.
- Potrebna skripta na serveru: `Posalji-Izvjestaje.ps1` **1.48.0**.

## 4.15.1

- **Tabele u mejlu u tamnoj temi Outlooka**: iza brojeva je sada puna boja. Outlook u tamnoj temi obrne svjetlinu boja, pa su dosadašnje vrlo svijetle nijanse izgledale kao providne. Red UKUPNO je u jačoj boji grada, ostali redovi u svjetlijoj; važi za sve stilove koji imaju pozadinu i za svijetlu temu.
- Potrebna skripta na serveru: `Posalji-Izvjestaje.ps1` **1.47.1**.

## 4.15.0

- **Izvještaji: Bez nedjelje (neradni dan)** - kvačica u kartici *Period* (prodaja, obračun izdatih računa, vlastiti upit).
  - Period *Juče*: ponedjeljkom se šalje **subota**. U naslovu i mejlu piše *prethodni radni dan* i datum.
  - Ostali periodi (sedmica, mjesec...): dokumenti sa datumom u nedjelju se ne računaju, a u mejlu piše *bez nedjelje*. Isto važi za *Provjeri obračun* i *Računi*.
  - Artikli bez prodaje: artikal prodat nedjeljom i dalje je prodat. Vlastiti upit: pomjera se samo *Juče*, ostale periode uređuje sam upit.
- **Dani slanja**: dugme *Pon - Sub*.
- Postojeća pravila rade kao do sada dok se kvačica ne uključi.
- Potrebna skripta na serveru: `Posalji-Izvjestaje.ps1` **1.47.0**.

## 4.14.0

- **Izvještaji: mejl bez priloga** - u kartici *Dokument u prilogu*, uz *PDF*, *Excel* i *Oba* (PDF i Excel), sada i **Bez priloga**. Važi za sve tipove izvještaja.
  - Tabela je u tekstu mejla, fajl se ne pravi. *Najviše redova u mejlu*: 25 do 500 (podrazumijevano 100). Ako ih ima više, piše koliko nije prikazano, a red UKUPNO je uvijek na kraju.
  - Slike artikala i Analitika idu samo uz prilog; kartice pokazatelja u mejlu rade i bez njega.
  - Po gradovima: ako je uključen spisak računa, i on je u mejlu.
- **Stil tabele u mejlu**, sa pregledom u bojama izvještaja: *Klasična*, *Linije*, *Zebra*, *Mreža*, *Tamno zaglavlje*, *Zbijena*, a za obračun po gradovima i *Grad u redu, sa udjelom* i *Kartica po gradu*. Po gradovima važi i kad se šalje prilog.
- **Po gradovima: paleta za boju grada** - klik na kvadratić otvara 60 boja, polje za svoju boju (#RRGGBB) i *Automatska*. Tačka označava boju koju već ima drugi grad. Presvijetla boja se potamni da bijeli naslov ostane čitljiv.
- Postojeća pravila šalju isto kao do sada.
- Ispravka na serveru: poslije uspješnog slanja bez fajla brisanje priloga više ne javlja grešku.
- Potrebna skripta na serveru: `Posalji-Izvjestaje.ps1` **1.46.0**. Do zamjene i dalje stiže prilog.

## 4.13.0

- **Izvještaji → Obračun po gradovima: svaki grad u svojoj boji** - ista boja u mejlu, PDF-u i Excelu (zaglavlje puna boja, iznosi svijetla nijansa), a kod oblika *Grupe u bojama* i *Kartice* i u spisku računa.
  - Uključeno i za postojeća pravila. Kartica *Gradovi* → *Svaki grad u svojoj boji*; klik na kvadratić ispred grada bira sljedeću slobodnu boju.
  - Iznosi u Excel tabeli po gradovima imaju separator hiljada i dvije decimale, a red UKUPNO je podebljan.
- Period u mejlu i naslovu ovog izvještaja: jedan dan se piše kao jedan datum, a za izabrani period više ne piše *period period (...)*.
- Potrebna skripta na serveru: `Posalji-Izvjestaje.ps1` **1.45.0**.

## 4.12.0

- **Izvještaji → Obračun po gradovima: spisak računa u istom dokumentu** (kartica *Gradovi* → *Spisak računa*): *Bez spiska*, *U istom dokumentu (Excel i PDF)* ili *Kao poseban Excel uz mejl*.
  - Excel: poslije tabele po gradovima, na listu *Računi* (kartice: po jedan list za grad i list *Računi Ukupno*). PDF: ispod tabele, ili na novoj strani kad nema mjesta.
- **Oblik spiska**: kao Pantheonov ispis 164, grupe u bojama, kartice, obična tabela - isti oblici kao u ostalim obračunima. Pregled je odmah ispod izbora. Tema tabele, boja i zaglavlje firme važe i za spisak.
- Pravila sačuvana u 4.11.0 ostaju kakva su bila (poseban Excel, grupe u bojama).
- Potrebna skripta na serveru: `Posalji-Izvjestaje.ps1` **1.44.0**.

## 4.11.0

- **Izvještaji → Obračun izdatih računa: dugme *Računi*** pored *Provjeri obračun* - svi računi iz kojih je zbir, za period i kriterijume iz prozora (pravilo ne mora biti sačuvano).
  - Izbor grada (kod ostalih rasporeda: objekta) sa brojem računa i iznosom, pretraga, zbir prikazanih računa, izbor kolona, izvoz u Excel i PDF.
  - Dvoklik ili Enter otvara račun. Iznosi su zbir stavki koje ulaze u izvještaj. Najviše 50.000 računa.
- **Po gradovima: *Uz mejl i spisak računa (Excel)*** - drugi prilog `..._racuni.xlsx`, računi grupisani po gradu sa zbirom za svaki grad (`acParametri.racuni`).
- `Posalji-Izvjestaje.ps1` **1.43.0** (samo za spisak uz mejl; dugme *Računi* radi i bez zamjene skripte).

## 4.10.0

- **Izvještaji → Obračun izdatih računa: raspored *Po gradovima*** (kartica *Dokument u prilogu* → *Raspored redova*), kao Pantheonov ispis *dnevna prodaja po PJ*.
  - Svaki grad je kolona sa zbirom svojih objekata, zadnja kolona je *Ukupno*. Računaju se samo objekti iz spiska.
  - Kartica **Gradovi**: naziv, objekti (kvačice), redoslijed kolona, dodavanje i uklanjanje, *Podrazumijevani*. Objekat je najviše u jednom gradu. Objekat kojeg nema u šifarniku je prijavljen.
  - **Iznos** sa ili bez PDV-a. **Redovi**: samo UKUPNO, ili po danu, vrsti dokumenta, klasifikaciji ili artiklu.
  - Tabela je u tekstu mejla i u prilogu (Excel, PDF ili oba). Iznosi se zaokružuju tek na kraju, kao u Pantheonu.
  - Prvi izbor rasporeda u pravilu označi vrste dokumenata i idenata sa Pantheonovog ispisa (dugme *Vrste kao u Pantheonovom ispisu*) i isključi zaradu; oboje se može promijeniti.
  - **Provjeri obračun** pokazuje iznos po gradu prije slanja.
- Potrebna je nova skripta na serveru: `Posalji-Izvjestaje.ps1` **1.42.0**. Sa starijom se ovakvo pravilo ne može sačuvati (stigao bi detaljni obračun).

## 4.9.0

- **Oblici ispisa → uređivač: pravi uređivač koda** (umjesto običnog tekstualnog polja).
  - Brojevi redova, boje za oznake, atribute i vrijednosti, istaknut naziv polja (`Name`), označen trenutni red.
  - **Prelom** dugih redova sa uvlačenjem, pa je cijela oznaka vidljiva bez vodoravnog pomjeranja (samo prikaz, kod se ne mijenja). Pamti se.
  - **Sažimanje** strana i traka (pojedinačno ili sve). Slike, podaci i skripta u kodu su odmah svedeni na kratku oznaku (npr. *skripta, redova: 181*); dvoklik ih otvara.
  - **Formatiraj**: svaka oznaka u svom redu, uvučena po nivou. Mijenjaju se samo praznine između oznaka; prije primjene se provjeri da su sve oznake i vrijednosti iste.
  - **Pretraga** (Ctrl+F) boji sve pojave, **zamjena** (Ctrl+H) jednu ili sve, **idi na red** (Ctrl+G), **korak nazad / naprijed** (Ctrl+Z / Ctrl+Y) i poslije nacrta, fonta, stila i kolona.
  - Red sa greškom je crven, a klik na poruku iznad pregleda vodi na njega. Veličina slova: Ctrl+točkić ili dugmad (pamti se).
- **Uvećanje pregleda**: cijela strana, širina ili 50-400 % (Ctrl+točkić, Ctrl +, -, 0, 1). Uvećan pregled se pomjera prevlačenjem i crta se oštrije. **Cijeli ekran** (F11): isti pregled bez ostatka prozora, izlaz Esc.
- **Spisak oblika**: dugme **Kolone** (i desni klik na zaglavlje) bira šta se vidi, i pamti se. Kratke kolone imaju stalnu širinu, pa se zaglavlja više ne sijeku.
- **Dugmad po namjeni, sa ikonicama**: *Uvezi oblike* i *Izvezi* (fajlovi), *Analiziraj*; desno *Kolone* i *Obriši*. *Otvori i uredi* i *Preimenuj* su ispod pregleda izabranog oblika.
- **Uvoz prevlačenjem**: fajlovi (`.xml`, `.fr3`, `.bin`) i folderi se puste na spisak ili u prozor uvoza. Prozor za svaki fajl pokazuje radnju - *Zamjena*, *Novi*, *Vraćanje* (obrisani oblik iz rezervne kopije), *Isto*, *Dopuni podatke* ili *Ne može* sa razlogom - veličinu i ocjenu za štampu prije i poslije, i sliku trenutnog i novog oblika jednu pored druge. Šifra se može ispraviti, a red isključiti kvačicom.
  - **Novi oblik iz fajla**: šifra koja ne postoji pravi novi oblik na osnovu izabranog postojećeg (forma, vrste dokumenata i prava). *Uvezi kao novi* čuva postojeći i daje prvu slobodnu šifru.
  - Potvrda poimenično navodi šta se zamjenjuje, a šta je novo. Rezervna kopija i provjera poslije upisa rade kao i do sada.
- **Ispravka**: polja *Font u kodu* i *Stil polja* (font, veličina, boje, okvir) nisu prikazivala izabranu ni upisanu vrijednost. Početni font za zamjenu je sada Arial.
- Uređivač koristi biblioteku AvalonEdit 6.3.2 (MIT), ugrađenu u Cer IT; ništa se ne instalira.

## 4.8.2

- **Oblici ispisa zapisani komprimovano (`PKZ#900Z`)** - novi Pantheonovi originalni oblici (npr. 2IT, 2IS, 2IU, A0Z). Cer IT ih je do sada čuvao kao `.bin` i nije ih mogao prikazati ni mijenjati, jer ih je po prva dva slova (PK) čitao kao zip. Unutra je običan FastReport XML: `PKZ#900Z` (8 B), dužina XML-a (uint32), 4 B oznake, pa zlib.
  - **Sačuvaj u fajl** ih čuva kao `.xml`. Pregled, uređivač, nacrti i analiza rade kao za ostale oblike.
  - **Učitaj iz fajla u Pantheon**, **Upiši u Pantheon** i **Kopiraj kao novi oblik** ih sami zapakuju u isti zapis (zaglavlje originala, nova dužina, zlib). Zapakovano se prije upisa raspakuje i poredi bajt po bajt. Oblik koji je u bazi običan XML ostaje običan XML.
  - **Rezervna kopija** takvog oblika je `.bin`, bajt za bajt kao u Pantheonu. *Učitaj iz fajla u Pantheon* prima i `.bin` (i ranije sačuvane) i vraća ga nepromijenjenog.
  - Potvrda uvoza navodi **zaštićene** oblike (`anCanEdit = 0`), jer ih nadogradnja Pantheona može vratiti na staro.
- **Pretraga više oblika odjednom**: šifre odvojene zarezom, tačka-zarezom ili razmakom (`A5K, A6E, 2IT`), ili kolona šifara zalijepljena iz Excela. Mogu se miješati tačna šifra (3 znaka), početak šifre (`A5`) i dio naziva. Ispod tabele piše koje tražene šifre ne postoje. Polje za pretragu je u svom redu, a dugmad ispod njega.
- **Analiza za štampu**: koliko je kod oblika dobar za papir, ocjena 0-100 i nalazi po važnosti, svaki sa prijedlogom i dugmetom *Pokaži*.
  - Papir i margine, polja van papira i u margini, natpis koji ne staje u polje, uska kolona za iznos, dugačak naziv koji se siječe, traka koja ne raste sa tekstom, preklapanja, podloga preko teksta, sitna, blijeda i nevidljiva slova, pretanke linije, font koji nije instaliran, zaglavlje tabele samo na prvoj strani, broj strane, premala ili razvučena slika, polja koja su u pregledu a ne štampaju se, isto ime na više polja.
  - U **uređivaču** (kartica *Analiza* → *Štampa*; dosadašnja analiza je *Brzina (PDF i Excel)*), sa dugmetom *Kopiraj nalaze*.
  - U **spisku**: *Analiziraj* puni kolonu *Štampa*, a nalazi izabranog oblika su ispod pregleda.
  - U **potvrdi uvoza**: ocjena trenutnog i novog oblika (npr. *štampa 82 -> 100*).
  - Čita se samo kod: stvarne podatke i ono što Pantheon pri ispisu sakrije ili pomjeri analiza ne vidi.
- **Ispravka**: oblik sačuvan sa zarezom kao decimalnim znakom (`Left="430,007"`) se do sada čitao kao da su položaji 0, pa su pregled, *Kolone i polja* i *Analiza* bili pogrešni. Sada se čita tačno, a nove vrijednosti se upisuju istim načinom.
- **Bočni meni**: dugme u meniju ili **Ctrl+B** ga skupi na ikone i vrati. Desna ivica se prevlači (180-420 px), ispod 140 px se meni sam skupi, a dvoklik vraća početnu širinu. Pamti se u `config.ini` (`[Izgled] MeniSirina`, `MeniSkupljen`).

## 4.8.1

- **Tekst se ne siječe** (zamjena fonta, Stil polja, nacrt): 4.8.0 je polju davala prostor za svaku razliku između starog i novog fonta, pa je i natpis kojem je veličina samo povećana (npr. *Datum*, *PDV broj* sa 6 na 8 pt u polju od 14–15 px) dobijao veći razmak redova - tekst se podigao i više nije bio u ravni sa svojom vrijednošću. Sada se računa prema donjoj ivici polja: polje kojem novi font ili veličina još staje se ne dira; ako ne staje, dobija tačno onoliko koliko prelazi (a ako je i staro slovo prelazilo ivicu, novo ne smije preći više od starog).

## 4.8.0

- **Oblici ispisa → uređivač → kartica Stil polja**: izgled izabranih polja bez kucanja koda - font, veličina (poeni), podebljano / obično, kurziv, podvlačenje, boja slova, pozadina (ili bez pozadine), vodoravno i okomito poravnanje, okvir (bez, oko polja, linija dolje / gore, gore i dolje, lijevo i desno), boja i debljina okvira i linije, format broja (cijeli, 2 / 3 / 4 decimale, bez tačke) i datuma, prikaz nule, prikaži / sakrij. Polja se biraju u spisku: **kolone tabele** (svi natpisi, sve stavke, sav zbir, pa svaka kolona; *Dio kolone* bira natpis, stavku ili zbir), **redovi i trake ispod stavke** i **sva polja po trakama** (sva polja trake ili jedno). Pretraga po tekstu, imenu i fontu (bez obzira na č / ć / š / ž / đ). Klik na polje u pregledu ga izabere, Ctrl + klik dodaje ili makne. *Trenutno* pokazuje stil izabranih polja, *Primijeni* upisuje samo stvarne promjene, *Vrati prethodno* vraća kod od prije zadnjeg stila (do 20 koraka). Polje sa fontom trake dobija svoj font; simbol i barkod fontovi se ne diraju.
- **Tekst se ne siječe** (kvačica u *Font u kodu* i u *Stil polja*, nacrt uvijek): FastReport razmiče redove za visinu slova i razmak redova, isto za svaki font, a slova crta punom ćelijom fonta. Segoe UI ima višu ćeliju (1,33 visine slova) od Tahome (1,21) i Ariala (1,12), pa je spuštao tekst i odsijecao donji dio zadnjeg reda (g, j, p, y; npr. *Kupac*, *Podgorica*, zadnji red zaglavlja firme). Sada polje dobija tačno onoliko koliko novi font ili veličina traže više: jedan red na sredini ili dolje - veći razmak redova (tekst se podigne, polje ostaje isto), polje koje se rasteže - razmak redova, ostalo - visina (na sredini: na obje strane); traka raste samo ako polje izađe iz nje. Ćelija fonta se čita iz samog fonta (Windows), za poznate fontove postoji i tabela. Manja slova ništa ne smanjuju.

## 4.7.0

- **Kompanija → Oblici ispisa → Obriši...** briše i **zaštićene** oblike (`anCanDelete = 0`), ali samo uz posebnu kvačicu u potvrdi (*Obriši i zaštićene oblike (n)*). Potvrda ih navodi odvojeno i upozorava da su to obično Pantheonovi originalni oblici koje nadogradnja može ponovo dodati. Podrazumijevani oblici, oblici iz Pantheonovog menija izvještaja i oni koje koristi neka druga tabela i dalje se ne brišu. Rezervna kopija prije brisanja i vraćanje rade kao i do sada; u dnevnik ide oznaka *zaštićen*. `sql\FirmaRepDelete.sql` dobija `@f` (bez transakcije, uslov ponovo u `WHERE`).
- **Preimenuj...**: novi naziv oblika (`tPA_Reports.acName`, do 100 znakova) - u spisku oblika (ispod pregleda) i u uređivaču. Šifra, kod, vrste dokumenata i prava ostaju; za zaštićen oblik (`anCanEdit = 0`) napomena da nadogradnja može vratiti stari naziv.
- **Uređivač oblika → Sačuvaj kao nacrt...**: iz koda oblika se izvuku font, debljina, boja slova, pozadina i okvir za svaku ulogu polja (naslov, naziv firme, zaglavlje kolona, stavke, zbir, za plaćanje, okviri, ostali tekst, linije i oblici) i sačuvaju kao **svoj nacrt** u `nacrti-ispisa.xml` pored `config.ini` (element `uloga`). Nacrt se nudi u listi *Nacrt* kod drugih oblika (stil iste uloge, položaji ostaju; druga boja zamjenjuje boju nacrta) i u prozoru za štampu (PDF iz Cer IT-a: font, boja i najbliži raspored). Svoj nacrt se briše dugmetom *Obriši nacrt*.
- **Font u kodu**: zamjena fonta u postojećem kodu - jedan font (lista sa brojem polja) ili *svi fontovi teksta* (bez simbola i barkod fontova) -> izabrani ili upisani font. Mijenja se samo `Font.Name`; veličina, debljina i boja ostaju; RTF polja zadržavaju svoj font (prijavljeno).
- **Pretraga u kodu (Ctrl+F)** se vidi: narandžasta oznaka preko koda i kad je fokus u polju za pretragu, *pogodak i od n*, pogodak se dovodi u vidno polje i vodoravno (dugi redovi XML-a), F3 / Shift+F3 sljedeći / prethodni, Esc vraća u kod, označen tekst ide u pretragu.
- **Pregled oblika**: polje koje se ne može nacrtati više ne obara cijeli pregled - dobija crveni okvir, a ostatak strane se crta. Greška (i za cijeli pregled) je u polju ispod slike iz kojeg se može kopirati, sa imenom polja i trakom. Dugačka strana (npr. traka za kasu) prikazuje početak umjesto da pregled padne; zaobljeni okviri nulte veličine i obrnute mjere ne obaraju crtanje.

## 4.6.1

- **Analiza oblika** broji `sqlexp` i u **skripti** koju trake i polja po stavci pozivaju (`OnBeforePrint` i sl.), ne samo u poljima. Do sada je takav upit bio nevidljiv: oblik koji tri upita po stavci spoji u jedan, u skripti trake, dobijao je *Nema SQL upita po stavci*. Sada nalaz kaže gdje su upiti (npr. *1 u skripti (DetailOnBeforePrint)*). Kad je ostao jedan upit po stavci, prijedlog kaže da je to najmanje što se može sa `sqlexp`. Upozorenje za šifru sa apostrofom važi i za skriptu.

## 4.6.0

- **Kompanija → Oblici ispisa → Obriši...**: briše označene oblike (ili izabrani red), najviše 200 odjednom.
  - Briše se **samo ono što Pantheon dozvoljava**: oblik ima `anCanDelete = 1`, nije podrazumijevani, nije u Pantheonovom meniju izvještaja (`tPA_SysReport`, `tPA_SysReportObject`, `tPA_SysReportOrg`) i nijedna druga tabela ga ne koristi (Pantheonov registar veza `tPA_SysRef` i strani ključevi). Za ostale potvrda kaže zašto se ne brišu.
  - Potvrda za svaki oblik pokazuje veze sa vrstama dokumenata, prava korisnika i grupa, koliko je puta štampan i kada zadnji put. Ako je dnevnik štampe prevelik da se pročita za 25 s, potvrda ide bez toga.
  - Prije brisanja se pravi **rezervna kopija** u *Rezervne kopije*: cijeli red oblika, veze sa vrstama i prava, kao `..._obrisan_oblik_A63_....xml`. Kopija se čita nazad i provjerava, i bez ispravne kopije nema brisanja.
  - Bez transakcije, korak po korak: prvo prava korisnika i grupa, pa veze sa vrstama, pa red oblika, uz iste uslove u `WHERE`. Ako red oblika ne bude obrisan, veze i prava se odmah vraćaju iz kopije. Dnevnik štampe (`tPA_ReportLog`) ostaje. Svako brisanje ide u dnevnik izmjena.
  - **Vraćanje**: *Učitaj iz fajla u Pantheon* prepoznaje rezervnu kopiju obrisanog oblika i vraća cijeli oblik (red, veze i prava). Ako je šifra u međuvremenu zauzeta, oblik dobija slobodnu šifru i potvrda to kaže.
- **Uređivač oblika - kartica *Analiza*** (pored *Kod (XML)* i *Kolone i polja*): koliko posla oblik daje FastReportu za PDF i Excel.
  - **Ocjena** od 0 do 100, uz *lagan / umjeren / težak*, i šta to znači za 100 stavki (npr. *300 SQL upita, 100 slika...*).
  - **Nalazi** po važnosti, svaki sa objašnjenjem i prijedlogom:
    - polja sa `sqlexp` u stavkama: upit po stavci, uz isti red koji se čita više puta i upozorenje za šifru sa apostrofom
    - slike po stavci i velike slike ugrađene u oblik
    - RTF polja po stavci
    - podtabele koje se prolaze za svaku stavku
    - skripte po stavci, prazne procedure i trake visine 0
    - *Strana x / y* (`[TotalPages#]`), koja traži dva prolaza
    - Excel: kolone od svih ivica polja; ivice koje se razilaze za 0,5-3 px daju uske pomoćne kolone
    - broj fontova, nestandardni fontovi i skupovi podataka koji se ne koriste
  - **Pokaži** označi polje na pregledu i njegov tag u kodu (sljedeći klik prelazi na sljedeće polje), a **U kodu** prebacuje na kod. **Poravnaj u kodu** stavkama i zbirovima tabele daje ivice natpisa iz zaglavlja (samo `Left` / `Width`), pa je tabela u Excelu čista.
  - Analiza samo čita kod i prati izmjene. Stvarno vrijeme zavisi i od Pantheona, baze i broja stavki.
- **Nacrti: 13 novih ozbiljnih tema**: Korporativni, Poslovni, Bankarski, Formalni, Izvršni, Teget traka, Figtree minimal, Antracit, Revizorski, Tehnički, Klasični serif, Petrolej i Administrativni. Ukupno ih je 18, uz Klasičan.
  - **7 novih ozbiljnih boja**: teget, čelično plava, petrolej, šumska zelena, maslinasta, kestenjasta i antracit.
  - **Font po izboru** u prozoru *PDF i štampa* (*Iz nacrta* ili jedan od ozbiljnih fontova) i u uređivaču oblika. Font se pamti uz nacrt po vrsti dokumenta (`[Ispis] Nacrti = vrsta:NACRT:boja:font`). Officeovi fontovi (Book Antiqua, Garamond, Century Gothic) nude se samo ako su instalirani.
  - **Figtree** (2.001, SIL Open Font License) i **Inter** su ugrađeni u Cer IT, **samo za PDF i štampu iz Cer IT-a**. Ne instaliraju se u Windows: raspakuju se u `%LOCALAPPDATA%\CerIT\Fontovi`. U Pantheonovom obliku nacrt sa Figtree ili Inter dobija **Segoe UI**, jer Pantheon štampa fontom instaliranim na računaru. Uređivač nudi samo Windows fontove.
  - Kartice nacrta u prozoru *PDF i štampa* su u polju sa klizačem, a izabrana se sama prikaže.

## 4.5.0

- **Oblici ispisa → Pregled i uređivanje: kartica *Kolone i polja*** (lijevo, pored *Kod (XML)*): biraš šta se štampa bez kucanja koda.
  - **Kolone tabele** (lijevo → desno): kvačica za svaku kolonu. Kolona je natpis u zaglavlju tabele, podatak u stavci i zbir ispod, ako postoji. Uz svaku kolonu piše polje (npr. `‹acCode›` = dobavljačeva šifra), tagovi i širina. **Strelice** mijenjaju redoslijed.
  - **Oslobođeni prostor dobija**: kad sakriješ kolonu, izabrana kolona (podrazumijevano najšira, obično *Naziv*) postaje šira za njenu širinu, a kolone između se pomjere. Zaglavlje tabele ostaje bez rupe, a desna ivica tabele ostaje na mjestu. Može i *niko* (ostaje prazan prostor).
  - **Redovi ispod stavke**: polja u istoj traci ispod prvog reda (npr. **opis artikla**, dobavljač, slika artikla). **Zatvori prazan prostor u stavci**: kad ih sakriješ, ono ispod se podigne i stavka postane niža.
  - **Trake ispod stavke** (npr. napomena, tehnološki postupak, serijski broj): sakriva se traka i polja u njoj. Ako traku uključi Pantheon ili skripta oblika, polja ostaju sakrivena.
  - Pregled desno prikazuje izbor odmah, a **Primijeni u kod** ga upisuje u kod. Mijenjaju se samo atributi `Visible`, `Left`, `Width`, `Top` i `Height`, a ostatak koda ostaje bajt po bajt. Sakriveno ostaje u kodu kao `Visible="False"`: skripta oblika i Pantheon i dalje nalaze polje po imenu, a kvačica ga vraća. **Poništi izbor** briše izbor koji još nije u kodu.
- **Klik na pregled pokazuje tag**: izabrano polje dobija okvir, ispod piše ime, vrsta, podatak (npr. *Memo21 · ‹acdescr› = opis artikla (SQL iz tHE_SetItem) · traka Detail (stavke) · kod: red 61*), a tag je označen u kodu. Dugme `</>` u spisku kolona prebacuje na kod sa označenim tagom.
- **Pregled - tačni nazivi polja**: `sqlexp('select acDescr from tHE_SetItem ...')` se prikazuje kao `‹acDescr›` (do sada kao `‹acIdent›`, zadnje polje u izrazu), a izraz sa više polja kao npr. `‹PZAPLACILO/anQty›`. Natpisi sa *AutoWidth* se ne skraćuju, a RTF polje pokazuje svoj podatak (npr. `‹acNote›`).
- **Upiši u Pantheon** i **Kopiraj** prvo traže da izabrani nacrt i izbor kolona budu u kodu. Do sada se upisivao kod bez nacrta koji je bio samo u pregledu. Zatvaranje prozora pita i za izbor kolona koji nije primijenjen.

## 4.4.1

- **Oblici ispisa - Kopiraj kao novi oblik**: kopija se nije pravila nego je javljala *Failed to convert parameter value from a Object[] to a Byte[]* (definicija oblika se predavala bazi kao lista, a ne kao niz bajtova). Ispravljeno. U Pantheonu tada **ništa nije upisano**: greška nastaje prije upisa. Test sada provjerava baš tu vrstu podatka.
- Kod oblika i slike u pregledu idu kao niz bajtova bez usputnog pretvaranja, pa su pregled, upis i čuvanje u fajl malo brži.

## 4.4.0

- **Kompanija → Oblici ispisa: pregled, nacrti i uređivanje Pantheonovih oblika (FastReport).**
  - Desno od spiska je **pregled izabranog oblika** (prva strana dizajna). Polja su prikazana kao `‹naziv›` (podatke puni Pantheon pri štampi), a traka sa stavkama je ponovljena nekoliko puta.
  - **Pregled i uređivanje...** (dugme ili dvoklik na red) otvara prozor sa **XML kodom lijevo i pregledom desno**. Pregled se osvježava dok kucaš, a greška u kodu se javlja sa redom i znakom. Tu su i traženje u kodu (Ctrl+F, Enter / Shift+Enter), izbor broja redova stavki i listanje strana oblika.
  - **Nacrti 2027 na oblik** (Moderan, Minimalistički, Elegantan, Snažan, Svjež 2027, uz boju po izboru). Izabrani nacrt se prvo samo vidi u pregledu, a **Primijeni nacrt na kod** ga upisuje u kod. Mijenjaju se samo **fontovi, boje, linije i pozadine**, po ulozi polja: naslov, naziv firme, zaglavlje kolona, stavke, zbir, *za plaćanje*, okviri (npr. kupac) i linije. Polja, izrazi i položaji ostaju isti, a kvačicama se bira šta se mijenja.
  - **Upiši u Pantheon**: mijenja taj oblik, uz rezervnu kopiju trenutnog (vraća se sa *Učitaj iz fajla u Pantheon*), provjeru dužine i zapis u dnevnik. Za zaštićene oblike (anCanEdit = 0) prozor savjetuje kopiju.
  - **Kopiraj kao novi oblik...**: novi oblik sa slobodnom šifrom (predlog: isto prvo slovo), sa kodom iz prozora (i nacrtom) ili kao original. **Kao original**: kopiraju se i veze sa vrstama dokumenata i prava korisnika i grupa, a original ostaje podrazumijevani oblik. Nakon kopije prozor nastavlja sa uređivanjem novog oblika.
  - Kod se čuva **bajt po bajt**: ispravan UTF-8 se uređuje kao tekst, a oblik sa bajtovima koji nisu UTF-8 (npr. skripta u Windows-1250) prikazuje se bajt po bajt. Nacrt mijenja samo atribute u postojećim oznakama i ne prepisuje cijeli XML.
  - Komprimovani oblici imaju pregled i kopiju, ali upis odavde nije moguć (kao i do sada). Oblici za matrični štampač i Delphi binarni oblici nemaju pregled.
- **Izvještaji - Fiskalizovan: DA** (kvačica ispod tipa, podrazumijevano uključena) za **Obračun izdatih računa, Prodaju po artiklu (i bez prodaje), Prodaju po korisniku i Prati artikal**: prodato je samo ono što je na računu sa fiskalnim brojem (kao kolona *Fiskal.* u Dokumentima). Važi i za ranije sačuvana pravila, a isključena kvačica broji i nefiskalizovane dokumente. Kod *Prati artikal* račun fiskalizovan poslije zadnjeg izvještaja dolazi u sljedećem. Provjera u pravilu broji isto. Pravi ga server **`Posalji-Izvjestaje.ps1` 1.41.0**.
- *Da li ste znali?*: nasumičan redoslijed rjeđe stavlja dvije zanimljivosti iste teme jednu za drugom.

## 4.3.0

- **Nacrti izgleda dokumenata za 2027.** (PDF i štampa iz prozora dokumenta - narudžbenice, računi, ponude, otpremnice). Podaci su isti, mijenja se samo oblik ispisa; **dosadašnji izgled ostaje kakav je bio** (*Klasičan*) i on je podrazumijevan dok sami ne izaberete drugi.
  - Pet novih nacrta: **Moderan** (kupac u kartici, traka sa podacima o dokumentu, iznos za plaćanje u boji), **Minimalistički** (puno bijelog prostora, tanke linije, veliki razmaknut naslov), **Elegantan** (centrirano zaglavlje, naslovi u fontu Georgia, dupla linija, druga ukrasna boja), **Snažan** (tamna traka preko vrha, tamno zaglavlje tabele, traka za iznos) i **Svjež 2027** (traka u boji uz ivicu, font Bahnschrift, datumi u zaobljenim oznakama).
  - U svim novim nacrtima: redni broj stavke, druga i sljedeće strane sa kraćim zaglavljem, *Strana x / n*, PDV po stopama, iznos slovima, napomena i poziv na broj.
  - Prozor **PDF i štampa** je širi: desno je **pregled prve strane sa stvarnim podacima dokumenta** (klik otvara pregled svih strana), a ispod opcija kartice nacrta sa sličicama, **9 boja** i **"Uvijek ovaj izgled za vrstu ..."** - izbor se pamti po vrsti dokumenta (config.ini `[Ispis] Nacrti`), pa se npr. računi otvaraju u novom izgledu, a ostalo ostaje klasično.
  - Nacrti su opisani u `resursi\nacrti-ispisa.xml` (font, boja, vrsta zaglavlja, tabele i zbira). Fajl `nacrti-ispisa.xml` pored config.ini (isti oblik) dodaje svoje nacrte ili mijenja ugrađene - bez nove verzije.
  - Popis (inventar) i Pantheonovi obrasci ispisa (FastReport) nisu dirani.
- **Pravila izvještaja - "Tema važi i za grupe"**: uz izgled tabele (Excel i PDF) može se uključiti da i grupisani podaci dobiju boje izabrane teme - redovi i naslovi grupa u dvije nijanse teme umjesto narandžaste / plave / zelene..., jezičci listova (kartice) i trake grupa u PDF-u u boji teme. Pregled u pravilu odmah pokazuje izgled. Pravi ga server **`Posalji-Izvjestaje.ps1` 1.40.0** (`izgledTabele.grupe`; starija skripta šalje dosadašnje boje grupa).
- **Zanimljivosti**: čuva se najviše **1.500 preuzetih** (najstarije se same brišu), pa ni poslije mnogo godina fajl ne raste preko ~0,6 MB; učitavanje i redoslijed su brži. U *Podešavanja → Da li ste znali?* piše **koliko zauzimaju** fajl preuzetih, fajl viđenih i ugrađene zanimljivosti.
- **Zaglavlje bočnog menija (logo i naziv) u boji vrha prozora** - po izboru (*Podešavanja → Izgled → Vrh prozora → I zaglavlje bočnog menija*), visine kao traka, pa se spaja sa vrhom prozora. config.ini `[Izgled] VrhMeni` (prazno ili 1 = uključeno, 0 = isključeno).
- **Pretraga**: rezultati su širi i udobniji - ikonica u zaobljenom kvadratu, veći razmaci, naslov i opis jasnije odvojeni, izabrani red blago osjenčen bojom akcenta (umjesto pune zelene). **Mali spinner u polju pretrage** dok se traži u bazi (artikli, dokumenti, narudžbenice) ili se podaci za pretragu još pripremaju.
- **Krugovi boja** u izboru izgleda tabele su pravi krugovi (bili su izduženi kao jaje).
- Server `Posalji-Izvjestaje.ps1` **1.40.0** (tema i za grupe); Cer IT upozori kad je na serveru starija.

## 4.2.0

- **Da li ste znali?**
  - Kartica je sada **u istom redu sa vremenskom prognozom** (pola reda, ili 40 / 60 %), pa prečice na Početnoj ostaju vidljive. Na uskom prozoru kartice idu jedna ispod druge. U podešavanjima se može staviti i ispod ili iznad prognoze, ili na dno Početne.
  - Uklonjeni su traka do sljedeće zanimljivosti i ukupan broj zanimljivosti (i brojevi pored tema).
  - **288 ugrađenih zanimljivosti** (bilo je 134) - u svakoj temi po desetak novih, napisanih za Cer IT po izvorima u koloni Izvor.
  - **Nasumičan redoslijed** u kome se ne ponavljaju već viđene, dok se ne prikažu sve (pamti se i poslije zatvaranja aplikacije).
  - **Dopuna sa interneta** u pozadini, na izabrani razmak (pri svakom pokretanju, svakih 6 / 12 sati, jednom dnevno, jednom sedmično ili samo ručno): Wikipedia na bosanskom - *Na današnji dan* (događaji iz istorije za datum), Wikipedia na srpskom - *Da li ste znali* (prikazuje se latinicom) i, po želji, **dodatna zbirka** sa https adrese u istom obliku kao `resursi\zanimljivosti.txt` (npr. sirovi fajl iz repozitorijuma - tako nove zanimljivosti stižu bez nove verzije). Preuzete se čuvaju u `%LOCALAPPDATA%\CerIT\zanimljivosti-online.txt`; uz svaku je izvor (CC BY-SA 4.0) i veza na članak. Nove teme *Dogodilo se* i *Wikipedia*.
  - Novi odjeljak **Podešavanja → Da li ste znali?** (i dugme sa zupčanikom na kartici): mjesto i širina, veličina teksta, automatska smjena i vrijeme, redoslijed (nasumično / redom), prelaz (klizanje / pretapanje / bez), pitanja (prvo pitanje ili odmah odgovor), pamćenje viđenih, zastajanje pod mišem, izvor, *Pročitaj više*, teme, izvori i razmak dopune, *Dopuni sada*, *Obriši preuzete*, stanje posljednje dopune. config.ini `[Pocetna] Zanimljivosti<ključ>` (vidi `resursi\config_sablon.ini`).
  - *Pročitaj više* otvara samo https adrese (ostalo ide na pretragu Wikipedije).
- **Još tema**: 12 novih osnova - tamne *Ametist, Grafit noć, Jantar, Moka, Neon noć, Solarna tamna, Vino* i svijetle *Solarna svijetla, Latte, Menta, Breskva, Nebo* - 12 novih gotovih kombinacija i boje *Smaragd* i *Okean*. Sunce / mjesec prebacuje Solarnu i Moka / Latte u par.
- **Zasebna boja vrha prozora** (*Podešavanja → Izgled → Vrh prozora*): kao tema, boja akcenta, 16 boja ili svoja (#RRGGBB), **nijansa** (10 - 100 %) i **prelaz** u drugu nijansu. Tekst, ikonice, dugmad i polje pretrage u traci sami dobijaju čitljivu boju (svijetlu na tamnoj, tamnu na svijetloj traci); klasična naslovna traka Windowsa dobija istu boju. config.ini `[Izgled] VrhBoja`, `VrhNijansa`, `VrhPrelaz`.
- **Novi prozor za potvrdu i obavještenje** (po uzoru na savremene nacrte modalnih prozora): prozor ispod se zatamni, kartica ulazi uz blagu animaciju, ikonica u krugu pokazuje vrstu radnje (odjava, brisanje, isključivanje, slanje, čuvanje, upozorenje, pitanje, informacija, greška), naslov i opis, dugmad desno (*Otkaži* tiho, radnja u boji - crveno za opasne). Enter i Esc i dalje znače *Otkaži*; klik van kartice je samo protrese.
- **Grupa Operacije je iznad grupe Pantheon** u bočnom meniju i u karticama Početne.
- Server `Posalji-Izvjestaje.ps1` je i dalje 1.39.0 (bez promjene).

## 4.1.0

- **Da li ste znali?** - nova kartica na Početnoj, ispod vremenske prognoze. Smjenjuje **134 zanimljivosti iz 15 tema**: nauka, astronomija, priroda, ljudsko tijelo, istorija, jezik i riječi, film, muzika, umjetnost, književnost, strip, sport, automobilizam, tehnologija i Crna Gora i region.
  - Svaka tema ima svoju boju i ikonicu; zanimljivost ulazi sa strane, a tanka traka na dnu pokazuje koliko je ostalo do sljedeće (duži tekst ostaje malo duže).
  - Neke su **pitanja** (npr. *Da li su Vikinzi nosili šljemove sa rogovima?*): odgovor se otkrije dugmetom *Otkrij odgovor* ili sam, poslije kraćeg vremena.
  - Strelice za prethodnu / sljedeću, pauza (smjena zastane i dok je miš iznad kartice), dugme **Teme** za izbor o čemu se čita, redni broj.
  - Uz svaku zanimljivost je **izvor**, a *Pročitaj više* otvori stranicu izvora ili Wikipediju u pregledaču.
  - Tekstovi su napisani za Cer IT (vlastitim riječima, ne prepisani), po provjerenim izvorima: NASA, ESA, National Geographic, Smithsonian, Guinness, UNESCO, UEFA, IOC, Britannica, Microsoft i drugi. Nalaze se u `resursi\zanimljivosti.txt` i lako se dopunjuju.
  - *Podešavanja → Početna*: uključeno / isključeno i smjena na 10 - 60 s (config.ini `[Pocetna] Zanimljivosti`, `ZanimljivostiInterval`, `ZanimljivostiBez`).
- **Suvišan okvir oko polja je uklonjen**: polje u kome se piše imalo je ivicu u boji teme i još jedan, deblji prsten oko nje (sjaj iz 3.72). Sada ima samo ivicu u boji teme (i padajući spisak, višeredno polje i pretraga). Prekidač *Sjaj oko polja* u Podešavanjima više ne postoji (`[Izgled] SjajPolja` se ne koristi).
- **Stil Windows 11 Fluent** se nije primjećivao. Sada:
  - učita se prije prvog prozora, pa ga dobiju i prozori napravljeni pri pokretanju;
  - Fluent izgled dobiju i glavna (plava) dugmad, obična dugmad i višeredna polja Cer IT-a, a ne samo kontrole bez svog stila;
  - napomena u *Podešavanja → Izgled → Stil kontrola* kaže koliko je Fluent stilova aktivno ili zašto se Fluent nije uključio; isto piše u audit.log (`FLUENT ucitan ...` / `FLUENT STIL: ...`). Tabele (filter u zaglavlju kolone) i posebna polja Cer IT-a i dalje ostaju svoji.
- Server `Posalji-Izvjestaje.ps1` je i dalje 1.39.0 (bez promjene).

## 4.0.0

- **PowerShell 7.6 (pwsh.exe, .NET 10) umjesto Windows PowerShella 5.1.** Na svakom računaru jednom treba instalirati PowerShell 7.6 (LTS), kao administrator: `winget install --id Microsoft.PowerShell --source winget`, MSI paket ili GPO.
  - Cer IT pokrenut u Windows PowerShellu 5.1 (stara prečica, `.bat`, ažuriranje sa 3.74) **sam se prebaci u pwsh 7.6**. Ako 7.6 nije instaliran, javi to porukom sa uputstvom i ne pokreće se.
  - **Novi CerIT.exe**: mali pokretač (umjesto ps2exe, čiji `.exe` uvijek radi u 5.1). Ugrađen je CerIT.ps1, koji se raspakuje u `%LOCALAPPDATA%\CerIT\app` (provjera SHA-256 pri svakom pokretanju). Pokretač nađe pwsh 7.6 (MSI, Program Files, PATH, Microsoft Store) i pokrene ga **bez konzole**. Ako se Cer IT u prvih 20 s ugasi sa greškom, pokaže je (`%LOCALAPPDATA%\CerIT\pokretac.log`). `config.ini` ostaje pored `.exe`-a.
  - Ažuriranje, pomoćni program za zamjenu verzije, prečica na radnoj površini i `.bat` fajlovi rade preko pwsh.exe, bez prozora konzole.
- **Prijava na SQL drugim nalogom** (`/netonly`) radi preko `ImpersonateLoggedOnUser` / `RevertToSelf` (.NET 10 nema `WindowsIdentity.Impersonate`). Ponašanje je isto: impersonacija važi samo u niti koja izvršava upit.
- **Stil kontrola** (*Podešavanja → Izgled*): **Cer IT** (podrazumijevano) ili **Windows 11 Fluent (Microsoft)**. Fluent je Microsoftov stil iz .NET 10 za obična polja, liste, dugmad, menije, kalendar i klizače, u boji akcenta Cer IT-a i tamnoj ili svijetloj temi. Prozori, tekst, tabele (filter u zaglavlju kolone) i posebna polja Cer IT-a ostaju svoji. Važi odmah (config.ini `[Izgled] Kontrole = FLUENT`).
- C# dijelovi (PDF, prečice, Snap Layouts, oštrenje slika, GIF potpisa) se prevode za .NET 10; keš prevoda je odvojen po verziji PowerShella.
- JSON datumi ostaju tekst (`ConvertFrom-Json -DateKind String`), kao u 5.1.
- `Build.bat`, `Testiraj.bat` i `Pokreni.bat` koriste pwsh.exe 7.6. Za izdanje više ne treba ps2exe; CerIT.exe pravi `csc` iz .NET Frameworka 4.x, koji postoji na svakom Windowsu.
- `Testiraj.bat` provjerava i da izvorni kod nema sintaksu koja postoji samo u PowerShellu 7, jer ga 5.1 mora pročitati da bi se prebacio u pwsh ili pokazao poruku.
- **Server: Posalji-Izvjestaje.ps1 1.39.0** radi i u Windows PowerShellu 5.1 i u PowerShellu 7.6. Prelazak servera na 7.6 nije obavezan: u koraku posla SQL Server Agenta `powershell.exe` se zamijeni sa `"C:\Program Files\PowerShell\7\pwsh.exe"`.

## 3.74.0

- **Animacije kao u Windowsu 11**:
  - minimizovanje, uvećanje i vraćanje prozora imaju sistemsku animaciju (od 3.70 je bila isključena za glavne prozore);
  - **Snap Layouts**: kad zadržiš miš na dugmetu Uvećaj, Windows 11 ponudi raspored prozora - i na stranicama modula u Početnoj; ikona Uvećaj / Vrati na stranici prati stanje prozora;
  - **prelaz između stranica** kao u Windows aplikacijama: ulaz odozdo (podrazumijevano), klizanje, iz dubine (uvećanje), pretapanje ili bez - *Podešavanja → Animacije i efekti → Prelaz između stranica* (config.ini `[Izgled] PrelazStranica`); važi za stranice modula, kartice i stranice unutar modula i povratak na Početnu;
  - meniji se pojavljuju sa blagim pretapanjem (kad su animacije uključene).
- **Tamni režim - crni tekst**: liste bez svog stila (Sektori, Tipovi izvještaja i druge) imale su sistemski crni tekst. Sve liste sada imaju stil kao u Windowsu 11 (tekst u boji teme, zaobljen izbor, akcentna traka uz izabranu stavku).
- **Izgled tabele (Excel i PDF) u pravilu izvještaja**: izbor je sada vidljiv u kartici *Dokument u prilogu* (u 3.72 je ostao u skrivenom dijelu prozora), i kod tipa Prati artikal:
  - **8 gotovih stilova** sa malim pregledom u izabranoj boji: Klasičan, Moderan, Minimalan, Tamni, Okvir, Mreža, Za štampu, Prozračan;
  - **27 boja** (bilo 9): Terakota, Jantar, Zlatna, Limeta, Maslinasta, Smaragd, Cijan, Nebo, Ponoćna, Indigo, Ametist, Fuksija, Malina, Bordo, Čokolada, Pijesak, Škriljac, Crna i ranije;
  - nova zaglavlja kolona: **Tamna boja teme** i **Okvir u boji**; **gustina redova**: normalni, zbijeni (više redova na strani), prozračni;
  - isti izbor u Podešavanjima i prozorima Pošalji na e-mail / Izvoz (config.ini `[Izvoz] TabelaGustina`).
- **Zaglavlje firme kao na fakturama**: u pravilu izvještaja *Bez zaglavlja / Prva strana / Svaka strana*. Logo i tekst za ispis iz Pantheona (Kompanija - zaglavlje ispisa) idu na vrh PDF-a (prva ili svaka strana) i Excela (prvi list ili svi listovi sa tabelom; tabela, filter i zamrznuto zaglavlje se pomjere ispod). Pregled u prozoru pravila pokazuje zaglavlje sa pravim logom i tekstom.
- **12 novih tema kartica u mejlu** (ukupno 19): Koral, Sunce (jantar), Limeta, Tirkiz, Indigo, Lavanda, Roza, Fuksija, Čokolada, Maslina, Pijesak, Noć.
- **Server: Posalji-Izvjestaje.ps1 1.38.0** - zamijeni fajl na serveru baze (`Posalji-Izvjestaje.ini` ostaje). Do zamjene prilozi stižu u dosadašnjem izgledu (prozor pravila na to upozori).

## 3.73.0

- **Vremenska prognoza nije radila** ("Prognoza trenutno nije dostupna" i za Podgoricu). Kartica nije govorila zašto, pa je preuzimanje sada otpornije i pokazuje razlog:
  - poznata mjesta u Crnoj Gori (Podgorica, Nikšić, Budva, Bar, Herceg Novi, Kotor, Tivat, Ulcinj, Cetinje, Bijelo Polje, Pljevlja, Berane, Danilovgrad, Rožaje, Kolašin, Žabljak, Mojkovac, Plav, Sutomore, Tuzi) imaju ugrađene koordinate - jedan upit manje;
  - tri načina veze: sistemski proxy (sa prijavom korisnika Windowsa), proxy iz config.ini `[Pocetna] Proxy` (npr. `http://proxy:8080`), bez proxyja; način koji proradi se pamti;
  - kad Open-Meteo nije dostupan, prognoza se uzima od **MET Norway** (api.met.no, yr.no) - izvor piše na kartici;
  - JSON se čita i kad u okruženju nema `ConvertFrom-Json`;
  - bez veze kartica pokaže **razlog** (npr. `ConnectFailure`, `NameResolutionFailure`, HTTP 407 od proxyja), sve pokušaje u opisu dugmeta za osvježavanje i jednom u audit.log (`PROGNOZA nije dostupna`).
- Ikonica mjesta na kartici prognoze je oznaka lokacije.

## 3.72.0

- **Boje i stil tabela u Excelu i PDF-u.** Bira se tema boja (Narandžasta CEROVO, Plava, Zelena, Tirkizna, Ljubičasta, Roza, Crvena, Grafit, Siva za štampu - ili *Kao ranije*), zaglavlje kolona (puna boja sa bijelim tekstom, svijetla boja, samo linija u boji, sivo), naizmjenično osjenčeni redovi i linije (bez, između redova, mreža). Excel: stil zaglavlja i uslovno formatiranje (osjenčeni redovi ostaju tačni i poslije sortiranja; u tabeli sa bojama grupa se ne osjenčava), PDF: zaglavlje, redovi, trake grupa, naslovna linija i linije u boji teme.
  - **Podešavanja - Izgled tabela (Excel i PDF)** sa malim pregledom - važi za *Izvoz u Excel / PDF* i *Pošalji na e-mail* (config.ini `[Izvoz] TabelaTema`, `TabelaZaglavlje`, `TabelaRedovi`, `TabelaLinije`).
  - Isti izbor je i u prozorima **Pošalji na e-mail** i **Izvoz u Excel** (pregled tabele se odmah mijenja) i u **Izvozu u PDF** (*Boje tabele*: tema i zaglavlje; redovi i linije kao do sada).
  - **Pravila izvještaja** (*Dokument u prilogu*): svoj izgled tabele za svako pravilo (`acParametri.izgledTabele`), pregled PDF-a i Excela u prozoru pravila ga prikazuje. Pravi ga **`Posalji-Izvjestaje.ps1` 1.37.0** - do zamjene skripte prilog stiže u dosadašnjem izgledu (prozor pravila to kaže).
- **Animacije i efekti** (Podešavanja - Izgled): animacije uključene / isključene i brzina (brze, normalne, sporije), sjaj u boji teme oko polja u kome se piše, kartice na Početnoj se podignu pod mišem, oznake u tabelama kao **bedž** (obojena kapsula) ili tačka u boji, polje *Probaj*. Kad su u Windowsu animacije isključene, ni Cer IT ih ne prikazuje. config.ini `[Izgled] Animacije`, `BrzinaAnimacija`, `SjajPolja`, `PodizanjeKartica`, `Oznake`.
- **Interaktivnija polja**: polje u kome se piše dobija ivicu u boji teme i blagi animirani sjaj oko sebe (tekst, lozinka, padajući spisak, pretraga); ivica pod mišem.
- Stranica modula i Početna se pojave animirano (providnost i blago klizanje) pri prelasku; prognoza na Početnoj se pojavi isto.
- **Bedževi u tabelama**: vrsta dokumenta (Nivelacija, Popis), vrsta akcije (Nivelacija, Uvoz, Uklanjanje) i radnja u Logovima su obojene kapsule sa tačkom (ili samo tačka - Podešavanja).
- **6 novih boja teme**: Bordo, Magenta, Ponoćna plava, Čokolada, Maslinasta, Lavanda (ukupno 22).
- Server `Posalji-Izvjestaje.ps1` **1.37.0**: izgled tabele u prilogu iz pravila (bez izbora kao ranije).

## 3.71.0

- **Pravi jedan prozor.** Stranica modula se više ne otvara kao poseban prozor koji se "smjenjuje" sa prethodnim: prikazuje se **unutar prozora Početne**, desno od bočnog menija (Windows: prozor modula postaje dio - *child* - prozora Početne). Prelazak sa stranice na stranicu je bez treptanja i bez prelaska fokusa između prozora; pomjeranje, uvećanje i X važe za cijeli prozor, dijalozi se otvaraju iznad njega. Naslov prozora (traka zadataka, Alt+Tab) je naziv trenutne stranice. Uključeno po pravilu; **Podešavanja - Izgled - Jedan prozor** ([Izgled] `JedanProzor = 0`) vraća način iz 3.70 (važi poslije ponovnog pokretanja). Ako Windows ne dozvoli ugradnju stranice, Cer IT to upiše u audit.log i do kraja rada koristi način iz 3.70.
- **Vremenska prognoza na Početnoj**: trenutna temperatura, opis i ikonica vremena, najviša / najniža za danas, sljedeća 3 dana (sa vjerovatnoćom padavina), osjećaj, vlažnost i vjetar; podloga kartice u boji vremena. Podaci: Open-Meteo.com (bez naloga i ključa), preuzimanje u pozadini, osvježavanje svakih 30 minuta (dugme za osvježavanje na kartici). Bez interneta kartica kaže da prognoza nije dostupna i pokuša ponovo za 10 minuta. **Podešavanja - Početna**: uključi / isključi i mjesto (prazno = Podgorica); config.ini `[Pocetna] Vrijeme`, `Grad`.
- **Server `Posalji-Izvjestaje.ps1` 1.36.0** (zamijeniti na serveru baze, `Posalji-Izvjestaje.ini` ostaje):
  - **Obračun izdatih računa - "Arithmetic overflow error converting float to data type numeric"** (npr. period *Ova godina*): vrijednosti stavki ostaju `float` dok se ne saberu, stavka sa količinom preko milijardu ili iznosom preko 100 milijardi (neispravan zapis u Pantheonu) računa se kao 0 i navodi u napomeni mejla, a zbirovi su `decimal(28, 2)`. Isto i za izvještaje prodaje i provjere iz aplikacije (`RepObrCheck.sql`, `RepSalesCheck.sql`).
  - **Zarada (RUC) i marža**: RUC = prodaja bez PDV − nabavna vrijednost, marža % = RUC / prodaja × 100, RUC na nabavnu = RUC / nabavna × 100. Kad je nabavna vrijednost suprotnog znaka od prodaje (posljedica neispravnih nabavnih cijena u Pantheonu - npr. nabavna −71 milion uz prodaju 23 hiljade), marža se više ne prikazuje kao 299763 %, nego mejl kaže da zarada i marža nisu pouzdane i upućuje na `READ_-_Neispravne_nabavne_cijene.sql`. Ogromni iznosi iz prijave su bili sa servera na kom je i dalje stara skripta (prije 1.35.0) - Izvještaji sada upozore kad je skripta na serveru starija od one koja ide uz aplikaciju.
  - **Mejl u Outlooku za Windows (svijetli i tamni režim)**: kartice sa brojevima su sada obične ćelije tabele sa bojom pozadine (ranije VML oblici koje Outlook u tamnom režimu ne prebojava, dok tekst prebojava - brojevi su se gubili i stapali). Oznaka promjene (bedž) je posebna ćelija ispod broja, marža posebna ćelija pored iznosa.
- Izvještaji: verzija skripte na serveru u kartici *Slanje*; ako je starija od 1.36.0, crvena poruka šta zamijeniti.

## 3.70.1

- **Izvještaji - "Cannot index into a null array" (pravi uzrok)**: od 3.68.0, kad u bazi postoji tabela sektora sa više od jednog sektora, spisak sektora je u Update-ORep (i Read-ORepSectors) prosleđivan kroz `$( )`, koji PowerShell "razmota" iz tabele u niz redova - `.Rows` je tada niz praznih vrijednosti i prvi `$red['Kljuc']` baca grešku, pa se pravila uopšte ne prikažu. Slanje na serveru nije bilo pogođeno. Tabela sada ide kroz promjenljivu, a `Set-ORepSectors` prihvata i razmotanu tabelu. Mjesto greške je pronađeno zahvaljujući dijagnostici iz 3.70.0.
- **Test-CerIT 7e**: greška ako se `$x.Tables[n]` vraća kroz `$( )`.
- Stavke bočnog menija ne uzimaju fokus: klik ne odvlači fokus sa stranice i oko stavke nema prstena (tastaturom: *Pretraži meni* + Enter).

## 3.70.0

- **Jedan prozor.** Početna i svi moduli su stranice istog prozora: nova stranica se prikaže na istom mjestu, iste veličine (i uvećana, ako je prozor uvećan), a prethodna se zatvori kao ranije dugme Početna (podaci se oslobode; Kompanija pita za nesačuvane izmjene). U traci zadataka je uvijek jedan prozor. **X (ili Alt+F4) zatvara aplikaciju** na svakoj stranici, kao ranije na Početnoj. *Pokreni SSMS* je i dalje posebna aplikacija. Dugmad *Nazad*, *Početna* i meni *Moduli* u trakama modula više nisu potrebni.
- **Zajednički bočni meni** (lijevo, na svakoj stranici): znak Cer IT, polje **Pretraži meni**, *Početna*; grupe **Pantheon** (Sesije i odjava, Negativne zalihe, Šifarnici, Kompanija), **Operacije** (Artikli, Slike, Dokumenti, Narudžbenice, Izvještaji, Cijene i akcije, Logovi - stranice Operacija su stavke menija) i **Tim i alati** (Kontakti, Problemi i rješenja, Pokreni SSMS ↗); dolje *Podešavanja*, prijavljeni korisnik i **odjava**. Sekcije Šifarnika (Korisnici, Objekti, Kupci, Kontakt osobe, SQL prijave) i Kompanije su podstavke na svojoj stranici; dosadašnji unutrašnji meniji tih stranica su sklonjeni (Ctrl+1...7 rade i dalje). Trenutna stranica je označena. Stavke prema licenci.
- **Pretraži meni**: kucanjem se suzi meni na stavke čiji naziv odgovara (i podstavke svih modula, npr. "kup" → Šifarnici - Kupci); Enter otvara prvu, Esc briše. Pretraga podataka (artikli, dokumenti, kontakti...) ostaje u polju na vrhu (Ctrl+K).
- **Početna**: kartice u istim grupama kao bočni meni (do 4 u redu; u užem prozoru 3 ili 2), glavne radnje *Sesije i odjava* i *Novi izvještaj*, kartica **Stanje** (baza, server, način prijave, verzija i poruka zadnje radnje).
- **Izvještaji - greška "Cannot index into a null array"**: učitavanje pravila je otpornije - rezultat upita se uzima direktno (ne preko zajedničke promjenljive koju je mogao promijeniti drugi upit), provjerava se da je stiglo svih 6 tabela, jedno pravilo sa neočekivanim parametrima više ne ruši cijeli spisak (opis: "Opis nije moguće prikazati: ..."), a greška se upiše u audit.log sa mjestom gdje je nastala. Ista zaštita i za pretragu (pravila izvještaja) i provjeru nove verzije.
- **"Učitavam..." u polju pretrage** više se ne prikazuje. Uzrok zaglavljivanja je popravljen: kad se za vrijeme pozadinskog učitavanja klikne nešto što i samo čeka bazu, spoljno čekanje je ostajalo zauvijek (zajednički okvir u `Flush-UI`) - sada svako čekanje ima svoj okvir. Ako se kuca dok se podaci još pripremaju, rezultati to kažu u jednom redu.
- Polje pretrage na vrhu je više (42 px) i sa malo većim tekstom.
- Prsten fokusa na stavkama menija i karticama vidi se samo kad se do njih dođe tastaturom (Tab), ne poslije klika mišem.
- Podešavanja - Izgled - Veličina prozora važi odmah (za sve stranice).
- Server: bez izmjena (`Posalji-Izvjestaje.ps1` 1.35.0), bez SETUP skripte.

## 3.69.0

- **Novi izgled (redizajn po nacrtu "Cer IT - nacrt redizajna").**
  - Teme **Cer IT svijetla** i **Cer IT tamna**: svijetle neutralne površine (u tamnoj temi grafitne), bijele kartice sa tankim okvirom, glavno dugme tamno (u tamnoj temi narandžasto), izabrana stavka menija narandžasta, zaglavlja tabela blago osjenčena, tiha strelica padajućih spiskova, zaobljenije kartice, dugmad i polja, font Inter. Pri prvom pokretanju 3.69.0 nova tema se uključi sama (svijetla ili tamna prema dosadašnjoj); ranije teme su i dalje u Podešavanja - Izgled, a dugme sunce / mjesec prelazi između Cer IT svijetle i tamne.
  - **Početna (Launcher)**: bočna navigacija (Početna, moduli, Izvještaji, Podešavanja, prijavljeni korisnik, Pretraga Ctrl K), pozdrav sa oznakom stanja veze ("Povezano sa bazom ..." / "Server nije dostupan"), dugmad *Sesije i odjava* i *Novi izvještaj*, kartice modula (do 4 u redu), **Brze akcije** (Pošalji izvještaj odmah, Webshop i artikli, Dodaj slike artiklima, Nosilac troška i kupac na dokumentu) i kartica **Stanje** (baza, server, način prijave, verzija). Prozor se može uvećati i mijenjati mu se veličina.
  - **Prozori modula**: uska traka modula lijevo (ikone): Početna, moduli prema licenci, Izvještaji, Podešavanja; trenutni modul je označen (u Operacijama i stranica Izvještaji). Klik otvara modul ispred, kao meni Moduli.
- **Izvještaji - zarada (RUC)**: nabavna vrijednost stavke se računa samo uz ispravnu nabavnu (zalihe) cijenu. Pantheonova prosječna cijena zaliha zna "eksplodirati" (npr. zaliha 0,0001 kom sa ostatkom vrijednosti), pa je **Obračun izdatih računa pucao** (*Arithmetic overflow error converting float to data type numeric*), a izvještaji prodaje imali **gubitke u milijardama**. Za stavku sa neispravnom cijenom (negativna, ogromna ili nabavna vrijednost veća od 50 × prodajne bez PDV) zarada je 0, a mejl to navodi u napomeni. Nova skripta **`READ_-_Neispravne_nabavne_cijene.sql`** pokazuje takve stavke i artikle (sa trenutnom prosječnom cijenom zaliha) - ispravljaju se u Pantheonu (preračun zaliha).
- Server: `Posalji-Izvjestaje.ps1` **1.35.0** (zamijeniti na serveru).

## 3.68.0

- **Obračun izdatih računa - nosilac troška sa spiska.** Polje *Nosilac troška* je padajući spisak svih nosilaca troška iz Pantheona (šifra - naziv), sa pretragom dok se kuca. Može se i upisati šifra ili dio naziva; prazno = svi nosioci. Ispravka: filter je ranije tražio samo po šifri, pa upisan naziv nosioca nije nalazio nijedan račun - sada traži po šifri ili nazivu (u Cer IT-u i na serveru).
- **Sektori - izmjena i novi sektori.** Dugme **Sektori...** (Izvještaji) i **Uredi sektore...** (u pravilu): naziv, boja (paleta ili #RRGGBB), ikonica iz biblioteke od 191 ikonice sa pretragom (riječi na našem jeziku: slavina, sijalica, alat, kada, bašta...) ili **Uvezi SVG...** (24 x 24, sa linijama - npr. lucide.dev), riječi za predlog po nazivu pravila, aktivan / neaktivan, redoslijed, novi sektor, brisanje (ne može ako ga koristi neko pravilo). Pregled oznake i kartice uživo. Sektori se čuvaju u bazi (nova tabela **`dbo._Izvjestaji_Sektori`** - pokrenuti **`SETUP_-_Cer_IT_sektori.sql`**, koji upiše postojećih 7 sektora); server ih čita iz baze, pa se nove ikonice vide i u mejlu, PDF-u i Excelu. Bez tabele sve radi kao do sada. Ikonice: Cer IT i [Lucide](https://lucide.dev) (ISC licenca, link *licenca* u prozoru Sektori).
- **Preuzmi potpis...** (prozor Potpis u mejlovima): ZIP sa potpisom za ručno podešavanje u poslovnom mejlu - `Potpis.htm` sa folderom slika (Outlook za Windows: kopirati u folder potpisa), `Potpis (jedan fajl).html` sa ugrađenim slikama i banerima (novi Outlook, Outlook na webu, Gmail: otvoriti, označiti sve, kopirati, zalijepiti), `Potpis.txt` i `Uputstvo.txt`. Isti potpis i baneri kao u izvještajima.
- **Brže pokretanje i rad:**
  - C# dijelovi (naslovna traka, prečice, PDF, akcijske cijene, tabele) prevode se **jednom** i čuvaju u `%LOCALAPPDATA%\CerIT\kes` - ranije se prevodili pri svakom pokretanju (pola sekunde do nekoliko sekundi). Prvo pokretanje nove verzije ih prevede, sljedeća samo učitaju. Isto na serveru (folder `kes` pored skripte).
  - `CerIT.ps1` je oko trećine manji (bez komentara, resursi sabijeni u jedan blok): 2,7 MB umjesto 4 MB, brže čitanje, ps2exe i antivirus imaju manje posla.
  - Tabele: virtualizacija kolona i recikliranje redova (brže pomjeranje i učitavanje velikih tabela).
  - `pokretanje.log` sada pokazuje i vrijeme **prije** skripte (pokretanje .exe-a, provjera antivirusa, mreža), da li je pokrenut .exe ili .ps1, sa lokalnog ili mrežnog diska, i C# iz keša / prevod.
- Server: `Posalji-Izvjestaje.ps1` **1.34.0** (zamijeniti na serveru; `Posalji-Izvjestaje.ini` ostaje).

## 3.67.1

- **Izvorni kod na GitHub-u** (javni repozitorij). Iz koda i dokumentacije su uklonjeni interni podaci: adresa SQL servera, mejl nalog za slanje, nazivi SQL prijava i računara, ime iz primjera i broj telefona iz primjera (zamijenjeni opštim primjerima).
- **Server `Posalji-Izvjestaje.ps1` 1.33.1**: adresa SQL servera i naziv baze više nisu u skripti nego u fajlu **`Posalji-Izvjestaje.ini`** pored nje (`Server = ...`, `Baza = ...`; ili parametri `-Server` / `-Database`). Bez tog fajla skripta upiše grešku u `izvjestaji.log` i stane - zato se ini fajl stavlja na server zajedno sa novom skriptom. Ini fajl, `config.ini`, `dist\` i `Skripte\` ne idu na GitHub (`.gitignore`).
- Poruke o grešci mail servera više ne navode naziv naloga (opšte uputstvo).
- **`Posalji-na-GitHub.bat`**: slanje izvornog koda iz foldera na GitHub jednim klikom - prvi put napravi Git repozitorij u folderu, pokaže spisak izmjena, provjeri da nema internih IP adresa, mejl adresa i lozinki, pita za opis i potvrdu, pa pošalje.

## 3.67.0

- **Sektor - obilježje izvještaja**. U pravilu (ispod Analitike) se bira sektor: **Vodovod, Struja, Mašine i alat, Drvni sektor (stolarija), Keramika i sanitarije, Home & Decor, Rasvjeta** - svaki ima svoju ikonicu i boju.
  - Mejl: znak sektora u karticama, po izboru (*Znak sektora u karticama*): **znak u krugu u ćošku** (umjesto natpisa CEROVO), **vodeni žig** (veliki providni znak u pozadini kartice), **mali znak ispred naziva**, **samo u naslovu Analitike** ili bez znaka. Naslov Analitike dobija znak i naziv sektora desno. Boja znaka: boja sektora ili boja teme kartica.
  - PDF: znak sektora u krugu i naziv sektora pored naslova (na ostalim stranama mali znak); uz *vodeni žig* i veliki providni znak na svakoj strani; kartice Analitike sa znakom po izabranom stilu.
  - Excel: znak sektora desno od zaglavlja tabele i jezičak lista u boji sektora.
  - Predlog sektora po nazivu pravila (npr. "Stolarija" → Drvni sektor) - klik na predlog ga bira. Pregled kartica uživo pokazuje izabrani znak.
- **Raspored slanja - kalendar**: u svakom pravilu se biraju tačni datumi (klik na dan u kalendaru, ponovni klik ga skida) i za svaki datum vrijeme ili više vremena (npr. `07:30, 14:00`). Radi uz dane u sedmici ili umjesto njih; prošli datumi se ne mogu izabrati.
- **Kartice iste visine**: naziv kartice zauzima tačno dva reda (duži nazivi skraćeni i sitnijim slovima), pa su sve kartice u redu jednake.
- **Potpis**: ispod slajdera banera više nema reda sa linkovima; klik na slajder vodi na link prvog banera. Server uklanja taj red i iz ranije sačuvanih potpisa.
- **Futer PDF-a**: "Cer IT · IT sektor Podgorica · naziv izvještaja" umjesto naziva i verzije skripte.
- Server: `Posalji-Izvjestaje.ps1` **1.33.0** (zamijeniti na serveru). Bez izmjena u bazi (sve u `acParametri`).

## 3.66.0

- **Ukupna zarada (RUC) i marža** u izvještajima prodaje (po objektu, korisniku, kupcu, artiklu) i u obračunu izdatih računa:
  - Nabavna vrijednost = količina × nabavna (zalihe) cijena sa stavke dokumenta (`tHE_MoveItem.anStockPrice`, kao Pantheonovi pregledi RVC); **Zarada (RUC)** = prodaja bez PDV − nabavna vrijednost; **Marža %** = zarada / prodaja bez PDV; uz to i RUC na nabavnu %.
  - Mejl: istaknut zeleni okvir *Ukupna zarada (RUC)* sa maržom ispod osnovnih brojeva; kartica **Zarada (RUC)** svojom bojom (zelena; u temi Smaragd zlatna; gubitak crveno) i kartica *Nabavna vrijednost*.
  - PDF: traka sa zaradom, maržom i nabavnom vrijednošću na prvoj strani (ispod naslova); u Analitici kartica Zarada i grafikon *Top 10 po zaradi*.
  - Excel: istaknuti zeleni redovi ispod tabele (prodaja bez PDV, nabavna vrijednost, zarada, marža %, RUC na nabavnu %); u listu Analitika zelena kartica zarade.
  - Nove kolone u *Kolone u dokumentu*: **Nabavna vrijednost**, **Zarada (RUC)**, **Marža %** (zelenim slovima) - po artiklu / objektu / kupcu / stavci, zbir u redu UKUPNO; u sumarnoj tabeli zarada i marža po grupi.
  - Uključeno podrazumijevano; po pravilu se isključuje kvačicom *Zarada (RUC) i marža* (npr. za primaoce koji ne treba da vide zaradu).
- **Izgled kartica i analitike** po pravilu (ispod Analitike, sa pregledom uživo i dugmetom *Pusti animaciju*):
  - 7 tema (Cerovo narandžasta, Ponoć plava, Smaragd, Okean, Grafit, Bordo, Ametist) - boje kartica i grafikona u mejlu i PDF-u.
  - Stil: istaknuta prva / ostale tonirane / sve u boji / minimalističke (linija u boji).
  - Animacija pri otvaranju (odozdo, samo pojavljivanje, klizanje, uvećanje, bez), efekat pod mišem (podizanje, sjaj, uvećanje, bez), blago pulsiranje istaknutih kartica, sjenka, uglovi, logo u ćošku.
- **Outlook za Windows (klasični)**: kartice su sada zaobljene, sa prelazom u boji teme i sjenkom (VML - jedini način koji Word, kojim Outlook crta mejl, razumije). Animacije Outlook za Windows ne može prikazati; vide ih Apple Mail, iPhone / iPad i Outlook za Mac.
- **Artikli i Slike: prevlačenje slika na tabelu** - slike ili folder iz Explorera se puste na tabelu i otvori se Uvoz slika sa njima (naziv fajla = ident). Jedna slika puštena na red artikla ide tom artiklu, bez obzira na naziv fajla. Dok se prevlači, tabela dobija okvir i natpis šta će se desiti.
- Server: `Posalji-Izvjestaje.ps1` **1.32.0** (zamijeniti na serveru).

## 3.65.0

- **Artikli - Izmjena: svi atributi iz baze**. U padajućem meniju *Izmjena*, ispod postojećih izmjena, sekcija **Atributi (svi iz baze)** sa svim atributima koji se koriste za artikle (npr. *Boja (atribut)*, *Materijal (atribut)*). Desno se upisuje **bilo koja vrijednost** - ili se bira postojeća iz liste (vrijednosti koje se već koriste za taj atribut, pretraga dok se kuca).
  - Označenim artiklima se vrijednost mijenja; artiklima koji nemaju taj atribut se dodaje (acType novog reda kao kod većine postojećih redova tog atributa). Prazno = vrijednost postaje prazna (atribut ostaje).
  - Vrijednost koja se do sada nije koristila za taj atribut - upozorenje u potvrdi (greška u kucanju).
  - Brend, Outlet i Akcija ostaju sa svojim izmjenama (Brend uvijek acType 1, Outlet / Akcija samo dozvoljene vrijednosti).
  - Spisak atributa se učita uz prvu pretragu (ili otvaranje menija), jednom po bazi.
- Server: bez izmjena (`Posalji-Izvjestaje.ps1` 1.31.0).
- Novi fajl: `sql\OpArtAttrSet.sql`. Izmijenjen: `sql\OpArtListVals.sql` (`@kind = 'atr'`, `@q`).

## 3.64.0

- **Sporo pravljenje izvještaja (Pregled mejla, Pošalji odmah)**:
  - *Artikli i zalihe*: server je zalihe, cijene u objektima, akcije, atribute (Brend, Outlet) i barkodove računao za **cijeli šifarnik artikala**, pa tek onda uzimao artikle pravila. Sada prvo uzme artikle pravila (klasifikacije, aktivni, webshop, zaključani), pa sve ostalo računa samo za njih. Grupisanje po objektima pravi redove bez pomoćnog bloka po redu.
  - **Šta server radi dok čekaš**: prozor čekanja pokazuje i fazu (npr. *Server pravi: pregled mejla 'P08 ...' - pravim Excel (12.345 redova) (od 10:12:40, 35 s)*). Kad je server zauzet drugim zahtjevom, piše *Prije tebe - ...*; zahtjev koji stigne usred tuđeg izvještaja odmah dobije *Na redu poslije: ...*.
  - U `izvjestaji.log` na serveru je trajanje svake faze (čitanje iz baze, zaliha po objektima, slike, Excel, PDF, slanje) - ako i dalje traje dugo, taj red pokazuje gdje.
- **Analitika i u PDF-u**: prva strana PDF-a su kartice pokazatelja (prva istaknuta, Cerovo boje, značke sa udjelom) i grafikoni (top 10, udio, po danima / mjesecima, broj redova); tabela je ispod (kad ima mjesta) ili na sljedećoj strani. Isto i u *Pošalji na e-mail* (PDF ili PDF i Excel).
- **Kartice u mejlu po izboru** (Dokument u prilogu - Dodaci): *Kartice pokazatelja u tekstu mejla* - i kad Analitika nije u prilogu; *Animacije kartica* (podizanje pod mišem, blago pojavljivanje) da / ne. Postojeća pravila rade kao do sada (Analitika = i kartice, animacije uključene).
- **Artikli - Kolone - Atributi**: u izboru kolona nova sekcija *Atributi* sa svim atributima koji se koriste za artikle u bazi (sa brojem artikala, pretraga po nazivu, *Nijedan*). Svaki izabrani atribut je kolona tabele (na kraju) sa vrijednošću atributa artikla; ide i u Excel / PDF / mejl tabele. Izbor se pamti (`config.ini` `[Operacije] ArtikliAtributi`).
- **Server**: `Posalji-Izvjestaje.ps1` **1.31.0** (zamijeniti na serveru u `C:\CEROVO\Izvjestaji`). Novih tabela i kolona u bazi nema.
- Novi fajlovi: `sql\OpArtAttrList.sql`, `sql\OpArtAttrVals.sql`. Izmijenjeni: `resursi\CerPdf.cs` (strana Analitika), `xaml\repRule.xaml`, `xaml\op.xaml`, `xaml\potpis.xaml`, `resursi\config_sablon.ini`.

## 3.63.0

- **Ispravka - Artikli: „The correlation name 'ak' is specified multiple times in a FROM clause“**. Kolona *Akcija (atr.)* iz 3.62.0 je u upitu pretrage (`sql\OpArtFind.sql`) dobila isti alias (`ak`) kao akcijski popust, pa SQL Server odbija cijeli upit. Alias je sada `atk`. U provjere izdanja je dodata provjera duplih aliasa u svim SQL upitima (i upitima u skripti servera).
- **Pošalji na e-mail - PDF, Excel ili PDF i Excel** (tabele iz aplikacije, kao kod izvještaja): kartica *Dokument u prilogu* sa izborom formata i **Strana PDF-a** (položena / uspravna); pregled prikazuje PDF stranu ili Excel (uz *PDF i Excel* prekidač). PDF je isti kao u izvještajima sa servera (zaglavlje tabele na svakoj strani, grupe u bojama, red UKUPNO, akcijska cijena crvenom, slike artikala) - pravi ga Cer IT, bez štampača i bez servera. *PDF i Excel* = dva priloga istog naziva u jednom mejlu (server 1.23.0+). Analitika, sumarna tabela i poseban prilog po vrijednosti su samo u Excelu; kartice su u PDF-u grupe jedna ispod druge. Izbor se pamti (`config.ini` `[Izvoz] EmailFormat`, `EmailPdfStrana`).
- **Kartice analitike u mejlu - novi izgled** (server 1.30.0): Cerovo boje - prva kartica istaknuta narandžastim prelazom, ostale bijele sa zaobljenim uglovima i blagom sjenkom, veće vrijednosti, **značka sa udjelom** (npr. *66,1 % artikala* sa zalihom, PDV u % prodaje). **Hover** (kartica se blago podigne) i **blago pojavljivanje** jedna za drugom gdje mejl program to podržava (Apple Mail, iPhone / iPad, Outlook za Mac); Outlook za Windows, Gmail i ostali prikazuju iste kartice bez animacije. Na telefonu dvije kartice u redu (gdje mejl program podržava).
- **Logo u uglu kartica**: Potpis i napomena - *Logo na karticama analitike* (*Izaberi logo...*; najbolje PNG sa providnom pozadinom). Znak (kvadratni logo) je u malom krugu, natpis (širok logo) diskretno u uglu. Bez loga u uglu je diskretan natpis CEROVO. Logo važi i kad je potpis isključen.
- **Baneri (promocije) u potpisu**: Potpis i napomena - *Uredi banere...*: do 6 banera (slika, naziv, link, uključen, redoslijed). Prikaz **Slajder** (jedna animirana slika, 2 - 10 s po baneru, opciono blagi prelaz; klik vodi na link prvog banera, a ispod slajdera su linkovi svih banera - mejl programi ne dozvoljavaju poseban link za svaki kadar) ili **Jedan ispod drugog** (svaki baner svoja slika i svoj link). Širina 480 - 640 px; pregled i veličina u mejlu u prozoru. Baneri su dio potpisa (šalju se kad je potpis uključen; zajedno sa slikama potpisa najviše 1 MB po mejlu).
- **Server**: `Posalji-Izvjestaje.ps1` **1.30.0** (zamijeniti na serveru u `C:\CEROVO\Izvjestaji`). Novih tabela i kolona u bazi nema (logo i baneri su redovi u `_Izvjestaji_PotpisSlike`). Baneri rade i sa starijom skriptom; kartice i logo traže 1.30.0.
- Novi fajlovi: `resursi\CerPdf.cs` (isti PDF motor kao na serveru), `resursi\CerGif.cs` (animirani GIF za slajder), `xaml\baneri.xaml`. Izmijenjeni: `xaml\mail.xaml`, `xaml\potpis.xaml`, `sql\OpArtFind.sql`, `resursi\config_sablon.ini`.

## 3.62.0

- **Obračun izdatih računa - kolone po izboru** (kartica *Kolone u dokumentu*, kao Prati artikal): Broj dokumenta je uvijek prvi, a biraju se Datum, Kupac, Objekat, Ident, **Slika artikla**, Naziv, Klasifikacija, Brend, Primarni dobavljač, Nosilac troška, Količina, JM, Cijena (bez PDV), **Cijena sa PDV**, Rabat %, PDV %, Popust, **Vrijednost bez PDV**, **PDV (iznos)**, **Vrijednost sa PDV**. Podrazumijevane kolone su kao do sada i **Vrijednost sa PDV**; kolona *Vrijednost* se sada zove *Vrijednost bez PDV*. Zbirovi (UKUPNO vrsta dokumenta, UKUPNO) za količinu, popust, vrijednost bez PDV, PDV i sa PDV.
- **Kolone u dokumentu i za ostale tipove**:
  - *Prodaja po artiklu - bez prodaje*: Ident je prvi, a biraju se Naziv, Klasifikacija, JM, Brend, Proizvođač, Primarni dobavljač, Zaliha, Cijena sa PDV, Vrijednost zalihe, Zadnja prodaja, Dana od zadnje prodaje. Izbor za prodaju i za bez prodaje se pamti posebno.
  - *Vlastiti upit (SQL)*: kvačice za kolone rezultata (poslije *Pokreni*); isključene kolone se ne prikazuju u dokumentu (kolona za grupe i vrijednost ostaju).
  - *Artikli i zalihe*: kartica u dvije kolone sa *Osnovne* / *Sve* u zaglavlju, kao Prati artikal.
- **Kartica Dokument u prilogu kao kod Prati artikal** u svim tipovima: naslov *Dokument u prilogu*, izbor **PDF / Excel / PDF i Excel**, ispod **Raspored redova** i **Strana PDF-a** jedno pored drugog, pa *Grupiši po*, napomena i pregled (PDF ili Excel).
- **Artikli - Izmjena: Akcija (atribut)** sa samo dvije vrijednosti **DA** i **NE**; artiklima koji nemaju atribut Akcija on se dodaje. Atribut mora postojati u šifarniku atributa (inače poruka, ništa se ne mijenja). U tabeli Artikli nova kolona *Akcija (atr.)* (dugme Kolone).
- **Server**: `Posalji-Izvjestaje.ps1` **1.29.0** (zamijeniti na serveru u `C:\CEROVO\Izvjestaji`). Novih kolona u bazi nema. Sa starijom skriptom stižu osnovne kolone.
- Izmijenjeni fajlovi: `xaml\repRule.xaml`, `sql\OpArtOutlet.sql` (`@attName`), `sql\OpArtFind.sql` (kolona Akcija).

## 3.61.0

- **Izvještaji su „stajali“ (Pregled mejla i Pošalji odmah čekali do 15 min)**: PDF prilog je na serveru pravio PowerShell - za veći izvještaj (npr. Artikli i zalihe sa par hiljada artikala) to je trajalo minutima, a za to vrijeme job je bio zauzet pa su svi ostali zahtjevi čekali. **Posalji-Izvjestaje.ps1 1.28.0** računa i crta PDF u C# - isti izgled (provjereno bajt po bajt), 12.000 redova za par sekundi.
  - Dok Cer IT čeka server, u prozoru čekanja piše **šta server upravo radi** (npr. *Server pravi: pregled mejla 'Masine i alati - Webshop' (od 22:46:10)* ili *Na redu poslije: ...*).
  - Zahtjev koji je ostao „u obradi“ iz prekinutog kruga (npr. vremensko ograničenje joba) dobija grešku umjesto da se ponavlja.
  - U `izvjestaji.log` na serveru: trajanje svakog izvještaja i zahtjeva, i za PDF broj redova, strana i vrijeme.
- **Dugme „Ponovo mi pošalji izvještaj“** se stavlja u mejlove samo dok prijem (IMAP) radi - inače bi klik slao mejl koji niko ne čita. Podešavanja slanja objašnjavaju grešku prijema: *actively refused* znači da IMAP na mail serveru nije uključen (Exchange: servisi *Microsoft Exchange IMAP4* i *IMAP4 Backend*, port 993 / 143).
- **Obračun izdatih računa - artikli kao u Prati artikal**: kartica *Artikli (opciono)* - pretraga (ident, šifra, barkod, naziv), Enter ili lupa otvara prozor za izbor sa slikom, spisak sa slikom, zalihom i cijenom, *Ukloni izabrane* / *Ukloni sve*. Kriterijum *Ident* je sada *Ident (obrazac)*; važe oba. *Provjeri obračun* uzima i spisak. Pravilo sa spiskom se ne može sačuvati dok je na serveru skripta starija od 1.28.0 (stigao bi obračun svih artikala).
- **Dokument u prilogu je u kartici izgleda tabele** (Artikli i zalihe, Prodaja, Obračun, Vlastiti upit): na vrhu kartice izbor **PDF / Excel / PDF i Excel** i strana PDF-a; naslov kartice prati izbor (*Izgled PDF tabele*, *Izgled Excel tabele*, *Izgled PDF i Excel tabele*).
  - **Pregled prema formatu**: za PDF mala strana kao u prilogu (naslov i linija u boji tipa, zaglavlje kolona, trake grupa u boji, redovi naizmjenično, zbirovi, *Strana 1 / n*; uspravna strana je uža); za Excel kao do sada; uz *PDF i Excel* prekidač **PDF / Excel** iznad pregleda.
  - Opcije samo za Excel (razmak između grupa, naslovni red grupe) se kriju kad je izabran samo PDF; *Dodaci u Excelu* postaju *Dodaci u mejlu* (pokazatelji analitike i prvih 10 redova sumarne tabele su u mejlu).
  - Kartica *Kolone u Excelu* (Artikli i zalihe) je *Kolone u dokumentu*.
- **Server**: `Posalji-Izvjestaje.ps1` **1.28.0** (zamijeniti na serveru u `C:\CEROVO\Izvjestaji`). Novih kolona u bazi nema.
- Izmijenjeni fajlovi: `xaml\repRule.xaml`, `sql\RepObrCheck.sql` (`@idl`).

## 3.60.0

- **Izvještaji - Prodaja po artiklu** (i Prodaja po objektu / nosiocu troška / kupcu) po ugledu na *Prati artikal*:
  - **Artikli (opciono)**: polje za pretragu (ident, šifra, barkod ili dio naziva) - **Enter ili lupa** otvara isti prozor za izbor kao u Prati artikal (slika, klasifikacija, JM, zaliha, cijena; više artikala odjednom, zalijepljen spisak identa). Izabrani su u tabeli sa slikom; *Ukloni izabrane* (Delete), *Ukloni sve*. Bez artikala = svi artikli (iz klasifikacija, ako su upisane). Pored toga **Ident po obrascu** (npr. 6008%).
  - **Kolone u dokumentu** po izboru: slika artikla, naziv, klasifikacija, JM, brend, primarni dobavljač, količina, dokumenata, kupaca, bez PDV / PDV / sa PDV, prosječna cijena, udio %, **zaliha sada** (objekti iz Podešavanja slanja), **zadnja prodaja**; za objekat / nosioca troška / kupca i broj artikala i prosjek po dokumentu. *Osnovne* = kolone kao do sada.
  - Razlika prema Prati artikal ostaje: Prodaja gleda **izabrani prethodni period** (juče, prošla sedmica...), Prati artikal prati promjene od pravljenja izvještaja.
- **Prilog PDF, Excel ili oba za sve tipove** (Artikli i zalihe, Prodaja, Obračun, Vlastiti SQL...; Prati artikal ima svoj izbor): PDF sa grupama u bojama, redom UKUPNO, zaglavljem kolona na svakoj strani, slikama; strana položena ili uspravna. Analitika i Sumarno su samo u Excelu.
- **Dugme „Ponovo mi pošalji izvještaj“ u mejlu izvještaja**: primalac klikne, otvori se novi mejl ka adresi pošiljaoca (unaprijed popunjen naslov sa oznakom pravila i potpisom) - pošalje ga, a server u sljedećem krugu pošalje **samo njemu** izvještaj sa osvježenim podacima (napomena na vrhu: poslat na tvoj zahtjev). Radi i sa telefona; zahtjev se prihvata samo od primaoca (ili CC) tog pravila, sa ispravnim potpisom, najviše jednom u N minuta (podrazumijevano 10). Zakazano slanje i praćenje se ne mijenjaju.
  - **Podešavanja slanja**: uključi dugme, IMAP server / port / veza (prazno = isti server i nalog kao za slanje), razmak između dva zahtjeva, **Provjeri prijem** (server se prijavi na sanduče i javi rezultat), zadnja provjera sandučeta.
- **Analitika u mejlu - redizajn**: naslov sa bojom tipa izvještaja, kartice pokazatelja u redovima po 4 (bijele, tanak okvir, traka u boji, prva istaknuta), prva dva grafikona kao trake sa procentima. **Artikli i zalihe**: u mejlu više nema kartica *Vrijednost zalihe (MP sa PDV)* i *Prosječno po artiklu sa zalihom* (ostaju na listu Analitika u Excelu).
- **Pretraga (Ctrl+K)**:
  - Ident (ili više identa) uz vrstu **Dokumenti** / **Narudžbenice**: ponuda **Prikaži sve dokumente sa artiklom** (Operacije - Dokumenti, datum *Bilo kad*) i dokumenti iz baze na kojima je taj artikal, najnoviji prvi.
  - Naziv artikla: prvi izbor (Enter) je **Pretraži artikle po nazivu**; izbor strelicama ostaje i kad stignu rezultati iz baze.
- **Server**: `Posalji-Izvjestaje.ps1` **1.27.0** (zamijeniti na serveru u `C:\CEROVO\Izvjestaji`); novi `SETUP_-_Cer_IT_ponovno_slanje.sql` (kolone za dugme u `_Izvjestaji_Postavke`; `DELETE_-_...` ih briše). Na mail serveru mora biti uključen IMAP za nalog pošiljaoca.
- Izmijenjeni fajlovi: `xaml\repRule.xaml` (Dokument u prilogu, Artikli, Kolone u dokumentu), `xaml\repSet.xaml` (Ponovno slanje), `xaml\repArtPick.xaml`, `sql\GsTrazi.sql` (`@dids`).

## 3.59.0

- **Nova šifra kupca** (do sada je polje *Šifra* bilo samo za čitanje): **Šifarnici - Kupci** - desni klik **Promijeni šifru kupca...**, ili u prozoru kupca dugme **Promijeni...** pored polja *Šifra*.
  - Kao u Pantheonu (Šifranti - Subjekti, izmjena šifre): šifra se mijenja u šifarniku i u **svim zapisima koji na nju pokazuju** (dokumenti, stavke, kontakt osobe...). Veze se čitaju iz same baze: strani ključevi na `tHE_SetSubj` i Pantheonova mapa veza (`tPA_SysRef`).
  - Prozor *Nova šifra kupca*: sadašnja šifra, nova šifra (do 30 znakova, brojač), **Provjeri** (Enter) - ništa se ne mijenja, a tabela pokazuje svaku vezu: tabela i kolona, kako se mijenja, broj zapisa i napomenu. **Promijeni šifru** je dostupno tek poslije uspješne provjere iste šifre, uz potvrdu.
  - Promjena: šifarnik i veze sa kaskadnom izmjenom mijenja **jedna naredba** u bazi (sve ili ništa); ostale veze Cer IT mijenja odmah poslije - ako bilo koja ne uspije, **sve se vraća na staru šifru**. Na kraju provjera da nigdje nije ostala stara šifra. Bez transakcija.
  - Ne radi se (sa objašnjenjem): šifra koja već postoji ili se razlikuje samo po velikim / malim slovima, znakovi `< > ' " : / \ | ? *`, objekat (skladište), odjeljenje, banka, naša firma, veza bez kaskade koju SQL Server ne dozvoljava mijenjati dok ima zapisa (tada šifru promijeni u Pantheonu), zapisi koji već imaju novu šifru. Istorija izmjena (`_Undo` tabele) se ne mijenja.
  - Informacija: pravila izvještaja Cer IT-a sa starom šifrom u filteru i svoje tabele (`_...`) sa istom šifrom - ne mijenjaju se, ispravljaju se ručno.
  - Poslije: red u tabeli Kupci dobije novu šifru (filter, sortiranje i oznake ostaju), otvoren prozor kupca se osvježi (nesačuvane izmjene ostaju), pretraga (Ctrl+K) zna novu šifru. Audit log: stara i nova šifra, broj zapisa i svaki korak.
- **Pretraga (Ctrl+K) - spisak ID-eva**:
  - Zalijepljen spisak ID-eva (kolona iz Excela, odvojeni novim redom, tabom, zarezom ili razmakom) se **formatira kao polje *Samo ovi ID-evi*** u Artiklima: samo ispravni ID-evi, bez duplikata, odvojeni zarezom; zanemareno (npr. zaglavlje kolone) piše u rezultatima. Lijepljenje uz postojeći spisak dodaje ID-eve.
  - Polje tada **zna da je to pretraga po ID-evima**: oznaka *N ID-eva* u polju, a dok je polje aktivno **raste nadolje i tekst se prelama** (u traci do 5 redova, dalje se tekst pomjera); traka prozora zadržava visinu. Van polja je opet jednoredno.
  - Rezultati: **Prikaži N ID-eva u Operacije - Artikli** (prvi red - Enter) i artikli iz baze **redom kao u spisku** (po identu ili šifri), *pronađeno X od N* i koji ID-evi nisu pronađeni.
  - Tekst sa razmacima kao *NYM-J 3x2.5 mm2* ostaje pretraga po nazivu; spisak samo brojeva dokumenata (26-3002-2736, ...) ostaje pretraga dokumenata.
- Novi fajlovi: `sql\KSubjSifra.sql`, `xaml\subjSifra.xaml`; izmijenjeni `sql\GsTrazi.sql` (parametar `@ids`), `xaml\searchField.xaml` (oznaka *N ID-eva*). Server skripta i SETUP se ne mijenjaju.

## 3.58.0

- **Izvještaji - novi tip Prati artikal** (Novi izvještaj - grupa *Artikli*): mejl sa promjenama izabranih artikala od prethodnog izvještaja.
  - **Artikli za praćenje**: polje za pretragu (ident, šifra, barkod ili dio naziva) - **Enter ili lupa** otvara prozor za izbor: tabela sa **slikom**, klasifikacijom, JM, zalihom, cijenom; klik na red označava (više artikala odjednom, *Označi sve*), dvoklik ili Enter dodaje u praćenje. Zalijepljen **spisak identa** (zarez, novi red) se traži odjednom i svi su označeni; koji ne postoje, piše ispod. U izboru se može suziti i na klasifikaciju i samo aktivne.
  - Izabrani artikli su u tabeli sa slikom, zalihom (zbir izabranih objekata) i cijenom; *Ukloni izabrane* (i taster Delete), *Ukloni sve*.
  - **Artikli iz klasifikacija** (opciono, P03% ...; Samo aktivni / Samo webshop): prate se svi artikli iz njih, i novi koji uđu u klasifikaciju.
  - **Objekti**: u kojima se prate zaliha, cijene i akcije (prodaja: objekat izdavalac; ulaz: primalac; narudžbe: skladište narudžbenice).
  - **Šta se prati** (po izboru): **Prodaja**, **Ulaz na zalihu**, **Narudžba**, **Promjena zalihe** (po objektu ili zbir; opciono samo kad pređe granicu, npr. padne na 5), **Promjena cijene** (sa PDV, sniženje / poskupljenje u %; opciono samo od najmanje X %), **Akcija** (nova, kraj, popust, trajanje), **Izmjena artikla** (naziv, klasifikacija, aktivan, webshop, zaključana cijena, slika). *Pošalji i kad nema promjena* (inače se izvještaj bez promjena ne šalje).
  - **Dokument u prilogu**: **PDF**, **Excel** ili **oba**; raspored (grupe po događaju u bojama, grupe po artiklu, obična tabela), strana PDF-a (položena / uspravna), veličina slike.
  - **Kolone u dokumentu** po izboru (27): događaj, ident, **slika artikla**, naziv, objekat, opis promjene, staro / novo, razlika, %, dokument, vrsta, datum, kupac / dobavljač, količina, cijena, vrijednost, zaliha i cijena sada, brend, proizvođač, dobavljač, barkod, korisnik, vrijeme...
  - Tekst mejla: broj promjena po događaju (u bojama) i prvih 15 promjena; prilog sa svim.
  - **Provjeri praćenje**: koliko artikala se prati (izabrani + iz klasifikacija), na zalihi, bez slike, od kada traje praćenje i zadnji poslati izvještaj.
  - Prvi izvještaj je **početno stanje** (zaliha, cijena) i prodaja / ulazi od tog dana; isto za artikal dodat kasnije. Pregled mejla i slanje na drugu adresu ne pomjeraju praćenje. Brisanje pravila briše i njegovo praćenje.
- **Server**: `Posalji-Izvjestaje.ps1` **1.26.0** (zamijeniti u `C:\CEROVO\Izvjestaji`) - tip Prati artikal; **PDF pravi sama skripta** (bez štampača i Office-a, radi i kao SQL Agent job): naslov, period, zaglavlje kolona na svakoj strani, grupe u bojama, slike, *Strana i / n*.
- **Nova SETUP skripta**: `server\SETUP_-_Cer_IT_pracenje_artikala.sql` (jednom, u bazi CEROVO) - tabele `_Izvjestaji_Pracenje` (snimak stanja) i `_Izvjestaji_PracenjeOznake`; `DELETE_-_Cer_IT_pracenje_artikala.sql` ih briše. `SETUP_-_Cer_IT_tipovi_izvjestaja.sql` zna za novi tip. Dok tabele ne postoje ili je na serveru starija skripta, Cer IT čuva pravilo isključeno (piše zašto).
- Novi fajlovi: `xaml\repArtPick.xaml`, `sql\RepArtPick.sql`, `sql\RepWatchCheck.sql`; izmijenjen `sql\RepLoad.sql`. Bez transakcija; Pantheon tabele se samo čitaju.

## 3.57.0

- **Novo korisničko ime korisnika Pantheona** (do sada se korisniku Pantheona naziv prijave nije mogao mijenjati):
  - **Šifarnici - Korisnici**: desni klik **Promijeni korisničko ime...**, ili u prozoru korisnika dugme **Promijeni...** pored polja *Korisničko ime*;
  - **Šifarnici - SQL prijave**: polje *Prijava (login)* u formi prijave / desni klik *Promijeni naziv prijave...* - sada i za korisnika Pantheona.
- **Svoja prijava** (SQL prijava sa kojom radi Cer IT, npr. administratorska) se sada može preimenovati: Cer IT odmah nastavlja sa novim nazivom (nove konekcije), upisuje ga u `config.ini` (`[Prijava] SqlNalog`) i u polje na prijavi - lozinka ostaje ista i zapamćena. Do sada je bila zaključana (*To je prijava sa kojom upravo radiš*).
- Kao u ručnoj skripti: korisnik prijave se preimenuje i u bazama **master** i **msdb** (ranije samo korisničke baze), a **šema istog naziva** (pravi je `sp_adduser`) - ako je prazna: `CREATE SCHEMA [novo] AUTHORIZATION [novo]`, podrazumijevana šema korisnika prelazi na nju, `DROP SCHEMA [staro]`. Šema sa objektima, dodijeljenim pravima ili koju koriste drugi korisnici ostaje (vlasnik je isti korisnik - radi kao i prije). Greška u ovom koraku vraća samo njega.
- Šta se mijenja (jednim potvrđivanjem):
  - **prijava na SQL Serveru** (`ALTER LOGIN … WITH NAME`) i **korisnik u bazama** istog naziva (`ALTER USER … WITH NAME`) - **lozinka se ne dira**, uloge, prava i SID ostaju;
  - **korisnik u Pantheonu** u svakoj bazi gdje postoji: `tHE_SetSubjContact.acUserId` i sve tabele Pantheona sa kolonom `acUserId` / `acUserIdRLS` (lična podešavanja `tPA_UserSetting`, prava `*UserSecurity`…) - samo redovi tog korisnika (gdje tabela ima `anUserId`, samo njegov Id). Tabele se pronalaze same, iz šeme baze;
  - veza u `_CerIT_Prijave`.
  - **Ne diraju se**: `_Undo` tabele (istorija izmjena ostaje sa starim imenom), tabele Cer IT-a, lozinka (`acPassword`, `ALTER LOGIN … PASSWORD`).
- Prije potvrde se sve provjeri i prikaže (baze, Id korisnika, tabele i broj redova). **Ne može** ako: korisnik je sada prijavljen (prvo *Sesije - Odjavi*), novi naziv već postoji kao prijava, korisnik baze, korisnik Pantheona ili u nekoj od tih tabela (ostaci ranije obrisanog korisnika), naziv ima slova sa kvačicama / razmak (dozvoljeno A-Z, a-z, 0-9, `. _ - @`, do 30 znakova), nema prava izmjene; svoja prijava, `sa` i Windows prijava i dalje ne.
- **Bez transakcije**: redom prijava → korisnici u bazama → Pantheon (prvo `tHE_SetSubjContact`); ako neki korak ne uspije, **sve urađeno se vraća na staro** obrnutim redom i prikaže se svaki korak (i šta bi, ako vraćanje ne uspije, trebalo vratiti ručno). Audit log.
- Poslije promjene se tabela Korisnici i otvoreni prozor korisnika osvježe; Kontakt osobe se učitaju ponovo pri otvaranju.
- Izmijenjen `sql\KSqlLoginRename.sql`. Server: bez izmjena (Posalji-Izvjestaje.ps1 1.25.0), bez SETUP skripte.

## 3.56.0

- **Pretraga aplikacije (Ctrl+K)**:
  - **Vrste pretrage** ispod polja (kao u Postmanu): *Sve, Dokumenti, Narudžbenice, Artikli, Kupci, Kontakti, Korisnici, SQL prijave, Objekti, Izvještaji, Problemi, Moduli i radnje* - klik ili **Tab / Shift+Tab** u polju; uz izabranu vrstu više rezultata (do 25 po grupi). Esc: briše tekst, pa vraća na *Sve*, pa izlazi.
  - **Nedavno**: klik na prazno polje pokazuje zadnjih 6 otvorenih rezultata (dokument, artikal, kontakt, korisnik, modul...) - klik ih otvara ponovo; *Obriši istoriju*. Istorija je samo na ovom računaru (`%APPDATA%\CerIT\pretraga-istorija.json`, najviše 30).
  - **Pretraga u bazi dok se kuca** (u pozadini, kad se kucanje smiri; novo slovo poništava prethodni upit): **artikli** po identu, nazivu (sve riječi, bez obzira na kvačice), šifri i barkodu; **dokumenti i narudžbenice po broju** (26-3002-002736, 26-3002-0027…, 26-3002, 26-991C%; uz vrstu *Dokumenti* / *Narudžbenice* i dio broja, npr. 2736). Klik otvara artikal / dokument direktno. `sql\GsTrazi.sql`, samo čitanje, bez zaključavanja. Podešavanja - Pretraga: *Pretraga u bazi dok se kuca*.
  - U pretrazi su i **kontakt osobe** (Pantheon) i **SQL prijave**; sekcije *Kontakt osobe* i *SQL prijave*; radnja *Ručni SQL upit*.
  - **Klik van polja** (bilo gdje u prozoru, i kad je zatamnjenje isključeno, i desnim dugmetom) i prelazak u drugi program **gase pretragu** - polje se ne aktivira samo kad se prozor ponovo izabere.
- **Ručni SQL upit** (prekidač **SQL** u pretrazi, samo administrator - licenca kao za SSMS): SQL se kuca u polju pretrage, **Enter** = pokreni, **Ctrl+Enter** / lijepljenje upita u više redova = SQL editor. Rezultat se otvara u **novom (modalnom) prozoru**: editor, **rezultati po karticama** (Rezultat 1, 2…; više SELECT-a u jednom upitu), *Poruke* (PRINT, broj redova, greška sa brojem reda - kursor ide na taj red), **Izvoz** u Excel / PDF, *Kopiraj tabelu*, F5 / Ctrl+Enter = ponovo, **Poništi** (Esc) prekida upit.
  - **Samo čitanje** - provjerava se prije slanja: upit počinje sa SELECT / WITH (i DECLARE, SET, IF, BEGIN, PRINT); nije dozvoljeno INSERT, UPDATE, DELETE, MERGE, DROP, ALTER, CREATE, TRUNCATE, EXEC, procedure (sp_, xp_), transakcije (BEGIN TRAN, COMMIT, ROLLBACK), SELECT … INTO tabela, GO, DBCC, KILL…; dozvoljene su #privremene tabele i @tabele. Komentari, tekst pod navodnicima i [nazivi] se ne gledaju (npr. `WHERE acName LIKE '%DELETE%'` je u redu).
  - Izvršava se u pozadini (prozor ostaje živ), `READ UNCOMMITTED` (kao NOLOCK - ne čeka Pantheon i ne blokira ga), najviše **50.000 redova po rezultatu** (više = upit se prekida uz poruku), najviše 5 minuta. Upit (skraćeno) i ishod idu u audit log; upit i u *Nedavni SQL upiti*.
- **Desni klik na artikal** (Artikli, Slike, Cijene, stavke akcija): *Dokumenti sa ovim artiklom* - period je uvijek **Bilo kad**; novo **Narudžbenice sa ovim artiklom** i **Akcije i popusti nad ovim artiklom** (Cijene i akcije - Dokumenti: nivelacije i akcijski popusti Cer IT-a) - oboje **Bilo kad**. Bilo kad se ne pamti (*Očisti filtere* vraća zapamćeni period).
- **Narudžbenice**: **Period** kao u Dokumentima (*Danas … Ova godina, Bilo kad, Opciono*; pamti se, podrazumijevano *Ova godina*) i novo polje **Identi artikala** (narudžbenice sa tim artiklom; % = obrazac) sa kolonama *Traženi artikal* i *Kol. (art.)*.
- **Cijene i akcije - Dokumenti**: period **Bilo kad** (uz artikal, broj dokumenta ili klasifikaciju).
- **Šifarnici - SQL prijave - izmjena naziva prijave** (polje *Prijava (login)* u formi prijave, desni klik *Promijeni naziv prijave...*): `ALTER LOGIN … WITH NAME` - **lozinka se ne dira**, uloge, prava i SID ostaju; po izboru i korisnik u bazama istog naziva (`ALTER USER … WITH NAME`); veza sa korisnikom Pantheona (`_CerIT_Prijave`) prelazi na novi naziv. Provjera i potvrda prije upisa, bez transakcija, audit log. Ne preimenuje se: **korisnik Pantheona** (Pantheon se prijavljuje tim imenom i lozinkom koju sam šifruje), naziv koji je korisničko ime korisnika Pantheona, svoja prijava, `sa`, Windows prijava. Upozorenje ako je prijava sada prijavljena. `sql\KSqlLoginRename.sql`.
- **Ispravka**: zapamćeni period u *Logovima* i *Cijenama i akcijama*, vrste radnji u Logovima i prikaz Akcija (Dokumenti / Cijene) su se upisivali u config.ini, ali se pri pokretanju nisu čitali.
- Moduli: novi `42-Rucni-SQL.ps1`, `42-Start.ps1` je sada `43-Start.ps1`. Novi resursi: `xaml\sqlRun.xaml`, `sql\GsTrazi.sql`, `sql\KSqlLoginRename.sql`. Server: bez izmjena (Posalji-Izvjestaje.ps1 1.25.0), bez SETUP skripte.

## 3.55.0

- **Operacije - Logovi** (nova stranica, **Ctrl+7**; i iz pretrage aplikacije: *logovi*): ko je (**ime i prezime**) šta uradio u Pantheonu, svaka radnja jednom jasnom rečenicom, npr.
  - *Kreiran dokument 26-3002-002736 (Fakturisanje VP BUDVA), kupac SOL LA SI DOO, iznos 1.234,50, 12 stavki*
  - *Izmijenjen dokument 26-3002-002736 (Fakturisanje VP BUDVA): zaglavlje, 2 stavke izmijenjene (200153, 618161), 1 stavka obrisana (700001)*
  - *Obrisan dokument …*, *Izmijenjena prava korisniku Edina Duškić: 12 funkcija*, *Izmijenjen korisnik Pantheona …*, *Ispis: A2Y – Račun CG fiskalni VP - CEROVO (dokument 26-3004-005249)*, *Otvoreno: Šifarnik idenata (artikal 200153, kartica Zaliha)*, *Prijava u Pantheon* (sa računarom).
- **Izvori** (sve iz zapisa koje Pantheon već vodi, samo čitanje):
  - prijave / odjave / nadogradnja (`tPA_SysLog`), otvaranja formi, dokumenata, artikala i pregleda ispisa (`tPA_sysLogEvents`), ispisi (`tPA_ReportLog` + naziv ispisa);
  - novi dokumenti, narudžbenice, artikli, subjekti, blagajnički dokumenti i nalozi za knjiženje (ko i kada je kreirao);
  - **izmjene i brisanja sa starim vrijednostima** iz istorije Pantheona (`_Undo` tabele): zaglavlje i stavke dokumenta, plaćanje, subjekti, kontakti i korisnici, prava korisnika i grupa, vrste dokumenata, parametri, blagajna;
  - obrisani dokumenti / artikli / subjekti (`tPA_PrimaryKeyStringDeletes`; ko - iz istorije, ako je ima).
- **Jedna radnja = uzastopna snimanja** istog korisnika na istom zapisu (razmak do 2 minute): unos dokumenta sa stavkama je jedan red *Kreiran dokument … ; tokom unosa: …*, a ne desetine redova.
- **Filteri**: period (*Danas, Juče, Prethodnih 7 dana, Ovaj mjesec, Prethodni mjesec, Ova godina, Bilo kad, Opciono* sa datumima i kalendarom), **korisnik** (kucaj dio imena ili prijave), **dokument** (sve o jednom dokumentu, bilo kad), **ident** (artikal, cijene po objektima, stavke dokumenata sa tim artiklom). **Vrste radnji** (Izmjene, Novo, Brisanja, Ispisi, Otvaranja, Prijave i odjave) su dugmad sa **brojem zapisa** - uključi / isključi prikaz; izbor se pamti. **Pretraga** u učitanim zapisima (Ctrl+F; kvačice nisu bitne, više riječi = sve moraju postojati).
- **Dvoklik / Enter - detalji radnje**: ko (prijava, Id), kada (od - do), računar, izvor; **šta je promijenjeno - staro → novo po poljima** (Količina 3 → 5, Primalac STARI → NOVI, Proknjižen NE → DA…; *i tehnička polja* za ono što Pantheon sam preračunava); **istorija zapisa** - sve radnje nad istim dokumentom / subjektom / korisnikom (kreiranje, izmjene, ispisi), klik na red pokazuje njegove promjene. Novije / Starije (Alt + strelice), *Otvori dokument / artikal*, *Sve radnje korisnika*, *Sve o dokumentu*, *Kopiraj opis*.
- Desni klik u tabeli: detalji, otvori dokument / artikal, sve radnje korisnika, sve o dokumentu / artiklu, kopiraj opis; Izvoz u Excel / PDF / e-mail kao i ostale tabele.
- **Brzina i sigurnost**: pri prvoj pretrazi Cer IT pročita iz kataloga baze koje tabele i indeksi postoje (`sql\LogMeta.sql`) i prema tome sastavi upit - velike tabele istorije (`tHE_Move_UNDO`, `tHE_MoveItem_Undo`, desetine miliona redova) čitaju se samo po vremenu ili po ključu dokumenta, nikad cijele; najviše 2.000 najnovijih zapisa po izvoru (poruka kad ih ima više). Svaki izvor je poseban dio upita - greška jednog ne obara ostale. `WITH (NOLOCK)`, bez transakcija, upit se može prekinuti. Lozinke, PIN-ovi i slike se ne čitaju.
- **Napomene**: izmjena napravljena **van Pantheona** (Cer IT, SQL skripta) nema red istorije - vidi se kao *zadnja izmjena* (ko i kada), bez starih vrijednosti. Pantheon ne čuva istoriju šifarnika artikala i narudžbenica (vidi se kreiranje i zadnja izmjena). Ispis ima dvije Pantheonove oznake (*P* / *S*) - prikazuju se u detaljima.

## 3.54.0

- **Izvještaji - Zadnja slanja**: **dvoklik** na red (ili Enter, ili desni klik - *Detalji slanja...*) otvara prozor sa svim o tom slanju:
  - **Pregled**: status (*Poslato* / *Greška - nije poslato* / *Preskočeno*), vrijeme i trajanje, način (po rasporedu, ručno - *Pošalji odmah*, *Pošalji na e-mail*, test mejl; ko je tražio), primaoci, kopija i skrivena kopija, naslov mejla, broj artikala / stavki / redova, rezultat, server i verzija skripte; **prilog** - *Otvori* / *Sačuvaj*.
  - Kod **greške**: da li je stalo pri pravljenju izvještaja ili na mail serveru, poruka, **puna greška** (sa mjestom u skripti, može se kopirati) i šta provjeriti. Kod *Preskočeno*: zašto (izvještaj bez podataka nije greška).
  - **Izvještaj u trenutku slanja**: naziv (i da li je kasnije preimenovan ili obrisan), tip, klasifikacije, raspored, podešavanja, primaoci iz pravila; *Tehnički detalji* = snimak pravila (JSON). *Otvori izvještaj...* otvara pravilo.
  - **Zadnja slanja ovog izvještaja** (do 15): klik otvara to slanje. **Novije / Starije** (Alt + strelice) lista kroz tabelu Zadnja slanja bez zatvaranja.
  - **Mejl**: tekst mejla kako ga je primalac dobio (sa potpisom i napomenom); *Otvori u pregledaču*.
  - **Podaci iz priloga**: Excel iz mejla kao tabela (svi listovi, npr. Analitika i Sumarno; do 10.000 redova, ostalo u Excelu), šifre i barkodovi kako su; kod više priloga (.zip) izbor fajla. *Kopiraj opis* = cijelo slanje kao tekst.
- Detalje upisuje **Posalji-Izvjestaje.ps1 1.25.0** u novu tabelu `dbo._Izvjestaji_LogDetalji` (`server\SETUP_-_Cer_IT_log_slanja.sql`, jednom na serveru). Prilog i tekst mejla (sa slikama potpisa) se čuvaju `dbo._Izvjestaji_Postavke.anDanaPriloga` dana (prazno = 60; 0 = prilozi se ne čuvaju; prilog veći od 25 MB se ne čuva), pa ih skripta briše; naslov, primaoci, greška i ostalo ostaju. Stara slanja (prije 1.25.0) pokazuju osnovne podatke i šta treba za više.
- **Logovi Pantheona** (priprema): `server\READ_-_Logovi_Pantheona_(provjera).sql` - samo čita i pokazuje strukturu logova u bazi (dnevnik događaja, sistemski log, `_Undo` istorija izmjena, štampa), da bi sekcija Logovi imala jasne formulacije.

## 3.53.0

- **Izvoz slika - bijela pozadina**: bijelo sada samo **dopunjuje razliku u proporciji** - slika uvijek ide do ivica (po širini ili po visini), nikad nije umanjena unutar bijelog okvira. Primjer za 1200 × 1200: slika 1600 × 1200 -> 1200 × 900 + bijelo 150 px gore i dolje; slika 600 × 600 -> 1200 × 1200 bez bijelog.
  - **Ne povećavaj manje slike** uz tačnu dimenziju: manja slika ostaje svoje veličine, a platno dobija samo proporciju Š : V - *bijela pozadina*: 800 × 600 -> 800 × 800 (bijelo gore i dolje); *izreži*: 800 × 600 -> 600 × 600. Bez kvačice izlaz je uvijek tačno Š × V. Pregled i opis ispod dimenzija to pokazuju.
  - Gotova podešavanja *JPG 600 × 600* i *Web: JPG 1200 × 1200* uvijek daju tačnu dimenziju (manje slike se uvećavaju).
- **Moji šabloni** u **Brzom izboru**: dugme **Sačuvaj kao šablon** (i Ctrl+Shift+S) pored Brzog izbora - trenutna podešavanja dobijaju naziv i pojavljuju se na vrhu liste (*Moji šabloni*, pa *Gotova podešavanja*, pa *Ručno podešeno*).
  - Šablon pamti dimenzije, popunjavanje, *ne povećavaj*, format, kvalitet, izoštravanje, WEBP bez gubitaka i nazive fajlova; po izboru i **izlazni folder**.
  - Isti naziv = **zamjena** (prozor to kaže prije čuvanja): izaberi šablon, promijeni šta treba, *Sačuvaj kao šablon* - naziv je već upisan.
  - Meni **⋯** pored dugmeta: **Preimenuj**, **Pomjeri gore / dolje** (redoslijed u listi), **Obriši** (uz potvrdu). Radnje važe za zadnji izabrani šablon (naziv piše u stavci).
  - Opis šablona je oblačić na stavci u listi. Zadnji korišteni šablon se bira sam pri sljedećem otvaranju. Najviše 30 šablona.
  - Čuvaju se na ovom računaru u config.ini, sekcija `[SlikeIzvozSabloni]` (red po šablonu).
- *Moja podešavanja* u Brzom izboru se sada zove **Ručno podešeno**.

## 3.52.0

- **Slike - Sačuvaj označene u folder...** sada otvara prozor **Izvoz slika** (kao tvoj Image Resizer, ali direktno iz baze): slike označenih artikala se čitaju iz Pantheona i snimaju na računar - kao **original** ili **obrađene**. Slike u bazi se ne mijenjaju.
  - **Brzi izbor**: *Original iz baze (bez obrade)* (kao do sad), *Kao Prilagodi u bazi* (600 × 600 JPG, iz Podešavanja), *Web: 1200 × 1200 JPG, bijela pozadina*, *WEBP do 1200 px*, *PNG, iste dimenzije*, *Moja podešavanja*. Svaka izmjena prelazi na *Moja podešavanja*; sve se pamti (config.ini `[SlikeIzvoz]`).
  - **Dimenzije**: bez promjene / **tačna dimenzija** (Š × V) sa izborom kad proporcije nisu iste: **bijela pozadina (bez izobličenja)**, **izreži (crop, iz sredine)** ili **razvuci** / **maksimalna širina** / **maksimalna visina** / **maksimalna dimenzija** (uklopi u Š × V bez pozadine). **Ne povećavaj manje slike**.
  - **Format**: originalni, **JPG**, **PNG**, **WEBP**, **BMP**; **kvalitet** (JPG / WEBP), **blago izoštravanje** (poslije smanjivanja), **WEBP bez gubitaka**. Originalni format: GIF / ICO -> PNG, HEIC / AVIF -> JPG, SVG se kopira. JPG bez EXIF podataka, orijentacija sa telefona se uvažava. Providnost ostaje za PNG / WEBP (osim bijele pozadine).
  - **WEBP**: Windows nema WEBP koder, pa WEBP pravi Google-ov besplatni **`cwebp.exe`** (paket libwebp): stavi ga u folder Cer IT-a (ili `alati`), ili ga izaberi dugmetom u prozoru (pamti se). Bez njega prozor to jasno kaže; ostali formati rade bez ičega.
  - **Pregled prije / poslije**: original i rezultat jedan ispod drugog, sa dimenzijama, formatom i veličinom (+/- %), strelice za listanje označenih slika; procjena ukupne veličine.
  - **Nazivi fajlova**: *ident*, *ident - naziv* ili *naziv - ident* (zabranjeni znakovi -> `_`); postojeći fajl se **zamijeni** ili dobije broj (`902058 (2).jpg`). **Otvori folder po završetku**.
  - Snimanje jedna po jedna sa napretkom i prekidom; na kraju zbir (broj, veličina, obrada) i spisak grešaka / napomena ako ih ima.
- Prepoznavanje formata slika (nastavak fajla, Prozor artikla): i **WEBP, TIFF, ICO, HEIC, AVIF, SVG** (do sad su se snimali kao `.bin` / `.img`).

## 3.51.0

- **Šifarnici - SQL prijave - više prijava odjednom**: novo dugme **Opcije** (tri tačke, pored kante) i isto na **desni klik**, za **označene** prijave (kvačica u tabeli; bez označenih - izabrani red):
  - **Uloge u bazi...** i **Uloge na serveru...**: prozor sa svim ulogama; kvačica ima tri stanja - **označeno** = dodaj svima koji je nemaju, **prazno** = ukloni svima koji je imaju, **kvadratić** = bez promjene (neke prijave je imaju, neke ne - piše koliko, npr. *3/5*). Prije upisa provjera i potvrda sa brojem izmjena i spiskom onoga što se preskače; rezultat po prijavi i ulozi, audit log. Prijavi bez korisnika u bazi se korisnik napravi pri dodavanju uloge.
  - **Obriši označene...** (i kanta kad je označeno više prijava): svaka se provjeri (kao brisanje jedne), jedna potvrda sa spiskom onih koje se ne mogu obrisati i zašto, izbor *i korisnike u bazama*, pa brisanje jedne po jedne; zbirni rezultat.
- **Lozinka se ne dira**: izmjene uloga (i više prijava i jedna prijava) izvršavaju samo `ALTER ROLE` / `ALTER SERVER ROLE ... ADD / DROP MEMBER` - **bez `ALTER LOGIN`**: lozinka, pravila i istek lozinke, podrazumijevana baza i uključenost ostaju kakvi su, pa ni lozinka korisnika Pantheona (šifrovana, mijenja je samo Pantheon) se ne mijenja. (Forma jedne prijave od 3.48.0 radi `ALTER LOGIN` samo za ono što se stvarno promijeni, a od 3.48.2 lozinku korisnika Pantheona ne postavlja uopšte.)
- **Zaštita korisnika Pantheona**: korisnik Pantheona ostaje član bar jedne od uloga **PAUserRole / PAAdminRole** - uklanjanje koje bi ga ostavilo bez obje se preskače (više prijava) odnosno odbija (forma jedne prijave), jer prijava u Pantheon tada ne bi radila. Korisnika isključuje *Korisnici - Deaktiviraj*.
- Ispravka: nazivi uloga sa donjom crtom su se u formi prijave vidjeli bez nje (*dbowner* umjesto *db_owner*).

## 3.50.0

- **Šifarnici - SQL prijave - Obriši** (dugme sa kantom pored *Uredi*, i desni klik *Obriši SQL prijavu...*): briše izabranu prijavu (`DROP LOGIN`).
  - Prije brisanja provjera; **ne briše se**: prijava sa kojom upravo radiš, `sa`, **korisnik Pantheona** (u ovoj ili drugoj bazi - njega briše *Korisnici - Obriši*, zajedno sa loginom), prijava koja je **trenutno prijavljena** (prvo je odjavi u modulu Sesije), **vlasnik baze** ili **SQL Agent posla**. Administratora servera (sysadmin) briše samo član sysadmin, uz upozorenje u potvrdi.
  - Potvrda pokazuje tip prijave, vezu sa korisnikom Pantheona i **korisnike te prijave u bazama** (traže se po SID-u u svim bazama: CEROVO, CEROVO_INVEST...), sa izborom *Obriši i korisnike ove prijave u bazama* (uključeno; isključeno = ostaju bez prijave).
  - Redoslijed bez transakcije: 1. prijava (ako ne uspije - ništa drugo se ne dira), 2. korisnici u bazama (korisnik koji je vlasnik šeme ostaje - javi se), 3. veza sa korisnikom Pantheona (`dbo._CerIT_Prijave`). Rezultat po koraku i audit log.

## 3.49.0

- **Evidencija izmjena - veza SQL prijave sa korisnikom Pantheona**: prijava koja nije korisnik Pantheona (npr. `ADMIN` - samo SQL autentifikacija, najveća prava) se može povezati sa korisnikom Pantheona (npr. `MARKO`). Kad se tom prijavom radi u Cer IT-u, izmjene koje Cer IT upisuje dobijaju tog korisnika u `anUserChg` / `anUserIns` (kao u `READ - Log izmjena.sql`), umjesto praznog.
  - **Šifarnici - SQL prijave**: u formi prijave novo polje **Korisnik Pantheona (izmjene se upisuju kao)** - *Izaberi...* (spisak korisnika Pantheona) i *Ukloni*. Radi i za **novu** prijavu (pravljenje + povezivanje odjednom). Prijava koja je i sama korisnik Pantheona ne treba vezu (polje to pokazuje). Nova kolona u tabeli: **Izmjene se upisuju kao** (`MARKO (prijava)` / `MARKO (povezana)`).
  - Veze su u bazi: `dbo._CerIT_Prijave` - prvo jednom pokreni **`SETUP_-_Cer_IT_prijave.sql`** na serveru u bazi CEROVO (može ponovo; `DELETE_-_Cer_IT_prijave.sql` briše veze).
  - Pri prijavi u Cer IT se veza pročita; u naslovu modula piše *Izmjene kao: MARKO (...)*, a u logu prijave i Id korisnika. Promjena veze za prijavu sa kojom upravo radiš važi odmah.
  - Tehnički: korisnik se upisuje u `SESSION_CONTEXT` svake konekcije Cer IT-a (`CerIT.Korisnik`); svi upiti Cer IT-a koji pišu `anUserChg` / `anUserIns` (artikli, kupci, kontakt osobe, korisnici, cijene i akcije, kompanija) uzimaju njega, a bez veze - korisnika Pantheona iste prijave, kao do sad.
  - **Artikli**: izmjene iz Cer IT-a (Artikli - Izmjena, Webshop, prozor artikla - npr. naziv, slike) sada upisuju i **datum i korisnika izmjene** (`adTimeChg`, `anUserChg`) - do sad ih nisu dirale.
- **Artikli - Izmjena: Proizvođač i Primarni dobavljač**: dvije nove izmjene za označene artikle. Proizvođač = polje po želji SA (`acFieldSA`; nova vrijednost ili prazno = ukloni). Primarni dobavljač = `acSupplier` (subjekat mora postojati; prazno = bez dobavljača; dobavljačeva šifra artikla se ne mijenja). Potvrda, preskaču se artikli koji već imaju tu vrijednost, audit log.
- **Desni padajući meni (Brend, Proizvođač, Primarni dobavljač)**: ispravka - izabrana vrijednost se sada **upiše u polje** (meni je imao stil bez polja za tekst). **Pretraga dok kucaš**: lista se suzi na stavke koje sadrže upisani tekst (velika / mala slova svejedno), strelice + Enter ili klik biraju; može i nova vrijednost. Dobavljač se traži po šifri i nazivu.
- **Kolona Marža %** (`anRTPriceP` - Pantheon: Kalkulacija, *Prodajna bez PDV*, Marža %):
  - **Artikli**: nova kolona (izbor kolona) - marža iz objekata, uz cijenu koja je u najviše objekata (kao kolone cijena); bez cijene u objektima iz šifarnika artikla.
  - **Izvještaji komercijalistima**: nova kolona u pravilu. Šalje je **Posalji-Izvjestaje.ps1 1.24.0** - zamijeni skriptu na serveru (starija je preskače; Cer IT tada upozori u pravilu).

## 3.48.2

- **Lozinka korisnika Pantheona** (npr. MARKO): Pantheon za svakog korisnika ima SQL login istog imena, ali lozinku na SQL Serveru **ne čuva onakvu kakvu korisnik kuca**, nego šifrovanu svojim (tajnim) algoritmom (Datalab: *Always change passwords in PANTHEON*). Zato:
  - lozinka postavljena iz Cer IT-a (ili SSMS-a) radi za SQL prijavu u Cer IT, ali **ne radi u Pantheonu**;
  - lozinka postavljena u Pantheonu radi u Pantheonu, ali se njome **ne može u Cer IT** SQL prijavom.
  - Cer IT ne može da pravi lozinku "za oba" (Pantheonov algoritam nije javan).
- **SQL prijave**: za prijavu koja je korisnik Pantheona polje lozinke je isključeno (objašnjenje u formi), a SQL Server-strana provjera odbija upis lozinke korisniku Pantheona. Nova prijava za korisnika Pantheona (desni klik u Korisnici) se pravi bez lozinke - lozinku postavlja Pantheon.
- **Novi korisnik**: nema više polja za lozinku - SQL login se pravi bez lozinke, lozinka se postavlja u Pantheonu.
- **Prijava u Cer IT**: kad SQL prijava ne prođe, poruka objašnjava da se lozinkom iz Pantheona ne može u Cer IT i šta koristiti umjesto toga (Windows prijava ili posebna SQL prijava za Cer IT, npr. `MARKO.CERIT`).

## 3.48.1

- **Novi korisnik - ispravka**: provjera je javljala grešku *The column "acTitle" cannot be modified because it is either a computed column...*. U ovoj bazi `acTitle` (Naziv / titula) je **izračunata kolona** - Pantheon je sam sastavlja, pa se ne može upisivati. Upit je imao `acTitle` u UPDATE-u (kontakt osoba 1 koja već postoji), a SQL Server takav upit odbija već pri prevođenju, pa je padala i sama provjera.
  - `acTitle` se upisuje samo ako u bazi nije izračunata kolona (provjera `COLUMNPROPERTY ... IsComputed`, dinamički upit).
  - Polje **Naziv (titula)** se tada ne prikazuje u prozorima *Novi korisnik* i *Nova kontakt osoba*; u prozoru korisnika / kontakt osobe (dvoklik) je samo za čitanje.

## 3.48.0

- **Šifarnici - SQL prijave - uloge**: umjesto padajućeg menija sa jednom ulogom, forma prikazuje **sve uloge u bazi** i **sve uloge na serveru** kao kvačice. Označene su uloge čiji je korisnik / prijava **trenutno član** (npr. NENAD: PAUserRole, db_datareader, db_datawriter).
  - Označi više uloga odjednom = dodaje se u svaku (`ALTER ROLE [uloga] ADD MEMBER [korisnik]`).
  - Skini kvačicu = uklanja se iz te uloge (`ALTER ROLE [db_datawriter] DROP MEMBER [korisnik]` - DROP MEMBER ide na ulogu iz koje se korisnik uklanja, a ne obrnuto).
  - **Uloge na serveru** (sysadmin, securityadmin, dbcreator...): `ALTER SERVER ROLE [sysadmin] ADD / DROP MEMBER [prijava]`. Mijenja ih samo član sysadmin; za sysadmin posebno upozorenje u potvrdi.
  - Svaki korak (lozinka, baza, pravila, korisnik u bazi, svaka uloga) se izvršava posebno i ima svoj rezultat: poslije upisa se prikaže spisak koraka (OK / greška sa porukom SQL Servera). Greška u jednom koraku ne zaustavlja ostale (status *djelimično*). `ALTER LOGIN` samo za ono što se stvarno mijenja. Članstvo se provjerava direktno u katalogu (`sys.database_role_members`, `sys.server_role_members`). Bez transakcija.
  - Svoj nalog se ne može isključiti niti ukloniti iz sysadmin / db_owner.
- **Šifarnici - Kupci - Novi kupac** (`tHE_SetSubj`, ista tabela kao Kupci, Objekti i subjekti korisnika): naziv, šifra (prazno = naziv), naziv 2, adresa, pošta, država (provjera u šifarnicima), PIB, matični broj, telefon, kupac / dobavljač / fizičko lice, aktivan. Obavezna polja Pantheona kojih nema u prozoru (valuta, način plaćanja, vrsta subjekta...) se preuzimaju od **uzora** - postojećeg kupca (podrazumijevano zadnji uneseni aktivni kupac; potvrda pokazuje koja polja). Provjera, potvrda, jedan INSERT, bez transakcije.
  - Dugme **Novi...** pored *Izaberi...* u prozorima **Nova kontakt osoba** i **Novi korisnik**: novi subjekat se odmah upisuje u polje Subjekat (za korisnika: ime i prezime, fizičko lice).
- **Kupci - Obriši**: briše se samo subjekat na koji **ništa** u bazi ne pokazuje (pretražuju se sve tabele osim _Undo, dnevnika i selekcija - dokumenti, stavke, zalihe, cijene, artikli, drugi subjekti...; može potrajati par minuta). Njegove kontakt osobe bez prijave se brišu zajedno sa njim; subjekat sa korisnikom Pantheona se ne briše. Ako ima veza: spisak tabela i ponuda **Deaktiviraj** (Aktivan = NE).
- **Kontakt osobe - Obriši**: samo kontakt osoba bez prijave i bez stranih ključeva koji pokazuju na nju; brišu se i njene adrese / telefoni.
- Desni klik: Kupci - *Novi kupac*, *Obriši kupca*; Kontakt osobe - *Obriši kontakt osobu*.
- Novi korisnik / nova kontakt osoba / novi kupac: kolona `anQId` (i jedinstvene brojčane kolone) bez podrazumijevane vrijednosti dobija najveću + 1, umjesto 0.

## 3.47.0

- **Prijava - Windows ili SQL Server autentifikacija**: na prozoru *Prijava* novi padajući meni **Autentifikacija**:
  - **Windows autentifikacija** (podrazumijevano, kao do sad): nalog iz config.ini (npr. `DOMEN\nalog`) i njegova lozinka.
  - **SQL Server autentifikacija**: upisuje se **korisničko ime** SQL prijave (npr. `MARKO`) i **lozinka**. Sve konekcije aplikacije tada rade sa tom prijavom (bez mrežnih kredencijala Windowsa); nalog se vidi u Launcheru i modulima (*Nalog: MARKO (SQL Server)*), a audit log i provjere svog naloga (Sesije, automatska odjava, korisnici) koriste SQL prijavu.
  - Izbor i korisničko ime se pamte (config.ini `[Prijava] Autentifikacija`, `SqlNalog`). *Zapamti lozinku* radi za oba načina, odvojeno (SQL lozinka šifrovano u `SqlLozinkaSifrovana`).
  - *Pokreni SSMS* sa SQL prijavom otvara SSMS sa serverom, bazom i korisnikom (`-S -d -U`); lozinku treba upisati u SSMS-u (SSMS je ne prima iz komandne linije).
  - Cer IT traži lozinku i za SQL prijavu (prijava bez lozinke se ne može koristiti za Cer IT).
- **Šifarnici - Kontakt osobe** (nova sekcija, Ctrl+4): sve kontakt osobe subjekata (`tHE_SetSubjContact`) - subjekat, redni broj, ime i prezime, funkcija, odjeljenje, telefon i e-mail (prikaz), prijava (korisnik Pantheona), aktivna.
  - **Nova kontakt osoba**: subjekat (*Izaberi...*), redni broj (prazno = sljedeći; ispod se vide postojeće osobe subjekta), ime, prezime, funkcija, odjeljenje, naziv (titula), aktivna. Provjera u bazi pa potvrda.
  - **Uredi** (dvoklik): ime, prezime, srednje ime, naziv, aktivna, funkcija, odjeljenje, šifra; izmjena označenih (aktivna, funkcija, odjeljenje).
  - Desni klik: *Nova kontakt osoba ovog subjekta*, **Napravi korisnika Pantheona** (za kontakt osobu 1 bez prijave - otvara *Novi korisnik* sa subjektom, imenom i prezimenom).
  - Telefoni i e-mail kontakt osobe se i dalje unose u Pantheonu (šifre vrsta adresa nisu poznate).
- **Šifarnici - SQL prijave** (nova sekcija, Ctrl+5): **tabela svih prijava na SQL Server** - tip (SQL / Windows), uključena, podrazumijevana baza, **bez lozinke**, pravila i istek lozinke, zaključana, kad je lozinka postavljena, administrator servera, korisnik u ovoj bazi, uloge u bazi, korisnik Pantheona sa tim imenom. Pretraga, filter *Aktivni* (= uključene), izvoz u Excel / PDF, e-mail.
  - *Bez lozinke* se vidi samo sa pravom administratora servera (inače *?*).
  - **Nova SQL prijava / Uredi** (dvoklik): prijava, podrazumijevana baza, **lozinka** (dva puta; prazno = bez lozinke), pravila lozinke (CHECK_POLICY), istek (CHECK_EXPIRATION), uključena, korisnik u bazi, **uloga** (PAUserRole, PAAdminRole, db_owner...; po izboru *samo ova uloga*). Provjera pa potvrda sa svim izmjenama; upozorenje za prijavu bez lozinke i db_owner.
  - Po priloženom upitu, uz ispravke: bez transakcije; nova prijava se pravi sa `CREATE LOGIN` (`ALTER LOGIN` radi samo za postojeću); baza nije fiksna i bez `USE`; prvo `CHECK_EXPIRATION` pa `CHECK_POLICY`; zaključana prijava se uz novu lozinku otključa; korisnik baze istog imena vezan za drugi login (npr. poslije vraćanja baze) se poveže (`ALTER USER ... WITH LOGIN`); nova prijava koja ne uspije do kraja se poništi; svoj nalog se ne može isključiti.
  - U Korisnicima desni klik **SQL prijava korisnika...** otvara prijavu tog korisnika (ili novu sa njegovim korisničkim imenom).
- Ispravka: pretraga cijele aplikacije nalazi telefone u bilo kom zapisu i kad Šifarnici nisu otvarani (3.46.0 je to radio samo poslije otvaranja Šifarnika).
- Server: bez izmjena (Posalji-Izvjestaje.ps1 1.23.0).

## 3.46.1

- **Ispravka - Novi korisnik (Šifarnici - Korisnici)**: korisnik je **uvijek kontakt osoba 1** svog subjekta (`anNo = 1` je redni broj osobe u subjektu, nije Id korisnika - Id je `anUserID`). U 3.46.0 je nova osoba dobijala sljedeći redni broj ako subjekat već ima kontakt osobe, a postojala je i lista za izbor osobe.
  - Kontakt osoba 1 ne postoji → pravi se sa korisnikom (novi Id).
  - Postoji bez prijave → dobija prijavu i zadržava svoj Id (kao *UPDATE* u priloženoj skripti, ali bez promjene Id-a).
  - Postoji sa prijavom → greška *Subjekat već ima korisnika* (ništa se ne mijenja).
  - U prozoru *Novi korisnik* umjesto liste piše stanje kontakt osobe 1 izabranog subjekta.

## 3.46.0

- **Izvoz u više fajlova - pravilo za nazive fajlova** (Excel, PDF i e-mail): kad se izabere *Poseban fajl za svaku vrijednost*, pojavi se polje **Naziv fajlova (pravilo)** sa dugmićima za oznake i primjerom ispod (prva tri naziva).
  - Oznake: `{Vrijednost}` (npr. P01, Sa slikom), `{Naslov}` (naslov tabele), `{Kolona}` (po čemu se dijeli), `{Datum}` (2026-12-31), `{Vrijeme}` (0930), `{Baza}`, `{Redova}` (broj redova u fajlu), `{Rb}` (01, 02...). Ostali tekst ostaje kako je upisan; zabranjeni znakovi postaju `_`.
  - Podrazumijevano: `{Naslov} - {Vrijednost}` (dugme *Podrazumijevano* ga vraća). Pravilo se pamti u config.ini (`[Izvoz] NazivFajlova`).
  - Upozorenje ispod primjera: nepoznata oznaka, ili pravilo bez `{Vrijednost}` / `{Rb}` (nazivi bi se razlikovali samo po (2), (3)...).
  - Pri izvozu se bira samo **folder** (više se ne upisuje početak naziva).
- **Poseban fajl za Sliku artikla**: u izboru *Fajlovi* nova stavka - dva fajla, **Sa slikom** i **Bez slike** (Excel, PDF i e-mail; u tabelama koje imaju kolonu slike).
- **Pošalji na e-mail - više priloga**: u prozoru *Pošalji na e-mail* isti izbor **Prilozi** (jedan prilog ili poseban Excel prilog za svaku vrijednost kolone / Sliku artikla) i isto pravilo za nazive. Svi prilozi idu u **jednom mejlu**; *Pregled priloga* napravi sve fajlove i otvori folder.
  - Potrebna je **Posalji-Izvjestaje.ps1 1.23.0** na serveru (prilozi se šalju kao zip koji skripta raspakuje u posebne priloge). Sa starijom verzijom aplikacija javi da treba zamijeniti skriptu (jedan prilog radi kao i do sad).
- **Dugmad prozora** (umanji, uvećaj, zatvori) su visoka koliko i traka prozora - do linije ispod trake (početni ekran ostaje kao i do sad).
- **Pretraga telefona u bilo kom zapisu**: `067123456` nalazi i `067/123456`, `067/123-456`, `+382 67 123456`, `+382 67 123 456`, `382 67 123 456`, `38267123456`, `00382...`, `(067) 123-456`... - i obrnuto (bilo koji zapis u pretrazi nalazi sve ostale). Dio broja (npr. `123456`) takođe radi.
  - Važi u **Šifarnicima** (Kupci: Telefon i Fax; Objekti: Telefon - do sad Objekti nisu tražili po telefonu), u **Kontaktima** (mobilni i fiksni) i u **pretrazi cijele aplikacije**. Brojevi drugih zemalja (+381, +387) se nalaze sa svojim pozivnim brojem ili bez njega.
  - Ostale riječi pretrage rade kao i do sad (npr. `Marko 067/123-456`).
- **Šifarnici - Korisnici: novi korisnik, uređivanje, deaktivacija i brisanje** (dugmad iznad tabele i desni klik, samo u sekciji Korisnici):
  - **Novi korisnik**: korisničko ime, ime i prezime, subjekat (*Izaberi...* - pretraga subjekata), kontakt osoba (ispravljeno u 3.46.1: uvijek 1), naziv (titula), odjeljenje (*Izaberi...*), funkcija, jezik (predložen najčešći), uloga u bazi (PAUserRole / PAAdminRole), lozinka SQL logina - **prazno = bez lozinke** (podrazumijevano). Prije upisa se sve provjeri u bazi i prikaže potvrda sa svim podacima.
  - Ispravke u odnosu na priloženu skriptu: **bez transakcije** (sve provjere su prije bilo kakve izmjene; ako neki korak ne uspije, poništi se ono što je napravljeno - login / korisnik baze); login i korisnik baze se prave tek poslije provjera; baza nije fiksno `[CEROVO]` nego trenutna; `tPA_User` je view nad `tHE_SetSubjContact`, pa se korisnik upisuje **samo u tHE_SetSubjContact** (upis i u view i u tabelu je pravio dupli / konfliktan red); postojeća kontakt osoba se koristi samo ako je izabrana i nema prijavu (ranije je *UPDATE* mogao preoteti kontakt *anNo = 1* drugog korisnika); `anUserIns` / `anUserChg` = korisnik koji radi u Cer IT-u (ne fiksno 7685); novi Id ne preuzima Id ranije obrisanog korisnika koji još ima prava (da ih novi ne naslijedi).
  - **Uredi** (isto kao dvoklik): prozor stavke kao do sad, sa novim poljem **Naziv (titula)**.
  - **Deaktiviraj / Aktiviraj** (označeni ili izabrani): *Aktivan* = NE / DA, uz kvačicu **i SQL login** (isključi / uključi - preporučeno, naročito za login bez lozinke). Tvoj nalog i administratori servera se ne diraju.
  - **Obriši**: samo korisnik **bez istorije** (nije referent, nije unio ni mijenjao dokumente i narudžbenice, nije komercijalista kupaca, nije prijavljen, nema veza u drugim tabelama). Korisniku sa istorijom se nudi deaktivacija (istorija dokumenata ostaje čitljiva). Briše se kontakt osoba (sa njenim adresama / telefonima), prava i lična podešavanja tog korisnika (*_Undo* tabele se ne diraju), korisnik baze i - po izboru - SQL login (ne briše se ako je administrator servera, ima otvorenu sesiju ili se koristi u drugoj bazi).
  - Sve radnje su u audit logu (bez lozinke).
- Server: **Posalji-Izvjestaje.ps1 1.23.0** - više priloga u jednom mejlu (zip iz Cer IT-a se raspakuje; samo .xlsx i .pdf). Zamijeniti na serveru.

## 3.45.0

- **Ispravka - filter u zaglavlju kolone**: prozorčić filtera se otvarao na pritisak tastera miša, pa se odmah zatvarao čim se taster pusti. Sada se otvara na puštanje (kao meni na desni klik), a ponovni klik na levak ga zatvara.
- **Brend (atribut) - `acType` je uvijek 1**: i kad se brend mijenja i kad se dodaje, i u Artiklima (*Izmjena: Brend* - Primijeni na označene) i u prozoru artikla. Postojeći brend sa istom vrijednošću, a drugim `acType`, se takođe ispravi na 1 (inače se ne vidi u Pantheonu i na webshopu). Ostali atributi: novi red dobija `acType` 1 kao i do sad, postojeći zadržavaju svoj.
- **Izvoz u više fajlova** (Excel i PDF): u prozoru izvoza novo polje **Fajlovi** - *Jedan fajl (sve zajedno, kao do sad)* ili *Poseban fajl za svaku vrijednost* izabrane kolone: **Primarna klasifikacija (P01, P02...)**, Klasifikacija, Brend, Proizvođač i druge tekstualne kolone.
  - Ispod izbora piše koliko fajlova će nastati i koje su vrijednosti (npr. *12 fajlova: P01 (340), P02 (85)...*); dugme postaje *Izvezi u 12 fajlova...*.
  - U dijalogu se bira folder i početak naziva; fajlovi su `<početak> - P01.xlsx`, `<početak> - P02.xlsx`... (prazna vrijednost = *(bez vrijednosti)*). Ako fajlovi sa tim nazivima već postoje, pita se za zamjenu.
  - Svaki fajl ima isti izgled kao jedan fajl (grupe, kartice, UKUPNO, analitika, slike; u PDF-u oblik, grupe i zbirovi), samo sa redovima te vrijednosti; naslov dobija vrijednost (*Artikli - P09*). Napredak *1 / 12* i *Prekini*; na kraju se otvori folder.
  - Izbor se pamti po tabeli dok je Cer IT otvoren.
- **Očisti filtere** (Artikli, Dokumenti, Narudžbenice), **Resetuj filtere** (Slike) i **Očisti** u Cijenama brišu i filtere u zaglavlju kolona. Isto i kad se Artikli / Dokumenti otvore iz pretrage cijele aplikacije.
- Server: bez izmjena (Posalji-Izvjestaje.ps1 1.22.0).

## 3.44.0

- **Filter u zaglavlju kolone - u svim tabelama** (kao AutoFilter u Excelu). Kad je miš iznad zaglavlja, pojavi se dugme sa levkom; klik otvara:
  - **sortiranje** (od A do Ž / od najmanjeg / od najstarijeg i obrnuto),
  - **spisak vrijednosti kolone sa kvačicama** - pretraga, *(Označi sve)*, broj redova uz svaku vrijednost, *(Prazno)* na kraju; vrijednosti su iz redova koji prolaze ostale filtere (kao u Excelu),
  - **Ukloni filter iz kolone**. Kolona sa filterom ima levak stalno vidljiv, u boji akcenta.
  - Filter se dodaje na filtere sekcije (pretraga, Format i Dimenzije u Slikama, polja Šifarnika...) i ostaje i kad se tabela ponovo napuni (nova pretraga, Primijeni). Desni klik na tabelu: **Ukloni filtere kolona (N)**. Izvoz u Excel / PDF i e-mail idu sa filtriranim redovima.
- **Red ispod miša je istaknut** u svim tabelama (vidi se i na označenim i izabranim redovima, u svim temama).
- **Poništi** na kartici *Učitavam...*: upit koji samo čita podatke (pretrage, izvještaji, provjere) prekida se odmah na serveru i aplikacija ostaje sa prethodnim podacima - poruka *Upit je poništen.* Upiti koji mijenjaju podatke nemaju dugme (ne prekidaju se). *Prethodni upit još traje* više nije crvena greška nego siva poruka.
- **Ispravka - Artikli: „Prethodni upit još traje“ poslije promjene objekata** (*Zaliha iz objekata*). Zatvaranje izbora objekata ponovi pretragu, a klik na **Traži** kojim se izbor zatvara pokretao je još jednu dok prva traje.
  - Ista pretraga se više ne pokreće dva puta; izmijenjena (ili ako traje neki drugi upit) se pokrene sama čim tekući upit završi. Isto i za izbor kolona (*Opis*, *Tehnološke specifikacije*).
- **Slike - novi uslovi pretrage** (važe za oba načina, *Po veličini* i *Po spisku identa*): **Klasifikacija** (više: zarez, obrazac sa %), **Aktivan**, **Zaliha** (objekti kao u Artiklima - *Zaliha iz objekata*), **Webshop** (premješten iz filtera ispod u uslove pretrage). Nove kolone **Aktivan** i **Zaliha**.
- **Uvoz slika prevlačenjem** - dugme **Uvoz slika** u Artiklima i Slikama otvara prozor sa zonom za prevlačenje (slike ili folder sa slikama) i dugmetom *Izaberi slike...*:
  - naziv fajla je ident artikla: `81898.jpg` → 81898, `81898-AB.jpg` → 81898-AB;
  - svaka slika se **odmah prilagodi** kao *Prilagodi označene slike* (JPG iz Podešavanja, npr. 600 × 600, proporcije se čuvaju, višak bijelo; *Uvećaj manje slike*) i čeka u **spisku prije uvoza**: sličica, fajl, ident, naziv artikla, trenutna slika, original i prilagođena (KB, dimenzije), status (*Spremno*, *zamjenjuje postojeću*, *Nema artikla*, *Duplikat*, greška);
  - **Uvezi N slika** (potvrda): postojeća slika se prvo sačuva u **Podaci\Rezervne slike\<datum vrijeme>\**, pa se upiše nova; napredak i *Prekini*; audit log. Poslije uvoza se sličice u Artiklima i redovi u Slikama osvježe.
- Server: bez izmjena (Posalji-Izvjestaje.ps1 1.22.0).

## 3.43.0

- **Artikli - desni klik**: nove radnje **Deaktiviraj** i **Ukloni sa Webshopa** za označene artikle (desni klik na red koji nije označen označi samo njega). Ide ista potvrda, upis i audit log kao dugme *Primijeni* (Aktivan = Ne (F) / Webshop = Ne (F); artikli koji već imaju tu vrijednost se preskaču). Stavka je siva kad nijedan označeni artikal nije aktivan / na webshopu.
  - Od kopiranja su ostali samo **Kopiraj ident**, **Kopiraj naziv** (novo) i **Kopiraj cijelu tabelu**; za više označenih: *Kopiraj idente (N)* / *Kopiraj nazive (N)*.
- **Sortiraj** je uklonjen iz menija na desni klik u svim tabelama (sortira se klikom na zaglavlje kolone).
- **Spisak ID-eva** (Artikli - *Samo ovi ID-evi*, Webshop, Slike po identima):
  - Zalijepljen tekst se **očisti**: ostaju samo ispravni ID-evi (npr. 824383, 26-991C, obrazac 26-1001-%), bez duplikata, odvojeni zarezom. Iz *Klasifikacija P09-04-06-02 · 1 artikal 824383* ostaje samo **824383**. Zanemaruju se riječi, klasifikacije, datumi, broj ispred *artikal / kom / stavka* i znakovi; kopija iz Excela sa više kolona uzima samo ćelije koje su ID (naziv artikla ne daje lažne ID-eve). U statusu piše koliko je zalijepljeno i šta je zanemareno.
  - Pretraga uzima samo ispravne ID-eve; zanemareno se navodi posebno (*Zanemareno, nije ID*), a ne više kao *ID-evi koji nisu pronađeni*. Ako u polju nema nijednog ispravnog ID-a, pretraga javi grešku umjesto da traži sve artikle.
  - **Dugme Proširi** (dolje desno u polju): prozor sa velikim poljem, jedan ID po redu - *Formatiraj* (samo ispravni, bez duplikata), *Sortiraj*, *Provjeri u bazi* (koji ID-evi postoje u šifarniku artikala; postojeći se upišu kako su u šifarniku), *Ukloni nepostojeće*, *Isprazni*. Ispod polja: broj ispravnih, duplikata i šta nije ID. *Primijeni* (Ctrl+Enter) vraća spisak u polje.
  - ID je 3-16 znakova (slova, cifre, - . / _) sa bar jednom cifrom; kraći brojevi (npr. 12) se više ne traže.
- Server: bez izmjena (Posalji-Izvjestaje.ps1 1.22.0).

## 3.42.0

- **Cijena sa akcijskim popustom u Excelu i PDF-u**: kad artikal ima aktivni akcijski popust (u tabeli se vidi precrtana stara i nova cijena), isto se vidi i u izvozu i prilogu mejla - u **istoj ćeliji stara cijena precrtana (siva, sitnije) i nova cijena crvenom bojom**.
  - Važi za kolone *Cijena sa PDV* i *Cijena bez PDV* (u objektima, sa akcijskim popustom) u Artiklima: Izvoz u Excel, Izvoz u PDF i Pošalji na e-mail (svi izgledi - obična tabela, grupe, kartice, po brendu / objektima).
  - Zbirovi (red UKUPNO, zbir grupe u PDF-u, list Sumarno, Analitika) računaju **novu** cijenu.
  - U Excelu je takva ćelija tekst (stara + nova), pa se ne može sabirati formulom u Excelu; ćelije bez akcije ostaju brojevi. Format broja (zarez / tačka) je kao na računaru na kome se pravi fajl.
- **Izvještaji - akcijske kolone** (kao u Artiklima): *Cijena sa PDV (u objektima, sa akcijskim popustom)*, *Cijena bez PDV (u objektima, sa akcijskim popustom)*, *Akcijski popust % (aktivni)*, *Akcijski popust traje do*.
  - Akcija se računa u objektima pravila (Objekti za zalihu): popust veći od 0, kraj danas ili kasnije, početak prošao; ako artikal nema cijenu u objektima - popust i cijena iz šifarnika artikla (isto kao Artikli).
  - U Excelu izvještaja ista ćelija: stara precrtana, nova crvena.
  - Traži **Posalji-Izvjestaje.ps1 1.22.0** na serveru; sa starijom skriptom ove kolone se preskaču (u pravilu se pojavi upozorenje).
- Server: Posalji-Izvjestaje.ps1 **1.22.0** (isti generator Excela kao Cer IT 3.42.0).

## 3.41.1

- **Ispravka - „Prethodni upit još traje - sačekaj da se završi“**: poruka se pojavljivala kad se klikne *Traži* (ili drugi upit) dok aplikacija u pozadini učitava podatke za pretragu cijele aplikacije (kontakti, korisnici, objekti, kupci, pravila izvještaja - učitava se pri prvom kliku u polje pretrage ili Ctrl+K, bez zavjese *Učitavam*, pa se nije vidjelo da upit traje). Upit koji pokreneš sada se izvrši odmah, a pozadinsko učitavanje se nastavi poslije njega.
- Isto važi za provjeru nove verzije pri pokretanju i na svaka 3 sata - ide u pozadini i ne blokira rad.
- Oznaka „upit u toku“ više ne može ostati zaglavljena ako pravljenje upita pukne (tada bi svaki sljedeći upit javljao istu poruku do ponovnog pokretanja).
- Prečice u Operacijama (npr. Enter = Traži) rade i dok traje pozadinsko učitavanje.
- Server: bez izmjena (Posalji-Izvjestaje.ps1 1.21.0).

## 3.41.0

- **Artikli - Zaliha iz objekata**: novo polje pored *Samo ovi ID-evi* - padajući spisak objekata (iz šifarnika objekata, sa nazivom; neaktivni prigušeni) sa pretragom i dugmadima *Podrazumijevani*, *Svi*, *Nijedan*.
  - Kolona **Zaliha** i filter **Zaliha** (sa zalihom / bez zalihe) računaju zbir samo izabranih objekata.
  - *Podrazumijevani* = objekti iz Podešavanja (dosadašnje ponašanje); *Svi* = zbir svih objekata; inače izabrani objekti. Na dugmetu piše izbor (npr. *Podrazumijevani (16)*, *MP BUDVA*, *3 objekta*), a spisak je u opisu na prelaz mišem.
  - Kad se spisak zatvori i izbor je promijenjen, pronađeni artikli se odmah preračunaju (ne treba ponovo *Traži*). Prazan izbor se vraća na podrazumijevane.
  - Izbor se pamti (`config.ini` → `[Operacije] ArtikliObjekti`; `*` = svi, prazno = podrazumijevani) i ne briše ga *Očisti filtere*.
  - Prozor artikla prati isti izbor: kolona *U zbiru* u tabeli zaliha i tekst *Zbir u izabranim / podrazumijevanim / svim objektima*.
  - Cijene u objektima (Osnovna cijena, akcije) i dalje se računaju iz objekata u Podešavanjima; tamo je natpis sada *Podrazumijevani objekti za zalihe i cijene*.
- SQL: `OpArtFind.sql` i `OpArtOne.sql` imaju posebne parametre za objekte zalihe (`@sklz`, `@zsve`). Server: bez izmjena (Posalji-Izvjestaje.ps1 1.21.0).

## 3.40.2

- **Ispravka - dupliran meni na desni klik** (Izvještaji, a isto i Problemi i Kontakti): zajednički dio menija se pri svakom otvaranju dodavao ponovo (*Označi sve prikazane / Poništi sve oznake / Ukloni oznaku...* više puta), a kopiranje, sortiranje, izvoz i e-mail se nisu ni pojavili. Uzroci: natpisi tipa *Sortiraj „Naziv“* - PowerShell tipografske navodnike („ “) čita kao obične, pa se natpis raspao i sastavljanje menija je puklo na pola; spisak kolona za kopiranje je bio prazan. Ista greška je u 3.40.0 / 3.40.1 sprečavala i otvaranje menija u ostalim tabelama.
- Dodate stavke se sada uvijek uklone pri sljedećem otvaranju, a greška u jednom dijelu menija ne sprečava ostatak (upisuje se u audit log).
- **Izvještaji - Pošalji odmah** u meniju pravila (uz potvrdu, kao dugme): šalje pravilo na kome je desni klik, a kad je ono među označenima - sva označena (*Pošalji odmah (3)...*).
- Pretraga: poruka *Nema rezultata za „…“* je bila odsječena (ista greška sa navodnicima).
- `alati\Test-CerIT.ps1`: nova provjera - tipografski navodnik ne smije biti granica stringa u kodu.

## 3.40.1

- **Ispravka: meni na desni klik se nije otvarao.** Meni se otvarao tek kad događaj otpuštanja desnog tastera stigne do prozora, a tabele i polja za tekst ga ne propuštaju do prozora. Sada se otvara na početku tog događaja (isto kao meniji u Problemima i Kontaktima, koji su radili).
- Ako se meni ipak ne otvori, razlog se upisuje u audit log (Podešavanja - Otvori audit log, redovi „DESNI KLIK …“).

## 3.40.0

- **Desni klik kroz cijelu aplikaciju** (i taster Meni / Shift+F10):
  - **Tabele** - na vrhu menija radnje modula, ispod zajedničke radnje:
    - Artikli: otvori artikal, prikaži sliku, dokumenti sa ovim (označenim) artiklom, kopiraj ident(e), primijeni izmjenu na označene.
    - Dokumenti / Narudžbenice: otvori dokument, kopiraj broj(eve), dokumenti ovog kupca, postavi nosioca troška / kupca označenim.
    - Slike, Cijene i akcije, stavke akcija, stavke dokumenta: otvori artikal, dokumenti sa artiklom, radnje sa dugmadi ispod tabele.
    - Sesije: odjavi označene korisnike, uključi / isključi serversku odjavu za korisnika, najmanje aktivni; Automatska odjava i Negativne zalihe: radnje nad označenima.
    - Šifarnici: otvori stavku, dokumenti kupca (Kupci), primijeni izmjenu na označene. Dokumenti korisnika i izbor sa spiska: otvori / izaberi.
    - Zajedničko za sve tabele: kopiraj vrijednost ćelije, red ili označene redove (sa ili bez naziva kolona - za lijepljenje u Excel), kolonu, cijelu tabelu; označi sve / poništi oznake / dodaj red u označene; sortiraj po koloni rastuće / opadajuće, ukloni sortiranje; Kolone...; Izvoz u Excel / PDF; Pošalji na e-mail; Osvježi / Ponovi pretragu.
    - Desni klik na red koji nije označen označi samo taj red (kao lijevi klik); na već označeni red - radnja važi za sve označene.
    - Problemi, Kontakti i Izvještaji zadržavaju svoje radnje, a zajedničke su dodate na dno.
  - **Polja za tekst** (pretraga, filteri, forme): Poništi, Ponovi, Iseci, Kopiraj, Zalijepi, Obriši, Označi sve, Kopiraj sve, Isprazni polje - u boji teme, umjesto sivog menija Windowsa.
- **Dugmad prozora su manja** (36 x 28 px) u gornjem desnom uglu uz ivicu; na prelaz mišem blago žuta / zelena, zatvori crveno.
- **Izvještaji - filter po tipu**: dugmad su razmaknuta, a broj izvještaja je u posebnoj maloj oznaci pored naziva.
- Moduli: novi `39-Kontekst-meni.ps1`, `39-Start.ps1` je sada `40-Start.ps1`. Server: bez izmjena (Posalji-Izvjestaje.ps1 1.21.0).

## 3.39.0

- **Dugmad prozora uz ivicu, kao u Windowsu**: umanji, uvećaj / vrati i zatvori su sada pravougaona dugmad (46 px široka, cijele visine trake) uz samu gornju i desnu ivicu prozora - klik radi i u samom uglu. Na prelaz mišem pozadina dobija boju ranijeg semafora (žuto - umanji, zeleno - uvećaj, crveno - zatvori); znak za uvećaj se mijenja u *vrati* kad je prozor uvećan, a u neaktivnom prozoru znakovi su prigušeni. Dijalozi imaju samo dugme zatvori (dugmad koja prozor nema se ne prikazuju). U Podešavanjima je stil nazvan *Moderna traka (dugmad uz ivicu)*.
- **Podešavanja - Pretraga** (nova kartica, pamti se odmah u `config.ini` `[Pretraga]` i važi odmah u svim prozorima):
  - Proširi polje kad se klikne (+60 / +100 / +160 / +220 px), širina polja (320 / 420 / 520 px).
  - Animacije (brzo / standardno / sporije / sporo): širenje polja, postepeno zatamnjenje, pojavljivanje liste rezultata (odmah / postepeno / klizanje).
  - Zatamni prozor dok je pretraga aktivna i jačina zatamnjenja (blago - vrlo jako).
  - Prsten fokusa, sjenka ispod polja, prečica Ctrl+K, oznaka „Ctrl K“ u praznom polju.
  - Pretraga dok kucaš (odmah - 400 ms), rezultata po grupi (standardno, 3, 5, 8, 12), visina liste rezultata, ponuda pretrage artikala i dokumenata u bazi.
  - Dugme *Vrati podrazumijevano*.
- **Launcher - polje pretrage se vidi**: kad desno u traci ima mnogo toga (nalog, tema, odjava, dugmad prozora), polje se smjesti na sredinu slobodnog mjesta između naslova i dugmadi umjesto da se sakrije.
- **Manje objašnjenja u aplikaciji**: uklonjeni opisi ispod naslova stranica, napomene na dnu bočnog menija i podnaslov sa nalogom i licencom u modulima; duge napomene u formama su skraćene ili premještene u opis koji se pokaže kad se miš zadrži (ToolTip). Obavještenja su kraća: bez putanja (samo naziv fajla), bez dugih zagrada, najviše jedna - dvije rečenice.
- Server: bez izmjena (Posalji-Izvjestaje.ps1 1.21.0).

## 3.38.0

- **Izvoz i Pošalji na e-mail se otvaraju odmah** i kad je u Artiklima 12 - 13 hiljada artikala sa kolonom Slika: provjera koje su slike već zapamćene ranije je išla fajl po fajl (oko 8 s, i ponovo pri svakoj promjeni veličine). Sada je jedno čitanje foldera i nazivi bez regex zamjene (13.000 slika ~0,1 s), a broj slika koje treba učitati se računa jednom pri otvaranju prozora. Isto ubrzanje i za PDF i za samo pravljenje fajla.
- **Klik na sliku = slika preko cijelog ekrana**: originalna slika iz baze (puna veličina; veća od ekrana se smanji da stane), tamna pozadina, ident, naziv, dimenzije i veličina slike. Zatvara se klikom, tasterom Esc ili prelaskom u drugi prozor. Pregled na prelaz mišem je uklonjen; nad slikom je kursor ruka.
- **Kolona „Slika artikla“**: novi naziv kolone (i u Excelu / PDF-u), nije među *Osnovnim* kolonama i podrazumijevano je sakrivena - uključuje se dugmetom *Kolone* (pamti se, `[Operacije] ArtikliSlika = 1`).
- **Izvještaji (Artikli i zalihe) - slika artikla**: u *Kolone u Excelu* je nova kolona **Slika artikla**; kad je izabrana, ispod spiska se bira **Veličina slike artikla** (40 - 200 px ili upisana 24 - 400; `acParametri.slikaPx`). Slika je u ćeliji Excela kao kod Izvoza (sortira se i filtrira sa redom), radi i sa grupama, karticama i objektima.
- Server **Posalji-Izvjestaje.ps1 1.21.0** (zamijeniti na SQL serveru, C:\CEROVO\Izvjestaji): kolona Slika, slike se pamte u folderu `slike-kes` pored skripte (JPG najviše 400 px; iz baze se čitaju samo nove ili promijenjene), prilog sa slikama veći od 18 MB se šalje bez slika uz napomenu u mejlu; isti generator Excela kao Cer IT 3.38.0. Dok se skripta ne zamijeni, kolona Slika se preskače (pravilo radi kao do sada).

## 3.37.0

- **Launcher - pretraga u traci**: polje pretrage je premješteno gore u traku prozora, isto kao u modulima (širi se na klik, Ctrl+K, zatamnjenje ostatka prozora). Veliko polje ispod pozdrava je uklonjeno.
- **Artikli - kolona Slika**: sličica artikla u svakom redu (prva kolona, iza kvačice).
  - Slike se učitavaju u pozadini, samo za redove koji su na ekranu - prozor ne koči i kad je pronađeno hiljade artikala. Artikal bez slike ima prigušenu ikonicu.
  - Kad se miš zadrži na sličici, prikaže se uvećana slika (do 320 px) sa identom i nazivom.
  - Slike se smanje (najviše 400 px) i zapamte u privremenom folderu Cer IT-a (`slike-artikala`), pa se sljedeći put prikažu odmah; promijenjena slika u bazi se učita ponovo. Brišu se dugmetom *Obriši sve* (Podešavanja - Podaci - Privremeni fajlovi).
  - Kolona se uključuje / isključuje dugmetom *Kolone* (pamti se: `[Operacije] ArtikliSlika`).
- **Izvoz sa slikama** (Excel, PDF, Pošalji na e-mail) za tabelu Artikli:
  - U *Izgledu Excel tabele* / *Izgledu Excel priloga* i u *obliku ispisa PDF-a* je novo polje **Slike artikala**: Bez slika, 40, 64, 96, 128 ili 200 px - ili upisana veličina (24 - 400 px). Izbor se pamti (`[Izvoz] SlikaPx`).
  - Ispod polja: broj slika, procjena veličine fajla i upozorenje kad bi prilog za mejl prešao 20 MB.
  - Excel: slika je u ćeliji kolone Slika (visina reda i širina kolone prema veličini), tekst reda na sredini visine; slika se pomjera sa redom pri sortiranju i filteru. Radi i sa grupama, karticama, sumarnom tabelom i analitikom. Ista slika se u fajlu čuva jednom.
  - PDF: slika u redu tabele izabrane veličine (kolona Slika te širine).
  - Slike koje još nisu zapamćene učitaju se iz baze pri pravljenju fajla, uz napredak (*Učitavam slike artikala: 120 / 950*) i dugme *Prekini*.
  - *Bez slika*: kolona Slika ne ide u fajl (grupe i ostale kolone ostaju kako su izabrane).
- Server: bez izmjena (Posalji-Izvjestaje.ps1 1.20.0); zakazani izvještaji ne šalju slike.

## 3.36.5

- **Dokumenti - period "Bilo kad"**: novi izbor u polju Period (svi datumi, bez ograničenja).
  - Kad se upišu **brojevi dokumenata** (ručno ili iz pretrage Ctrl+K), period se **sam prebaci na Bilo kad** - dokument se traži u bilo kom periodu i polje to i pokazuje (ranije je stajalo *Ovaj mjesec*). Kad se brojevi obrišu, vrati se period koji je bio prije.
  - Bilo kad bez brojeva radi uz filter koji sužava pretragu: ident artikla, kupac, objekat, odgovorni ili nosilac troška (inače poruka - da se ne pretražuju svi dokumenti).
  - Bilo kad se ne pamti kao podrazumijevani period (config.ini ostaje npr. *Ovaj mjesec*); dugme za čišćenje filtera ga vraća na zapamćeni.
  - Ako se uz brojeve ručno izabere drugi period, taj izbor ostaje (i dok se brojevi dopisuju), a pored naslova piše *ne gleda se (upisani brojevi)*.
- **Narudžbenice**: dok su upisani brojevi narudžbenica, polja *Datum od / do* su zasivljena (traži se u svim datumima).
- Uz brojeve se datumi više ni ne provjeravaju (pogrešno upisan datum ne zaustavlja pretragu po broju).
- Cijene i akcije: period bez izmjena (Bilo kad je samo u Dokumentima).
- Server: bez izmjena (Posalji-Izvjestaje.ps1 1.20.0).

## 3.36.4

- **Pretraga dokumenata bez kucanja cijelog broja** (Ctrl+K):
  - `26-991C-8` - tačan broj, nule se dopune same (= `26-991C-0000008`);
  - `26-991C` ili `26-991C%` - svi dokumenti vrste 991C iz 2026. (ponuda se pojavi čim su upisani godina i vrsta);
  - `26-99%` - vrste koje počinju sa 99; `26991C%` - isto preko ključa (acKey);
  - više unosa odjednom (razmak, zarez ili ;), npr. `26-991C% 26-3000%`.
  Obrasci idu preko ključa dokumenta (acKey), pa je pretraga brza.
- **Obrazac sa % nudi i dokumente i artikle**: npr. `26-991C%` daje *Pretraži dokumente*, *Pretraži narudžbenice* i *Pretraži artikle po identu: 26-991C%* (polje *Samo ovi ID-evi* u Artiklima prima obrazac). Tačan broj sa crticama i dalje nudi samo dokumente.
- Server: bez izmjena (Posalji-Izvjestaje.ps1 1.20.0).

## 3.36.3

- **Ctrl+K u modulima**: prečica se sada hvata u petlji poruka aplikacije (prije nego što je obradi prozor), pa otvara polje pretrage u svakom modulu, gdje god da je fokus (tabela, polje, dugme ili nigdje). Kad aktivni prozor nema polje pretrage (npr. otvoren dijalog), taster ide dalje kao i do sada. Stari put (PreviewKeyDown prozora) ostaje kao rezerva.
- **Prsten fokusa prati polje**: dok se polje u traci modula širi, i plavi prsten i nezatamnjeni dio oko polja rastu zajedno sa njim (ranije je nezatamnjeni dio odmah skočio na punu širinu, pa je izgledalo kao da prsten kasni).
- **Pretraga dokumenata**: broj dokumenta kako ga Pantheon prikazuje (**acKeyView**, npr. `26-3000-000123`) ili ključ (**acKey**, npr. `2630000000123`, i bez jedne nule) nudi *Pretraži dokument* (Operacije › Dokumenti) i *Pretraži narudžbenicu* (Operacije › Narudžbenice). Može i više brojeva odjednom (razmak, zarez ili ;). Upit na bazu ide tek na klik; ostali filteri na stranici se očiste, a prvi pronađeni dokument je označen (dvoklik = stavke). Za broj sa crticama se više ne nudi pretraga artikla.
- Server: bez izmjena (Posalji-Izvjestaje.ps1 1.20.0).

## 3.36.2

- **Prikaz 90 % (i svaka veličina)**: naslov modula u traci ostaje lijevo i skraćuje se, umjesto da se centrira ispod polja pretrage (isto i "Početna" u Launcheru).
- **Polje pretrage izrazitije**: svijetla (u tamnoj temi prozirno svijetla) ispuna sa ivicom i blagom sjenkom, oznaka **Ctrl K** kao taster, lupa u boji akcenta dok je polje aktivno. Dok je aktivno, polje se **blago proširi** (do +100 px, 170 ms) i vrati kad se završi - naslov se unaprijed skrati koliko treba, pa se ništa ne preklapa.
- **Launcher**: veliko polje pretrage ispod pozdrava, cijelom širinom (*Pretraži module, kontakte, korisnike, objekte, kupce, izvještaje...*), rezultati ispod njega, zatamnjenje kao u modulima.
- **Ctrl+K** radi pouzdano u Launcheru i svim modulima: prečica stiže i kad je neki drugi dio prozora već obradio taster, a poslije pretrage (Esc, klik na zatamnjeno) fokus ostaje na prozoru, pa ponovni Ctrl+K odmah radi.
- Greške pri pravljenju polja / dugmeta Moduli se upisuju u audit log (NAVIGACIJA ...).
- Server: bez izmjena (Posalji-Izvjestaje.ps1 1.20.0).

## 3.36.1

- **Polje pretrage** preuređeno po uzoru na polje pretrage u traci na macOS-u: blaga ispuna bez jake ivice, lupa i tekst *Pretraži*, oznaka prečice **Ctrl K** (dok polje nije aktivno) i okruglo **X** za brisanje teksta. Prsten fokusa je oko polja (ne smanjuje ga i ne odsijeca se), polje je cijelo vidljivo u traci. Klik bilo gdje u polje stavlja kursor u njega.
- **Zatamnjenje**: dok je pretraga aktivna, ostatak prozora je zatamnjen (osim polja i rezultata); klik na zatamnjeni dio ili Esc završava pretragu.
- **Traka modula lijevo**: **Nazad** · Početna · **Moduli ⌄**.
  - *Moduli* je dugme sa ikonom, tekstom i strelicom (meni sa svim modulima).
  - *Nazad* se pojavi kad je modul otvoren iz drugog modula (dugme Moduli ili pretraga) i taj modul je još otvoren; vraća u njega, a ovaj zatvara (oblačić kaže kamo). Modul otvoren iz Launchera nema dugme Nazad.
- Kad u traci nema mjesta za polje pretrage, prvo se sakrije naslov modula (kao na macOS-u), a tek onda polje.
- Server: bez izmjena (Posalji-Izvjestaje.ps1 1.20.0).

## 3.36.0

- **Pretraga cijele aplikacije**: polje *Pretraži Cer IT* na sredini trake Launchera i svakog modula (prečica **Ctrl+K**).
  - Rezultati se pojavljuju dok kucaš i grupisani su po modulu / sekciji: **Moduli** (i stavke: Artikli, Dokumenti, Izvještaji, Kupci...), **Radnje** (obriši privremene fajlove, tema, ažuriranja, odjava), **Kontakti**, **Korisnici Pantheona**, **Izvještaji komercijalistima** (naziv, primaoci, klasifikacije), **Problemi i rješenja**, **Objekti**, **Kupci**.
  - Bez kvačica i velikih slova: *sasa* nalazi *Saša*; više riječi = sve moraju biti u istoj stavci.
  - Klik (ili strelice + Enter) otvara stavku u njenom modulu: kontakt u Kontaktima (pretraga po imenu, red označen), korisnika / objekat / kupca u Šifarnicima, pravilo u Izvještajima, problem u Problemima i rješenjima. *Prikaži sve rezultate* otvara modul sa tom pretragom.
  - **Ident** (npr. 541141) ili tekst: nema upita na bazu dok kucaš - nudi se *Pretraži artikal po identu* / *Pretraži artikle po nazivu*, a pretraga u Operacije - Artikli ide tek na klik.
  - Podaci za pretragu (kontakti, problemi, šifarnici, pravila izvještaja) se učitaju jednom, pri prvom kliku u polje; dalje se traži u memoriji (i hiljade kupaca bez čekanja).
- **Iz modula u modul**: dugme **Moduli** pored dugmeta Početna u svakom modulu - meni sa svim modulima. Izabrani modul se otvori ispred, a trenutni ostaje otvoren iza; **X** na novom modulu vraća u prethodni, **Početna** uvijek na Launcher.
- **Privremeni fajlovi** (Podešavanja): broj i veličina fajlova koje Cer IT napravi kroz *Pregled* (prilog mejla, Pregled mejla izvještaja: Excel, PDF, HTML) i ostataka ažuriranja; **Obriši sve**, **Otvori folder** i kvačica **Briši privremene fajlove pri zatvaranju Cer IT-a**. Fajl koji je još otvoren u Excelu se preskoči (poruka kaže koliko). Isto i iz pretrage: *Obriši privremene fajlove*.
- Launcher je širok bar 800 px (mjesto za polje pretrage).
- Moduli: novi `38-Navigacija.ps1`, `38-Start.ps1` je sada `39-Start.ps1`.
- Server: bez izmjena (Posalji-Izvjestaje.ps1 1.20.0).

## 3.35.2

- **Izvoz u Excel / Pošalji na e-mail - Primarna klasifikacija**: samo grupiše (grupe, kartice, analitika, sumarna tabela), a u Excel tabelu idu samo kolone koje su izabrane u tabeli - kolona *Primarna klasifikacija* se više ne dodaje (kao *Grupa klasifikacije* u izvještajima). Naslov grupe / naziv kartice je npr. *Primarna klasifikacija: P09*.
- Opcija radi i kad kolona Klasifikacija nije prikazana u tabeli (klasifikacija se uzima iz podataka tabele).
- Server: bez izmjena (Posalji-Izvjestaje.ps1 1.20.0).

## 3.35.1

- **Izvoz u Excel** i **Pošalji na e-mail**: u spisku *Kolona (grupe, kartice, analitika)* nova opcija **Primarna klasifikacija (P01, P02...)**, odmah ispod Klasifikacije. Grupe, kartice, analitika i sumarna tabela idu po krovnom nivou (P01-01-01 → P01); u Excelu se dodaje kolona *Primarna klasifikacija* ispred kolone Klasifikacija. Artikli bez klasifikacije su u grupi *(bez klasifikacije)* na kraju. Opcija postoji u svakoj tabeli koja ima kolonu Klasifikacija.
- Server: bez izmjena (Posalji-Izvjestaje.ps1 1.20.0). U pravilima izvještaja isto već postoji kao *Grupiši po: Grupa klasifikacije (npr. P09)*.

## 3.35.0

- **Izvještaji - Artikli i zalihe: grupisanje Excela po više kriterijuma** (kartica *Izgled Excel tabele* u pravilu, kao *Izvoz u Excel*):
  - **Tabela**: obična tabela, grupe (svaka grupa svojom bojom, naslovni red i razmak) ili kartice (svaka grupa na svom listu Excela);
  - **Grupiši po**: klasifikacije iz pravila, klasifikacija artikla, grupa klasifikacije (P09), podgrupa klasifikacije (P09-01), brend, proizvođač, primarni dobavljač i **objekti (zaliha po objektu)**;
  - **po objektima**: artikal se ponavlja za svaki objekat iz kartice *Objekti za zalihu* u kome ima zalihu, uz kolone **Objekat** i **Zaliha u objektu** (iza Naziva). Grupe idu redom objekata, a artikli bez zalihe u tim objektima su u posljednjoj grupi. Uz kartice svaki objekat dobija svoj list;
  - pregled tabele i opis prate izbor; postojeća pravila (grupe / kartice po klasifikacijama) se otvaraju kao i do sada;
  - u tabeli pravila (kolona Detalji) piše npr. *grupe po objektima*, *kartice po brendu*.
- **Server: Posalji-Izvjestaje.ps1 1.20.0** - zamijeniti skriptu na SQL serveru (C:\CEROVO\Izvjestaji). Bez izmjena u bazi. Dok je na serveru 1.19.0, pravila sa novim kriterijumima (grupa / podgrupa, brend, proizvođač, dobavljač, objekti) stižu kao obična tabela; klasifikacije iz pravila i klasifikacija artikla rade i sa 1.19.0.

## 3.34.4

- **Semafor dugmad**: 30% manja (22 px) i u obliku **zaobljenog kvadrata**; traka dijaloga je ponovo niža.
- **Obavještenja**: bez naslova i opisa ispod - samo **ikonica stanja** i jedan tekst:
  - zeleni štrik = uspješno, žuti uzvičnik = upozorenje, crveni X = neuspješno, plavo *i* = informacija (npr. nova verzija, mejl predat serveru);
  - novo stanje **upozorenje**: izmjena je upisana, ali uz napomenu (npr. Cijene i akcije - dokument vraćanja nije upisan, Cijena 3 i dalje drugačija). Ranije je to bilo crveno; u statusnoj liniji je žuto/narandžasto.
- **Tabele kao na macOS-u**:
  - redovi su **zaobljeni** (naizmjenični, označeni i izabrani red), malo niži (30 px) i uvučeni od ivice;
  - izabrani red je **tamnija nijansa akcenta** sa bijelim tekstom (kao na macOS-u); obojeni tekst u izabranom redu (DA, akcijska cijena, rezultat...) postaje bijel da se ne stopi sa pozadinom; kvačica u izabranom redu ima bijelu ivicu;
  - nema isticanja reda ni zaglavlja ispod miša;
  - **oznake** (tip izvještaja, Nivelacija / Popis, vrsta akcije) više nisu obojene kapsule: kao oznake u Finderu - ikonica ili tačka u boji i naziv običnim tekstom (bez odsijecanja "Artikli i zali...").
- **Operacije**: uklonjena stavka **Webshop (ID-evi)** iz menija (Ctrl+1-6 su sada Artikli ... Cijene i akcije). Izmjena webshopa za više artikala i dalje postoji u stavci Artikli (Izmjena: Webshop).
- Server: bez izmjena (Posalji-Izvjestaje.ps1 1.19.0).

## 3.34.3

- **Brže pokretanje**:
  - zajednički stilovi se učitavaju **jednom** za cijelu aplikaciju, umjesto posebno u svaki prozor (pri pokretanju se pravi 10 prozora, a i svaki dijalog se sada otvara brže);
  - prozor **Prijava se prikaže odmah**, a ostali moduli se učitavaju dok upisuješ lozinku (klik i tipkanje u tom trenutku sačekaju i obrade se kad je sve spremno);
  - kartica Izgled u Podešavanjima (spisak instaliranih fontova, dugmad tema i boja) pravi se tek kad se Podešavanja prvi put otvore;
  - prekidači u tabelama crtaju sjenku bez efekta (brže pomjeranje tabele);
  - **dnevnik pokretanja** `%LOCALAPPDATA%\CerIT\pokretanje.log`: koliko je trajalo do prozora Prijava i do kraja učitavanja, i koliko je trajao svaki prozor (zadnjih 30 pokretanja).
- **Ažuriranje uživo**: poslije klika na *Ažuriraj sada* prozor prikazuje traku napretka - preuzimanje iz baze u dijelovima (procenat, preuzeto od ukupno, brzina, preostalo vrijeme), provjera SHA-256, priprema i zatvaranje - sa koracima koji se štikliraju. *Prekini* zaustavlja preuzimanje u svakom trenutku. Kad se Cer IT zatvori, mali prozor u istom stilu pokazuje zamjenu fajla (čekanje, čuvanje prethodne verzije, postavljanje nove, pokretanje).
- **Ikona nove verzije u traci**: ako se ažuriranje odloži (*Kasnije*), u traci Launchera i svih modula, lijevo od dugmeta za temu, stoji ikona preuzimanja sa **crvenom tačkom**; klik otvara prozor za ažuriranje. Obavještenje o novoj verziji ima dugme **Ažuriraj**, koje odmah pokreće ažuriranje sa napretkom.
- **Obavještenja kao na macOS-u** (u cijeloj aplikaciji): kartica gore desno na ekranu (monitor na kome radiš), ikona aplikacije sa malom oznakom stanja (zeleno / crveno), podebljan naslov, "sada" i tekst; **uklizava zdesna** i izlazi nadesno, novija su na vrhu, a starija se pomjere nadolje. Dok je miš iznad ne nestaje i pokaže okruglo **X**; klik ne oduzima fokus prozoru u kome radiš i obavještenje se ne vidi u Alt+Tab.
- **Semafor dugmad** duplo veća: 32 px (traka dijaloga je viša).
- **Prijava**: uklonjen spisak modula ispod naslova.
- Server: bez izmjena (Posalji-Izvjestaje.ps1 1.19.0).

## 3.34.2

- **Prsten fokusa** je sada sam okvir polja (pri fokusu postane plava traka od 3 px), a ne poseban element oko polja. Raniji prsten se pri zaokruživanju na piksele pomjerao u odnosu na polje (gore / lijevo tanji, dolje / desno deblji); sada je uvijek ravnomjeran i prati uglove polja. Isto za polja za pretragu, lozinku, polja u više redova i padajuće liste u koje se upisuje. Boja prstena je puna (pola akcenta, pola pozadine polja).
- **Semafor dugmad** veća: 16 px.
- Server: bez izmjena (Posalji-Izvjestaje.ps1 1.19.0).

## 3.34.1

- **Prsten fokusa** oko polja za unos sada prati ivicu polja (isti zaobljeni uglovi, bez tamne linije unutra) - jedna ujednačena plava traka kao na macOS-u.
- **Semafor dugmad desno**: umanji (žuto), uvećaj (zeleno), zatvori (crveno, uz ivicu prozora - kao u Windowsu); veća (14 px). Na prijavi je dugme za temu prešlo lijevo.
- **Animacije svedene na minimum** (kao na macOS-u): stranice i prozori se prikazuju odmah, meniji i padajuće liste se otvaraju bez prelaza, pločice na početnoj nemaju podizanje ni sjaj (samo blaga pozadina), obavještenje se samo kratko pojavi (bez klizanja). Ostao je samo indikator učitavanja.
- **Segmenti** (filter tipova u Izvještajima) su na sredini; izabrana opcija ima ravnomjeran obrub, pa više ne izgleda spušteno.
- **Server / Baza** su uklonjeni iz Operacija, Sesija i Negativnih zaliha - vrijednosti su iz `config.ini` i mijenjaju se u Podešavanja - Veza sa serverom. Dugmad iz tog reda (Osvježi, Pošalji na e-mail, Izvoz) su u traci alata, bez okvira kao na macOS-u (i Učitaj / Izvoz u Kompaniji, Kontaktima, Problemima i Šifarnicima).
- **Meniji** (Izvoz, desni klik, Opcije): kao na macOS-u - samo naziv i prečica, bez ikonica i drugog reda (opis je u oblačiću), niži redovi; označena je samo stavka ispod miša (ranije su mogle biti dvije). **Izvoz** nudi samo *Excel* i *PDF*.
- Server: bez izmjena (Posalji-Izvjestaje.ps1 1.19.0).

## 3.34.0

- **Izgled po uzoru na macOS** (gotovo isti kao aplikacije na Macu):
  - **Prozori bez naslovne trake Windowsa**: lijevo u traci su **semafor dugmad** - crveno = zatvori, žuto = umanji, zeleno = uvećaj / vrati (znakovi se vide kad je miš iznad; u neaktivnom prozoru su siva, kao na macOS-u). Prozor se pomjera povlačenjem trake (i iz uvećanog, uz Aero Snap), **dvoklik na traku** = uvećaj / vrati, ivice i dalje mijenjaju veličinu. Moduli imaju traku alata od 52 px (dugme Početna, naslov i podnaslov, dugmad desno), dijalozi tanku traku sa naslovom na sredini.
  - **Font**: SF Pro ako je instaliran na računaru, inače ugrađeni **Inter** (font istog karaktera; SIL Open Font License 1.1 - Appleov SF Pro se ne smije isporučivati uz aplikacije za Windows). Raspakuje se jednom u `%LOCALAPPDATA%\CerIT\Fontovi` - bez instalacije i administratorskih prava. Ostali fontovi se i dalje biraju u Podešavanjima.
  - **Teme macOS svijetla i macOS tamna** (bijeli / tamni sadržaj, siva traka i bočni meni) i boja **macOS plava**; gotove kombinacije *macOS svijetla* i *macOS tamna*. Sunce / mjesec u macOS temi prelazi na drugu macOS temu.
  - **Kontrole**: zaobljena dugmad (glavno dugme plavo sa blagim sjajem), polja za unos sa **plavim prstenom fokusa** oko polja, padajuće liste kao macOS pop-up dugme (plavi kvadrat sa strelicama, meni sa kvačicom ispred izabrane stavke i plavim isticanjem), kvačice i radio dugmad u plavoj, **prekidači** (bijela kuglica na sivoj / plavoj stazi), **segmentirane kontrole** (siva podloga, bijela pilula izabrane opcije - i kartice u Sesijama), tanak zaobljen skrolbar.
  - **Tabele**: tanko sivo zaglavlje sa razdjelnicima, izabran red **u boji akcenta sa bijelim tekstom** dok tabela ima fokus (inače sivo), niži redovi.
  - **Meniji** (desni klik, Opcije, Izvoz): stavka ispod miša plava sa bijelim tekstom.
  - **Bočni meni** (Operacije, Šifarnici, Kompanija, Artikal, stavka šifarnika): uz lijevu ivicu prozora preko cijele visine, ikonice u boji akcenta, izabrana stavka sa sivom zaobljenom pozadinom. Server / Baza u Operacijama su iznad stranica.
  - Veći, podebljani naslovi stranica i dijaloga.
- **Stil prozora** (Podešavanja - Izgled; `config.ini` -> `[Izgled] Stil`): *macOS* ili *Windows* (klasična naslovna traka, logotip u trakama). Primjenjuje se pri sljedećem pokretanju. Efekat stakla (Mica / Akril) radi uz Windows stil.
- **Prvo pokretanje 3.34.0** prelazi na macOS izgled (macOS svijetla ili tamna prema dosadašnjoj temi, macOS plava, font macOS) i upiše to u `config.ini`; ranija tema se može vratiti u Podešavanja - Izgled.
- **Provjere** (`Testiraj.bat`): nova provjera 4b - svaki prozor se učita u WPF-u (sa stilovima, bez prikaza), pa se greška u izgledu vidi prije pokretanja.
- Server: bez izmjena (Posalji-Izvjestaje.ps1 1.19.0).

## 3.33.0

- **Artikli - akcijski popust u cijeni**: kolone *Cijena sa PDV* i *Cijena bez PDV* (u objektima) sada uzimaju u obzir **aktivni akcijski popust** - popust veći od 0 čiji kraj (adDiscountEnd) je danas ili kasnije (i početak, ako je upisan, prošao). Cijena je umanjena za popust; pored nje je **stara cijena precrtana**, a nova je istaknuta. **Oblačić** na novoj cijeni: procenat, do kad traje (i koliko dana još), u koliko objekata važi (ako ne u svim) i redovna cijena. Popust se čita iz cijena po objektima (kao i cijena); artikal bez cijena po objektima koristi popust iz šifarnika. Nove kolone po izboru: *Redovna sa PDV*, *Akcija %*, *Akcija do*. U Excel / PDF ide nova (umanjena) cijena.
- **Izvještaji - desni klik na red**: *Izmijeni*, **Kopiraj izvještaj...** (novo pravilo sa svim podešavanjima, vlastitim tipom, primaocima i CC; naziv *... - kopija*, isključeno dok se ne sačuva i uključi), *Pregled mejla*, *Uključi / Isključi*, *Obriši*. Prečica **Ctrl+D** = kopija izabranog izvještaja. Radi za sve tipove.
- **Izgled**:
  - Polja za unos (tekst, lozinka, padajući spiskovi, polja u više redova) više ne mijenjaju boju kad je miš iznad - samo okvir postane jači; kad je polje aktivno, okvir je u boji teme.
  - Bočni meni (Operacije, Šifarnici, Firma, Artikal): izabrana stavka je jasno označena - blaga pozadina, tekst i ikonica u boji teme i traka lijevo.
  - **Nove teme**: Ugalj (OLED crna), Arktik, Šuma, Kafa, Visok kontrast (tamne), Magla, Lavanda (svijetle) - ukupno 11.
  - **Nove boje**: Zlatna, Bakar, Koralna, Roze, Indigo, Nebo, Limeta - ukupno 14.
  - **Gotove kombinacije** (Podešavanja - Izgled): Cerovo klasik, Dan, Okean, Nord, Šuma, Espresso, Pustinja, Lavanda, Jutarnja magla, Noć (OLED), Ruža, Visok kontrast - tema i boja jednim klikom.
- Server: bez izmjena (Posalji-Izvjestaje.ps1 1.19.0).

## 3.32.0

- **Ispravka**: pri otvaranju pravila Vlastiti upit više ne iskače upozorenje (dugme za brisanje se dodavalo i padajućem spisku).
- **Tip izvještaja u svakom pravilu** (kartica Izvještaj, polje *Tip izvještaja*):
  - Prodaja: može se prebaciti na drugi tip prodaje (po objektu, korisniku, kupcu, artiklu) - prozor se prilagodi (objekti, način, sumarna tabela, izgled).
  - Svaki tip (prodaja, zalihe, obračun, vlastiti upit) može dobiti **vlastiti naziv tipa** sa spiska ili novi (npr. *Prodaja VP*). Vlastiti tip ima svoju ikonicu i boju (Tipovi izvještaja), preimenuje se u svim pravilima, nudi se pri novom izvještaju (novo pravilo preuzima podešavanja zadnjeg pravila tog tipa, bez naziva i primalaca), a naziv ide i u tekst mejla.
  - **Ugrađeni tipovi su u bazi**: SETUP upiše sve ugrađene tipove koji nemaju red (postojeći, npr. *Ručni upit (SQL)*, ostaju), a *Sačuvaj* u Tipovima izvještaja upisuje pun red za svaki ugrađeni tip.
- **Izgled Excel tabele za prodaju** (sva četiri tipa i artikli bez prodaje): *Obična tabela*, *Grupe po koloni* (svaka grupa svojom bojom, naslov grupe i red Ukupno grupe, na kraju UKUPNO) ili *Kartice po koloni* (svaka grupa na svom listu sa redom UKUPNO + list **Ukupno** sa zbirom po grupama). Kolona: klasifikacija, grupa / podgrupa klasifikacije, brend, proizvođač, primarni dobavljač, objekat, vrsta dokumenta, kupac, korisnik, mjesec (bez onoga po čemu je izvještaj već grupisan; bez prodaje samo osobine artikla). *Prvih N* tada važi za svaku grupu. Uz izbor je **mali pregled tabele**.
- **Izgled Excel tabele za Obračun**: kao Pantheonov ispis 164 (podrazumijevano), grupe po vrsti u bojama, kartice po vrsti dokumenta (+ list Ukupno) ili obična tabela sa kolonom Vrsta - sa pregledom.
- **Pošalji na e-mail**: prozor u dvije kolone - lijevo mejl, desno izgled priloga sa **malim pregledom Excel tabele** iz pravih podataka (prvi redovi, grupe / kartice, UKUPNO, listovi Sumarno / Analitika). Kolona i **Primarni dobavljač** (šifra i naziv iz šifarnika artikala). Za kolonu **Objekti** se biraju objekti: *Podrazumijevani* (Podešavanja), *Svi* ili po izboru (spisak sa pretragom).
- **Izvoz u Excel**: prije čuvanja prozor sa istim izborom izgleda (obična, grupe, kartice, UKUPNO, sumarna tabela, analitika, Brend / Primarni dobavljač / Objekti) i pregledom tabele; izbor se pamti po tabeli.
- **Izvoz u PDF**: *Izgled tabele* - obična, **grupe po koloni** (traka sa nazivom i brojem redova) ili **svaka grupa na novoj strani**, uz **zbir brojčanih kolona** po grupi i UKUPNO na kraju.
- **Server**: Posalji-Izvjestaje.ps1 **1.19.0** (izgled prodaje i obračuna, vlastiti naziv tipa u mejlu). **SETUP_-_Cer_IT_tipovi_izvjestaja.sql pokrenuti ponovo** (upis ugrađenih tipova).

## 3.31.0

- **Objekti sa spiska**: u pravilima Artikli i zalihe, Prodaja (po objektu, korisniku, kupcu) i Obračun umjesto polja za upis je stvarni spisak objekata (skladišta iz šifarnika) sa dugmadima **Podrazumijevani** (objekti iz Podešavanja slanja) i **Svi**, pretragom i brojačem.
  - Artikli i zalihe: nova kartica *Objekti za zalihu* - zaliha je zbir izabranih objekata, a kolona *Zaliha u objektima* ima po kolonu za svaki. Podrazumijevani se ne pamte u pravilu (prate Podešavanja slanja).
  - Prodaja / Obračun: svi označeni = svi objekti (i novi). Novo pravilo prodaje počinje sa podrazumijevanim objektima, postojeće bez objekata ostaje na svim.
- **Kartice u Excelu** (svaka grupa na svom listu, jezičak u boji grupe, filter i zamrznuto zaglavlje na svakom): Artikli i zalihe (*Kartice po klasifikacijama iz pravila / po klasifikaciji artikla*), Vlastiti upit i Pošalji na e-mail (*Kartice po koloni*). Više od 100 grupa ide u boje na jednom listu.
- **Tipovi izvještaja**: *Novi tip* (vlastiti tip za Vlastiti upit, postoji i bez pravila) i *Obriši* - samo tip bez pravila; vlastiti tip se briše, a ugrađeni se više ne nudi za nove izvještaje (*Vrati* ga vraća).
- **Novi izvještaj**: vlastiti tipovi se biraju sa spiska (kartice u izboru tipa i padajući spisak *Tip izvještaja* u Vlastitom upitu); novi naziv upisan u pravilu se sam doda u spisak tipova.
- Vlastiti upit: objašnjenje perioda (@od i @do) u prozoru.
- **Server**: Posalji-Izvjestaje.ps1 **1.18.0** (objekti po pravilu za zalihe i kartice). **SETUP_-_Cer_IT_tipovi_izvjestaja.sql pokrenuti ponovo** (kolona za obrisane ugrađene tipove).

## 3.30.1

- **Pregled izvještaja**: verziju Posalji-Izvjestaje.ps1 upisuje sama skripta kad je job pokrene. Ako je prijavljena starija od 1.17.0, Cer IT sada pokrene job i sačeka (do 90 s, uz Prekini) da se nova skripta javi - poslije zamjene skripte nije potrebno čekati krug od 15 minuta. Ako job i dalje pokreće staru skriptu, poruka to jasno kaže (koji fajl zamijeniti).
- Server: bez izmjena (Posalji-Izvjestaje.ps1 1.17.0).

## 3.30.0

- **Pošalji na e-mail je brz i ne koči**:
  - Tabela se za prilog čita oko 10× brže, vrsta kolona (broj / datum / tekst) se uzima iz tipa kolone (bez prolaza kroz podatke), a Excel se pravi oko 2× brže (i na serveru).
  - Prilog se pravi **u pozadini**: prozor ostaje živ, indikator sa vremenom i dugmetom Prekini.
  - Poslije upisa zahtjeva prozor se **odmah zatvara** - ne čeka se server. Rezultat stiže kao obavještenje (Mejl je poslat / Mejl nije poslat sa razlogom); ako slanje ne uspije, pri sljedećem otvaranju su adrese, naslov i poruka vraćeni.
  - Prozor je stalne veličine (ne skače dok se dodaju adrese); sadržaj se pomjera, a status i dugmad su uvijek dolje.
  - Server obrađuje i zahtjeve upisane dok šalje izvještaje po rasporedu (ne čekaju sljedeći krug od 15 min).
- **Pregled priloga** u prozoru Pošalji na e-mail: napravi prilog sa izabranim izgledom i otvori ga (Excel / PDF) prije slanja.
- **Izgled priloga - Kolona**: pored kolona tabele i **Brend (atribut artikla)** i **Objekti (zaliha po objektu)** - za tabele sa artiklima. Po objektima se artikal ponavlja za svaki objekat u kome ima zalihu (objekti iz Podešavanja), sa kolonama Objekat i Zaliha u objektu; artikli bez zalihe su na kraju.
- **Vrijednost se može isključiti** (prva stavka: Bez vrijednosti - broj redova, podrazumijevano; više se ne bira sama Zaliha). Vrijednost važi samo za Analitiku i Sumarnu tabelu, a Kolona za grupe, analitiku i sumarnu tabelu - polja su isključena kad se ne koriste. Isto u Vlastitom upitu (SQL).
- **Izvještaji - Pregled**: dugme Pregled ispod tabele pravila i **Pregled mejla** u prozoru pravila (prvo sačuva pravilo) - server napravi izvještaj kao za slanje, ali ga **ne šalje**; prikaže se naslov, primaoci, CC, tekst mejla sa potpisom i napomenom i prilog (Otvori prilog, Sačuvaj prilog). Pregled se ne upisuje u log slanja.
- **Tipovi izvještaja** (dugme Tipovi izvještaja...): za svaki tip naziv, ikonica (24) i boja bedža (12 ili #RRGGBB), Vrati podrazumijevano. Važi za sve korisnike; naziv tipa ide i u tekst mejla. Vlastiti tipovi (Vlastiti upit) se preimenuju u svim pravilima tog tipa i mogu imati svoju ikonicu i boju. Bedž u tabeli pravila sada ima i ikonicu.
- **Server**: **Posalji-Izvjestaje.ps1 1.17.0** (potrebna za Pregled i nazive tipova u mejlu; Pošalji na e-mail radi i sa starijom). Nova `SETUP_-_Cer_IT_tipovi_izvjestaja.sql` (tabela `dbo._Izvjestaji_Tipovi`, jednom) i `DELETE_-_Cer_IT_tipovi_izvjestaja.sql`.

## 3.29.0

- **Vlastiti upit (SQL)** - novi tip izvještaja (grupa Vlastiti):
  - Upišeš svoj SELECT (ili WITH ... SELECT); dugme **Pokreni upit** (i Provjeri na dnu) izvrši upit i prikaže rezultat u tabeli (provjera do 5.000 redova, sa brojem redova i trajanjem).
  - Parametri u upitu: **@od** i **@do** (period kao kod prodaje, i Opciono od - do; @do je dan poslije kraja perioda) i **@danas**. Dugme Primjer upita upisuje primjer u prazno polje.
  - Dozvoljeno je samo čitanje: jedan upit koji počinje sa SELECT ili WITH; INSERT, UPDATE, DELETE, MERGE, DROP, ALTER, CREATE, EXEC, INTO, DECLARE, SET i slično se odbijaju - i u Cer IT-u i na serveru prije izvršavanja.
  - Excel: kolone iz upita; po izboru grupe po koloni (svaka svojom bojom), red UKUPNO, list Analitika (pokazatelji i grafikoni) i list Sumarno po izabranoj koloni i vrijednosti. Server šalje najviše 200.000 redova; upit bez redova se ne šalje.
  - **Naziv tipa** (npr. Pregled marži): pravila sa nazivom tipa se nude u Novi izvještaj kao vlastiti tipovi - novo pravilo dobija isti upit i podešavanja.
- **Artikli i zalihe**: nova kolona **Zaliha u objektima** - po jedna kolona za svaki objekat zalihe iz Podešavanja slanja (Zaliha MP1, Zaliha VP2...).
- **Pošalji na e-mail iz tabele** (Artikli, Webshop, Dokumenti, šifarnici...): dio **Izgled Excel priloga** - obična tabela ili grupe po koloni, Analitika (grafikoni), Sumarna tabela i red UKUPNO, po izabranoj koloni i vrijednosti. Izbor se pamti po tabeli dok je Cer IT otvoren.
- Excel izvoz u aplikaciji koristi isti generator kao server (grupe, dodatni listovi, grafikoni); tekst u više redova u ćeliji ostaje sa prelomom.
- Server: **Posalji-Izvjestaje.ps1 1.16.0**. SETUP nije potreban.

## 3.28.0

- **Prozor pravila izvještaja je komotniji**: veći (do 1380 × 900, ne veći od ekrana), može se razvući, sadržaj u karticama. Lijevo: Izvještaj, Kome se šalje, Raspored slanja, Artikli. Desno dvije kolone parametara tipa (Zalihe: kolone | izgled tabele i dodaci; Prodaja: šta prikazuje, period, filteri | vrste dokumenata i dodaci; Obračun: period i vrste | kriterijumi i dodaci). Provjera, poruke i Sačuvaj su na dnu.
- **E-mail adrese svuda nude kolege iz Kontakata** (čipovi kao u Pošalji na e-mail): pravilo izvještaja (Primaoci, CC), Podešavanja - E-mail (podrazumijevani primaoci, CC, BCC), Podešavanja slanja (test mejl) i Potpis u mejlovima (probni mejl).
- **Podrazumijevane vrste dokumenata**: jedan spisak (76 vrsta, sa 3010; bez 3275) za sve izvještaje prodaje; nov Obračun ih ima unaprijed označene, a u Obračunu je dodato dugme Podrazumijevane.
- **Mejl Zaliha** više nema spisak klasifikacija sa brojem artikala (to je u tabeli).
- Server: **Posalji-Izvjestaje.ps1 1.15.0**. SETUP nije potreban.

## 3.27.0

- **Analitika i Sumarna tabela za sve tipove izvještaja**:
  - **Zalihe**: Analitika (artikala, sa zalihom, bez zalihe, negativna zaliha, ukupna zaliha, vrijednost zalihe MP sa PDV; grafikoni: vrijednost po grupi klasifikacije, top 10 artikala, po brendu, po dobavljaču, artikli po stanju zalihe). Sumarna tabela kao i do sada.
  - **Prodaja po objektu / korisniku / kupcu**: pored Analitike sada i Sumarna tabela.
  - **Obračun izdatih računa**: Analitika (vrijednost bez PDV, sa PDV, PDV, popust, dokumenata, prosjek, stavki, artikala, količina, kupaca, objekata; grafikoni: top 10 kupaca i artikala, udio po grupi klasifikacije, promet po danima ili mjesecima, po vrsti dokumenta, po objektima) i Sumarna tabela.
  - Novi kriterijumi sumarne tabele: **Artikal, Kupac, Korisnik (nosilac troška), Mjesec** (uz klasifikaciju, grupu, podgrupu, brend, proizvođača, dobavljača, objekat i vrstu dokumenta). Kriterijum po kojem je izvještaj već grupisan se ne nudi (npr. Kupac kod Prodaje po kupcu).
- **Prodaja po artiklu**:
  - Podrazumijevane vrste dokumenata su dopunjene (veleprodaja, maloprodaja i 3211 - 32C1; ukupno 76). Ostali tipovi prodaje zadržavaju spisak veleprodaje i maloprodaje.
  - **Objekti se ne gledaju**: prodato / neprodato znači samo da je artikal na dokumentu izabranih vrsta u periodu, u bilo kojem objektu. Polje Objekti je sklonjeno; kolona Zaliha kod artikala bez prodaje je zbir objekata za zalihu iz podešavanja slanja (kao kod Zaliha).
- Grafikoni sa trakama i stubićima počinju od nule.
- SETUP nije potreban. Server: **Posalji-Izvjestaje.ps1 1.14.0**.

## 3.26.0

- **Izvještaji - periodi**: Danas, Juče, Prethodnih 7 dana, Ova / prethodna sedmica, Ovaj / prethodni mjesec, Zadnjih 30 / 90 dana, Zadnjih 6 / 12 mjeseci, Ova / prethodna godina i **Opciono** (datum od - do, sa kalendarom; isti period pri svakom slanju). Važi za sve izvještaje prodaje i za Obračun izdatih računa.
- **Vrste dokumenata prodaje**: spisak svih vrsta iz Pantheona sa pretragom; podrazumijevane su **veleprodaja i maloprodaja** (3000 - 3096, 32C1, 3100 - 31C2), dugmad Podrazumijevane / Sve / Nijedna. Postojeća pravila prodaje sada koriste taj spisak (umjesto vrsta po nazivu Maloprodaja POS / Veleprodaja / Fakturisanje).
- **Filter po identima** (jedan ili više, % = obrazac) uz klasifikacije i objekte.
- **Prodaja po artiklu - artikli BEZ prodaje u periodu**: artikli po klasifikacijama / identima koji nemaju nijednu stavku izabranih vrsta dokumenata u periodu (i objektima). Opcije: samo aktivni, samo sa zalihom. Excel: Ident, Naziv, Klasifikacija, JM, Zaliha, Cijena sa PDV, Vrijednost zalihe, Zadnja prodaja, Dana od zadnje prodaje; Prvih N = najveća vrijednost zalihe.
- **Analitika** (kvačica u pravilu prodaje): list Analitika u Excelu sa pokazateljima (prodaja sa / bez PDV, PDV, dokumenata, prosjek po dokumentu, stavki, artikala, količina, kupaca, objekata) i grafikonima (Top 10, udio - pogača, prodaja po danima ili mjesecima, po vrsti dokumenta - prsten, po objektima). Za artikle bez prodaje: vrijednost zalihe po grupi, Top 10 po vrijednosti, artikli po vremenu od zadnje prodaje. Pokazatelji i dva grafikona (trake) su i u mejlu.
- **Sumarna tabela** (list Sumarno) za Prodaju po artiklu i za Zalihe: zbir izvučenog spiska po klasifikaciji, grupi i podgrupi klasifikacije, brendu, proizvođaču, primarnom dobavljaču, a za prodate artikle i po objektu i vrsti dokumenta; sa UKUPNO i udjelom. Prvi kriterijum (prvih 10) je i u mejlu.
- Sve se čuva u acParametri pravila - SETUP nije potreban. Server: **Posalji-Izvjestaje.ps1 1.13.0** (potrebna za sve izmjene).

## 3.25.0

- **Cijene i akcije - prikaz Dokumenti** (podrazumijevan; prekidač Dokumenti / Cijene po objektima, izbor se pamti): umjesto 1,3 mil. pojedinačnih cijena spisak dokumenata - **nivelacije iz Pantheona** (vrste Promjena cijene; objekat, Online od - do, promjena cijene %) i **dokumenti Cer IT-a** (Uvoz, Uklanjanje, Vraćanje; CI-broj). Uz svaki dokument: broj stavki i koliko artikala SADA ima akcijski popust u objektu (važi danas, istekao, opseg popusta). Filteri: period (kao u Dokumentima), izvor, objekti, stanje popusta, broj dokumenta, artikal, klasifikacija, korisnik. Klik na dokument prikazuje njegove stavke ispod (nivelacija: stara / nova cijena; Cer IT: popust prije i upisano, da li je mijenjano poslije) sa popustom sada, MP cijenom, cijenom sa popustom i Cijenom 3; dvoklik na nivelaciju otvara prozor dokumenta, dvoklik na stavku prozor artikla. Izvoz stavki u Excel / PDF.
- **Uklanjanje akcijskih popusta** (dugme Ukloni akcijske popuste... i Ukloni popust označenim... kod stavki): artiklima iz označenih dokumenata, označenim stavkama (ili označenim cijenama u prikazu Cijene), po identima, po klasifikacijama (P09%, P15%...) ili svim artiklima kojima je popust istekao; opcija samo istekli, izbor objekata. Kolona Akcijski popust postaje prazna (popust 0, od i do prazni); cijene i Cijena 3 se ne mijenjaju. Pregled svake cijene prije upisa, jedna naredba UPDATE.
- **Vraćanje po dokumentu**: svaki dokument Cer IT-a (uvoz, uklanjanje, vraćanje) se vraća na stanje prije njega; vraćaju se samo cijene koje od tada niko nije mijenjao (ostale se preskaču i navode). Vrati zadnji uvoz u prozoru uvoza koristi isti mehanizam; stare lokalne rezervne kopije (3.22 - 3.24) se i dalje mogu vratiti.
- **Cijena 3 (anWSPrice2) se nikad ne upisuje** pri uvozu, uklanjanju i vraćanju akcija: čitaju se samo kolone A - D Excela (aplikacija javi ako fajl ima više kolona), a SQL odmah vraća Cijenu 3 ako je nešto drugo (npr. triger) promijeni i to prijavljuje. Pregled uvoza ima kolonu Cijena 3 (ostaje); u prikazu Cijene kolona VP 2 se zove Cijena 3.
- **Server**: nova `SETUP_-_Cer_IT_akcije.sql` (tabele `dbo._CerIT_Akcije`, `dbo._CerIT_AkcijeStavke`) i `DELETE_-_Cer_IT_akcije.sql`. Uvoz i uklanjanje traže te tabele.

## 3.24.0

- **Izvještaji - Zalihe: izgled Excel tabele** (pravilo izvještaja, ispod Kolone u Excelu): Obična tabela, Grupe po klasifikacijama iz pravila (npr. P09% i P15% - redom kako su upisane; artikal ide u prvu grupu koja mu odgovara) ili Grupe po klasifikaciji artikla. Svaka grupa ima svoju boju preko cijelog reda (8 boja, ponavljaju se), po želji naslovni red grupe (klasifikacija i broj artikala) i 1 ili 2 prazna reda između grupa. Pregled izgleda u prozoru pravila; Provjeri artikle prikazuje i broj artikala po grupi. Mejl uz grupisan izvještaj sadrži i spisak grupa. Čuva se u acParametri (izgled, razmak, bezNaslovaGrupe) - SETUP nije potreban.
- **Izvještaj bez nijednog reda se ne šalje** (Zalihe: nijedan artikal po kriterijumu; prodaja: bez prodaje; obračun: bez stavki): u logu je status PRESKOČENO, a termin se smatra obrađenim. Pošalji odmah i Provjeri artikle to jasno javljaju.
- Server: **Posalji-Izvjestaje.ps1 1.12.0** (potrebna za oba izmjene).

## 3.23.0

- **Prozor dokumenta / narudžbenice**: dvoklik na stavku otvara prozor artikla (isti kao u Artiklima), nad bazom dokumenta; ako se artikal sačuva, stavke se ponovo učitaju.
- **Izbor kolona** u cijeloj aplikaciji: desni klik na zaglavlje bilo koje tabele (i dugme Kolone u prozoru dokumenta i u Cijenama i akcijama; Kolone... u Opcijama Kontakata i Problema) - spisak kolona sa kvačicama, Sve / Podrazumijevane. Izbor se pamti po tabeli (config.ini [Kolone]); u dokumentu posebno za nivelaciju, popis, dokument i narudžbenicu, a grupe kolona (Prodajna sa / bez PDV) prate vidljive kolone. Artikli, Dokumenti i Šifarnici zadržavaju svoj postojeći izbor kolona.
- **Dugme Izvoz** (umjesto Izvoz u Excel) u Operacijama, Sesijama, Negativnim zalihama, Šifarnicima, prozoru dokumenta i dokumentima korisnika: Excel (.xlsx) ili PDF. **PDF** nudi oblik ispisa: Standardni (A4 položeno), Uspravno (A4), Kompaktni (sitnija slova), Za štampu (bez sjenčenja, uokvirene ćelije), uz opcije logo i naziv firme, osjenčeni redovi, linije između kolona; brojevi su poravnati udesno, formati kao u tabeli. Zadnji izbor se pamti. Kontakti i Problemi koriste isti prozor za PDF.

## 3.22.0

- **Operacije - Cijene i akcije** (Ctrl+7): cijene artikala po objektima iz tHE_SetItemPriceForWrh. Filteri: ident (jedan ili više, % = obrazac), naziv artikla, objekti (više izbora), rabat artikla (zaključan 0 / otključan -1 / ograničen > 0), korisnik koji je cijenu unio ili mijenjao, popust (sa popustom / važi danas / bez popusta), popust od (adDiscountBegin) i do (adDiscountEnd). Glavne kolone + "Sve kolone"; najviše 5.000 redova po pretrazi. Izvoz u Excel i Pošalji na e-mail kao na ostalim stranicama.
- **Uvoz akcija iz Excela** (kao u Pantheonu: A ident, B popust %, C datum od, D datum do; prvi red može biti zaglavlje; Excel datumi ili tekst dd.MM.yyyy). Objekti se biraju pri uvozu; pregled svake izmjene (staro -> novo, artikal bez cijene u objektu, nepoznat ident) prije upisa; jedna naredba UPDATE bez transakcije; adTimeChg i anUserChg (Pantheon korisnik prijave, ako postoji). Opcija: preračunaj i cijene sa popustom (anDiscountPrice / anDiscountPriceRT). Prethodne vrijednosti se čuvaju (%APPDATA%\CerIT\Rezervne kopije\Akcije_*.json) - "Vrati zadnji uvoz". Šablon za uvoz (Excel sa formatima i provjerama).
- Moduli 27-37 su pomjereni za jedan (novi modul 27-Cijene-i-akcije.ps1); README ima tačan spisak modula.

## 3.21.0

- **Standardni prozor "Pošalji na e-mail"** za cijelu aplikaciju (Operacije, Sesije, Negativne zalihe, Šifarnici, Kontakti, Problemi i rješenja): polja **Primaoci**, **CC** i **BCC** su adrese kao čipovi; kucanje nudi kolege iz Kontakata (ime, adresa, sektor, funkcija, bez obzira na kvačice), strelica otvara cijeli spisak; adresa koje nema u Kontaktima se upiše i potvrdi Enterom ili zarezom. Ime iza zareza dodaje kolegu ako odgovara tačno jednom kontaktu. Ista adresa se ne ponavlja (ni između Primaoci / CC / BCC).
- **Podešavanja - E-mail**: Podrazumijevani CC i Podrazumijevani BCC (pored podrazumijevanih primalaca); svaki korisnik ima svoje (config.ini). Primaoci se više ne prepisuju zadnjim korištenim adresama - podrazumijevani su oni iz Podešavanja.
- **Kontakti / Problemi - Opcije - Pošalji spisak kao Excel / PDF** otvara isti prozor (šalje server); "Pošalji e-mail prikazanim kontaktima" i desni klik i dalje otvaraju novu poruku u tvom programu za e-mail.
- **Server**: SETUP_-_Izvjestaji_komercijalistima.sql dodaje kolone acCc, acBcc (zahtjevi) i acVerzijaSkripte (podešavanja); Posalji-Izvjestaje.ps1 1.11.0 šalje CC i BCC, prima i PDF prilog i upisuje svoju verziju. Cer IT ne dozvoljava CC / BCC dok server nema novu skriptu (inače bi kopije tiho izostale).

## 3.20.1

- Kad se Cer IT pokrene iz dist\ projekta (iznad je alati\Build-CerIT.ps1) ili iz izvornog koda, u config.ini se sami upisuju [Azuriranje] FolderIzdanja (putanja do dist\) i Objavljivanje = 1 - i u novi i u postojeći config.ini koji ih nema. Izričito Objavljivanje = 0 se poštuje. Kod ostalih korisnika se ništa ne upisuje (nove verzije dobijaju iz baze).
- Kopija u dist\ projekta se ne zamjenjuje verzijom iz baze (taj folder pravi Build.bat).
- Podešavanja - Verzija i ažuriranje: prikazuje da li je objavljivanje uključeno i koji je folder izdanja.

## 3.20.0

- Operacije - Dokumenti: umjesto polja Datum od / do je padajuća lista Period: Danas, Juče, Prethodnih 7 dana, Ovaj mjesec, Prethodni mjesec, Ova godina i Opciono (tada se pojave polja Datum od i Datum do). Izabrani raspon piše pored natpisa, datumi se računaju u trenutku pretrage, a izbor se pamti.
- Novi filter Tip: Nivelacija, Popis, Prenos. Prenos su sve vrste dokumenata čiji naziv sadrži riječ Prenos; Popis prepoznaje i naziv sa riječju Popis (ne samo Inventura). Isti tip se vidi u koloni Tip i u prozoru dokumenta.
- Novi filter Odgovorna osoba: korisničko ime ili ime i prezime (sadrži; kvačice i velika slova nisu bitni).

## 3.19.0

- Ažuriranje iz same aplikacije: pri prijavi (i svaka 3 sata) Cer IT provjerava da li je objavljena novija verzija, prikazuje šta je novo i jednim klikom se ažurira (provjera SHA-256, prethodna verzija ostaje kao .bak, config.ini se ne mijenja).
- Objava nove verzije: Podešavanja - Verzija i ažuriranje - Objavi novu verziju (samo uz config.ini [Azuriranje] Objavljivanje = 1). Verzija se čita iz izgrađenih fajlova, a opis iz CHANGELOG.md. Obavezna verzija: starije ne rade dok se ne ažuriraju.
- Kanal je Pantheon baza (SETUP_-_Cer_IT_azuriranje.sql) - ništa ne ide na internet.
- Build pravi dist\CerIT.exe i dist\CerIT.ps1 (verzija nije u nazivu fajla, nego u aplikaciji i u svojstvima .exe).
- Interni podaci (nalog za prijavu, IP adrese servera, adresa pošiljaoca) više nisu upisani u kodu - samo u config.ini.

## 3.18.0

- **Bedževi statusa** u Kontaktima i Problemima i rješenjima (obojena pilula: tačka i naziv; boje čitljive u svijetloj i tamnoj temi). Kontakti: Aktivan zeleno, Ne radi crveno, Provjeriti narandžasto, Ugasiti ljubičasto, Slobodan broj plavo, Penzija sivo. Problemi: Riješeno zeleno, Djelimično narandžasto, Otvoreno crveno.
- **Sektor** u kontaktu: padajuća lista postojećih sektora u koju se može upisati novi (stil EditCombo); upis se svodi na postojeći naziv ako se razlikuje samo u slovima / kvačicama; novi sektor se odmah pojavljuje u spisku i filteru.
- **Filteri** Kontakata: Sektor, Lokacija, Funkcija, Status (Paket uklonjen iz filtera).
- **Ispravka**: desni klik - Pošalji e-mail javljao je da kontakti nemaju adresu (lista je slata u pipeline kao jedan element). Test-CerIT 7c sada hvata i taj oblik.
- **Opcije - Pošalji na e-mail**: Kontakti - e-mail prikazanim kontaktima, spisak kao Excel ili PDF u prilogu; Problemi - Excel ili PDF u prilogu. Prilog ide preko podrazumijevanog programa za e-mail (Simple MAPI), zatim Outlook, inače mailto + folder sa fajlom.
- **Veličina prozora modula** (Podešavanja - Izgled): Kompaktno, Standardno, Veliko, Preko cijelog ekrana; uvijek u granicama ekrana.

## 3.17.1

Kontakti: **Fiksni / lokal** se zove **Sektor**, a **Odjeljenje / lokacija** se zove **Lokacija** (prozor, filter "Sve lokacije", dijalog, izvoz u Excel i PDF, šablon - kolona E). Kolone u bazi ostaju iste (acFiksni = sektor, acOdjeljenje = lokacija), SETUP se ne pokreće ponovo. Uvoz prepoznaje i staro zaglavlje "Odjeljenje" u koloni E.

## 3.17.0

**Kontakti** - uvoz sa ključem po mobilnom broju (kolona B): broj kojeg nema = novi kontakt, broj koji postoji = dopuna (popunjena ćelija zamjenjuje podatak, prazna ne briše ništa); isti broj u fajlu više puta = prvi red. Broj se nikad ne duplira: provjera u aplikaciji (pregled prije uvoza sa spiskom izmjena), u SQL-u pri upisu (KntImport, KntSave - Rezultat 4) i u bazi (`acMobilniKljuc` + jedinstveni indeks `UX__CerIT_Kontakti_Mobilni`, SETUP). Opcije (⋯): šablon, uvoz, izvoz u Excel (raspored kao šablon - izmijeni i uvezi nazad) i PDF. Desni klik na red: Otvori (pregled), Izmijeni, Kopiraj broj, Pošalji e-mail (podrazumijevana aplikacija, mailto).

**Problemi i rješenja** - isto: uvoz sa ključem po broju problema (kolona A; bez broja: ista oblast i problem - dopunjuje se samo rješenje), šablon A-D, Opcije (šablon, uvoz, Excel, PDF), desni klik: Otvori, Izmijeni, Kopiraj problem i rješenje (Ctrl+Shift+C), Pošalji e-mailom (predug tekst se skrati, cijeli ide u međuspremnik).

Meniji su Popup u prozoru (ne ContextMenu), pa prate temu; strelice, Enter, Esc, taster Meni / Shift+F10.

## 3.16.1

Kontakti: dugme Opcije (⋯) sa padajućim menijem u stilu aplikacije (Popup u prozoru, prati temu): **Preuzmi šablon za uvoz** i **Uvezi iz Excela**. Šablon (pravi se bez Excela): list Kontakti sa zaglavljem A-H (Ime i prezime, Mobilni broj, E-mail, Funkcija, Odjeljenje, Paket, Status, Napomena), kolona B kao tekst, padajuća lista statusa u G, upozorenje za e-mail bez @ u C; list Uputstvo. Uvoz čita kolone A-H: status sa liste (velika/mala slova i kvačice svejedno; nepoznat = Provjeriti), neispravan e-mail se izostavlja, predugačke vrijednosti se skraćuju na dužinu kolone u bazi. Fajl sa drugačijim zaglavljem (npr. pregled potrošnje operatera) čita se samo iz A i B. Broj bez vodeće nule (67123456) se prepoznaje kao +382.

## 3.16.0

Problemi i rješenja i Kontakti se čuvaju u bazi: tabele `dbo._CerIT_Problemi` i `dbo._CerIT_Kontakti` (pravi ih `server\SETUP_-_Cer_IT_problemi_i_kontakti.sql`, briše `server\DELETE_-_Cer_IT_problemi_i_kontakti.sql`). Uklonjeni su lokalni JSON fajlovi, rezervne kopije, provjera konflikta po fajlu i kartica Podešavanja - Lokalni podaci. Svaki zapis pamti ko ga je i kada dodao i zadnji mijenjao (Windows korisnik). Istovremena izmjena istog zapisa sa dva računara se prepoznaje (rowversion): aplikacija pita čija verzija ostaje; zapis obrisan na drugom računaru nestaje iz prikaza. Uvoz iz Excela upisuje sve redove jednom naredbom (XML). Podaci iz 3.14 / 3.15 se nude za prenos kad je tabela prazna (isti brojevi; fajl dobija nastavak .preneseno). Bez transakcija u SQL-u.

## 3.15.0

Šifarnici → Korisnici → Aktivnost: broj dokumenata i zadnji dokument se računaju po nosiocu troška na stavkama (tHE_MoveItem.acCostDrv), a ne po odgovornoj osobi; dokument se broji jednom (EXISTS), bez obzira na broj stavki. Nosilac korisnika: šifra ili naziv nosioca = korisničko ime ili ime i prezime; ako takvog nema, nosilac na kome je korisnik odgovorna osoba (sql/KorNosioci.sql). Ikonica na kartici Dokumenata otvara modalni prozor sa dokumentima (godina, filter, Excel, dvoklik = dokument), a na kartici Zadnji dokument otvara taj dokument. Show-ODocument prima konekciju i vlasnika prozora.

## 3.14.1

Ispravljeno pokretanje: Podešavanja su pri učitavanju koristila Get-CerDataDir iz modula koji se učitava kasnije. Uvoz kontakata čita samo kolone A (ime i prezime) i B (broj), uvoz problema samo A-D (R.BR., APP, PROBLEM, RJEŠENJE). Test-CerIT: nova provjera 7d - funkcija pozvana pri učitavanju mora već biti definisana.

## 3.14.0

Novi moduli **Problemi i rješenja** (baza znanja) i **Kontakti**: lokalni JSON (problemi.json, kontakti.json) sa rezervnim kopijama i zaštitom od istovremene izmjene, uvoz iz Excela (problemi i rješenja; pregled potrošnje m:tel - bez ALARM, AUTOTRACK, ????), pretraga bez kvačica i po broju u bilo kom formatu, filteri, zastavice / statusi, dodaj / izmijeni / obriši, izvoz u Excel i PDF. Ikonica aplikacije: znak Cer IT u .exe (Build.bat), promjena u Podešavanja - Izgled (iz slike ili logotipa), prečica na radnoj površini. Folder lokalnih podataka u Podešavanjima (i OneDrive / mrežni folder).

## 3.13.0

Napomena na kraju mejlova se mijenja u prozoru Potpis i napomena: tekst, uključeno / isključeno, Vrati podrazumijevanu; {adresa} se zamjenjuje adresom pošiljaoca. Čuva se u bazi (SETUP dodaje acNapomena i anNapomena); Posalji-Izvjestaje.ps1 1.10.0 je koristi (bez kolona: podrazumijevana napomena).

## 3.12.0

Potpis u mejlovima: običan Windows editor teksta (kao WordPad), lijepljenje iz Worda (RTF) sa fontovima, bojama, linkovima i razmacima; bez preglednika i bez HTML-a (TinyMCE uklonjen, aplikacija opet manja); dokument potpisa se čuva u bazi i ponovo otvara za uređivanje. Posalji-Izvjestaje.ps1 1.9.0: napomena o adresi koja ne prima odgovore na kraju svakog mejla (umjesto reda „Ne odgovarajte na ovu poruku“).

## 3.11.2

Efekat stakla: verzija Windowsa se čita iz registra (CurrentBuildNumber). .NET je programu bez Windows 10/11 oznake u manifestu (npr. skripta kompajlirana u .exe) javljao Windows 8, pa je staklo bilo „nedostupno" i na Windowsu 11.

## 3.11.1

Potpis: samo Word editor (meniji Uredi, Umetni, Format, Tabela); bez prikaza HTML-a i HTML koda; Word tekst se lijepi sa zadržanim izgledom (font, veličina, boje, poravnanje); uklonjeni uvoz iz međuspremnika i .htm fajla (lijepi se direktno u editor).

## 3.11.0

Novi znak Cer IT (C i kursor) i prilagođeni logotip (Podešavanja - Izgled: izaberi sliku / vrati znak); efekat stakla Windows 11 (Mica / Akril) na svim prozorima (Podešavanja - Izgled); Artikli: filter Cijena (zaključane / otključane / ograničen rabat); potpis u mejlovima: editor TinyMCE 5 (ugrađen u aplikaciju, raspakuje se u %APPDATA%\CerIT\editor; LGPL-2.1).

## 3.10.0

Potpis u mejlovima: napredni editor (uređivanje direktno u potpisu: podebljano, kurziv, podvučeno, font, veličina, boja, poravnanje, link, slika, širina slike, linija, poništi), šablon iz Kompanije (logo iz Pantheona); ispravljeno otvaranje iz Podešavanja (nedostajalo dugme Prekini u indikatoru učitavanja). Posalji-Izvjestaje.ps1 1.8.1: osnovni font potpisa kao u editoru.

## 3.9.1

Potpis: lijepljenje čita HTML direktno iz međuspremnika (Win32, UTF-8) - nema više CLIPBRD_E_BAD_DATA, greške se prikazuju u prozoru potpisa; Podešavanja: posebna kartica Potpis u mejlovima (stanje + Uredi potpis).

## 3.9.0

Kompanija - Oblici ispisa: Učitaj iz fajla u Pantheon (ispravljeni oblici ili vraćanje iz rezervne kopije): šifra iz naziva fajla, provjera FastReport XML-a, rezervna kopija trenutnog, potvrda, upis i provjera dužine.

## 3.8.2

Oblici ispisa: Analiziraj i Sačuvaj u fajl ponovo rade sa označenim oblicima (lista označenih se prenosila kao jedan objekat, pa se tražio oblik sa praznom šifrom).

## 3.8.1

Kompanija: logo i prilagođeni logo se ponovo vide (slika se više ne „razmotava" pri vraćanju iz funkcije); Oblici ispisa: kvačice (više oblika), Sačuvaj u fajl - XML (FastReport) kao .xml, više označenih u folder (svaki u svoj fajl + _spisak.csv), komprimovani oblici i u izvornom obliku (_izvorno.bin).

## 3.8.0

Kompanija: slike (logo, prilagođeni logo) se ispravno prikazuju i čuvaju (.png / .jpg umjesto .bin); potpis u mejlovima (Izvještaji - Podešavanja slanja - Potpis): lijepljenje iz Outlooka / Worda / weba ili Outlook .htm fajla, slike ugrađene u mejl (cid), pregled, probni mejl; server ga dodaje na sve mejlove.

## 3.7.0

Kod podijeljen na module (src\, xaml\, sql\; build u jedan fajl); teme: osnova (Tamna, Svijetla, Ponoc, Pijesak) x boja (7) + font i velicina prikaza; nova sekcija Kompanija: pregled zaglavlja, osnovni podaci, zaglavlje ispisa (tekstovi, logo, prilagodjeni logo, rezervne kopije), oblici ispisa (analiza zaglavlja), sva polja subjekta sa provjerom tipa i stranih kljuceva; PDF iz Cer IT-a koristi zaglavlje iz Pantheona.

## 3.6.0

Prozor artikla: sekcija Kalkulacija (kao u Pantheonu) - kupovina i prodaja iz sifarnika identa, cijene i marze, i cijene po skladistima (tHE_SetItemPriceForWrh) sa grupama kolona, akcijskim popustom i oznakom aktivne akcije.

## 3.5.0

Dokumenti: pretraga po identima artikala (jedan ili vise; tacno ili obrazac sa %) - dokumenti na kojima je artikal, sa kolonama za taj artikal (kolicina, cijena, rabat, vrijednost; kod nivelacija stara / nova cijena i %); u prozoru dokumenta se odmah oznaci red trazenog artikla.

## 3.4.0

Dokumenti: popis (vrste sa rijecju Inventar) - oznaka Popis, siri prozor sa kolonama kao u Pantheonu (inventar, stanje, razlika, cijena za vrijednost, prodajna i MP cijena, vrijednost skladista, rezervisano, slobodne zalihe), zapisnik, popis, referent, zbirovi (ukupna MPC / PC, ukupno, inventar vrijednost), napomena; PDF popisa (pejzaz, potpisi, opcija samo razlike); Izvoz u Excel stavki iz prozora dokumenta.

## 3.3.1

Sacuvaj u Pantheon radi i bez prethodnog Ucitaj (trenutne podatke procita sam, ne dira upisane tekstove), poslije upisa provjerava da je Pantheon zaista sacuvao izmjene; Ucitaj iz Pantheona pita prije nego sto zamijeni neupisane izmjene; obavjestenja o greskama gore desno.

## 3.3.0

Izvjestaji: novi tip Obracun izdatih racuna - detaljno (kao Pantheonov 164) sa kriterijumima kao u Pantheonu (vrste dokumenata, vrste idenata, ident, naziv, klasifikacije, kupac, dobavljac, skladiste, odjeljenje, nosilac troska, odgovorna osoba, nacin placanja, prefiks); Podesavanja: upis podataka o vlastitoj firmi u Pantheon.

## 3.2.1

Sifarnici / Objekti: zbirovi zaliha (kolicina, vrijednost) ostaju float, bez pretvaranja u numeric koje je padalo na ogromnim vrijednostima u tHE_Stock; greska ucitavanja se prikazuje u tabeli umjesto "Ucitavam...".

## 3.2.0

Vrijednosti u prozorima dokumenta, artikla i stavke sifarnika se mogu oznaciti i kopirati; Podesavanja: Podaci o kompaniji (zaglavlje, logo; ucitavanje iz Pantheona); dokumenti i narudzbenice: PDF i stampa (pregled, stampac, PDF) u obliku Pantheonovog predracuna.

## 3.1.1

Sifarnici: posta, drzava, valuta, nacin placanja i odjeljenje se biraju iz Pantheonovih sifarnika (sa nazivom ispod polja) i provjeravaju prije upisa; jasna poruka ako vrijednost ne postoji u povezanom sifarniku.

## 3.1.0

Sifarnici: prozor stavke (dvoklik / Enter) sa pregledom i izmjenom svih polja po grupama, oznakom izmijenjenih polja, potvrdom (staro -> novo), pregledom prometa / zaliha / aktivnosti i prelaskom na prethodnu / sljedecu; izmjena oznacenih redova (aktivnost, webshop, uslovi prodaje, komercijalista, nosilac troska, odjeljenje...).

## 3.0.1

Sve preimenovano u Cer IT: naziv aplikacije u SQL sesijama (Application Name = CerIT), fascikla %APPDATA%\CerIT (audit log se prenosi iz stare), sablon config.ini; sacuvana lozinka se automatski presifruje za Cer IT.

## 3.0.0

Cer IT: novi naziv, znak i izgled (paleta, traka aplikacije sa dugmetom Pocetna, animirane plocice, prelazi); Launcher je pocetna tacka (moduli ga skrivaju, Pocetna i X vracaju na njega); nove sekcije Podesavanja i Sifarnici (Korisnici, Objekti, Kupci: pretraga, izbor kolona, izvoz, e-mail); Artikli: izmjena Brend.

## 2.8.1

Izvjestaji: CC primaoci; Artikli i zalihe: uslov za zalihu (Vise od / Manje od / Jednako, 4 decimale).

## 2.8.0

Dugme "Pošalji na e-mail" pored "Izvoz u Excel" (Operacije, Sesije i odjava, Negativne zalihe): tabela kao Excel prilog; salje server (nalog za izvjestaje), zapis u logu izvjestaja.

## 2.7.5

Cijene artikala iz objekata (tHE_SetItemPriceForWrh, 16 objekata) - vazi i poslije nivelacija; cijena iz sifarnika kao dodatna kolona; Izvjestaji isto.

## 2.7.4

Ispravka cijena: tHE_SetItem.anSalePrice = cijena sa PDV, anRTPrice = cijena bez PDV (Artikli, Izvjestaji); Artikli: nova kolona Cijena bez PDV.

## 2.7.3

Izvjestaji: naslov mejla po pravilu (sablon sa {prefiks} {naziv} {datum} {vrijeme} {period}); Artikli i zalihe: opcija Zakljucani artikli i kolona Zakljucana cijena (DA / NE).

## 2.7.2

Izvjestaji: novi izgled izbora tipa (kartice); Artikli i zalihe: opcija Bez zalihe (0 ili manje).

## 2.7.1

Izvjestaji: Prodaja po korisniku = po nosiocu troska na stavkama dokumenta.

## 2.7.0

Izvjestaji: tipovi izvjestaja (Artikli i zalihe; Prodaja po objektu, korisniku, kupcu, artiklu), filter po tipu, izbor tipa za novi izvjestaj, parametri prodaje (period, objekti, prvih N, klasifikacije).

## 2.6.2

Ispravka 2.6.1: redni brojevi brojeva se grupisu preko pomocne tabele (SQL Server ne dozvoljava XML metode u GROUP BY).

## 2.6.1

Dokumenti / Narudzbenice: pretraga po brojevima vraca dokumente redom kojim su brojevi upisani.

## 2.6.0

Dokumenti: izbor kolona (dugme Kolone, pamti se) i nova kolona Proizvodi (artikli dokumenta: ident | naziv | kolicina JM); u Excelu svaki artikal u svom redu iste celije.

## 2.5.4

Izvjestaji: prefiks naziva Excel fajla po pravilu (umjesto fiksnog "Zalihe"), sa primjerom naziva.

## 2.5.3

Izvjestaji: izbor kolona u Excelu i opcija Samo webshop po pravilu; dugme X uz polja fiksne sirine.

## 2.5.2

Izvjestaji: sve na serveru baze (SQL Agent job); Posalji odmah / Test pokrecu job odmah.

## 2.5.1

Izvjestaji: slanje radi zadatak na administratorskom serveru (Task Scheduler, svakih 5 min); Posalji odmah / Test cekaju sljedeci krug servera, uz dugme Prekini.

## 2.5.0

Operacije: Izvjestaji komercijalistima - pravila (klasifikacije -> primaoci, dani, vrijeme), podesavanja slanja, Posalji odmah, test mejl i log. Slanje radi server (Posalji-Izvjestaje.ps1 + SQL Agent job).

## 2.4.4

Nivelacija: cijene iz vHE_MoveItemChgPrice (kao u Pantheonu), grupe kolona Pozicija / Prodajna sa PDV / Prodajna bez PDV, status (acVerifyStatus); prozor dokumenta ostaje na ekranu na kome je aplikacija.

## 2.4.3

Dokumenti: nivelacije (vrsta Promjena cijene) sa oznakom "Nivelacija" u spisku i u prozoru dokumenta; prozor nivelacije prikazuje stare / nove cijene sa i bez PDV-a, razliku, %, maržu i razliku vrijednosti.

## 2.4.2

Operacije: sekcija Racuni preimenovana u Dokumenti (tHE_Move sadrzi i druge vrste dokumenata).

## 2.4.1

Obavjestenja gore desno, u boji sa ikonom; Operacije: jedno dugme Trazi u svakoj sekciji (bez dugmeta gore), prazne tabele sa uputstvom.

## 2.4.0

Operacije: nova sekcija Slike (pretraga slika po velicini / spisku identa, filteri formata i dimenzija, prilagodjavanje oznacenih slika i snimanje u folder); prozor artikla: ko je unio i zadnji izmijenio; obavjestenja u boji (toast) za izmjene u cijeloj aplikaciji.

## 2.3.1

Artikal: opis i tehnoloski postupak kao obican tekst (kao TXT u Pantheonu; liste sa • i tabom), RTF se uklanja; citljiva lista vrijednosti polja po zelji; X u poljima prozora; slika 600 x 600 JPG sa bijelom pozadinom (kao EksportSlika).

## 2.3.0

Operacije: prozor artikla (dvoklik / Enter u Artiklima i Webshopu) sa menijem: osnovni podaci, opis i tehnoloski postupak (uredjivac sa formatiranjem, RTF + tekst), polja po zelji, atributi, slika, zaliha; upiti se izvrsavaju u pozadini uz indikator ucitavanja (prozor ostaje ziv).

## 2.2.7

Artikli: vise klasifikacija odvojenih zarezom (bez % = tacna klasifikacija, sa % = obrazac); Operacije: dugme X za brisanje u poljima pretrage.

## 2.2.6

Racuni / Narudzbenice: umjesto donje tabele stavki, dvoklik (ili Enter) na dokument otvara prozor sa zaglavljem i stavkama: nosilac troska po stavkama, kupac za cijeli dokument.

## 2.2.5

Racuni: brze listanje (tHE_Move se cita jednom, stavke jednim prolazom) i prikaz trajanja po koracima; znak % u poljima pretrage (npr. broj 26-1001-% = svi koji pocinju sa 26-1001-), u svim sekcijama.

## 2.2.4

Operacije: bez ogranicenja od 2000 redova; Artikli: filter Brend, izbor kolona (dodatna polja tHE_SetItem, barkod), zaliha samo iz 16 objekata (config.ini -> [Operacije] SkladistaZaliha); brze oznacavanje velikih tabela.

## 2.2.3

Artikli: izmjena Aktivan (acActive); Narudzbe -> Narudzbenice (bez Web ID i Zavrsena, datum od = 1.1. tekuce godine); sira polja datuma; tabela stavki (Racuni, Narudzbenice) se povecava / smanjuje misem.

## 2.2.2

Operacije: kalendar za polja datuma; brza pretraga racuna i narudzbi (brojevi preko acKey indeksa, stavke se racunaju samo za pronadjene dokumente).

## 2.2.1

Operacije / Racuni: vrste dokumenta iz padajuce liste sa vise izbora (sifra + naziv), prema grupi vrsta.

## 2.2.0

modul Operacije (Webshop po spisku ID-eva, Artikli, Racuni, Narudzbe) sa pretragom, izmjenama, izborom kupca / nosioca troska i izvozom u Excel; plocica Operacije u Launcheru.

## 2.1.0

prozor Prijava pri pokretanju (sa provjerom lozinke na serveru) i Launcher sa plocicama (Pokreni SSMS, Sesije i odjava, Negativne zalihe), odjava nazad na prijavu.

## 2.0.1

ispravka: boje teme su se u resurse prozora upisivale kao PowerShell omotac (greska "'#FF262527' is not a valid value for property 'Background'").

## 2.0.0

Sesije, Automatska odjava (Pantheon) i Serverske odjave danas u jednom prozoru (kartice); izvoz svake tabele u Excel (.xlsx); tamna / svijetla tema; prozori vise ne blokiraju glavni prozor.

## 1.9.0

serverska odjava (SQL Agent job) ponovo u prozoru Sesije, kao u 1.7.0, uz Automatsku odjavu (Pantheon). Na serveru je potrebna SETUP_-_Automatska_odjava_korisnika.sql.

## 1.8.0

samo rucna odjava u prozoru Sesije + Automatska odjava (Pantheon); serverska odjava uklonjena.

## 1.7.0

prozor "Automatska odjava (Pantheon)": Autologoff po racunarima iz baze; odjava iz prozora Sesije (job) preimenovana u "Serverska odjava".

## 1.6.0

automatska odjava neaktivnih korisnika: panel i kolona Auto-odjava u prozoru Sesije (podesavanja u bazi, odjavu radi SQL Agent job na serveru). v3 - config.ini, licence, sacuvana (sifrovana) lozinka, jedna pokrenuta instanca, licenca u audit logu, izmjena skladista jednom UPDATE naredbom (bez eksplicitne transakcije). v2 - sys.dm_exec_sessions, kolona "Kod operatera" (tPA_User.acCerPub), server u potvrdama, audit log, Encrypt, sitne ispravke.
