
# ---------- SQL - modul Operacije ----------
# Spiskovi (ID-evi, brojevi) idu kao XML parametar <r><i>...</i></r> - bez ogranicenja broja i bez lijepljenja u tekst upita.

# [READ] Webshop: artikli iz spiska + ID-evi kojih nema
$sqlOpWebLoad = Get-CerText 'sql\OpWebLoad.sql'

# [READ] Spisak ID-eva (Prosiri - Provjeri u bazi, 3.43.0): koji ID-evi postoje u sifarniku artikala
$sqlOpIdentCheck = Get-CerText 'sql\OpIdentCheck.sql'

# [READ] Artikli: pretraga sa filterima (NULL / 0 = bez filtera), bez ogranicenja broja redova. __EXTRA__ = velika
# tekstualna polja (Opis, Tehnoloske specifikacije), samo kad je ta kolona prikazana (izraz iz $ArtCols, nikad korisnicki tekst).
$sqlOpArtFind = Get-CerText 'sql\OpArtFind.sql'
# [READ] 3.64.0: atributi artikala (izbor kolona) i vrijednosti izabranih atributa za artikle iz tabele
$sqlOpArtAttrList = Get-CerText 'sql\OpArtAttrList.sql'
$sqlOpArtAttrVals = Get-CerText 'sql\OpArtAttrVals.sql'
# [UPDATE/INSERT] 3.65.0: bilo koji atribut artikla (anQid) oznacenim artiklima - vrijednost po izboru; acType kao postojeci redovi
$sqlOpArtAttrSet = Get-CerText 'sql\OpArtAttrSet.sql'

# [UPDATE] jedna kolona tHE_SetItem za artikle iz spiska (__COL__ = kolona iz $ArtOps / Webshop, nikad korisnicki tekst).
# Preskacu se artikli koji vec imaju tu vrijednost. Vraca broj izmijenjenih.
# [UPDATE/INSERT] atribut Brend (kao INSERT - Brenda iz naziva artikla.sql): postojece vrijednosti se mijenjaju,
# artiklima bez atributa se dodaje red; prazna vrijednost brise vrijednost (atribut ostaje prazan). -1 = nema atributa Brend.
# 3.45.0: acType = 1 i kod izmjene i kod dodavanja (bez toga se brend ne vidi u Pantheonu i na webshopu).
$sqlOpArtBrand = Get-CerText 'sql\OpArtBrand.sql'

# [READ] vrijednosti za padajuci meni izmjene (3.49.0): brend, proizvodjac, primarni dobavljac
$sqlOpArtListVals = Get-CerText 'sql\OpArtListVals.sql'
# [UPDATE] Proizvodjac (acFieldSA) i Primarni dobavljac (acSupplier) oznacenim artiklima (3.49.0)
$sqlOpArtSetText = Get-CerText 'sql\OpArtSetText.sql'
$sqlOpArtSetSupplier = Get-CerText 'sql\OpArtSetSupplier.sql'

$sqlOpArtSet = Get-CerText 'sql\OpArtSet.sql'

# [UPDATE/INSERT] atribut Outlet (kao UPDATE - Outlet.sql i INSERT - Dodavanje atributa artiklima.sql):
# postojece vrijednosti se mijenjaju; za 'DA' se artiklima bez atributa dodaje red (acType = 1). -1 = nema atributa Outlet.
$sqlOpArtOutlet = Get-CerText 'sql\OpArtOutlet.sql'

# [READ] Racuni: jedan red po dokumentu. Brojevi se traze i po acKey (bez crtica) i po acKeyView (sa crticama).
# Grupe vrsta (veleprodaja / maloprodaja) su iz upita READ - Neuneseni nosioci troska.
$sqlOpDocFind = Get-CerText 'sql\OpDocFind.sql'

# [READ] jedan racun (prozor dokumenta): zaglavlje i stavke
$sqlOpDocOne = Get-CerText 'sql\OpDocOne.sql'

# [UPDATE] nosilac troska na stavkama oznacenih racuna (kao UPDATE - Nosioca troska.sql), po zelji samo prazne stavke.
# -1 = nosilac troska ne postoji u tHE_CostDrv.
$sqlOpDocSetCd = Get-CerText 'sql\OpDocSetCd.sql'

# [UPDATE] kupac (acReceiver) na oznacenim racunima. -1 = kupac ne postoji u tHE_SetSubj.
$sqlOpDocSetBuyer = Get-CerText 'sql\OpDocSetBuyer.sql'

# [READ] Narudzbe: jedan red po narudzbi
$sqlOpOrdFind = Get-CerText 'sql\OpOrdFind.sql'

# [READ] jedna narudzbenica (prozor dokumenta): zaglavlje i stavke
$sqlOpOrdOne = Get-CerText 'sql\OpOrdOne.sql'

# [UPDATE] nosilac troska na oznacenim stavkama jednog racuna / narudzbenice (@ids = anQId stavki). -1 = nema tog nosioca.
$sqlOpDocItemSetCd = Get-CerText 'sql\OpDocItemSetCd.sql'
$sqlOpOrdItemSetCd = Get-CerText 'sql\OpOrdItemSetCd.sql'

# [UPDATE] kupac (acReceiver) na oznacenim narudzbama, po zelji i primalac (acConsignee). -1 = kupac ne postoji.
$sqlOpOrdSetBuyer = Get-CerText 'sql\OpOrdSetBuyer.sql'

# [READ] izbor kupca (tHE_SetSubj) i nosioca troska (tHE_CostDrv): najvise 300 redova
$sqlPickSubj = Get-CerText 'sql\PickSubj.sql'
$sqlPickCostDrv = Get-CerText 'sql\PickCostDrv.sql'
