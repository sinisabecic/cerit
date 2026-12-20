-- * [DELETE] - Cer IT: brisanje kanala za ažuriranje
-- ! Briše sve objavljene verzije. Instalirane aplikacije rade i dalje, ali više ne dobijaju nove verzije
-- ! dok se ponovo ne pokrene SETUP_-_Cer_IT_azuriranje.sql i ne objavi verzija.

-- * [READ] Šta će biti obrisano
SELECT acVerzija AS Verzija, adDatum AS Objavljena, acObjavio AS Objavio FROM dbo._CerIT_Verzije ORDER BY anVerzijaBroj DESC;
GO

-- * [DELETE] Brisanje tabele
IF OBJECT_ID('dbo._CerIT_Verzije', 'U') IS NOT NULL DROP TABLE dbo._CerIT_Verzije;
