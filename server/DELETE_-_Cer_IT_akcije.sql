-- * [DELETE] - Cer IT: brisanje tabela dokumenata akcija (uvoz, uklanjanje i vraćanje akcijskih popusta)
-- ! BRIŠE SVE DOKUMENTE AKCIJA IZ CER IT-a - poslije toga se ti uvozi i uklanjanja više ne mogu vratiti.
-- ! Cijene u Pantheonu (tHE_SetItemPriceForWrh) se NE mijenjaju; nivelacije iz Pantheona ostaju.

-- * [READ] Šta će biti obrisano
SELECT 'dbo._CerIT_Akcije' AS Tabela, COUNT(*) AS Zapisa FROM dbo._CerIT_Akcije
UNION ALL
SELECT 'dbo._CerIT_AkcijeStavke', COUNT(*) FROM dbo._CerIT_AkcijeStavke;
GO

-- * [DELETE] Brisanje tabela (prvo stavke)
IF OBJECT_ID('dbo._CerIT_AkcijeStavke', 'U') IS NOT NULL DROP TABLE dbo._CerIT_AkcijeStavke;
IF OBJECT_ID('dbo._CerIT_Akcije', 'U') IS NOT NULL DROP TABLE dbo._CerIT_Akcije;
