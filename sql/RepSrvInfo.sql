SET NOCOUNT ON;
-- Stanje slanja mejlova na serveru (Cer IT 3.30.0): tabela zahtjeva i njene kolone, verzija Posalji-Izvjestaje.ps1.
-- Stanje: 0 = nema tabele zahtjeva, 2 = nema kolone za prilog, 3 = nema kolona za CC / BCC, 1 = sve postoji.
-- Verziju upisuje skripta kad je job pokrene; ZadnjiKrug = kad je skripta zadnji put zavrsila krug (3.30.1).
DECLARE @v nvarchar(50);
DECLARE @k datetime;
SET @v = NULL;
SET @k = NULL;
IF COL_LENGTH('dbo._Izvjestaji_Postavke', 'acVerzijaSkripte') IS NOT NULL
    EXEC sp_executesql
        N'SELECT TOP 1 @v = ISNULL(acVerzijaSkripte, N''''), @k = adZadnjiKrug FROM dbo._Izvjestaji_Postavke ORDER BY anId;',
        N'@v nvarchar(50) OUTPUT, @k datetime OUTPUT',
        @v = @v OUTPUT,
        @k = @k OUTPUT;

SELECT
    CASE
        WHEN OBJECT_ID('dbo._Izvjestaji_Zahtjevi', 'U') IS NULL THEN 0
        WHEN COL_LENGTH('dbo._Izvjestaji_Zahtjevi', 'acPrilog') IS NULL THEN 2
        WHEN COL_LENGTH('dbo._Izvjestaji_Zahtjevi', 'acCc') IS NULL THEN 3
        ELSE 1
    END AS Stanje,
    @v AS Verzija,
    @k AS ZadnjiKrug;
