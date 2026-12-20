-- Nosioci troska korisnika (@key = anUserID iz tHE_SetSubjContact). Nosilac troska je na STAVKAMA dokumenta (tHE_MoveItem.acCostDrv).
-- 1) sifra ili naziv nosioca = korisnicko ime, ime i prezime ili prezime i ime korisnika (velika / mala slova svejedno)
-- 2) ako takvog nema: nosioci na kojima je korisnik upisan kao odgovorna osoba (tHE_CostDrv.anClerk)
-- Rezultat: tabela @nt (sifre nosilaca) i @ntPo ('ime' / 'odgovorna' / '' = nije pronadjen).
DECLARE @kLogin nvarchar(256), @kIme0 nvarchar(256), @kIme1 nvarchar(600), @kIme2 nvarchar(600), @kIme nvarchar(600);
SELECT TOP 1
    @kLogin = UPPER(LTRIM(RTRIM(ISNULL(c.acUserId, N'')))),
    @kIme0  = UPPER(LTRIM(RTRIM(c.acName))),
    @kIme1  = UPPER(LTRIM(RTRIM(LTRIM(RTRIM(c.acName)) + N' ' + LTRIM(RTRIM(c.acSurname))))),
    @kIme2  = UPPER(LTRIM(RTRIM(LTRIM(RTRIM(c.acSurname)) + N' ' + LTRIM(RTRIM(c.acName))))),
    @kIme   = LTRIM(RTRIM(LTRIM(RTRIM(c.acName)) + N' ' + LTRIM(RTRIM(c.acSurname))))
FROM dbo.tHE_SetSubjContact c
WHERE c.anUserID = @key;
-- samo ime (bez prezimena) se ne uporedjuje - dva korisnika mogu imati isto ime; acName sa razmakom je vec puno ime
IF CHARINDEX(N' ', ISNULL(@kIme0, N'')) = 0 SET @kIme0 = NULL;
SET @kLogin = NULLIF(@kLogin, N''); SET @kIme1 = NULLIF(@kIme1, N''); SET @kIme2 = NULLIF(@kIme2, N'');

DECLARE @nt TABLE (c varchar(16) COLLATE DATABASE_DEFAULT PRIMARY KEY);
DECLARE @ntPo varchar(20) = 'ime';
INSERT INTO @nt (c)
SELECT cd.acCostDrv
FROM dbo.tHE_CostDrv cd
    CROSS APPLY (SELECT UPPER(LTRIM(RTRIM(cd.acCostDrv))) AS s, UPPER(LTRIM(RTRIM(ISNULL(cd.acName, '')))) AS n) x
WHERE x.s IN (@kLogin, @kIme0, @kIme1, @kIme2)
   OR x.n IN (@kLogin, @kIme0, @kIme1, @kIme2);
IF NOT EXISTS (SELECT 1 FROM @nt)
BEGIN
    INSERT INTO @nt (c) SELECT cd.acCostDrv FROM dbo.tHE_CostDrv cd WHERE cd.anClerk = @key;
    SET @ntPo = CASE WHEN EXISTS (SELECT 1 FROM @nt) THEN 'odgovorna' ELSE '' END;
END
