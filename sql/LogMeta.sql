SET NOCOUNT ON;
-- Cer IT 3.55.0: Operacije - Logovi. Opis tabela logova i istorije (_Undo) prije pretrage: da li postoje, velicina,
-- vodece kolone indeksa (da li se istorija moze citati po kljucu ili po vremenu bez citanja cijele tabele) i kolone.
-- Samo citanje sistemskog kataloga (bez podataka); rezultat se pamti dok je Cer IT otvoren (po serveru / bazi).
DECLARE @t TABLE (n sysname PRIMARY KEY);
INSERT INTO @t (n) VALUES
    (N'tPA_SysLog'), (N'tPA_sysLogEvents'), (N'tPA_ReportLog'), (N'tPA_Reports'), (N'tPA_SetDocType'), (N'tPA_SetAuthoFunc'), (N'tPA_UserGroup'),
    (N'tHE_Move'), (N'tHE_MoveItem'), (N'tHE_Order'), (N'tHE_OrderItem'), (N'tHE_SetItem'), (N'tHE_SetSubj'), (N'tHE_SetSubjContact'),
    (N'tHE_SetItemPriceForWrh'), (N'tHE_CashReg'), (N'tHE_CashRegItem'), (N'tHE_AcctTrans'), (N'tPA_UserAutho'),
    (N'tPA_PrimaryKeyStringDeletes'), (N'tPA_PrimaryKeyStringIntDeletes'),
    (N'tHE_Move_UNDO'), (N'tHE_MoveItem_Undo'), (N'tHE_MoveCash_Undo'), (N'tHE_MoveInstPay_Undo'), (N'tHE_SetSubj_Undo'),
    (N'tHE_SetSubjContact_Undo'), (N'tPA_UserAutho_Undo'), (N'tPA_SetAuthoFunc_Undo'), (N'tPA_UserGroupProfile_Undo'),
    (N'tPA_SetDocType_Undo'), (N'tPA_SysParam_Undo'), (N'tPA_SysParamSys_Undo'), (N'tHE_SetParam_Undo'), (N'tDE_SetParam_Undo'),
    (N'tHE_CashReg_Undo'), (N'tHE_CashRegItem_Undo'), (N'tPA_UserGroupProfile'), (N'tPA_SysParam'), (N'tPA_SysParamSys'), (N'tHE_SetParam'), (N'tDE_SetParam');

-- 0: tabele (Ime = stvarni naziv u bazi), broj redova i stranica (8 KB) - za odluku da li se mala istorija cita po periodu
SELECT t.n AS Tabela, o.name AS Ime, CASE WHEN o.object_id IS NULL THEN 0 ELSE 1 END AS Postoji,
       ISNULL((SELECT SUM(p.rows) FROM sys.partitions p WHERE p.object_id = o.object_id AND p.index_id IN (0, 1)), 0) AS Redova,
       ISNULL((SELECT SUM(a.total_pages) FROM sys.partitions p
               INNER JOIN sys.allocation_units a ON a.container_id = p.partition_id
               WHERE p.object_id = o.object_id AND p.index_id IN (0, 1)), 0) AS Stranica
FROM @t t
LEFT JOIN sys.tables o ON o.name = t.n AND o.schema_id = SCHEMA_ID(N'dbo')
ORDER BY t.n;

-- 1: kolone kljuca indeksa (prve tri), bez filtriranih i iskljucenih indeksa
SELECT o.name AS Tabela, i.name AS Indeks, ic.key_ordinal AS Red, c.name AS Kolona
FROM sys.tables o
INNER JOIN @t t ON t.n = o.name
INNER JOIN sys.indexes i ON i.object_id = o.object_id AND i.type IN (1, 2) AND i.is_disabled = 0 AND i.is_hypothetical = 0 AND i.has_filter = 0
INNER JOIN sys.index_columns ic ON ic.object_id = i.object_id AND ic.index_id = i.index_id AND ic.key_ordinal BETWEEN 1 AND 3
INNER JOIN sys.columns c ON c.object_id = ic.object_id AND c.column_id = ic.column_id
WHERE o.schema_id = SCHEMA_ID(N'dbo')
ORDER BY o.name, i.name, ic.key_ordinal;

-- 2: kolone (provjera prije upita: dio pretrage za kolonu koje nema se preskace, ne obara cijelu pretragu)
SELECT o.name AS Tabela, c.name AS Kolona, ty.name AS Tip
FROM sys.tables o
INNER JOIN @t t ON t.n = o.name
INNER JOIN sys.columns c ON c.object_id = o.object_id
INNER JOIN sys.types ty ON ty.user_type_id = c.user_type_id
WHERE o.schema_id = SCHEMA_ID(N'dbo')
ORDER BY o.name, c.column_id;

-- 3: vrijeme servera i nasa firma (dokumenti: ko je kupac / dobavljac)
SELECT GETDATE() AS Sada, ISNULL((SELECT TOP (1) LTRIM(RTRIM(p.acOurCompany)) FROM dbo.tPA_SysParam p WITH (NOLOCK)), N'') AS Firma;
