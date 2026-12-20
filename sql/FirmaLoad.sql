SET NOCOUNT ON;
DECLARE @own varchar(30) = (SELECT TOP 1 acOurCompany FROM dbo.tPA_SysParam);
SELECT @own AS Own, (SELECT COUNT(*) FROM dbo.tPA_SysParam) AS Redova,
       (SELECT TOP 1 CAST(acCompanyPrtTextA AS varchar(max)) FROM dbo.tPA_SysParam) AS TekstA,
       (SELECT TOP 1 CAST(acCompanyPrtTextB AS varchar(max)) FROM dbo.tPA_SysParam) AS TekstB,
       (SELECT TOP 1 acCompanyImage FROM dbo.tPA_SysParam) AS Logo,
       (SELECT TOP 1 acCustomLogoImage FROM dbo.tPA_SysParam) AS CustomLogo;
SELECT s.*, ISNULL(pc.acName, '') AS FirmaMjesto, ISNULL(uc.acSubject, '') AS FirmaIzmijenio
FROM dbo.tHE_SetSubj s
    LEFT JOIN dbo.tHE_SetPostCode pc ON pc.acPost = s.acPost
    OUTER APPLY (SELECT TOP 1 x.acSubject FROM dbo.tPA_User x WHERE x.anUserId = s.anUserChg) uc
WHERE s.acSubject = @own;
SELECT c.name AS Kolona, TYPE_NAME(c.system_type_id) AS Tip, c.max_length AS Duzina, c.precision AS Prec, c.scale AS Skala,
       c.is_nullable AS Nullable, c.is_identity AS Identitet, c.is_computed AS Izracunata, c.column_id AS Red,
       CAST(CASE WHEN EXISTS (SELECT 1 FROM sys.index_columns ic JOIN sys.indexes i ON i.object_id = ic.object_id AND i.index_id = ic.index_id
                              WHERE i.is_primary_key = 1 AND ic.object_id = c.object_id AND ic.column_id = c.column_id) THEN 1 ELSE 0 END AS bit) AS PK,
       ISNULL(fk.RefTab, '') AS RefTab, ISNULL(fk.RefCol, '') AS RefCol
FROM sys.columns c
    OUTER APPLY (SELECT TOP 1 OBJECT_NAME(f.referenced_object_id) AS RefTab, COL_NAME(f.referenced_object_id, f.referenced_column_id) AS RefCol
                 FROM sys.foreign_key_columns f WHERE f.parent_object_id = c.object_id AND f.parent_column_id = c.column_id) fk
WHERE c.object_id = OBJECT_ID('dbo.tHE_SetSubj')
ORDER BY c.column_id;
SELECT LTRIM(RTRIM(acPost)) AS V, ISNULL(acName, '') AS N FROM dbo.tHE_SetPostCode ORDER BY acPost;
SELECT LTRIM(RTRIM(acCountry)) AS V, ISNULL(acISOCode, '') AS N FROM dbo.tHE_SetCountry ORDER BY acCountry;
