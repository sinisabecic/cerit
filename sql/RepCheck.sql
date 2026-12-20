SELECT CASE WHEN OBJECT_ID('dbo._Izvjestaji_Pravila', 'U') IS NULL THEN 0
            WHEN COL_LENGTH('dbo._Izvjestaji_Pravila', 'acKolone') IS NULL OR COL_LENGTH('dbo._Izvjestaji_Pravila', 'anSamoWebshop') IS NULL
              OR COL_LENGTH('dbo._Izvjestaji_Pravila', 'acPrefiks') IS NULL OR COL_LENGTH('dbo._Izvjestaji_Pravila', 'acTip') IS NULL
              OR COL_LENGTH('dbo._Izvjestaji_Pravila', 'acParametri') IS NULL THEN 2
            ELSE 1 END AS Postoji;
