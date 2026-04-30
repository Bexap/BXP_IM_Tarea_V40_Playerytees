SELECT OADM."TaxIdNum" AS "EDIID", 
       T0."DocNum" AS "ifolio", 
       /*REPLACE(SUBSTRING(CAST(T0."DocDate" AS varchar(10)),3,300),'-','') || ':' || CAST(T0."DocTime" AS varchar(4))AS "FechaCortaDocto", */
       REPLACE(SUBSTRING(CAST(T0."DocDate" AS varchar(10)),3,300),'-','') || ':' AS "FechaCortaDocto",
       CAST(T0."DocTime" AS varchar(4))AS "HoraCortaDocto",
       REPLACE(CAST(T0."DocDate" AS varchar(10)),'-','') || CAST(T0."DocTime" AS varchar(4)) AS "FechaLargaDocto", 
       T0."DocTotal" AS "MontoLetra", 
       T0."NumAtCard" AS "NumAtCard", 
       CAST(T0."DocDate" AS varchar(10)) AS "FechaEntrega", 
       T1."SeriesName" AS "serie", 
       NULL AS "NoAprob", 
       'ON' AS "OrType" 
FROM OINV T0 LEFT OUTER JOIN NNM1 T1 ON T0."Series" = T1."Series" LEFT OUTER JOIN OCRD T2 ON T0."CardCode" = T2."CardCode", OADM 
WHERE T0."DocEntry" = @1; 
