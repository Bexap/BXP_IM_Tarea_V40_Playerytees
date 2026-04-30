SELECT T0."CompnyName", 
       T0."TaxIdNum", 
       --CAST(T1."GlblLocNum" AS varchar) AS "U_BXP_GLN1", 
       '7504000107903' AS "U_BXP_GLN1", 
       CAST(oc."OwnerIdNum" AS varchar) AS "GLN", 
       T1."Street", 
       IFNULL(T1."StreetNo", '') AS "StreetNo", 
       T1."Block", 
       T1."County", 
       T1."ZipCode", 
       T0."State" AS "estado", 
       T3."Name" AS "pais" 

FROM OADM T0 INNER JOIN ADM1 T1 ON T0."Code" = T1."Code" 
             INNER JOIN OCRY T3 ON T3."Code" = T0."Country", CRD1 CR 
             INNER JOIN OCRD OC ON CR."CardCode" = OC."CardCode" AND CR."Address" = OC."ShipToDef" 
             INNER JOIN OINV OI ON OC."CardCode" = OI."CardCode" AND CR."AdresType" = 'S' AND OI."DocEntry" = @1; 