SELECT IFNULL(T3."U_GLNS", T2."U_GLN") AS "U_BXP_GLNCOMER", left(IFNULL(T3."StreetS", T2."Street"), 35) "Street", 
       IFNULL(T3."BlockS", T2."Block") "Block", IFNULL(T3."CountyS", T2."County") "County", IFNULL(T3."StateS", T2."State") "State", 
       IFNULL(T3."CountryS", T2."Country") "Country", IFNULL(T3."ZipCodeS", T2."ZipCode") "ZipCode", 
       T0."GroupNum", T0."DocCur", left(T0."ShipToCode", 35) AS "ADDRESS" 
FROM OINV T0 INNER JOIN OCRD T1 ON T0."CardCode" = T1."CardCode" 
             LEFT JOIN CRD1 T2 ON T2."CardCode" = T0."CardCode" AND T2."Address" = T0."ShipToCode" 
                                                                 AND T2."AdresType" = 'S' 
             LEFT JOIN INV12 T3 ON T0."DocEntry" = T3."DocEntry"
WHERE T0."DocEntry" = @1; 