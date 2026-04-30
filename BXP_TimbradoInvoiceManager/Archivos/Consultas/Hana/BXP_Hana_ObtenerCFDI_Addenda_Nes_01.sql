SELECT T0."NumAtCard", T1."GlblLocNum", T2."StreetS", T2."BlockS", T2."CityS", T2."CountyS", T2."StateS", T2."ZipCodeS"  
FROM OINV T0 INNER JOIN OCRD T1 ON T0."CardCode" = T1."CardCode"
             INNER JOIN INV12 T2 ON T0."DocEntry" = T2."DocEntry"
WHERE T0."DocEntry" = @1; 