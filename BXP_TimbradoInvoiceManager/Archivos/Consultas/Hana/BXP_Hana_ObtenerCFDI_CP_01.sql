/*Ubicacion origen*/

SELECT 'Origen' "TipoUbicacion", T3."CompnyName", T3."TaxIdNum", NULL "U_CPFechaHoraSalida", T4."ZipCode", T2."Street", CASE WHEN T2."Country" = 'MX' THEN 'MEX' ELSE T2."Country" END "Country", T2."ZipCode", T2."State", IFNULL(T2."U_BXP_CPMunicipio", T2."County") "U_CPMunicipio", IFNULL(T2."U_BXP_CPLocalidad", T2."City") "U_CPLocalidad", IFNULL(T2."U_BXP_CPColonia", T2."Block") "U_CPColonia", T2."StreetNo"
FROM OINV T0 INNER JOIN INV1 T1 ON T0."DocEntry" = T1."DocEntry"
             INNER JOIN OWHS T2 ON T1."WhsCode" = T2."WhsCode",
         OADM T3, 
         ADM1 T4
WHERE T0."DocEntry" = @1;