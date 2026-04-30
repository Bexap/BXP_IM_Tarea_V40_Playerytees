/*Ubicacion destino*/

SELECT 'Destino' "TipoUbicacion", NULL "U_CPFechaHoraLlegada", T2."CardName", T2."LicTradNum", NULL "U_CPDistanciaRecorridaD", T0."Address", T3."Street", CASE WHEN T3."Country" = 'MX' THEN 'MEX' ELSE T3."Country" END "Country", T3."ZipCode", T3."State", IFNULL(T3."U_BXP_CPMunicipio", T3."County") "U_CPMunicipio", IFNULL(T3."U_BXP_CPLocalidad", T3."City") "U_CPLocalidad", IFNULL(T3."U_BXP_CPColonia", T3."Block") "U_CPColonia", T3."StreetNo"
FROM OINV T0 INNER JOIN INV1 T1 ON T0."DocEntry" = T1."DocEntry"
                       INNER JOIN OCRD T2 ON T0."CardCode" = T2."CardCode"
                       INNER JOIN CRD1 T3 ON T0."CardCode" = T3."CardCode" AND T0."ShipToCode" = T3."Address" AND T3."AdresType" = 'S'
WHERE T0."DocEntry" = @1;