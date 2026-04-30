
SELECT T0."DocEntry" AS "DocEntryCFDI", T0."U_BXP_INM_PACT" AS "PAC", T0."U_BXP_INM_MODO" AS "ModoTimbrado", 
T0."U_BXP_INM_EDOC" AS "EstadoTimbrado", T0."U_BXP_INM_TDOR" AS "TipoDoc", T0."U_BXP_INM_DEOR" AS "DocEntryDoc", T0."U_BXP_INM_FOLD" AS "DocNumDoc" 
FROM "@BXP_INM_CFDI_HEADER"  T0 INNER JOIN OINV T1 ON  T1."U_BXP_INM_DETM" = T0."DocEntry" 
WHERE T0."U_BXP_INM_EDOC" = 'P' AND T0."U_BXP_INM_TDOR" = 'FD' AND T1."U_BXP_INM_TIMB" = 'Y' AND T1."CANCELED" = 'N'
                                AND T1."U_IDev" IN ('POV', 'POE', 'BOE', 'ECOM', 'POS') 


UNION ALL

SELECT T0."DocEntry" AS "DocEntryCFDI", T0."U_BXP_INM_PACT" AS "PAC", T0."U_BXP_INM_MODO" AS "ModoTimbrado", 
T0."U_BXP_INM_EDOC" AS "EstadoTimbrado", T0."U_BXP_INM_TDOR" AS "TipoDoc", T0."U_BXP_INM_DEOR" AS "DocEntryDoc", T0."U_BXP_INM_FOLD" AS "DocNumDoc" 
FROM "@BXP_INM_CFDI_HEADER"  T0 INNER JOIN ORIN T1 ON  T1."U_BXP_INM_DETM" = T0."DocEntry" 
WHERE T0."U_BXP_INM_EDOC" = 'P' AND T0."U_BXP_INM_TDOR" = 'NC' AND T1."CANCELED" = 'N'
                                AND T1."U_IDev" IN ('POV', 'POE', 'BOE', 'ECOM', 'POS') 

/*UNION ALL

SELECT T0."DocEntry" AS "DocEntryCFDI", T0."U_BXP_INM_PACT" AS "PAC", T0."U_BXP_INM_MODO" AS "ModoTimbrado", 
T0."U_BXP_INM_EDOC" AS "EstadoTimbrado", T0."U_BXP_INM_TDOR" AS "TipoDoc", T0."U_BXP_INM_DEOR" AS "DocEntryDoc", T0."U_BXP_INM_FOLD" AS "DocNumDoc" 
FROM "@BXP_INM_CFDI_HEADER"  T0 INNER JOIN ORCT T1 ON  T1."U_BXP_INM_DETM" = T0."DocEntry" 
WHERE T0."U_BXP_INM_EDOC" = 'P' AND T0."U_BXP_INM_TDOR" = 'PG' AND T1."U_BXP_INM_TIMB" = 'Y' */