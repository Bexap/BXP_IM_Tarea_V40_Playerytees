SELECT "DocEntry" AS "Codigo", "LineId" AS "Linea", "U_BXP_INM_LNCN" AS "LineaConcepto", IFNULL("U_BXP_INM_NART", '') AS "NoIdentificacion", 
IFNULL("U_BXP_INM_TIMP", '') AS "TipoImpuesto", "U_BXP_INM_BASE" AS "Base", IFNULL("U_BXP_INM_CIMP", '') AS "Impuesto", 
IFNULL("U_BXP_INM_DIMP", '') AS "ImpuestoDes", IFNULL("U_BXP_INM_TFAC", '') AS "TipoFactor", IFNULL("U_BXP_INM_TSCT", 0) AS "TasaOCuota", 
"U_BXP_INM_IMPT" AS "Importe" 
FROM "@BXP_INM_CFDI_IMPSTS" 
WHERE "DocEntry" = @1 AND U_BXP_INM_LNCN = @2 /*AND "U_BXP_INM_TSCT" > 0*/
ORDER BY "U_BXP_INM_TIMP" DESC, "LineId"; 