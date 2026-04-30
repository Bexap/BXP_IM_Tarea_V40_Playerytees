SELECT "DocEntry" AS "Codigo", "LineId" AS "Linea", IFNULL("U_BXP_INM_CREL", '') AS "TipoRelacionCod", 
IFNULL("U_BXP_INM_DREL", '') AS "TipoRelacionDes", IFNULL("U_BXP_INM_UUID", '') AS "UUID", IFNULL("U_BXP_INM_TIDO", '') AS "TipoDocumento", 
IFNULL("U_BXP_INM_DEDO", '') AS "DocEntryDocumento" 
FROM "@BXP_INM_CFDI_RELCND" 
WHERE "DocEntry" = @1 AND NOT "U_BXP_INM_CREL" IS NULL AND NOT "U_BXP_INM_CREL" = ''
ORDER BY "U_BXP_INM_CREL", "LineId"; 