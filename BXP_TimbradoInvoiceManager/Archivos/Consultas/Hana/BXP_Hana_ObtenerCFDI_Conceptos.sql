SELECT "DocEntry" AS "Codigo", "U_BXP_INM_LNCN" AS "Linea", IFNULL("U_BXP_INM_CTIP", '') AS "TipoPoS", IFNULL("U_BXP_INM_CDVS", '') AS "DivisionPoS", 
IFNULL("U_BXP_INM_CGRP", '') AS "grupoPoS", IFNULL("U_BXP_INM_CCLS", '') AS "ClasePoS", IFNULL("U_BXP_INM_CPOS", 'ClaveProdServ') AS "ClaveProdServ", 
IFNULL("U_BXP_INM_NART", '') AS "NoIdentificacion", IFNULL("U_BXP_INM_CANT", 1) AS "Cantidad", IFNULL("U_BXP_INM_CUND", '') AS "ClaveUnidad", 
IFNULL("U_BXP_INM_DUND", '') AS "Unidad", IFNULL("U_BXP_INM_DESC", '') AS "Descripcion", IFNULL("U_BXP_INM_VALU", 0) AS "ValorUnitario", 
IFNULL("U_BXP_INM_IMPT", 0) AS "Importe", IFNULL("U_BXP_INM_IDES", 0) AS "Descuento", IFNULL("U_BXP_INM_OBJI", '') AS "ObjetoImp" 
FROM "@BXP_INM_CFDI_CONCPT" 
WHERE "DocEntry" = @1; 