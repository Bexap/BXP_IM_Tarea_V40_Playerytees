SELECT PRT."DocEntry" AS "Codigo", PRT."LineId" AS "Linea", PRT."U_BXP_INM_LNCN" AS "LineaConcepto", 
IFNULL(PRT."U_BXP_INM_CPOS", '') AS "ClaveProdServ", IFNULL(PRT."U_BXP_INM_NART", '') AS "NoIdentificacion", 
IFNULL(PRT."U_BXP_INM_CANT", 0) AS "Cantidad", IFNULL(PRT."U_BXP_INM_CUND", '') AS "CodUnidad", 
IFNULL(PRT."U_BXP_INM_DUND", '') AS "DesUnidad", IFNULL(PRT."U_BXP_INM_DESC", '') AS "Descripcion", 
IFNULL(PRT."U_BXP_INM_VALU", 0) AS "ValorUnitario", IFNULL(PRT."U_BXP_INM_IMPT", 0) AS "Importe",
IFNULL(PRT."U_BXP_INM_ITCO", '') AS "ItemCode"
FROM "@BXP_INM_CFDI_PARTE" PRT 
WHERE PRT."DocEntry" = @1 AND PRT."U_BXP_INM_LNCN" = @2; 
