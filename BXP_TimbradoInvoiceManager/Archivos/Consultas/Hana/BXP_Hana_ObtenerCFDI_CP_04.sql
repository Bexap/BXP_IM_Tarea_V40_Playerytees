/*Mercancia */

SELECT 

IFNULL(ART."U_BXP_CLVPRODSRV", DET."U_BXP_CLVPRODSRV") AS ClavePoS, 

DET."ItemCode" AS "NoIdentificacion", 
CASE WHEN ENC."DocType" = 'I' THEN DET."Quantity" ELSE 1 END AS "Cantidad", 


IFNULL(ART."U_BXP_CLVUND", DET."U_BXP_CLVUND") AS CodUnidad,

IFNULL(ART."BuyUnitMsr", '') AS "DesUnidad", 
CASE WHEN ENC."U_TIPO_DESCRIPCION" = '02' THEN DET."Dscription" ELSE CASE WHEN ART."FrgnName" IS NULL OR ART."FrgnName" = '' THEN IFNULL(DET."Dscription", '') ELSE ART."FrgnName" END END AS "Descripcion", 
ART."BWeight1" * DET."Quantity" "Weight1"
FROM "INV1" DET 
INNER JOIN "OINV" ENC ON (DET."DocEntry" = ENC."DocEntry") 
LEFT OUTER JOIN "ONCM" T0 ON DET."NCMCode" = T0."AbsEntry" 
LEFT OUTER JOIN "OITM" ART ON (DET."ItemCode" = ART."ItemCode") 
LEFT OUTER JOIN "OUOM" UAR ON (ART."UgpEntry" = UAR."UomEntry") 
LEFT OUTER JOIN "@BXP_INM_CONFIG" CON ON (CON."Code" = 'CON') 
WHERE ENC."DocEntry" = @1;