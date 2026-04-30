SELECT IT."ItemCode" "Id", 
       T1."SubCatNum" "Codigo", 
	   (T1."Quantity"/IT."U_SI7_BTLCASE") "CantidadUnidadCompra",
       (IT."U_SI7_BTLCASE") * T1."Price" "CostoNetoUnidadCompra",
       CAST(T3."TasaCuota" AS float) * 100 "PorcentajeIVA", 
	   T3."Importe" "taxAmount", 
	   CAST(T2."TasaCuota" AS float) * 100 PorcentajeIEPS
FROM INV1 T1 LEFT JOIN OITM IT on T1."ItemCode" = IT."ItemCode"
             LEFT JOIN (SELECT ENC."DocEntry", DET."LineNum",
			                   IFNULL(AIM."U_BXP_INM_CIMP",IFNULL(EIM."U_BXP_INM_CIMP", '')) AS "CodImpuesto", 
							   AIM."U_BXP_TASACUOTA" AS "TasaCuota", 
							   CASE WHEN DET."Currency" IN('MXN', 'MXP') THEN TRS."BaseSum" 
		                            WHEN DET."Currency" = 'USD' THEN TRS."BaseSumSys" 
		                            ELSE TRS."BaseSumFrg" 
	                                END * (TRS."TaxRate"/100)   "Importe"
			 	        FROM "OINV" ENC 
	                         INNER JOIN "INV1" AS DET ON (ENC."DocEntry" = DET."DocEntry") 
	                         INNER JOIN "INV4" AS TRS ON (ENC."DocEntry" = TRS."DocEntry" AND DET."LineNum" = TRS."LineNum") 
	                         INNER JOIN "OSTC" AS EIM ON (TRS."StcCode" = EIM."Code") 
	                         INNER JOIN (SELECT T0."Code", T0."U_BXP_INM_CIMP", T0."U_BXP_TASACUOTA" FROM "OSTA" T0 WHERE NOT T0."U_BXP_INM_CIMP" IS NULL GROUP BY T0."Code", T0."U_BXP_INM_CIMP", T0."U_BXP_TASACUOTA") AS AIM ON (TRS."StaCode" = AIM."Code") 
	                    WHERE ENC."DocEntry" = @1 AND DET."TaxStatus" = 'Y') T2 ON T1."DocEntry" = T2."DocEntry" AND T2."CodImpuesto" = '003' AND T2."LineNum" = T1."LineNum"
             LEFT JOIN (SELECT ENC."DocEntry", DET."LineNum",
			                   IFNULL(AIM."U_BXP_INM_CIMP",IFNULL(EIM."U_BXP_INM_CIMP", '')) AS "CodImpuesto", 
							   AIM."U_BXP_TASACUOTA" AS "TasaCuota", 
							   CASE WHEN DET."Currency" IN('MXN', 'MXP') THEN TRS."BaseSum" 
		                            WHEN DET."Currency" = 'USD' THEN TRS."BaseSumSys" 
		                            ELSE TRS."BaseSumFrg" 
	                                END * (TRS."TaxRate"/100)   "Importe"
			 	        FROM "OINV" ENC 
	                         INNER JOIN "INV1" AS DET ON (ENC."DocEntry" = DET."DocEntry") 
	                         INNER JOIN "INV4" AS TRS ON (ENC."DocEntry" = TRS."DocEntry" AND DET."LineNum" = TRS."LineNum") 
	                         INNER JOIN "OSTC" AS EIM ON (TRS."StcCode" = EIM."Code") 
	                         INNER JOIN (SELECT T0."Code", T0."U_BXP_INM_CIMP", T0."U_BXP_TASACUOTA" FROM "OSTA" T0 WHERE NOT T0."U_BXP_INM_CIMP" IS NULL GROUP BY T0."Code", T0."U_BXP_INM_CIMP", T0."U_BXP_TASACUOTA") AS AIM ON (TRS."StaCode" = AIM."Code") 
	                    WHERE ENC."DocEntry" = @1 AND DET."TaxStatus" = 'Y') T3 ON T1."DocEntry" = T3."DocEntry" AND T3."CodImpuesto" = '002' AND T3."LineNum" = T1."LineNum"
WHERE T1."DocEntry" = @1; 
