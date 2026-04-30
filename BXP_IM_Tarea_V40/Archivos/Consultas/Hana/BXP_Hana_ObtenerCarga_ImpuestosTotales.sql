SELECT SUM(FNL2."Importe") "Importe"
FROM (
SELECT SUM(FNL."Importe") "Importe"
FROM (
	SELECT ENC."DocEntry" AS "Codigo", DET."LineNum" AS "LineaConcepto", DET."ItemCode" AS "NoIdentificacion", 'T' AS "TipoImpuesto", 
	(CASE WHEN DET."Currency" IN('MXN', 'MXP') THEN TRS."BaseSum" 
		 WHEN DET."Currency" = 'USD' THEN TRS."BaseSumSys" 
		 ELSE TRS."BaseSumFrg" 
	END * (TRS."TaxRate"/100)) / CAST(AIM."U_BXP_TASACUOTA" AS float) "Base", 
	IFNULL(AIM."U_BXP_INM_CIMP",IFNULL(EIM."U_BXP_INM_CIMP", '')) AS "CodImpuesto", 
	IFNULL((SELECT AUX."U_BXP_CFDI_DESC" FROM "@BXP_CFDI_CAT_IMPSTO" AUX WHERE AUX."U_BXP_CFDI_CIMP" = EIM."U_BXP_INM_CIMP"), '') AS "DesImpuesto", 
	CASE WHEN EIM."U_B1SYS_FactorType" = 'T' THEN 'Tasa' 
		 WHEN EIM."U_B1SYS_FactorType" = 'C' THEN 'Cuota' 
		 WHEN EIM."U_B1SYS_FactorType" = 'E' THEN 'Exento' 
		 ELSE '' 
	END AS "TipoFactor", 
	AIM."U_BXP_TASACUOTA" AS "TasaCuota", 
	ROUND(CASE WHEN DET."Currency" IN('MXN', 'MXP') THEN TRS."BaseSum" 
		 WHEN DET."Currency" = 'USD' THEN TRS."BaseSumSys" 
		 ELSE TRS."BaseSumFrg" 
	END * (TRS."TaxRate"/100),2)   "Importe"
	FROM "O@TO" ENC 
	INNER JOIN "@TO1" AS DET ON (ENC."DocEntry" = DET."DocEntry") 
	INNER JOIN "@TO4" AS TRS ON (ENC."DocEntry" = TRS."DocEntry" AND DET."LineNum" = TRS."LineNum") 
	INNER JOIN "OSTC" AS EIM ON (TRS."StcCode" = EIM."Code") 
	INNER JOIN (SELECT T0."Code", T0."U_BXP_INM_CIMP", T0."U_BXP_TASACUOTA" FROM "OSTA" T0 WHERE NOT T0."U_BXP_INM_CIMP" IS NULL GROUP BY T0."Code", T0."U_BXP_INM_CIMP", T0."U_BXP_TASACUOTA") AS AIM ON (TRS."StaCode" = AIM."Code") 
	WHERE ENC."DocEntry" = @1 AND DET."TaxStatus" = 'Y' 
	
	UNION ALL 
	
	SELECT ENC."DocEntry" AS "Codigo", DET."LineNum" AS "LineaConcepto", DET."ItemCode" AS "NoIdentificacion", 'R' AS "TipoImpuesto", 
	CASE WHEN IMP."BaseType" = 'N' THEN (CASE WHEN DET."Currency" IN('MXN', 'MXP') THEN TRS."BaseSum" WHEN DET."Currency" = 'USD' THEN TRS."BaseSumSys" ELSE TRS."BaseSumFrg" END)
		 ELSE (CASE WHEN DET."Currency" IN('MXN', 'MXP') THEN TRS."TaxSum" WHEN DET."Currency" = 'USD' THEN TRS."TaxSumSys" ELSE TRS."TaxSumFrgn" END) 
	END AS "Base", 
	IFNULL(EIM."U_BXP_INM_CIMP", '') AS "CodImpuesto", 
	IFNULL((SELECT AUX."U_BXP_CFDI_DESC" FROM "@BXP_CFDI_CAT_IMPSTO" AUX WHERE AUX."U_BXP_CFDI_CIMP" = EIM."U_BXP_INM_CIMP"), '') AS "DesImpuesto", 
	CASE WHEN EIM."U_B1SYS_FactorType" = 'T' THEN 'Tasa' 
		 WHEN EIM."U_B1SYS_FactorType" = 'C' THEN 'Cuota' 
		 ELSE '' 
	END AS "TipoFactor", 
	(IMP."Rate"/100) AS "TasaCuota", 
	CASE WHEN IMP."BaseType" = 'N' THEN (CASE WHEN DET."Currency" IN('MXN', 'MXP') THEN TRS."BaseSum" WHEN DET."Currency" = 'USD' THEN TRS."BaseSumSys" ELSE TRS."BaseSumFrg" END)
		 ELSE (CASE WHEN DET."Currency" IN('MXN', 'MXP') THEN TRS."TaxSum" WHEN DET."Currency" = 'USD' THEN TRS."TaxSumSys" ELSE TRS."TaxSumFrgn" END) 
	END * (IMP."Rate"/100) AS "Importe" 
	FROM "O@TO" ENC 
	INNER JOIN "@TO1" AS DET ON (ENC."DocEntry" = DET."DocEntry") 
	INNER JOIN "@TO4" AS TRS ON (ENC."DocEntry" = TRS."DocEntry" AND DET."LineNum" = TRS."LineNum") 
	INNER JOIN "@TO5" AS IMP ON (ENC."DocEntry" = IMP."AbsEntry") 
	INNER JOIN "OSTC" AS EIM ON (TRS."StcCode" = EIM."Code") 
	INNER JOIN "OWHT" AS RIM ON (IMP."WTCode" = RIM."WTCode") 
	WHERE ENC."DocEntry" = @1 AND DET."WtLiable" = 'Y') FNL 
/*ORDER BY FNL."LineaConcepto", FNL."TipoImpuesto"; */
GROUP BY FNL."CodImpuesto", FNL."TasaCuota"
) FNL2