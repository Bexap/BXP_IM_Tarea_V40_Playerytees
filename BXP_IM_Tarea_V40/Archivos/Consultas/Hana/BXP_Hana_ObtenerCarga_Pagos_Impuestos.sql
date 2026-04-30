SELECT T0."TipoImpuesto", SUM(T0."Base") "Base", T0."CodImpuesto", '' "DesImpuesto", T0."TipoFactor", T0."TasaCuota", SUM(T0."Importe") "Importe"

FROM (


SELECT 'T' AS "TipoImpuesto", 


ROUND(SUM((CASE WHEN ENC_PG."DocCurr" IN('MXN', 'MXP') THEN TRS."BaseSum" 
		 WHEN ENC_PG."DocCurr" = 'USD' THEN TRS."BaseSumSys" 
		 ELSE TRS."BaseSumFrg" 
	END * (TRS."TaxRate"/100)) / CAST(AIM."U_BXP_TASACUOTA" AS float)) * ((MAX(CASE WHEN ENC_PG."DocCurr" IN('MXN', 'MXP') THEN DET_PG."SumApplied" ELSE DET_PG."AppliedFC" END) * 100 / MAX(CASE WHEN ENC_PG."DocCurr" IN('MXN', 'MXP') THEN ENC."DocTotal" ELSE ENC."DocTotalFC" END)) / 100),2) AS "Base",

IFNULL(AIM."U_BXP_INM_CIMP",IFNULL(EIM."U_BXP_INM_CIMP", '')) AS "CodImpuesto", 

IFNULL((SELECT AUX."U_BXP_CFDI_DESC" FROM "@BXP_CFDI_CAT_IMPSTO" AUX WHERE AUX."U_BXP_CFDI_CIMP" = EIM."U_BXP_INM_CIMP"), '') AS "DesImpuesto", 
CASE WHEN EIM."U_B1SYS_FactorType" = 'T' THEN 'Tasa' 
	 WHEN EIM."U_B1SYS_FactorType" = 'C' THEN 'Cuota' 
     WHEN EIM."U_B1SYS_FactorType" = 'E' THEN 'Exento' 
	 ELSE '' 
END AS "TipoFactor", 
AIM."U_BXP_TASACUOTA" AS "TasaCuota", 

ROUND(SUM(	CASE WHEN ENC_PG."DocCurr" IN('MXN', 'MXP') THEN TRS."BaseSum" 
		 WHEN ENC_PG."DocCurr" = 'USD' THEN TRS."BaseSumSys" 
		 ELSE TRS."BaseSumFrg" 
	END * (TRS."TaxRate"/100)) * ((MAX(CASE WHEN ENC_PG."DocCurr" IN('MXN', 'MXP') THEN DET_PG."SumApplied" ELSE DET_PG."AppliedFC" END) * 100 / MAX(CASE WHEN ENC_PG."DocCurr" IN('MXN', 'MXP') THEN ENC."DocTotal" ELSE ENC."DocTotalFC" END)) / 100),2) AS "Importe"

FROM "ORCT" ENC_PG 
INNER JOIN "RCT2" DET_PG ON (ENC_PG."DocEntry" = DET_PG."DocNum") 
INNER JOIN "RCT7" IMP_PG ON (ENC_PG."DocEntry" = IMP_PG."DocNum" AND DET_PG."InvoiceId" = IMP_PG."InvoiceSeq") 
INNER JOIN "OINV" ENC ON (DET_PG."DocEntry" = ENC."DocEntry") 

INNER JOIN "INV4" AS TRS ON (ENC."DocEntry" = TRS."DocEntry" AND TRS."LineSeq" = IMP_PG."Inv4Seq") 
INNER JOIN "OSTC" AS EIM ON (TRS."StcCode" = EIM."Code") 
INNER JOIN (SELECT T0."Code", T0."U_BXP_INM_CIMP", T0."U_BXP_TASACUOTA" FROM "OSTA" T0 WHERE NOT T0."U_BXP_INM_CIMP" IS NULL GROUP BY T0."Code", T0."U_BXP_INM_CIMP", T0."U_BXP_TASACUOTA") AS AIM ON (TRS."StaCode" = AIM."Code") 
WHERE ENC_PG."DocEntry" = @1 
GROUP BY ENC."DocEntry", DET_PG."InvoiceId", EIM."U_BXP_INM_CIMP", EIM."U_B1SYS_FactorType", AIM."U_BXP_INM_CIMP", AIM."U_BXP_TASACUOTA"

) T0

GROUP BY T0."TipoImpuesto", T0."CodImpuesto", T0."TipoFactor", T0."TasaCuota"

UNION ALL

SELECT 'R' AS "TipoImpuesto", 
/*SUM(CASE WHEN ENC_PG."DocCurr" IN('MXN', 'MXP') THEN (1 * ((SUM((ENC."DocTotal" + IMP."WTAmnt") * 100 / ENC."DocTotal") - 100 ) * ENC_PG."TrsfrSum" / 100) / (IMP."Rate"/100))
		 ELSE (1 * ((SUM((ENC."DocTotal" + IMP."WTAmnt") * 100 / ENC."DocTotal") - 100 ) * ENC_PG."TrsfrSum" / 100) / (IMP."Rate"/100))
	END) AS "Base", */

CASE WHEN ENC_PG."DocCurr" IN('MXN', 'MXP') THEN  SUM(100 * DET_PG."SumApplied"/ (100 * ENC."DocTotal" / TRS."BaseSum"))
		 ELSE SUM(100 * DET_PG."SumApplied"/ (100 * ENC."DocTotal" / TRS."BaseSum"))
	END AS "Base", 

/*CASE WHEN ENC_PG."DocCurr" IN('MXN', 'MXP') THEN (1 * ((SUM((ENC."DocTotal" + IMP."WTAmnt") * 100 / ENC."DocTotal") - 100 ) * ENC_PG."TrsfrSum" / 100) / (IMP."Rate"/100))
		 ELSE (1 * ((SUM((ENC."DocTotal" + IMP."WTAmnt") * 100 / ENC."DocTotal") - 100 ) * ENC_PG."TrsfrSum" / 100) / (IMP."Rate"/100))
	END AS "Base", */

IFNULL(EIM."U_BXP_INM_CIMP", '') AS "CodImpuesto", 
IFNULL((SELECT AUX."U_BXP_CFDI_DESC" FROM "@BXP_CFDI_CAT_IMPSTO" AUX WHERE AUX."U_BXP_CFDI_CIMP" = EIM."U_BXP_INM_CIMP"), '') AS "DesImpuesto", 
CASE WHEN EIM."U_B1SYS_FactorType" = 'T' THEN 'Tasa' 
	 WHEN EIM."U_B1SYS_FactorType" = 'C' THEN 'Cuota' 
	 ELSE '' 
END AS "TipoFactor", 
(IMP."Rate"/100) AS "TasaCuota", 
/*SUM(CASE WHEN ENC_PG."DocCurr" IN('MXN', 'MXP') THEN IMP."WTAmnt" WHEN ENC_PG."DocCurr" = 'USD' THEN IMP."WTAmntSC" ELSE IMP."WTAmntFC" END) AS "Importe" */

CASE WHEN ENC_PG."DocCurr" IN('MXN', 'MXP') THEN SUM((100 * DET_PG."SumApplied"/ (100 * ENC."DocTotal" / TRS."BaseSum")) * (IMP."Rate"/100))
		 ELSE SUM((100 * DET_PG."SumApplied"/ (100 * ENC."DocTotal" / TRS."BaseSum")) * (IMP."Rate"/100))
	END AS "Importe" 

/*CASE WHEN ENC_PG."DocCurr" IN('MXN', 'MXP') THEN ((SUM((ENC."DocTotal" + IMP."WTAmnt") * 100 / ENC."DocTotal") - 100 ) * ENC_PG."TrsfrSum" / 100) 
		 ELSE  ((SUM((ENC."DocTotal" + IMP."WTAmnt") * 100 / ENC."DocTotal") - 100 ) * ENC_PG."TrsfrSum" / 100) 
	END AS "Importe" */

FROM "O@TO" ENC_PG 
INNER JOIN "@TO2" DET_PG ON (ENC_PG."DocEntry" = DET_PG."DocNum") 
INNER JOIN "OINV" ENC ON (DET_PG."DocEntry" = ENC."DocEntry") 
INNER JOIN "INV1" AS DET ON (ENC."DocEntry" = DET."DocEntry") 
INNER JOIN "INV4" AS TRS ON (ENC."DocEntry" = TRS."DocEntry" AND DET."LineNum" = TRS."LineNum") 
INNER JOIN "INV5" AS IMP ON (ENC."DocEntry" = IMP."AbsEntry") 
INNER JOIN "OSTC" AS EIM ON (TRS."StcCode" = EIM."Code") 
INNER JOIN "OWHT" AS RIM ON (IMP."WTCode" = RIM."WTCode") 
WHERE ENC_PG."DocEntry" = @1 AND DET."TaxStatus" = 'Y' AND NOT EIM."U_B1SYS_FactorType" = 'E' AND DET."WtLiable" = 'Y'
GROUP BY EIM."U_BXP_INM_CIMP", EIM."U_B1SYS_FactorType", IMP."Rate", ENC_PG."DocCurr", ENC_PG."TrsfrSum", IMP."Rate", ENC_PG."TrsfrSumFC"; 

