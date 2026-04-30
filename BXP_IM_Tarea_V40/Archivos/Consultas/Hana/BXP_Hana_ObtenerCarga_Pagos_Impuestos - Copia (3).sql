SELECT 'T' AS "TipoImpuesto", 
/*CASE WHEN ENC_PG."DocCurr" IN('MXN', 'MXP') THEN CASE WHEN ENC."DocCur" IN('MXN', 'MXP') THEN DET_PG."SumApplied" - DET_PG."vatApplied" + DET_PG."WtInvCatS" ELSE (DET_PG."AppliedFC" - DET_PG."vatAppldFC" + DET_PG."WtInvCatSF") / ROUND((1 / DET_PG."DocRate"),10) END ELSE CASE WHEN ENC."DocCur" = ENC_PG."DocCurr" THEN CASE WHEN ENC_PG."DiffCurr" = 'Y' THEN TRS."BaseSumFrg" / ROUND((1 / DET_PG."DocRate"),10) ELSE (DET_PG."AppliedFC" - DET_PG."vatAppldFC" + DET_PG."WtInvCatSF") END ELSE (DET_PG."SumApplied" - DET_PG."vatApplied" + DET_PG."WtInvCatS") / ROUND((ENC_PG."DocRate"),10) END END AS "Base", */
/*CASE WHEN ENC_PG."DocCurr" IN('MXN', 'MXP') THEN CASE WHEN ENC."DocCur" IN('MXN', 'MXP') THEN IMP_PG."BaseSum" ELSE IMP_PG."BaseSumFrg" / ROUND((1 / DET_PG."DocRate"),10) END ELSE CASE WHEN ENC."DocCur" = ENC_PG."DocCurr" THEN CASE WHEN ENC_PG."DiffCurr" = 'Y' THEN IMP_PG."BaseSumFrg" / ROUND((1 / DET_PG."DocRate"),10) ELSE IMP_PG."BaseSumFrg" END ELSE IMP_PG."BaseSum" / ROUND((ENC_PG."DocRate"),10) END END AS "Base", */
/*CASE WHEN ENC_PG."DocCurr" IN('MXN', 'MXP') THEN CASE WHEN ENC."DocCur" IN('MXN', 'MXP') THEN DET_PG."SumApplied" - DET_PG."vatApplied" + DET_PG."WtInvCatS" ELSE (DET_PG."AppliedFC" - DET_PG."vatAppldFC" + DET_PG."WtInvCatSF") / ROUND((1 / DET_PG."DocRate"),10) END ELSE CASE WHEN ENC."DocCur" = ENC_PG."DocCurr" THEN CASE WHEN ENC_PG."DiffCurr" = 'Y' THEN (DET_PG."AppliedFC" - DET_PG."vatAppldFC" + DET_PG."WtInvCatSF") / ROUND((1 / DET_PG."DocRate"),10) ELSE (DET_PG."AppliedFC" - DET_PG."vatAppldFC" + DET_PG."WtInvCatSF") END ELSE (DET_PG."SumApplied" - DET_PG."vatApplied" + DET_PG."WtInvCatS") / ROUND((ENC_PG."DocRate"),10) END END AS "Base", */
/*IFNULL(EIM."U_BXP_INM_CIMP", '') AS "CodImpuesto", */

(CASE WHEN ENC_PG."DocCurr" IN('MXN', 'MXP') THEN TRS."BaseSum" 
		 WHEN ENC_PG."DocCurr" = 'USD' THEN TRS."BaseSumSys" 
		 ELSE TRS."BaseSumFrg" 
	END * (TRS."TaxRate"/100)) / CAST(AIM."U_BXP_TASACUOTA" AS float) AS "Base",

IFNULL(AIM."U_BXP_INM_CIMP",IFNULL(EIM."U_BXP_INM_CIMP", '')) AS "CodImpuesto", 

IFNULL((SELECT AUX."U_BXP_CFDI_DESC" FROM "@BXP_CFDI_CAT_IMPSTO" AUX WHERE AUX."U_BXP_CFDI_CIMP" = EIM."U_BXP_INM_CIMP"), '') AS "DesImpuesto", 
CASE WHEN EIM."U_B1SYS_FactorType" = 'T' THEN 'Tasa' 
	 WHEN EIM."U_B1SYS_FactorType" = 'C' THEN 'Cuota' 
     WHEN EIM."U_B1SYS_FactorType" = 'E' THEN 'Exento' 
	 ELSE '' 
END AS "TipoFactor", 
AIM."U_BXP_TASACUOTA" AS "TasaCuota", 
/*CASE WHEN ENC_PG."DocCurr" IN('MXN', 'MXP') THEN CASE WHEN ENC."DocCur" IN('MXN', 'MXP') THEN IMP_PG."TaxSum" ELSE IMP_PG."TaxSumFrgn" / ROUND((1 / DET_PG."DocRate"),10) END ELSE CASE WHEN ENC."DocCur" = ENC_PG."DocCurr" THEN CASE WHEN ENC_PG."DiffCurr" = 'Y' THEN IMP_PG."TaxSumFrgn" / ROUND((1 / DET_PG."DocRate"),10) ELSE IMP_PG."TaxSumFrgn" END ELSE IMP_PG."TaxSum" / ROUND((ENC_PG."DocRate"),10) END END AS "Importe" */
CASE WHEN ENC_PG."DocCurr" IN('MXN', 'MXP') THEN TRS."BaseSum" 
		 WHEN ENC_PG."DocCurr" = 'USD' THEN TRS."BaseSumSys" 
		 ELSE TRS."BaseSumFrg" 
	END * (TRS."TaxRate"/100) AS "Importe"
/*CASE WHEN ENC_PG."DocCurr" IN('MXN', 'MXP') THEN CASE WHEN ENC."DocCur" IN('MXN', 'MXP') THEN DET_PG."SumApplied" - DET_PG."vatApplied" + DET_PG."WtInvCatS" ELSE (DET_PG."AppliedFC" - DET_PG."vatAppldFC" + DET_PG."WtInvCatSF") / ROUND((1 / DET_PG."DocRate"),10) END ELSE CASE WHEN ENC."DocCur" = ENC_PG."DocCurr" THEN CASE WHEN ENC_PG."DiffCurr" = 'Y' THEN TRS."BaseSumFrg" / ROUND((1 / DET_PG."DocRate"),10) ELSE (DET_PG."AppliedFC" - DET_PG."vatAppldFC" + DET_PG."WtInvCatSF") END ELSE (DET_PG."SumApplied" - DET_PG."vatApplied" + DET_PG."WtInvCatS") / ROUND((ENC_PG."DocRate"),10) END END * (TRS."TaxRate"/100) AS "Importe" */
FROM "O@TO" ENC_PG 
INNER JOIN "@TO2" DET_PG ON (ENC_PG."DocEntry" = DET_PG."DocNum") 
INNER JOIN "@TO7" IMP_PG ON (ENC_PG."DocEntry" = IMP_PG."DocNum" AND DET_PG."InvoiceId" = IMP_PG."InvoiceSeq") 
INNER JOIN "OINV" ENC ON (DET_PG."DocEntry" = ENC."DocEntry") 
INNER JOIN "INV4" AS TRS ON (ENC."DocEntry" = TRS."DocEntry" AND TRS."LineNum" = IMP_PG."Inv4Seq")
INNER JOIN "OSTC" AS EIM ON (TRS."StcCode" = EIM."Code") 
INNER JOIN (SELECT T0."Code", T0."U_BXP_INM_CIMP", T0."U_BXP_TASACUOTA" FROM "OSTA" T0 WHERE NOT T0."U_BXP_INM_CIMP" IS NULL GROUP BY T0."Code", T0."U_BXP_INM_CIMP", T0."U_BXP_TASACUOTA") AS AIM ON (TRS."StaCode" = AIM."Code") 
WHERE ENC_PG."DocEntry" = @1 
/*GROUP BY EIM."U_BXP_INM_CIMP", EIM."U_B1SYS_FactorType", TRS."TaxRate", DET_PG."AppliedFC", DET_PG."vatAppldFC", DET_PG."SumApplied", DET_PG."vatApplied", ENC_PG."DocCurr", DET_PG."WtInvCatS", DET_PG."WtInvCatSF", DET_PG."InvoiceId", ENC_PG."DiffCurr", ENC_PG."DocRate"
, ENC."DocCur", DET_PG."DocRate"*/
/*GROUP BY EIM."U_BXP_INM_CIMP", EIM."U_B1SYS_FactorType", TRS."TaxRate", DET_PG."AppliedFC", DET_PG."vatAppldFC", DET_PG."SumApplied", DET_PG."vatApplied", ENC_PG."DocCurr", DET_PG."WtInvCatS", DET_PG."WtInvCatSF", DET_PG."InvoiceId", ENC_PG."DiffCurr", ENC_PG."DocRate"
, ENC."DocCur", DET_PG."DocRate", TRS."TaxSumFrgn", TRS."BaseSumFrg"*/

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

