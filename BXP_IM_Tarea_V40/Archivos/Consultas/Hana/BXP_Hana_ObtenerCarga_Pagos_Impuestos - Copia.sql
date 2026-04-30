SELECT 'T' AS "TipoImpuesto", 
/*CASE WHEN ENC_PG."DocCurr" IN('MXN', 'MXP') THEN CASE WHEN ENC."DocCur" IN('MXN', 'MXP') THEN DET_PG."SumApplied" - DET_PG."vatApplied" + DET_PG."WtInvCatS" ELSE (DET_PG."AppliedFC" - DET_PG."vatAppldFC" + DET_PG."WtInvCatSF") / ROUND((1 / DET_PG."DocRate"),10) END ELSE CASE WHEN ENC."DocCur" = ENC_PG."DocCurr" THEN CASE WHEN ENC_PG."DiffCurr" = 'Y' THEN TRS."BaseSumFrg" / ROUND((1 / DET_PG."DocRate"),10) ELSE (DET_PG."AppliedFC" - DET_PG."vatAppldFC" + DET_PG."WtInvCatSF") END ELSE (DET_PG."SumApplied" - DET_PG."vatApplied" + DET_PG."WtInvCatS") / ROUND((ENC_PG."DocRate"),10) END END AS "Base", */
CASE WHEN ENC_PG."DocCurr" IN('MXN', 'MXP') THEN CASE WHEN ENC."DocCur" IN('MXN', 'MXP') THEN DET_PG."SumApplied" - DET_PG."vatApplied" + DET_PG."WtInvCatS" ELSE (DET_PG."AppliedFC" - DET_PG."vatAppldFC" + DET_PG."WtInvCatSF") / ROUND((1 / DET_PG."DocRate"),10) END ELSE CASE WHEN ENC."DocCur" = ENC_PG."DocCurr" THEN CASE WHEN ENC_PG."DiffCurr" = 'Y' THEN (DET_PG."AppliedFC" - DET_PG."vatAppldFC" + DET_PG."WtInvCatSF") / ROUND((1 / DET_PG."DocRate"),10) ELSE (DET_PG."AppliedFC" - DET_PG."vatAppldFC" + DET_PG."WtInvCatSF") END ELSE (DET_PG."SumApplied" - DET_PG."vatApplied" + DET_PG."WtInvCatS") / ROUND((ENC_PG."DocRate"),10) END END AS "Base", 
IFNULL(EIM."U_BXP_INM_CIMP", '') AS "CodImpuesto", 
IFNULL((SELECT AUX."U_BXP_CFDI_DESC" FROM "@BXP_CFDI_CAT_IMPSTO" AUX WHERE AUX."U_BXP_CFDI_CIMP" = EIM."U_BXP_INM_CIMP"), '') AS "DesImpuesto", 
CASE WHEN EIM."U_B1SYS_FactorType" = 'T' THEN 'Tasa' 
	 WHEN EIM."U_B1SYS_FactorType" = 'C' THEN 'Cuota' 
	 ELSE '' 
END AS "TipoFactor", 
(TRS."TaxRate"/100) AS "TasaCuota", 
CASE WHEN ENC_PG."DocCurr" IN('MXN', 'MXP') THEN CASE WHEN ENC."DocCur" IN('MXN', 'MXP') THEN DET_PG."vatApplied" ELSE (DET_PG."vatAppldFC") / ROUND((1 / DET_PG."DocRate"),10) END ELSE CASE WHEN ENC."DocCur" = ENC_PG."DocCurr" THEN CASE WHEN ENC_PG."DiffCurr" = 'Y' THEN (DET_PG."vatAppldFC") / ROUND((1 / DET_PG."DocRate"),10) ELSE (DET_PG."vatAppldFC") END ELSE DET_PG."vatApplied" / ROUND((ENC_PG."DocRate"),10) END END AS "Importe" 
/*CASE WHEN ENC_PG."DocCurr" IN('MXN', 'MXP') THEN CASE WHEN ENC."DocCur" IN('MXN', 'MXP') THEN DET_PG."SumApplied" - DET_PG."vatApplied" + DET_PG."WtInvCatS" ELSE (DET_PG."AppliedFC" - DET_PG."vatAppldFC" + DET_PG."WtInvCatSF") / ROUND((1 / DET_PG."DocRate"),10) END ELSE CASE WHEN ENC."DocCur" = ENC_PG."DocCurr" THEN CASE WHEN ENC_PG."DiffCurr" = 'Y' THEN TRS."BaseSumFrg" / ROUND((1 / DET_PG."DocRate"),10) ELSE (DET_PG."AppliedFC" - DET_PG."vatAppldFC" + DET_PG."WtInvCatSF") END ELSE (DET_PG."SumApplied" - DET_PG."vatApplied" + DET_PG."WtInvCatS") / ROUND((ENC_PG."DocRate"),10) END END * (TRS."TaxRate"/100) AS "Importe" */
FROM "O@TO" ENC_PG 
INNER JOIN "@TO2" DET_PG ON (ENC_PG."DocEntry" = DET_PG."DocNum") 
INNER JOIN "OINV" ENC ON (DET_PG."DocEntry" = ENC."DocEntry") 
INNER JOIN "INV4" AS TRS ON (ENC."DocEntry" = TRS."DocEntry")
INNER JOIN "OSTC" AS EIM ON (TRS."StcCode" = EIM."Code") 
WHERE ENC_PG."DocEntry" = @1 AND NOT EIM."U_B1SYS_FactorType" = 'E' 
GROUP BY EIM."U_BXP_INM_CIMP", EIM."U_B1SYS_FactorType", TRS."TaxRate", DET_PG."AppliedFC", DET_PG."vatAppldFC", DET_PG."SumApplied", DET_PG."vatApplied", ENC_PG."DocCurr", DET_PG."WtInvCatS", DET_PG."WtInvCatSF", DET_PG."InvoiceId", ENC_PG."DiffCurr", ENC_PG."DocRate"
, ENC."DocCur", DET_PG."DocRate"
/*GROUP BY EIM."U_BXP_INM_CIMP", EIM."U_B1SYS_FactorType", TRS."TaxRate", DET_PG."AppliedFC", DET_PG."vatAppldFC", DET_PG."SumApplied", DET_PG."vatApplied", ENC_PG."DocCurr", DET_PG."WtInvCatS", DET_PG."WtInvCatSF", DET_PG."InvoiceId", ENC_PG."DiffCurr", ENC_PG."DocRate"
, ENC."DocCur", DET_PG."DocRate", TRS."TaxSumFrgn", TRS."BaseSumFrg"*/

UNION ALL

SELECT 'R' AS "TipoImpuesto", 
/*SUM(CASE WHEN ENC_PG."DocCurr" IN('MXN', 'MXP') THEN (1 * ((SUM((ENC."DocTotal" + IMP."WTAmnt") * 100 / ENC."DocTotal") - 100 ) * ENC_PG."TrsfrSum" / 100) / (IMP."Rate"/100))
		 ELSE (1 * ((SUM((ENC."DocTotal" + IMP."WTAmnt") * 100 / ENC."DocTotal") - 100 ) * ENC_PG."TrsfrSum" / 100) / (IMP."Rate"/100))
	END) AS "Base", */

CASE WHEN ENC_PG."DocCurr" IN('MXN', 'MXP') THEN (1 * ((SUM((ENC."DocTotal" + IMP."WTAmnt") * 100 / ENC."DocTotal") - 100 ) * ENC_PG."TrsfrSum" / 100) / (IMP."Rate"/100))
		 ELSE (1 * ((SUM((ENC."DocTotal" + IMP."WTAmnt") * 100 / ENC."DocTotal") - 100 ) * ENC_PG."TrsfrSum" / 100) / (IMP."Rate"/100))
	END AS "Base", 

IFNULL(EIM."U_BXP_INM_CIMP", '') AS "CodImpuesto", 
IFNULL((SELECT AUX."U_BXP_CFDI_DESC" FROM "@BXP_CFDI_CAT_IMPSTO" AUX WHERE AUX."U_BXP_CFDI_CIMP" = EIM."U_BXP_INM_CIMP"), '') AS "DesImpuesto", 
CASE WHEN EIM."U_B1SYS_FactorType" = 'T' THEN 'Tasa' 
	 WHEN EIM."U_B1SYS_FactorType" = 'C' THEN 'Cuota' 
	 ELSE '' 
END AS "TipoFactor", 
(IMP."Rate"/100) AS "TasaCuota", 
/*SUM(CASE WHEN ENC_PG."DocCurr" IN('MXN', 'MXP') THEN IMP."WTAmnt" WHEN ENC_PG."DocCurr" = 'USD' THEN IMP."WTAmntSC" ELSE IMP."WTAmntFC" END) AS "Importe" */

CASE WHEN ENC_PG."DocCurr" IN('MXN', 'MXP') THEN ((SUM((ENC."DocTotal" + IMP."WTAmnt") * 100 / ENC."DocTotal") - 100 ) * ENC_PG."TrsfrSum" / 100) 
		 ELSE  ((SUM((ENC."DocTotal" + IMP."WTAmnt") * 100 / ENC."DocTotal") - 100 ) * ENC_PG."TrsfrSum" / 100) 
	END AS "Importe" 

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

/* 2023/07/13

SELECT 'T' AS "TipoImpuesto", 
CASE WHEN ENC_PG."DocCurr" IN('MXN', 'MXP') THEN CASE WHEN ENC."DocCur" IN('MXN', 'MXP') THEN DET_PG."SumApplied" - DET_PG."vatApplied" + DET_PG."WtInvCatS" ELSE (DET_PG."AppliedFC" - DET_PG."vatAppldFC" + DET_PG."WtInvCatSF") / ROUND((1 / DET_PG."DocRate"),10) END ELSE CASE WHEN ENC."DocCur" = ENC_PG."DocCurr" THEN CASE WHEN ENC_PG."DiffCurr" = 'Y' THEN TRS."BaseSumFrg" / ROUND((1 / DET_PG."DocRate"),10) ELSE (DET_PG."AppliedFC" - DET_PG."vatAppldFC" + DET_PG."WtInvCatSF") END ELSE (DET_PG."SumApplied" - DET_PG."vatApplied" + DET_PG."WtInvCatS") / ROUND((ENC_PG."DocRate"),10) END END AS "Base", 
/*CASE WHEN ENC_PG."DocCurr" IN('MXN', 'MXP') THEN CASE WHEN ENC."DocCur" IN('MXN', 'MXP') THEN DET_PG."SumApplied" - DET_PG."vatApplied" + DET_PG."WtInvCatS" ELSE (DET_PG."AppliedFC" - DET_PG."vatAppldFC" + DET_PG."WtInvCatSF") / ROUND((1 / DET_PG."DocRate"),10) END ELSE CASE WHEN ENC."DocCur" = ENC_PG."DocCurr" THEN CASE WHEN ENC_PG."DiffCurr" = 'Y' THEN (DET_PG."AppliedFC" - DET_PG."vatAppldFC" + DET_PG."WtInvCatSF") / ROUND((1 / DET_PG."DocRate"),10) ELSE (DET_PG."AppliedFC" - DET_PG."vatAppldFC" + DET_PG."WtInvCatSF") END ELSE (DET_PG."SumApplied" - DET_PG."vatApplied" + DET_PG."WtInvCatS") / ROUND((ENC_PG."DocRate"),10) END END AS "Base", */
IFNULL(EIM."U_BXP_INM_CIMP", '') AS "CodImpuesto", 
IFNULL((SELECT AUX."U_BXP_CFDI_DESC" FROM "@BXP_CFDI_CAT_IMPSTO" AUX WHERE AUX."U_BXP_CFDI_CIMP" = EIM."U_BXP_INM_CIMP"), '') AS "DesImpuesto", 
CASE WHEN EIM."U_B1SYS_FactorType" = 'T' THEN 'Tasa' 
	 WHEN EIM."U_B1SYS_FactorType" = 'C' THEN 'Cuota' 
	 ELSE '' 
END AS "TipoFactor", 
(TRS."TaxRate"/100) AS "TasaCuota", 
/*CASE WHEN ENC_PG."DocCurr" IN('MXN', 'MXP') THEN CASE WHEN ENC."DocCur" IN('MXN', 'MXP') THEN DET_PG."vatApplied" ELSE (DET_PG."vatAppldFC") / ROUND((1 / DET_PG."DocRate"),10) END ELSE CASE WHEN ENC."DocCur" = ENC_PG."DocCurr" THEN CASE WHEN ENC_PG."DiffCurr" = 'Y' THEN (DET_PG."vatAppldFC") / ROUND((1 / DET_PG."DocRate"),10) ELSE (DET_PG."vatAppldFC") END ELSE DET_PG."vatApplied" / ROUND((ENC_PG."DocRate"),10) END END AS "Importe" */
CASE WHEN ENC_PG."DocCurr" IN('MXN', 'MXP') THEN CASE WHEN ENC."DocCur" IN('MXN', 'MXP') THEN DET_PG."SumApplied" - DET_PG."vatApplied" + DET_PG."WtInvCatS" ELSE (DET_PG."AppliedFC" - DET_PG."vatAppldFC" + DET_PG."WtInvCatSF") / ROUND((1 / DET_PG."DocRate"),10) END ELSE CASE WHEN ENC."DocCur" = ENC_PG."DocCurr" THEN CASE WHEN ENC_PG."DiffCurr" = 'Y' THEN TRS."BaseSumFrg" / ROUND((1 / DET_PG."DocRate"),10) ELSE (DET_PG."AppliedFC" - DET_PG."vatAppldFC" + DET_PG."WtInvCatSF") END ELSE (DET_PG."SumApplied" - DET_PG."vatApplied" + DET_PG."WtInvCatS") / ROUND((ENC_PG."DocRate"),10) END END * (TRS."TaxRate"/100) AS "Importe" 
FROM "O@TO" ENC_PG 
INNER JOIN "@TO2" DET_PG ON (ENC_PG."DocEntry" = DET_PG."DocNum") 
INNER JOIN "OINV" ENC ON (DET_PG."DocEntry" = ENC."DocEntry") 
INNER JOIN "INV4" AS TRS ON (ENC."DocEntry" = TRS."DocEntry")
INNER JOIN "OSTC" AS EIM ON (TRS."StcCode" = EIM."Code") 
WHERE ENC_PG."DocEntry" = @1 AND NOT EIM."U_B1SYS_FactorType" = 'E' 
GROUP BY EIM."U_BXP_INM_CIMP", EIM."U_B1SYS_FactorType", TRS."TaxRate", DET_PG."AppliedFC", DET_PG."vatAppldFC", DET_PG."SumApplied", DET_PG."vatApplied", ENC_PG."DocCurr", DET_PG."WtInvCatS", DET_PG."WtInvCatSF", DET_PG."InvoiceId", ENC_PG."DiffCurr", ENC_PG."DocRate"
, ENC."DocCur", DET_PG."DocRate", TRS."TaxSumFrgn", TRS."BaseSumFrg"

UNION ALL

SELECT 'R' AS "TipoImpuesto", 
/*SUM(CASE WHEN ENC_PG."DocCurr" IN('MXN', 'MXP') THEN (1 * ((SUM((ENC."DocTotal" + IMP."WTAmnt") * 100 / ENC."DocTotal") - 100 ) * ENC_PG."TrsfrSum" / 100) / (IMP."Rate"/100))
		 ELSE (1 * ((SUM((ENC."DocTotal" + IMP."WTAmnt") * 100 / ENC."DocTotal") - 100 ) * ENC_PG."TrsfrSum" / 100) / (IMP."Rate"/100))
	END) AS "Base", */

CASE WHEN ENC_PG."DocCurr" IN('MXN', 'MXP') THEN (1 * ((SUM((ENC."DocTotal" + IMP."WTAmnt") * 100 / ENC."DocTotal") - 100 ) * ENC_PG."TrsfrSum" / 100) / (IMP."Rate"/100))
		 ELSE (1 * ((SUM((ENC."DocTotal" + IMP."WTAmnt") * 100 / ENC."DocTotal") - 100 ) * ENC_PG."TrsfrSum" / 100) / (IMP."Rate"/100))
	END AS "Base", 

IFNULL(EIM."U_BXP_INM_CIMP", '') AS "CodImpuesto", 
IFNULL((SELECT AUX."U_BXP_CFDI_DESC" FROM "@BXP_CFDI_CAT_IMPSTO" AUX WHERE AUX."U_BXP_CFDI_CIMP" = EIM."U_BXP_INM_CIMP"), '') AS "DesImpuesto", 
CASE WHEN EIM."U_B1SYS_FactorType" = 'T' THEN 'Tasa' 
	 WHEN EIM."U_B1SYS_FactorType" = 'C' THEN 'Cuota' 
	 ELSE '' 
END AS "TipoFactor", 
(IMP."Rate"/100) AS "TasaCuota", 
/*SUM(CASE WHEN ENC_PG."DocCurr" IN('MXN', 'MXP') THEN IMP."WTAmnt" WHEN ENC_PG."DocCurr" = 'USD' THEN IMP."WTAmntSC" ELSE IMP."WTAmntFC" END) AS "Importe" */

CASE WHEN ENC_PG."DocCurr" IN('MXN', 'MXP') THEN ((SUM((ENC."DocTotal" + IMP."WTAmnt") * 100 / ENC."DocTotal") - 100 ) * ENC_PG."TrsfrSum" / 100) 
		 ELSE  ((SUM((ENC."DocTotal" + IMP."WTAmnt") * 100 / ENC."DocTotal") - 100 ) * ENC_PG."TrsfrSum" / 100) 
	END AS "Importe" 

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
*/


/* 2023/ 05 / 18

SELECT 'T' AS "TipoImpuesto", 
CASE WHEN ENC_PG."DocCurr" IN('MXN', 'MXP') THEN CASE WHEN ENC."DocCur" IN('MXN', 'MXP') THEN DET_PG."SumApplied" - DET_PG."vatApplied" + DET_PG."WtInvCatS" ELSE (DET_PG."AppliedFC" - DET_PG."vatAppldFC" + DET_PG."WtInvCatSF") / ROUND((1 / DET_PG."DocRate"),10) END ELSE CASE WHEN ENC_PG."DiffCurr" = 'N' THEN (DET_PG."AppliedFC" - DET_PG."vatAppldFC" + DET_PG."WtInvCatSF") ELSE (DET_PG."AppliedFC" - DET_PG."vatAppldFC" + DET_PG."WtInvCatSF")  / ROUND((1 / ENC_PG."DocRate"),10) END END AS "Base", 
IFNULL(EIM."U_BXP_INM_CIMP", '') AS "CodImpuesto", 
IFNULL((SELECT AUX."U_BXP_CFDI_DESC" FROM "@BXP_CFDI_CAT_IMPSTO" AUX WHERE AUX."U_BXP_CFDI_CIMP" = EIM."U_BXP_INM_CIMP"), '') AS "DesImpuesto", 
CASE WHEN EIM."U_B1SYS_FactorType" = 'T' THEN 'Tasa' 
	 WHEN EIM."U_B1SYS_FactorType" = 'C' THEN 'Cuota' 
	 ELSE '' 
END AS "TipoFactor", 
(TRS."TaxRate"/100) AS "TasaCuota", 
CASE WHEN ENC_PG."DocCurr" IN('MXN', 'MXP') THEN CASE WHEN ENC."DocCur" IN('MXN', 'MXP') THEN DET_PG."vatApplied" ELSE (DET_PG."vatAppldFC") / ROUND((1 / DET_PG."DocRate"),10) END ELSE CASE WHEN ENC_PG."DiffCurr" = 'N' THEN (DET_PG."vatAppldFC") ELSE (DET_PG."vatAppldFC")  / ROUND((1 / ENC_PG."DocRate"),10) END END AS "Importe" 
FROM "O@TO" ENC_PG 
INNER JOIN "@TO2" DET_PG ON (ENC_PG."DocEntry" = DET_PG."DocNum") 
INNER JOIN "OINV" ENC ON (DET_PG."DocEntry" = ENC."DocEntry") 
INNER JOIN "INV4" AS TRS ON (ENC."DocEntry" = TRS."DocEntry")
INNER JOIN "OSTC" AS EIM ON (TRS."StcCode" = EIM."Code") 
WHERE ENC_PG."DocEntry" = @1 AND NOT EIM."U_B1SYS_FactorType" = 'E' 
GROUP BY EIM."U_BXP_INM_CIMP", EIM."U_B1SYS_FactorType", TRS."TaxRate", DET_PG."AppliedFC", DET_PG."vatAppldFC", DET_PG."SumApplied", DET_PG."vatApplied", ENC_PG."DocCurr", DET_PG."WtInvCatS", DET_PG."WtInvCatSF", DET_PG."InvoiceId", ENC_PG."DiffCurr", ENC_PG."DocRate"
, ENC."DocCur", DET_PG."DocRate"

UNION ALL

SELECT 'R' AS "TipoImpuesto", 
SUM(CASE WHEN IMP."BaseType" = 'N' THEN (CASE WHEN ENC_PG."DocCurr" IN('MXN', 'MXP') THEN TRS."BaseSum" WHEN ENC_PG."DocCurr" = 'USD' THEN TRS."BaseSumSys" ELSE TRS."BaseSumFrg" END) 
		 ELSE (CASE WHEN ENC_PG."DocCurr" IN('MXN', 'MXP') THEN TRS."TaxSum" WHEN ENC_PG."DocCurr" = 'USD' THEN TRS."TaxSumSys" ELSE TRS."TaxSumFrgn" END) 
	END) AS "Base", 
IFNULL(EIM."U_BXP_INM_CIMP", '') AS "CodImpuesto", 
IFNULL((SELECT AUX."U_BXP_CFDI_DESC" FROM "@BXP_CFDI_CAT_IMPSTO" AUX WHERE AUX."U_BXP_CFDI_CIMP" = EIM."U_BXP_INM_CIMP"), '') AS "DesImpuesto", 
CASE WHEN EIM."U_B1SYS_FactorType" = 'T' THEN 'Tasa' 
	 WHEN EIM."U_B1SYS_FactorType" = 'C' THEN 'Cuota' 
	 ELSE '' 
END AS "TipoFactor", 
(IMP."Rate"/100) AS "TasaCuota", 
SUM(CASE WHEN ENC_PG."DocCurr" IN('MXN', 'MXP') THEN IMP."WTAmnt" WHEN ENC_PG."DocCurr" = 'USD' THEN IMP."WTAmntSC" ELSE IMP."WTAmntFC" END) AS "Importe" 
FROM "O@TO" ENC_PG 
INNER JOIN "@TO2" DET_PG ON (ENC_PG."DocEntry" = DET_PG."DocNum") 
INNER JOIN "OINV" ENC ON (DET_PG."DocEntry" = ENC."DocEntry") 
INNER JOIN "INV1" AS DET ON (ENC."DocEntry" = DET."DocEntry") 
INNER JOIN "INV4" AS TRS ON (ENC."DocEntry" = TRS."DocEntry" AND DET."LineNum" = TRS."LineNum") 
INNER JOIN "INV5" AS IMP ON (ENC."DocEntry" = IMP."AbsEntry") 
INNER JOIN "OSTC" AS EIM ON (TRS."StcCode" = EIM."Code") 
INNER JOIN "OWHT" AS RIM ON (IMP."WTCode" = RIM."WTCode") 
WHERE ENC_PG."DocEntry" = @1 AND DET."TaxStatus" = 'Y' AND NOT EIM."U_B1SYS_FactorType" = 'E' AND DET."WtLiable" = 'Y'
GROUP BY EIM."U_BXP_INM_CIMP", EIM."U_B1SYS_FactorType", IMP."Rate"; 



*/




/* 2023 / 03 / 20

SELECT 'T' AS "TipoImpuesto", 
SUM(CASE WHEN ENC."DocCur" IN('MXN', 'MXP') THEN DET_PG."SumApplied" - DET_PG."vatApplied" ELSE DET_PG."AppliedFC" - DET_PG."vatAppldFC" END) AS "Base", 
IFNULL(EIM."U_BXP_INM_CIMP", '') AS "CodImpuesto", 
IFNULL((SELECT AUX."U_BXP_CFDI_DESC" FROM "@BXP_CFDI_CAT_IMPSTO" AUX WHERE AUX."U_BXP_CFDI_CIMP" = EIM."U_BXP_INM_CIMP"), '') AS "DesImpuesto", 
CASE WHEN EIM."U_B1SYS_FactorType" = 'T' THEN 'Tasa' 
	 WHEN EIM."U_B1SYS_FactorType" = 'C' THEN 'Cuota' 
	 ELSE '' 
END AS "TipoFactor", 
(TRS."TaxRate"/100) AS "TasaCuota", 
SUM(CASE WHEN ENC."DocCur" IN('MXN', 'MXP') THEN DET_PG."vatApplied" ELSE DET_PG."vatAppldFC" END) AS "Importe" 
FROM "O@TO" ENC_PG 
INNER JOIN "@TO2" DET_PG ON (ENC_PG."DocEntry" = DET_PG."DocNum") 
INNER JOIN "OINV" ENC ON (DET_PG."DocEntry" = ENC."DocEntry") 

INNER JOIN "INV1" AS DET ON (ENC."DocEntry" = DET."DocEntry") 
INNER JOIN "INV4" AS TRS ON (ENC."DocEntry" = TRS."DocEntry" AND DET."LineNum" = TRS."LineNum") 
INNER JOIN "OSTC" AS EIM ON (TRS."StcCode" = EIM."Code") 
WHERE ENC_PG."DocEntry" = @1 AND DET."TaxStatus" = 'Y' AND NOT EIM."U_B1SYS_FactorType" = 'E' 
GROUP BY EIM."U_BXP_INM_CIMP", EIM."U_B1SYS_FactorType", TRS."TaxRate"

UNION ALL

SELECT 'R' AS "TipoImpuesto", 
SUM(CASE WHEN IMP."BaseType" = 'N' THEN (CASE WHEN ENC."DocCur" IN('MXN', 'MXP') THEN TRS."BaseSum" WHEN ENC."DocCur" = 'USD' THEN TRS."BaseSumSys" ELSE TRS."BaseSumFrg" END) 
		 ELSE (CASE WHEN ENC."DocCur" IN('MXN', 'MXP') THEN TRS."TaxSum" WHEN ENC."DocCur" = 'USD' THEN TRS."TaxSumSys" ELSE TRS."TaxSumFrgn" END) 
	END) AS "Base", 
IFNULL(EIM."U_BXP_INM_CIMP", '') AS "CodImpuesto", 
IFNULL((SELECT AUX."U_BXP_CFDI_DESC" FROM "@BXP_CFDI_CAT_IMPSTO" AUX WHERE AUX."U_BXP_CFDI_CIMP" = EIM."U_BXP_INM_CIMP"), '') AS "DesImpuesto", 
CASE WHEN EIM."U_B1SYS_FactorType" = 'T' THEN 'Tasa' 
	 WHEN EIM."U_B1SYS_FactorType" = 'C' THEN 'Cuota' 
	 ELSE '' 
END AS "TipoFactor", 
(IMP."Rate"/100) AS "TasaCuota", 
SUM(CASE WHEN ENC."DocCur" IN('MXN', 'MXP') THEN IMP."WTAmnt" WHEN ENC."DocCur" = 'USD' THEN IMP."WTAmntSC" ELSE IMP."WTAmntFC" END) AS "Importe" 
FROM "O@TO" ENC_PG 
INNER JOIN "@TO2" DET_PG ON (ENC_PG."DocEntry" = DET_PG."DocNum") 
INNER JOIN "OINV" ENC ON (DET_PG."DocEntry" = ENC."DocEntry") 
INNER JOIN "INV1" AS DET ON (ENC."DocEntry" = DET."DocEntry") 
INNER JOIN "INV4" AS TRS ON (ENC."DocEntry" = TRS."DocEntry" AND DET."LineNum" = TRS."LineNum") 
INNER JOIN "INV5" AS IMP ON (ENC."DocEntry" = IMP."AbsEntry") 
INNER JOIN "OSTC" AS EIM ON (TRS."StcCode" = EIM."Code") 
INNER JOIN "OWHT" AS RIM ON (IMP."WTCode" = RIM."WTCode") 
WHERE ENC_PG."DocEntry" = @1 AND DET."TaxStatus" = 'Y' AND NOT EIM."U_B1SYS_FactorType" = 'E' AND ENC."WtLiable" = 'Y'
GROUP BY EIM."U_BXP_INM_CIMP", EIM."U_B1SYS_FactorType", IMP."Rate"; 

*/