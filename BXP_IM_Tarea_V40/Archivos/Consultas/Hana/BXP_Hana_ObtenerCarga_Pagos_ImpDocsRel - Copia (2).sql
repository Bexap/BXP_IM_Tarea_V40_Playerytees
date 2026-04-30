SELECT ENC."DocEntry" AS "Codigo", DET_PG."InvoiceId" AS "LineaConcepto", /*DET."ItemCode" AS "NoIdentificacion",*/ 'T' AS "TipoImpuesto", 
/*CASE WHEN ENC."DocCur" IN('MXN', 'MXP') THEN DET_PG."SumApplied" - DET_PG."vatApplied" + DET_PG."WtInvCatS" ELSE TRS."BaseSumFrg" END AS "Base", */
/*CASE WHEN ENC."DocCur" IN('MXN', 'MXP') THEN DET_PG."SumApplied" - DET_PG."vatApplied" + DET_PG."WtInvCatS" ELSE DET_PG."AppliedFC" - DET_PG."vatAppldFC" + DET_PG."WtInvCatSF" END AS "Base", */
/*SUM(CASE WHEN ENC."DocCur" IN('MXN', 'MXP') THEN IMP_PG."BaseSum" ELSE IMP_PG."BaseSumFrg" END) AS "Base",*/

SUM((CASE WHEN ENC_PG."DocCurr" IN('MXN', 'MXP') THEN TRS."BaseSum" 
		 WHEN ENC_PG."DocCurr" = 'USD' THEN TRS."BaseSumSys" 
		 ELSE TRS."BaseSumFrg" 
	END * (TRS."TaxRate"/100)) / CAST(AIM."U_BXP_TASACUOTA" AS float)) AS "Base",

/*IFNULL(EIM."U_BXP_INM_CIMP", '') AS "CodImpuesto", */
IFNULL(AIM."U_BXP_INM_CIMP",IFNULL(EIM."U_BXP_INM_CIMP", '')) AS "CodImpuesto", 

IFNULL((SELECT AUX."U_BXP_CFDI_DESC" FROM "@BXP_CFDI_CAT_IMPSTO" AUX WHERE AUX."U_BXP_CFDI_CIMP" = EIM."U_BXP_INM_CIMP"), '') AS "DesImpuesto", 
CASE WHEN EIM."U_B1SYS_FactorType" = 'T' THEN 'Tasa' 
	 WHEN EIM."U_B1SYS_FactorType" = 'C' THEN 'Cuota' 
     WHEN EIM."U_B1SYS_FactorType" = 'E' THEN 'Exento' 
	 ELSE '' 
END AS "TipoFactor", 
AIM."U_BXP_TASACUOTA" AS "TasaCuota", 
/*CASE WHEN ENC."DocCur" IN('MXN', 'MXP') THEN DET_PG."vatApplied" ELSE DET_PG."vatAppldFC" END AS "Importe" */
/*(CASE WHEN ENC."DocCur" IN('MXN', 'MXP') THEN DET_PG."SumApplied" - DET_PG."vatApplied" + DET_PG."WtInvCatS" ELSE DET_PG."AppliedFC" - DET_PG."vatAppldFC" + DET_PG."WtInvCatSF" END * (TRS."TaxRate"/100)) + 0.01 AS "Importe"*/
/*SUM(CASE WHEN ENC."DocCur" IN('MXN', 'MXP') THEN IMP_PG."TaxSum" ELSE IMP_PG."TaxSumFrgn" END) AS "Importe"*/
SUM(	CASE WHEN ENC_PG."DocCurr" IN('MXN', 'MXP') THEN TRS."BaseSum" 
		 WHEN ENC_PG."DocCurr" = 'USD' THEN TRS."BaseSumSys" 
		 ELSE TRS."BaseSumFrg" 
	END * (TRS."TaxRate"/100)) AS "Importe"
/*CASE WHEN ENC."DocCur" IN('MXN', 'MXP') THEN DET_PG."SumApplied" - DET_PG."vatApplied" + DET_PG."WtInvCatS" ELSE TRS."BaseSumFrg" END * (TRS."TaxRate"/100) AS "Importe"*/
FROM "O@TO" ENC_PG 
INNER JOIN "@TO2" DET_PG ON (ENC_PG."DocEntry" = DET_PG."DocNum") 
INNER JOIN "@TO7" IMP_PG ON (ENC_PG."DocEntry" = IMP_PG."DocNum" AND DET_PG."InvoiceId" = IMP_PG."InvoiceSeq") 
INNER JOIN "OINV" ENC ON (DET_PG."DocEntry" = ENC."DocEntry") 
/*INNER JOIN "INV1" AS DET ON (ENC."DocEntry" = DET."DocEntry") */
INNER JOIN "INV4" AS TRS ON (ENC."DocEntry" = TRS."DocEntry" AND TRS."LineNum" = IMP_PG."Inv4Seq"/*AND DET."LineNum" = TRS."LineNum"*/) 
INNER JOIN "OSTC" AS EIM ON (TRS."StcCode" = EIM."Code") 
INNER JOIN (SELECT T0."Code", T0."U_BXP_INM_CIMP", T0."U_BXP_TASACUOTA" FROM "OSTA" T0 WHERE NOT T0."U_BXP_INM_CIMP" IS NULL GROUP BY T0."Code", T0."U_BXP_INM_CIMP", T0."U_BXP_TASACUOTA") AS AIM ON (TRS."StaCode" = AIM."Code") 
WHERE ENC_PG."DocEntry" = @1 /*AND DET."TaxStatus" = 'Y'*/ 
GROUP BY ENC."DocEntry", DET_PG."InvoiceId", EIM."U_BXP_INM_CIMP", EIM."U_B1SYS_FactorType", TRS."TaxRate", AIM."U_BXP_INM_CIMP", AIM."U_BXP_TASACUOTA"
/*GROUP BY ENC."DocEntry", DET_PG."InvoiceId", ENC."DocCur", DET_PG."SumApplied", DET_PG."vatApplied", 
         DET_PG."AppliedFC", DET_PG."vatAppldFC", EIM."U_BXP_INM_CIMP", 
         EIM."U_BXP_INM_CIMP", EIM."U_B1SYS_FactorType", TRS."TaxRate", DET_PG."WtInvCatS", DET_PG."WtInvCatSF"*/
/*GROUP BY ENC."DocEntry", DET_PG."InvoiceId", ENC."DocCur", DET_PG."SumApplied", DET_PG."vatApplied", 
         DET_PG."AppliedFC", DET_PG."vatAppldFC", EIM."U_BXP_INM_CIMP", 
         EIM."U_BXP_INM_CIMP", EIM."U_B1SYS_FactorType", TRS."TaxRate", DET_PG."WtInvCatS", DET_PG."WtInvCatSF", TRS."TaxSumFrgn", TRS."BaseSumFrg"
*/
UNION ALL

SELECT ENC."DocEntry" AS "Codigo", DET_PG."InvoiceId"  AS "LineaConcepto", /*DET."ItemCode" AS "NoIdentificacion",*/ 'R' AS "TipoImpuesto", 
CASE WHEN ENC_PG."DocCurr" IN('MXN', 'MXP') THEN  (100 * DET_PG."SumApplied"/ (100 * ENC."DocTotal" / TRS."BaseSum"))
		 ELSE (100 * DET_PG."SumApplied"/ (100 * ENC."DocTotal" / TRS."BaseSum"))
	END AS "Base", 
IFNULL(EIM."U_BXP_INM_CIMP", '') AS "CodImpuesto", 
IFNULL((SELECT AUX."U_BXP_CFDI_DESC" FROM "@BXP_CFDI_CAT_IMPSTO" AUX WHERE AUX."U_BXP_CFDI_CIMP" = EIM."U_BXP_INM_CIMP"), '') AS "DesImpuesto", 
CASE WHEN EIM."U_B1SYS_FactorType" = 'T' THEN 'Tasa' 
	 WHEN EIM."U_B1SYS_FactorType" = 'C' THEN 'Cuota' 
	 ELSE '' 
END AS "TipoFactor", 
(IMP."Rate"/100) AS "TasaCuota", 
CASE WHEN ENC_PG."DocCurr" IN('MXN', 'MXP') THEN (100 * DET_PG."SumApplied"/ (100 * ENC."DocTotal" / TRS."BaseSum")) * (IMP."Rate"/100)  
		 ELSE (100 * DET_PG."SumApplied"/ (100 * ENC."DocTotal" / TRS."BaseSum")) * (IMP."Rate"/100) 
	END AS "Importe" 
FROM "O@TO" ENC_PG 
INNER JOIN "@TO2" DET_PG ON (ENC_PG."DocEntry" = DET_PG."DocNum") 
INNER JOIN "OINV" ENC ON (DET_PG."DocEntry" = ENC."DocEntry") 

INNER JOIN (SELECT T0."DocEntry", T0."BaseSum", T0."BaseSumSys", T0."TaxSum", T0."TaxSumSys", T0."TaxSumFrgn", T0."BaseSumFrg", T0."StcCode" 
            FROM "INV4" T0 INNER JOIN "INV1" T1 ON T0."DocEntry" = T1."DocEntry" AND T0."LineNum" = T1."LineNum"
			WHERE T1."WtLiable" = 'Y'
			GROUP BY T0."DocEntry", T0."BaseSum", T0."BaseSumSys", T0."TaxSum", T0."TaxSumSys", T0."TaxSumFrgn", T0."BaseSumFrg", T0."StcCode") AS TRS ON (ENC."DocEntry" = TRS."DocEntry")

INNER JOIN "INV5" AS IMP ON (ENC."DocEntry" = IMP."AbsEntry") 
INNER JOIN "OSTC" AS EIM ON (TRS."StcCode" = EIM."Code") 
INNER JOIN "OWHT" AS RIM ON (IMP."WTCode" = RIM."WTCode") 
WHERE ENC_PG."DocEntry" = @1 /*AND DET."WtLiable" = 'Y'*/; 


/*2023 - 07 - 21*/

/*SELECT ENC."DocEntry" AS "Codigo", DET_PG."InvoiceId"  AS "LineaConcepto", 'R' AS "TipoImpuesto", 
CASE WHEN ENC_PG."DocCurr" IN('MXN', 'MXP') THEN (1 * ((((ENC."DocTotal" + IMP."WTAmnt") * 100 / ENC."DocTotal") - 100 ) * ENC_PG."TrsfrSum" / 100) / (IMP."Rate"/100))
		 ELSE (1 * ((((ENC."DocTotal" + IMP."WTAmnt") * 100 / ENC."DocTotal") - 100 ) * ENC_PG."TrsfrSum" / 100) / (IMP."Rate"/100))
	END AS "Base", 
IFNULL(EIM."U_BXP_INM_CIMP", '') AS "CodImpuesto", 
IFNULL((SELECT AUX."U_BXP_CFDI_DESC" FROM "@BXP_CFDI_CAT_IMPSTO" AUX WHERE AUX."U_BXP_CFDI_CIMP" = EIM."U_BXP_INM_CIMP"), '') AS "DesImpuesto", 
CASE WHEN EIM."U_B1SYS_FactorType" = 'T' THEN 'Tasa' 
	 WHEN EIM."U_B1SYS_FactorType" = 'C' THEN 'Cuota' 
	 ELSE '' 
END AS "TipoFactor", 
(IMP."Rate"/100) AS "TasaCuota", 
CASE WHEN ENC_PG."DocCurr" IN('MXN', 'MXP') THEN ((((ENC."DocTotal" + IMP."WTAmnt") * 100 / ENC."DocTotal") - 100 ) * ENC_PG."TrsfrSum" / 100) 
		 ELSE  ((((ENC."DocTotal" + IMP."WTAmnt") * 100 / ENC."DocTotal") - 100 ) * ENC_PG."TrsfrSum" / 100) 
	END AS "Importe" 
FROM "O@TO" ENC_PG 
INNER JOIN "@TO2" DET_PG ON (ENC_PG."DocEntry" = DET_PG."DocNum") 
INNER JOIN "OINV" ENC ON (DET_PG."DocEntry" = ENC."DocEntry") 

INNER JOIN (SELECT T0."DocEntry", T0."BaseSum", T0."BaseSumSys", T0."TaxSum", T0."TaxSumSys", T0."TaxSumFrgn", T0."BaseSumFrg", T0."StcCode" 
            FROM "INV4" T0 INNER JOIN "INV1" T1 ON T0."DocEntry" = T1."DocEntry" AND T0."LineNum" = T1."LineNum"
			WHERE T1."WtLiable" = 'Y'
			GROUP BY T0."DocEntry", T0."BaseSum", T0."BaseSumSys", T0."TaxSum", T0."TaxSumSys", T0."TaxSumFrgn", T0."BaseSumFrg", T0."StcCode") AS TRS ON (ENC."DocEntry" = TRS."DocEntry")

INNER JOIN "INV5" AS IMP ON (ENC."DocEntry" = IMP."AbsEntry") 
INNER JOIN "OSTC" AS EIM ON (TRS."StcCode" = EIM."Code") 
INNER JOIN "OWHT" AS RIM ON (IMP."WTCode" = RIM."WTCode") 
WHERE ENC_PG."DocEntry" = @1; */


/*

SELECT ENC."DocEntry" AS "Codigo", DET_PG."InvoiceId" AS "LineaConcepto", 'T' AS "TipoImpuesto", 
CASE WHEN ENC."DocCur" IN('MXN', 'MXP') THEN DET_PG."SumApplied" - DET_PG."vatApplied" + DET_PG."WtInvCatS" ELSE DET_PG."AppliedFC" - DET_PG."vatAppldFC" + DET_PG."WtInvCatSF" END AS "Base", 
IFNULL(EIM."U_BXP_INM_CIMP", '') AS "CodImpuesto", 
IFNULL((SELECT AUX."U_BXP_CFDI_DESC" FROM "@BXP_CFDI_CAT_IMPSTO" AUX WHERE AUX."U_BXP_CFDI_CIMP" = EIM."U_BXP_INM_CIMP"), '') AS "DesImpuesto", 
CASE WHEN EIM."U_B1SYS_FactorType" = 'T' THEN 'Tasa' 
	 WHEN EIM."U_B1SYS_FactorType" = 'C' THEN 'Cuota' 
	 ELSE '' 
END AS "TipoFactor", 
(TRS."TaxRate"/100) AS "TasaCuota", 
CASE WHEN ENC."DocCur" IN('MXN', 'MXP') THEN DET_PG."vatApplied" ELSE DET_PG."vatAppldFC" END AS "Importe" 
FROM "ORCT" ENC_PG 
INNER JOIN "RCT2" DET_PG ON (ENC_PG."DocEntry" = DET_PG."DocNum") 
INNER JOIN "OINV" ENC ON (DET_PG."DocEntry" = ENC."DocEntry") 

INNER JOIN "INV4" AS TRS ON (ENC."DocEntry" = TRS."DocEntry" ) 
INNER JOIN "OSTC" AS EIM ON (TRS."StcCode" = EIM."Code") 
WHERE ENC_PG."DocEntry" = 858  AND NOT EIM."U_B1SYS_FactorType" = 'E'
GROUP BY ENC."DocEntry", DET_PG."InvoiceId",  ENC."DocCur", DET_PG."SumApplied", DET_PG."vatApplied", 
         DET_PG."AppliedFC", DET_PG."vatAppldFC", EIM."U_BXP_INM_CIMP", 
         EIM."U_BXP_INM_CIMP", EIM."U_B1SYS_FactorType", TRS."TaxRate", DET_PG."WtInvCatS", DET_PG."WtInvCatSF"

UNION ALL

SELECT ENC."DocEntry" AS "Codigo", DET_PG."InvoiceId"  AS "LineaConcepto",  'R' AS "TipoImpuesto", 
CASE WHEN IMP."BaseType" = 'N' THEN (CASE WHEN ENC."DocCur" IN('MXN', 'MXP') THEN TRS."BaseSum" WHEN ENC."DocCur" = 'USD' THEN TRS."BaseSumSys" ELSE TRS."BaseSumFrg" END) 
	 ELSE (CASE WHEN ENC."DocCur" IN('MXN', 'MXP') THEN TRS."TaxSum" WHEN ENC."DocCur" = 'USD' THEN TRS."TaxSumSys" ELSE TRS."TaxSumFrgn" END) 
END AS "Base", 
IFNULL(EIM."U_BXP_INM_CIMP", '') AS "CodImpuesto", 
IFNULL((SELECT AUX."U_BXP_CFDI_DESC" FROM "@BXP_CFDI_CAT_IMPSTO" AUX WHERE AUX."U_BXP_CFDI_CIMP" = EIM."U_BXP_INM_CIMP"), '') AS "DesImpuesto", 
CASE WHEN EIM."U_B1SYS_FactorType" = 'T' THEN 'Tasa' 
	 WHEN EIM."U_B1SYS_FactorType" = 'C' THEN 'Cuota' 
	 ELSE '' 
END AS "TipoFactor", 
(IMP."Rate"/100) AS "TasaCuota", 
CASE WHEN ENC."DocCur" IN('MXN', 'MXP') THEN IMP."WTAmnt" WHEN ENC."DocCur" = 'USD' THEN IMP."WTAmntSC" ELSE IMP."WTAmntFC" END AS "Importe" 
FROM "ORCT" ENC_PG 
INNER JOIN "RCT2" DET_PG ON (ENC_PG."DocEntry" = DET_PG."DocNum") 
INNER JOIN "OINV" ENC ON (DET_PG."DocEntry" = ENC."DocEntry") 

INNER JOIN "INV4" AS TRS ON (ENC."DocEntry" = TRS."DocEntry" ) 
INNER JOIN "INV5" AS IMP ON (ENC."DocEntry" = IMP."AbsEntry") 
INNER JOIN "OSTC" AS EIM ON (TRS."StcCode" = EIM."Code") 
INNER JOIN "OWHT" AS RIM ON (IMP."WTCode" = RIM."WTCode") 
WHERE ENC_PG."DocEntry" = 858 ; 

*/