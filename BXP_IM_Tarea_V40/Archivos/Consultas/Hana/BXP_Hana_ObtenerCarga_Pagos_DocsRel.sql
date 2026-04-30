SELECT CASE WHEN DOC."ObjType" = 13 THEN 'FD' WHEN DOC."ObjType" = 14 THEN 'NC' END AS "TipoDocumento", 
DET."DocEntry" AS "DocEntryDoc", 
/*IFNULL(T1."ReportID", IFNULL(CFDI."U_BXP_INM_UUID", DOC."NumAtCard")) AS "UUID", */

/*IFNULL(CFDI."U_BXP_INM_UUID", DOC."NumAtCard")) AS "UUID", */
IFNULL(T1."ReportID", IFNULL(CFDI."U_BXP_INM_UUID", DOC."U_BXP_UUID")) AS "UUID",

SRS."SeriesName" AS "Serie", DOC."DocNum" AS "Folio", 
CASE WHEN DOC."DocCur" = 'MXP' THEN 'MXN' ELSE DOC."DocCur" END AS "Moneda", 

CASE WHEN ENC."DocRate" = 0 THEN ROUND(DET."DocRate",10) ELSE ROUND(ENC."DocRate",10) END AS "TipoCambio", 

DET."InstId" AS "Parcialidad", 
(CASE WHEN DOC."DocCur" IN ('MXN', 'MXP') THEN DOC."DocTotal" - DOC."PaidToDate" + DET."SumApplied" + ENC."UndOvDiff" ELSE DOC."DocTotalFC" - DOC."PaidFC" + DET."AppliedFC" + ENC."UndOvDiffF" END) AS "ImpSaldoAnt", 
(CASE WHEN DOC."DocCur" IN ('MXN', 'MXP') THEN DET."SumApplied" + ENC."UndOvDiff" ELSE DET."AppliedFC" + ENC."UndOvDiffF" END) AS "ImpPagado", 
(CASE WHEN DOC."DocCur" IN ('MXN', 'MXP') THEN DOC."DocTotal" - DOC."PaidToDate" ELSE DOC."DocTotalFC" - DOC."PaidFC" END) AS "ImpSaldoInsoluto", 
IFNULL(CASE WHEN(
				SELECT COUNT(IFNULL(AUX."TaxStatus", '')) AS "ObjImpuesto" 
				FROM INV1 AUX WHERE (IFNULL(AUX."TaxStatus", '') = 'Y' OR IFNULL(AUX."WtLiable", '') = 'Y') AND AUX."DocEntry" = DOC."DocEntry" 
			) > 0 THEN '02' ELSE '01' END, '02') AS "ObjetoImp"
FROM "O@TO" ENC 
INNER JOIN "@TO2" DET ON (ENC."DocEntry" = DET."DocNum") 
INNER JOIN "OINV" DOC ON (DET."DocEntry" = DOC."DocEntry" AND DOC."ObjType" = DET."ObjType") 
LEFT JOIN ECM2 T1 ON DOC."ObjType" = T1."SrcObjType" AND DOC."DocEntry" = T1."SrcObjAbs" 
INNER JOIN "NNM1" SRS ON (DOC."Series" = SRS."Series") 
LEFT JOIN "@BXP_INM_CFDI_HEADER" CFDI ON (DOC."U_BXP_INM_DETM" = CFDI."DocEntry")
WHERE ENC."DocEntry" = @1
UNION ALL
SELECT CASE WHEN DOC."ObjType" = 13 THEN 'FD' WHEN DOC."ObjType" = 14 THEN 'NC' END AS "TipoDocumento", 
DET."DocEntry" AS "DocEntryDoc", IFNULL(T1."ReportID", CFDI."U_BXP_INM_UUID") AS "UUID", SRS."SeriesName" AS "Serie", DOC."DocNum" AS "Folio", 
CASE WHEN DOC."DocCur" = 'MXP' THEN 'MXN' ELSE DOC."DocCur" END AS "Moneda", 

CASE WHEN ENC."DocRate" = 0 THEN ROUND(DET."DocRate",10) ELSE ROUND(ENC."DocRate",10) END AS "TipoCambio", 

DET."InstId" AS "Parcialidad", 
(CASE WHEN DOC."DocCur" IN ('MXN', 'MXP') THEN DOC."DocTotal" - DOC."PaidToDate" + DET."SumApplied" ELSE DOC."DocTotalFC" - DOC."PaidFC" + DET."AppliedFC" END) AS "ImpSaldoAnt", 
(CASE WHEN DOC."DocCur" IN ('MXN', 'MXP') THEN DET."SumApplied" ELSE DET."AppliedFC" END) AS "ImpPagado", 
(CASE WHEN DOC."DocCur" IN ('MXN', 'MXP') THEN DOC."DocTotal" - DOC."PaidToDate" ELSE DOC."DocTotalFC" - DOC."PaidFC" END) AS "ImpSaldoInsoluto", 
IFNULL(CASE WHEN(
				SELECT COUNT(IFNULL(AUX."TaxStatus", '')) AS "ObjImpuesto" 
				FROM INV1 AUX WHERE (IFNULL(AUX."TaxStatus", '') = 'Y' OR IFNULL(AUX."WtLiable", '') = 'Y') AND AUX."DocEntry" = DOC."DocEntry" 
			) > 0 THEN '02' ELSE '01' END, '02') AS "ObjetoImp"
FROM "O@TO" ENC 
INNER JOIN "@TO2" DET ON (ENC."DocEntry" = DET."DocNum") 
INNER JOIN "ORIN" DOC ON (DET."DocEntry" = DOC."DocEntry" AND DOC."ObjType" = DET."ObjType") 
LEFT JOIN ECM2 T1 ON DOC."ObjType" = T1."SrcObjType" AND DOC."DocEntry" = T1."SrcObjAbs"  
INNER JOIN "NNM1" SRS ON (DOC."Series" = SRS."Series") 
LEFT JOIN "@BXP_INM_CFDI_HEADER" CFDI ON (DOC."U_BXP_INM_DETM" = CFDI."DocEntry")
WHERE ENC."DocEntry" = @1; 
