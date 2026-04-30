select o."NumAtCard", oc."GlblLocNum", o."DocNum", '' "SeriesName", o."DocDate",
       CASE WHEN o."DocCur" IN ('MXN', 'MXP') THEN o."DocTotal" - o."VatSum" ELSE o."DocTotalFC" - o."VatSumFC" END "BaseAmount",
	   CASE WHEN o."DocCur" IN ('MXN', 'MXP') THEN o."VatSum" ELSE o."VatSumFC" END "taxAmount", o4."TaxRate",
	   CASE WHEN o."DocCur" IN ('MXN', 'MXP') THEN o."DocTotal" ELSE o."DocTotalFC" END "DocTotal",
	   ot."ExtraDays"
from OINV o inner join OCRD oc on o."CardCode" = oc."CardCode"
            inner join (SELECT T0."DocEntry", Max(T0."TaxRate") "TaxRate" FROM INV4 T0 GROUP BY T0."DocEntry") o4 on o."DocEntry" = o4."DocEntry" 
			INNER JOIN OCTG ot ON o."GroupNum" = ot."GroupNum" 
			/*INNER JOIN NNM1 ser on o."Series" = ser."Series"*/
where o."DocEntry" = @1; 
