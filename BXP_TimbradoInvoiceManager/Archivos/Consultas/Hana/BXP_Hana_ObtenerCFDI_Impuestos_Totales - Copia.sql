SELECT FNL."DocEntry", 
SUM(FNL."TotalImpuestosTrasladados") AS "TotalImpuestosTrasladados", SUM(FNL."TieneTraslados") AS "TieneTraslados" , 
SUM(FNL."TotalImpuestosRetenidos") AS "TotalImpuestosRetenidos", SUM(FNL."TieneRetenciones") AS "TieneRetenciones"
FROM (
	SELECT "DocEntry", 0 AS "TotalImpuestosTrasladados", 0 "TieneTraslados", SUM(IFNULL("U_BXP_INM_IMPT", 0)) AS "TotalImpuestosRetenidos", COUNT("U_BXP_INM_TIMP") "TieneRetenciones" 
	FROM "@BXP_INM_CFDI_IMPSTS" TRS 
	WHERE "DocEntry" = @1 AND "U_BXP_INM_TIMP" = 'R' 
	GROUP BY "DocEntry" 
	UNION ALL 
	 SELECT "DocEntry", SUM(IFNULL("U_BXP_INM_IMPT", 0)) AS "TotalImpuestosTrasladados", COUNT("U_BXP_INM_TIMP") "TieneTraslados", 0 AS "TotalImpuestosRetenidos", 0 "TieneRetenciones" 
	FROM "@BXP_INM_CFDI_IMPSTS" RET 
	WHERE "DocEntry" = @1 AND "U_BXP_INM_TIMP" = 'T' 
	GROUP BY "DocEntry" 
) FNL GROUP BY FNL."DocEntry"; 