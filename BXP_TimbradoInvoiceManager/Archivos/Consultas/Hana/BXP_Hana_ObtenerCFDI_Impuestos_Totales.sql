	SELECT T0."Codigo" "DocEntry", ROUND(SUM(T0."ImporteT"),2) "TotalImpuestosTrasladados", ROUND(SUM(T0."ImporteR"),2) "TotalImpuestosRetenidos", 0 "TieneRetenciones", COUNT("TieneTraslados") "TieneTraslados"
	FROM (
SELECT T00."Codigo", MIN(T00."Linea") AS "Linea", MIN(T00."LineaConcepto") AS "LineaConcepto", T00."TipoImpuesto", ROUND(SUM(T00."Base"),2) "Base", T00."Impuesto", 
       T00."ImpuestoDes", T00."TipoFactor", T00."TasaOCuota", ROUND(SUM(T00."ImporteT"),2) "ImporteT", ROUND(SUM(T00."ImporteR"),2) "ImporteR",
	   COUNT(T00."TieneRetenciones") "TieneRetenciones", COUNT(T00."TieneTraslados") "TieneTraslados"
		FROM (
				SELECT "DocEntry" AS "Codigo", "LineId" AS "Linea", "U_BXP_INM_LNCN" AS "LineaConcepto", IFNULL("U_BXP_INM_NART", '') AS "NoIdentificacion", 
					IFNULL("U_BXP_INM_TIMP", '') AS "TipoImpuesto", ROUND("U_BXP_INM_BASE",4) AS "Base", 
					IFNULL("U_BXP_INM_CIMP", '') AS "Impuesto", IFNULL("U_BXP_INM_DIMP", '') AS "ImpuestoDes", IFNULL("U_BXP_INM_TFAC", '') AS "TipoFactor", 
					IFNULL("U_BXP_INM_TSCT", 0) AS "TasaOCuota", ROUND("U_BXP_INM_IMPT",4) AS "ImporteR", 0 AS "ImporteT", NULL "TieneRetenciones", 
					NULL "TieneTraslados"
				FROM "@BXP_INM_CFDI_IMPSTS" 
				WHERE "DocEntry" = @1 AND "U_BXP_INM_TIMP" = 'R' 
				UNION ALL
				SELECT "DocEntry" AS "Codigo", "LineId" AS "Linea", "U_BXP_INM_LNCN" AS "LineaConcepto", IFNULL("U_BXP_INM_NART", '') AS "NoIdentificacion", 
					IFNULL("U_BXP_INM_TIMP", '') AS "TipoImpuesto", ROUND("U_BXP_INM_BASE",4) AS "Base", 
					IFNULL("U_BXP_INM_CIMP", '') AS "Impuesto", IFNULL("U_BXP_INM_DIMP", '') AS "ImpuestoDes", IFNULL("U_BXP_INM_TFAC", '') AS "TipoFactor", 
					IFNULL("U_BXP_INM_TSCT", 0) AS "TasaOCuota", 0 AS "ImporteR", ROUND("U_BXP_INM_IMPT",4) AS "Importe",  NULL "TieneRetenciones",
					"U_BXP_INM_TIMP" "TieneTraslados"
				FROM "@BXP_INM_CFDI_IMPSTS" 
				WHERE "DocEntry" = @1 AND "U_BXP_INM_TIMP" = 'T' 
		) T00
		GROUP BY T00."Codigo", T00."TipoImpuesto", T00."Impuesto", T00."ImpuestoDes", T00."TipoFactor", T00."TasaOCuota"
	) T0
              GROUP BY T0."Codigo"




/*SELECT FNL."DocEntry", 
SUM(FNL."TotalImpuestosTrasladados") AS "TotalImpuestosTrasladados", SUM(FNL."TieneTraslados") AS "TieneTraslados" , 
SUM(FNL."TotalImpuestosRetenidos") AS "TotalImpuestosRetenidos", SUM(FNL."TieneRetenciones") AS "TieneRetenciones"
FROM (
	SELECT T0."DocEntry", ROUND(SUM(T0."TotalImpuestosTrasladados"),2) "TotalImpuestosTrasladados", ROUND(SUM(T0."TotalImpuestosRetenidos"),2) "TotalImpuestosRetenidos", COUNT(T0."TieneRetenciones") "TieneRetenciones", COUNT("TieneTraslados") "TieneTraslados"
	FROM (
		SELECT TRS."DocEntry", 0 AS "TotalImpuestosTrasladados", NULL "TieneTraslados", IFNULL(TRS."U_BXP_INM_IMPT", 0) AS "TotalImpuestosRetenidos", (TRS."U_BXP_INM_TIMP") "TieneRetenciones", IFNULL(TRS."U_BXP_INM_TIMP", '') AS "TipoImpuesto", IFNULL(TRS."U_BXP_INM_TFAC", '') AS "TipoFactor", IFNULL(TRS."U_BXP_INM_TSCT", 0) AS "TasaOCuota"
		FROM "@BXP_INM_CFDI_IMPSTS" TRS 
		WHERE "DocEntry" = @1 AND "U_BXP_INM_TIMP" = 'R' 

			UNION ALL 
		
		SELECT RET."DocEntry", RET."U_BXP_INM_IMPT" AS "TotalImpuestosTrasladados", (RET."U_BXP_INM_TIMP") "TieneTraslados", 0 AS "TotalImpuestosRetenidos", NULL "TieneRetenciones", IFNULL(RET."U_BXP_INM_TIMP", '') AS "TipoImpuesto", IFNULL(RET."U_BXP_INM_TFAC", '') AS "TipoFactor", IFNULL(RET."U_BXP_INM_TSCT", 0) AS "TasaOCuota"
		FROM "@BXP_INM_CFDI_IMPSTS" RET 
		WHERE "DocEntry" = @1 AND "U_BXP_INM_TIMP" = 'T' 

	) T0
              GROUP BY T0."DocEntry", T0."TipoImpuesto", T0."TasaOCuota", T0."TipoFactor"
) FNL GROUP BY FNL."DocEntry"; */

/*SELECT FNL."DocEntry", 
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
) FNL GROUP BY FNL."DocEntry"; */