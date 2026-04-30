SELECT SUM(CASE WHEN T0."Impuesto" = '002' THEN T0."Importe" ELSE 0 END) "IVA", SUM(CASE WHEN T0."Impuesto" = '003' THEN T0."Importe" ELSE 0 END) "IEPS"
FROM (

SELECT T0."Codigo", MIN(T0."Linea") AS "Linea", MIN(T0."LineaConcepto") AS "LineaConcepto", T0."TipoImpuesto", SUM(T0."Base") "Base", T0."Impuesto", 
       T0."ImpuestoDes", T0."TipoFactor", T0."TasaOCuota", SUM(T0."Importe") "Importe"
FROM (

    SELECT "DocEntry" AS "Codigo", "LineId" AS "Linea", "U_BXP_INM_LNCN" AS "LineaConcepto", IFNULL("U_BXP_INM_NART", '') AS "NoIdentificacion", 
        IFNULL("U_BXP_INM_TIMP", '') AS "TipoImpuesto", IFNULL("U_BXP_INM_BASE", 0) AS "Base", IFNULL("U_BXP_INM_CIMP", '') AS "Impuesto", 
        IFNULL("U_BXP_INM_DIMP", '') AS "ImpuestoDes", IFNULL("U_BXP_INM_TFAC", '') AS "TipoFactor", IFNULL("U_BXP_INM_TSCT", 0) AS "TasaOCuota", 
        IFNULL("U_BXP_INM_IMPT", 0) AS "Importe" 
    FROM "@BXP_INM_CFDI_IMPSTS" 
    WHERE "DocEntry" = @1 /*AND "U_BXP_INM_TSCT" > 0*/

) T0

GROUP BY T0."Codigo", T0."TipoImpuesto", T0."Impuesto", T0."ImpuestoDes", T0."TipoFactor", T0."TasaOCuota"
) T0;