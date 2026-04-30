SELECT CON."U_BXP_INM_MODT" AS "Modo", 
'PG' AS "TipoDocOrigen", 
ENC."DocEntry" AS "DocEntryOrigen", IFNULL(CON."U_BXP_INM_TPAC", '') AS "PACTimbrado", 'No' AS "TieneDocRelacionados", 'No' AS "TieneComplementos", 
'No' AS "TieneAdendas", 'P' AS "EstadoTimbrado", SRS."SeriesName" AS "Serie", ENC."DocNum" AS "Folio", 
TO_NVARCHAR(IFNULL(ENC."CreateDate", CURRENT_DATE), 'YYYY-MM-DD') AS "FechaEmision", Current_Time AS "HoraEmision", 
'' AS "CodFormaPago", 
'' AS "DesFormaPago", 
'' AS "CondicionesDePago", 
0 AS "SubTotal", 
0 AS "Descuento", 
'XXX' AS "Moneda", 
0 AS "TipoCambio", 
0 AS "Total", 
CASE WHEN ENC."ObjType" = 24 THEN 'P'
	 WHEN ENC."ObjType" = 13 THEN 'I'
	 WHEN ENC."ObjType" = 14 THEN 'E'
	 ELSE 'T' 
	 END AS "TipoDeComprobante", 
'01' AS "CodExportacion", 'No aplica' AS "DesExportacion", 
'' AS "CodMetodoPago", '' AS "DesMetodoPago", 
DSC."ZipCode" AS "LugarExpedicion", '' AS "CodigoConfirmacionPAC", '' AS "CodPeriodicidad", 
'' AS "DesPeriodicidad", '' AS "CodMeses", '' AS "DesMeses", 
SOC."TaxIdNum" AS "RFCEmisor", SOC."CompnyName" AS "RazonSocialEmisor", IFNULL(SOC."TaxRegime", '') AS "CodRegimenFiscalEmisor", 
IFNULL((SELECT AUX."U_BXP_CFDI_DESC" FROM "@BXP_CFDI_CAT_REGFIS" AUX WHERE AUX."U_BXP_CFDI_REFI" = SOC."TaxRegime"), '') AS "DesRegimenFiscalEmisor", 
'' AS "PCECFDIoPCGCFDISP", 

SN."LicTradNum" AS "RFCReceptor", 
IFNULL(SN."CardName", '') AS "RazonSocialReceptor", 
DSN."ZipCode" AS "DomicilioFiscalReceptor", 

/*CASE WHEN DSN."Country" = 'MX' THEN 'MEX' ELSE DSN."Country" END AS "CodPais", */
CASE WHEN DSN."Country" = 'MX' THEN 'MEX' ELSE IFNULL(T0."ReportCode", DSN."Country") END AS "CodPais",

IFNULL(
	(SELECT AUX."U_BXP_CFDI_DESC" FROM "@BXP_CFDI_CAT_PAIS" AUX WHERE AUX."U_BXP_CFDI_PAIS" = CASE WHEN DSN."Country" = 'MX' THEN 'MEX' ELSE DSN."Country" END), 
	'') AS "DesPais", 
/*IFNULL(SN."VatIdUnCmp", '') AS "NumRegIdTributReceptor", IFNULL(SN."U_BXP_INM_IDRF", '') AS "CodRegimenFiscalReceptor", */
IFNULL(SN."VatIdUnCmp", '') AS "NumRegIdTributReceptor", IFNULL(SN."U_BXP_REGIMENF", '') AS "CodRegimenFiscalReceptor", 
/*BXP_REGIMENF*/
IFNULL((SELECT AUX."U_BXP_CFDI_DESC" FROM "@BXP_CFDI_CAT_REGFIS" AUX WHERE AUX."U_BXP_CFDI_REFI" = SN."U_BXP_INM_IDRF"), '') AS "DesRegimenFiscalReceptor", 
'CP01' AS "CodUsoCFDI", 'Pagos' AS "DesUsoCFDI", 
'2.0' AS "PG_VersionComplementoPago", PG_IMP."PG_TotalRetencionesIVA" AS "PG_TotalRetencionesIVA", PG_IMP."PG_TotalRetencionesISR" AS "PG_TotalRetencionesISR", 
PG_IMP."PG_TotalRetencionesIEPS" AS "PG_TotalRetencionesIEPS", PG_IMP."PG_TotalTrasladosBaseIVA16" AS "PG_TotalTrasladosBaseIVA16", 
PG_IMP."PG_TotalTrasladosImpuestoIVA16" AS "PG_TotalTrasladosImpuestoIVA16", PG_IMP."PG_TotalTrasladosBaseIVA8" AS "PG_TotalTrasladosBaseIVA8", 
PG_IMP."PG_TotalTrasladosImpuestoIVA8" AS "PG_TotalTrasladosImpuestoIVA8", PG_IMP."PG_TotalTrasladosBaseIVA0" AS "PG_TotalTrasladosBaseIVA0", 
PG_IMP."PG_TotalTrasladosImpuestoIVA0" AS "PG_TotalTrasladosImpuestoIVA0", PG_IMP."PG_TotalTrasladosBaseIVAExento" AS "PG_TotalTrasladosBaseIVAExento", 
ENC."DocTotal" AS "MontoTotalPagos" 
FROM "ORCT" ENC 
INNER JOIN "NNM1" SRS ON (ENC."Series" = SRS."Series") 
INNER JOIN "OCRD" SN ON (ENC."CardCode" = SN."CardCode") 
INNER JOIN "CRD1" DSN ON (SN."CardCode" = DSN."CardCode" AND DSN."Address"  = ENC."PayToCode"  AND DSN."AdresType" = 'B')
LEFT JOIN "OCRY" T0 ON DSN."Country" = T0."Code",
(

	SELECT SUM(CASE WHEN TRS1."WtLiable" = 'Y' THEN IMP."WtInvCatS" ELSE 0 END) AS "PG_TotalRetencionesIVA", 
	0 AS "PG_TotalRetencionesISR", 
	0 AS "PG_TotalRetencionesIEPS", 
	MAX(CASE  WHEN CAST(T0000."TasaCuota" AS float) * 100 = 16                               THEN (CASE WHEN T5."DocCurr" IN('MXN', 'MXP') THEN T0000."Base" WHEN T5."DocCurr" = 'USD' THEN TRS."BaseSumSys" ELSE TRS."BaseSumFrg" END ) ELSE 0 END) AS "PG_TotalTrasladosBaseIVA16", 
	MAX(CASE  WHEN CAST(T0000."TasaCuota" AS float) * 100 = 8                                THEN (CASE WHEN T5."DocCurr" IN('MXN', 'MXP') THEN T0000."Base" WHEN T5."DocCurr" = 'USD' THEN TRS."BaseSumSys" ELSE TRS."BaseSumFrg" END ) ELSE 0 END) AS "PG_TotalTrasladosBaseIVA8", 
	MAX(CASE  WHEN CAST(T0000."TasaCuota" AS float) * 100 = 0 AND "U_B1SYS_FactorType" = 'T' THEN (CASE WHEN T5."DocCurr" IN('MXN', 'MXP') THEN T0000."Base" WHEN T5."DocCurr" = 'USD' THEN TRS."BaseSumSys" ELSE TRS."BaseSumFrg" END ) ELSE 0 END) AS "PG_TotalTrasladosBaseIVA0", 
	MAX(CASE  WHEN CAST(T0000."TasaCuota" AS float) * 100 = 0 AND "U_B1SYS_FactorType" = 'E' THEN (CASE WHEN T5."DocCurr" IN('MXN', 'MXP') THEN T0000."Base" WHEN T5."DocCurr" = 'USD' THEN TRS."BaseSumSys" ELSE TRS."BaseSumFrg" END ) ELSE 0 END) AS "PG_TotalTrasladosBaseIVAExento",
	MAX(CASE  WHEN CAST(T0000."TasaCuota" AS float) * 100 = 16                               THEN CASE WHEN T5."DocCurr" IN('MXN', 'MXP') THEN T0000."Importe" WHEN T5."DocCurr" = 'USD' THEN TRS."BaseSumSys" ELSE TRS."BaseSumFrg" END ELSE 0 END) AS "PG_TotalTrasladosImpuestoIVA16",
	MAX(CASE  WHEN CAST(T0000."TasaCuota" AS float) * 100 = 8                                THEN CASE WHEN T5."DocCurr" IN('MXN', 'MXP') THEN T0000."Importe" WHEN T5."DocCurr" = 'USD' THEN TRS."BaseSumSys" ELSE TRS."BaseSumFrg" END ELSE 0 END) AS "PG_TotalTrasladosImpuestoIVA8",
	MAX(CASE  WHEN CAST(T0000."TasaCuota" AS float) * 100 = 0 AND "U_B1SYS_FactorType" = 'T' THEN CASE WHEN T5."DocCurr" IN('MXN', 'MXP') THEN T0000."Importe" WHEN T5."DocCurr" = 'USD' THEN TRS."BaseSumSys" ELSE TRS."BaseSumFrg" END ELSE 0 END) AS "PG_TotalTrasladosImpuestoIVA0"

	/*MAX(CASE  WHEN CAST(T0000."TasaCuota" AS float) * 100 = 16 AND "U_B1SYS_FactorType" = 'T' THEN CASE WHEN T5."DocCurr" IN('MXN', 'MXP') THEN 1 WHEN T5."DocCurr" = 'USD' THEN 2 ELSE 3 END ELSE 4 END) AS "PG_TotalTrasladosImpuestoIVA0"

	, MAX(T0000."Base"), MAX(T0000."Importe"), MAX(T5."DocCurr"), MAX(TRS."TaxRate")*/
	FROM "RCT2" IMP INNER JOIN "ORCT" T5 ON T5."DocEntry" = IMP."DocNum"
	                INNER JOIN "RCT7" IMP_PG ON (T5."DocEntry" = IMP_PG."DocNum" AND IMP."InvoiceId" = IMP_PG."InvoiceSeq") 
					INNER JOIN "OINV" ENC ON (IMP."DocEntry" = ENC."DocEntry") 
		            INNER JOIN "INV1" AS TRS1 ON (ENC."DocEntry" = TRS1."DocEntry" AND TRS1."LineNum" = IMP_PG."Inv4Seq")
					INNER JOIN "INV4" AS TRS ON (ENC."DocEntry" = TRS."DocEntry" AND TRS."LineSeq" = IMP_PG."Inv4Seq")
	                INNER JOIN "OSTC" SCT ON TRS."StcCode" = SCT."Code"
					INNER JOIN (SELECT T0."Code", T0."U_BXP_INM_CIMP", T0."U_BXP_TASACUOTA" FROM "OSTA" T0 WHERE NOT T0."U_BXP_INM_CIMP" IS NULL GROUP BY T0."Code", T0."U_BXP_INM_CIMP", T0."U_BXP_TASACUOTA") AS AIM ON (TRS."StaCode" = AIM."Code") 

					, (
					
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

						WHERE T0."CodImpuesto" = '002' AND T0."TipoImpuesto" = 'T'

						GROUP BY T0."TipoImpuesto", T0."CodImpuesto", T0."TipoFactor", T0."TasaCuota"

					
					) T0000 

	WHERE IMP."DocNum" = @1 


) PG_IMP, 
"OADM" SOC, "ADM1" DSC, 
(SELECT "U_BXP_INM_MODT", "U_BXP_INM_TPAC" FROM "@BXP_INM_CONFIG" WHERE "Code" = 'CON') CON 
WHERE ENC."DocEntry" = @1 AND ENC."Canceled" = 'N'; 
