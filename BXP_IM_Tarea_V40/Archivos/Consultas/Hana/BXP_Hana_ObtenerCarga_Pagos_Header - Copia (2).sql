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
IFNULL(SN."VatIdUnCmp", '') AS "NumRegIdTributReceptor", IFNULL(SN."U_BXP_INM_IDRF", '') AS "CodRegimenFiscalReceptor", 
IFNULL((SELECT AUX."U_BXP_CFDI_DESC" FROM "@BXP_CFDI_CAT_REGFIS" AUX WHERE AUX."U_BXP_CFDI_REFI" = SN."U_BXP_INM_IDRF"), '') AS "DesRegimenFiscalReceptor", 
'CP01' AS "CodUsoCFDI", 'Pagos' AS "DesUsoCFDI", 
'2.0' AS "PG_VersionComplementoPago", PG_IMP."PG_TotalRetencionesIVA" AS "PG_TotalRetencionesIVA", PG_IMP."PG_TotalRetencionesISR" AS "PG_TotalRetencionesISR", 
PG_IMP."PG_TotalRetencionesIEPS" AS "PG_TotalRetencionesIEPS", PG_IMP."PG_TotalTrasladosBaseIVA16" AS "PG_TotalTrasladosBaseIVA16", 
PG_IMP."PG_TotalTrasladosImpuestoIVA16" AS "PG_TotalTrasladosImpuestoIVA16", PG_IMP."PG_TotalTrasladosBaseIVA8" AS "PG_TotalTrasladosBaseIVA8", 
PG_IMP."PG_TotalTrasladosImpuestoIVA8" AS "PG_TotalTrasladosImpuestoIVA8", PG_IMP."PG_TotalTrasladosBaseIVA0" AS "PG_TotalTrasladosBaseIVA0", 
PG_IMP."PG_TotalTrasladosImpuestoIVA0" AS "PG_TotalTrasladosImpuestoIVA0", PG_IMP."PG_TotalTrasladosBaseIVAExento" AS "PG_TotalTrasladosBaseIVAExento", 
ENC."DocTotal" AS "MontoTotalPagos" 
FROM "O@TO" ENC 
INNER JOIN "NNM1" SRS ON (ENC."Series" = SRS."Series") 
INNER JOIN "OCRD" SN ON (ENC."CardCode" = SN."CardCode") 
INNER JOIN "CRD1" DSN ON (SN."CardCode" = DSN."CardCode" AND DSN."Address"  = ENC."PayToCode"  AND DSN."AdresType" = 'B')
LEFT JOIN "OCRY" T0 ON DSN."Country" = T0."Code",
(

	SELECT SUM(CASE WHEN TRS1."WtLiable" = 'Y' THEN IMP."WtInvCatS" ELSE 0 END) AS "PG_TotalRetencionesIVA", 
	0 AS "PG_TotalRetencionesISR", 
	0 AS "PG_TotalRetencionesIEPS", 
	SUM(CASE  WHEN TRS."TaxRate" = 16                               THEN (CASE WHEN T5."DocCurr" IN('MXN', 'MXP') THEN CASE WHEN ENC."DocCur" IN('MXN', 'MXP') THEN IMP_PG."BaseSum" ELSE IMP_PG."BaseSumFrg" * IMP."DocRate" END ELSE CASE  WHEN T5."DocCurr" = ENC."DocCur" THEN IMP_PG."BaseSumFrg" * T5."DocRate" ELSE IMP_PG."BaseSum" END END) ELSE 0 END) AS "PG_TotalTrasladosBaseIVA16", 
	SUM(CASE  WHEN TRS."TaxRate" = 8                                THEN (CASE WHEN T5."DocCurr" IN('MXN', 'MXP') THEN CASE WHEN ENC."DocCur" IN('MXN', 'MXP') THEN IMP_PG."BaseSum" ELSE IMP_PG."BaseSumFrg" * IMP."DocRate" END ELSE CASE  WHEN T5."DocCurr" = ENC."DocCur" THEN IMP_PG."BaseSumFrg" * T5."DocRate" ELSE IMP_PG."BaseSum" END END) ELSE 0 END) AS "PG_TotalTrasladosBaseIVA8", 
	SUM(CASE  WHEN TRS."TaxRate" = 0 AND "U_B1SYS_FactorType" = 'T' THEN (CASE WHEN T5."DocCurr" IN('MXN', 'MXP') THEN CASE WHEN ENC."DocCur" IN('MXN', 'MXP') THEN IMP_PG."BaseSum" ELSE IMP_PG."BaseSumFrg" * IMP."DocRate" END ELSE CASE  WHEN T5."DocCurr" = ENC."DocCur" THEN IMP_PG."BaseSumFrg" * T5."DocRate" ELSE IMP_PG."BaseSum" END END) ELSE 0 END) AS "PG_TotalTrasladosBaseIVA0", 
	SUM(CASE  WHEN TRS."TaxRate" = 0 AND "U_B1SYS_FactorType" = 'E' THEN (CASE WHEN T5."DocCurr" IN('MXN', 'MXP') THEN CASE WHEN ENC."DocCur" IN('MXN', 'MXP') THEN IMP_PG."BaseSum" ELSE IMP_PG."BaseSumFrg" * IMP."DocRate" END ELSE CASE  WHEN T5."DocCurr" = ENC."DocCur" THEN IMP_PG."BaseSumFrg" * T5."DocRate" ELSE IMP_PG."BaseSum" END END) ELSE 0 END) AS "PG_TotalTrasladosBaseIVAExento",
	SUM(CASE  WHEN TRS."TaxRate" = 16                               THEN (CASE WHEN T5."DocCurr" IN('MXN', 'MXP') THEN CASE WHEN ENC."DocCur" IN('MXN', 'MXP') THEN IMP_PG."TaxSum" ELSE IMP_PG."TaxSumFrgn" * IMP."DocRate" END ELSE CASE  WHEN T5."DocCurr" = ENC."DocCur" THEN IMP_PG."TaxSumFrgn" * T5."DocRate" ELSE IMP_PG."TaxSum" END END) ELSE 0 END) AS "PG_TotalTrasladosImpuestoIVA16",
	SUM(CASE  WHEN TRS."TaxRate" = 8                                THEN (CASE WHEN T5."DocCurr" IN('MXN', 'MXP') THEN CASE WHEN ENC."DocCur" IN('MXN', 'MXP') THEN IMP_PG."TaxSum" ELSE IMP_PG."TaxSumFrgn" * IMP."DocRate" END ELSE CASE  WHEN T5."DocCurr" = ENC."DocCur" THEN IMP_PG."TaxSumFrgn" * T5."DocRate" ELSE IMP_PG."TaxSum" END END) ELSE 0 END) AS "PG_TotalTrasladosImpuestoIVA8",
	SUM(CASE  WHEN TRS."TaxRate" = 0 AND "U_B1SYS_FactorType" = 'T' THEN (CASE WHEN T5."DocCurr" IN('MXN', 'MXP') THEN CASE WHEN ENC."DocCur" IN('MXN', 'MXP') THEN IMP_PG."TaxSum" ELSE IMP_PG."TaxSumFrgn" * IMP."DocRate" END ELSE CASE  WHEN T5."DocCurr" = ENC."DocCur" THEN IMP_PG."TaxSumFrgn" * T5."DocRate" ELSE IMP_PG."TaxSum" END END) ELSE 0 END) AS "PG_TotalTrasladosImpuestoIVA0" 
	
	FROM "RCT2" IMP INNER JOIN "ORCT" T5 ON T5."DocEntry" = IMP."DocNum"
	                INNER JOIN "RCT7" IMP_PG ON (T5."DocEntry" = IMP_PG."DocNum" AND IMP."InvoiceId" = IMP_PG."InvoiceSeq") 
					INNER JOIN "OINV" ENC ON (IMP."DocEntry" = ENC."DocEntry") 
		            INNER JOIN "INV1" AS TRS1 ON (ENC."DocEntry" = TRS1."DocEntry" AND TRS1."LineNum" = IMP_PG."Inv4Seq")
					INNER JOIN "INV4" AS TRS ON (ENC."DocEntry" = TRS."DocEntry" AND TRS."LineNum" = IMP_PG."Inv4Seq")
	                INNER JOIN "OSTC" SCT ON TRS."StcCode" = SCT."Code"
	WHERE IMP."DocNum" = @1 
	/*GROUP by TRS1."WtLiable"*/


) PG_IMP, 
"OADM" SOC, "ADM1" DSC, 
(SELECT "U_BXP_INM_MODT", "U_BXP_INM_TPAC" FROM "@BXP_INM_CONFIG" WHERE "Code" = 'CON') CON 
WHERE ENC."DocEntry" = @1 AND ENC."Canceled" = 'N'; 

