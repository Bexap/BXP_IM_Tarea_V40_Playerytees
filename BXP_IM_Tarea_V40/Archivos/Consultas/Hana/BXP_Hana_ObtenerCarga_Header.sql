SELECT CON."U_BXP_INM_MODT" AS "Modo", 
CASE WHEN ENC."ObjType" = 13 THEN 'FD' WHEN ENC."ObjType" = 14 THEN 'NC' WHEN ENC."ObjType" = 15 THEN 'CP' ELSE '' END AS "TipoDocOrigen", 
ENC."DocEntry" AS "DocEntryOrigen", IFNULL(CON."U_BXP_INM_TPAC", '') AS "PACTimbrado", 'No' AS "TieneDocRelacionados", 'No' AS "TieneComplementos", 
'No' AS "TieneAdendas", 'P' AS "EstadoTimbrado", SRS."SeriesName" AS "Serie", ENC."DocNum" AS "Folio", 
TO_NVARCHAR(IFNULL(ENC."CreateDate", CURRENT_DATE), 'YYYY-MM-DD') AS "FechaEmision", Current_Time AS "HoraEmision", 
/*CASE WHEN ENC."ObjType" = 15 THEN '' ELSE IFNULL((SELECT AUX."U_BXP_CFDI_FOPA" FROM "@BXP_CFDI_CAT_FORMPG" AUX WHERE AUX."U_BXP_CFDI_FOPA" = PGO."PmntType"), '99') END AS "CodFormaPago", */
CASE WHEN ENC."ObjType" = 15 THEN '' ELSE IFNULL(ENC."U_BXP_FORMAPAGO33",'') END AS "CodFormaPago",

IFNULL((SELECT AUX."U_BXP_CFDI_DESC" FROM "@BXP_CFDI_CAT_FORMPG" AUX WHERE AUX."U_BXP_CFDI_FOPA" = PGO."PmntType"), 'Por Definir') AS "DesFormaPago", 
/*CASE WHEN ENC."ObjType" = 15 THEN '' ELSE IFNULL(PGC."PymntGroup", '') END AS "CondicionesDePago", */

CASE WHEN ENC."ObjType" = 15 THEN '' ELSE CASE WHEN ENC."CardCode" = 'C00273' THEN 'PO: ' || ENC."NumAtCard" ELSE   IFNULL(PGC."PymntGroup", '') END END AS "CondicionesDePago", 

     (CASE WHEN ENC."ObjType" = 15 THEN 0 ELSE
     CASE WHEN MDA."Currency" IN('MXN', 'MXP') THEN (ENC."DocTotal" + ENC."DiscSum" + IFNULL(DET."DescuentoLineas", 0) - ENC."VatSum" + ENC."WTSum" + ENC."DpmAmnt") - ENC."RoundDif" 
 	      WHEN MDA."Currency" = 'USD' THEN (ENC."DocTotalFC" + ENC."DiscSumFC" + IFNULL(DET."DescuentoLineas", 0) - ENC."VatSumFC" + ENC."WTSumFC" + ENC."DpmAmntFC") - ENC."RoundDifFC" 
 	      ELSE (ENC."DocTotalFC" + ENC."DiscSumFC" + IFNULL(DET."DescuentoLineas", 0) - ENC."VatSumFC" + ENC."WTSumFC" + ENC."DpmAmntFC") - ENC."RoundDifFC" 
 	      END END) - (CASE WHEN MDA."Currency" IN('MXN', 'MXP') THEN (CASE WHEN ENC."DiscSum" + ENC."DpmAmnt" = 0 THEN IFNULL(DET."DescuentoLineas", 0) 
 	   								 			   ELSE ENC."DiscSum" + ENC."DpmAmnt" 
 	   								 			   END) 
 	 WHEN MDA."Currency" = 'USD' THEN (CASE WHEN ENC."DiscSumSy" + ENC."DpmAmntSC" = 0 THEN IFNULL(DET."DescuentoLineas", 0) 
							 	   			ELSE ENC."DiscSumSy" + ENC."DpmAmntSC" 
							 	   			END) 
 	 ELSE (CASE WHEN ENC."DiscSumFC" + ENC."DpmAmntFC" = 0 THEN IFNULL(DET."DescuentoLineas", 0) 
 	   			ELSE ENC."DiscSumFC" + ENC."DpmAmntFC" 
 	   			END) 
 	 END) AS "SubTotal", 
/*CASE WHEN MDA."Currency" IN('MXN', 'MXP') THEN (CASE WHEN ENC."DiscSum" + ENC."DpmAmnt" = 0 THEN IFNULL(DET."DescuentoLineas", 0) 
 	   								 			   ELSE ENC."DiscSum" + ENC."DpmAmnt" 
 	   								 			   END) 
 	 WHEN MDA."Currency" = 'USD' THEN (CASE WHEN ENC."DiscSumSy" + ENC."DpmAmntSC" = 0 THEN IFNULL(DET."DescuentoLineas", 0) 
							 	   			ELSE ENC."DiscSumSy" + ENC."DpmAmntSC" 
							 	   			END) 
 	 ELSE (CASE WHEN ENC."DiscSumFC" + ENC."DpmAmntFC" = 0 THEN IFNULL(DET."DescuentoLineas", 0) 
 	   			ELSE ENC."DiscSumFC" + ENC."DpmAmntFC" 
 	   			END) 
 	 END AS "Descuento", */
	 0 AS "Descuento",
	 CASE WHEN ENC."ObjType" = 15 THEN 'XXX' ELSE CASE WHEN MDA."Currency" = 'MXP' THEN 'MXN' ELSE MDA."Currency" END END AS "Moneda", 
     MDA."Rate" AS "TipoCambio", 
	 CASE WHEN ENC."ObjType" = 15 THEN 0 ELSE
          CASE WHEN MDA."Currency" IN('MXN', 'MXP') THEN ENC."DocTotal" - ENC."RoundDif" 
 	           WHEN MDA."Currency" = 'USD' THEN ENC."DocTotalFC" - ENC."RoundDifFC" 
 	           ELSE ENC."DocTotalFC" - ENC."RoundDifFC" 
 	      END END AS "Total" , 
CASE WHEN ENC."ObjType" = 13 THEN 'I'
	 WHEN ENC."ObjType" = 14 THEN 'E'
	 WHEN ENC."ObjType" = 15 THEN 'T'
	 ELSE 'T' 
	 END AS "TipoDeComprobante", 
IFNULL(ENC."U_BXP_INM_CEXP" ,'01') AS "CodExportacion", IFNULL(ENC."U_BXP_INM_DEXP" ,'No aplica') AS "DesExportacion", 
CASE WHEN ENC."ObjType" = 15 THEN '' ELSE IFNULL(ENC."U_BXP_METPAGO33", 'PUE') END AS "CodMetodoPago", 
IFNULL(ENC."U_BXP_INM_DMPG", 'Pago en una sola exhibición') AS "DesMetodoPago", 
DSC."ZipCode" AS "LugarExpedicion", IFNULL(ENC."U_BXP_INM_CCON", '') AS "CodigoConfirmacionPAC", IFNULL(ENC."U_BXP_INM_CPRD", '') AS "CodPeriodicidad", 
IFNULL(ENC."U_BXP_INM_DPRD", '') AS "DesPeriodicidad", IFNULL(ENC."U_BXP_INM_CMES", '') AS "CodMeses", IFNULL(ENC."U_BXP_INM_DMES", '') AS "DesMeses", 

SOC."TaxIdNum" AS "RFCEmisor", 
SOC."CompnyName" AS "RazonSocialEmisor", 
IFNULL(SOC."TaxRegime", '') AS "CodRegimenFiscalEmisor", 
IFNULL((SELECT AUX."U_BXP_CFDI_DESC" FROM "@BXP_CFDI_CAT_REGFIS" AUX WHERE AUX."U_BXP_CFDI_REFI" = SOC."TaxRegime"), '') AS "DesRegimenFiscalEmisor", 
IFNULL(ENC."U_BXP_INM_FAAD", '') AS "PCECFDIoPCGCFDISP", 

CASE WHEN ENC."ObjType" = 15 THEN SOC."TaxIdNum" ELSE ENC."LicTradNum" END AS "RFCReceptor", 
CASE WHEN ENC."ObjType" = 15 THEN SOC."CompnyName" ELSE IFNULL(SN."CardName", '') END AS "RazonSocialReceptor", 

CASE WHEN ENC."ObjType" = 15 THEN DSC."ZipCode" ELSE DIR."ZipCodeB" END AS "DomicilioFiscalReceptor", 


/*CASE WHEN DSN."Country" = 'MX' THEN 'MEX' ELSE IFNULL(T0."ISO3Code", DSN."Country") END AS "CodPais",*/
CASE WHEN DSN."Country" = 'MX' THEN 'MEX' ELSE IFNULL(T0."ReportCode", DSN."Country") END AS "CodPais",

/*CASE WHEN DSN."Country" = 'MX' THEN 'MEX' ELSE DSN."Country" END AS "CodPais", */


IFNULL(
	(SELECT AUX."U_BXP_CFDI_DESC" FROM "@BXP_CFDI_CAT_PAIS" AUX WHERE AUX."U_BXP_CFDI_PAIS" = CASE WHEN DSN."Country" = 'MX' THEN 'MEX' ELSE DSN."Country" END), 
	'') AS "DesPais", 
IFNULL(SN."VatIdUnCmp", '') AS "NumRegIdTributReceptor", IFNULL(SN."U_BXP_REGIMENF", '') AS "CodRegimenFiscalReceptor", 
IFNULL((SELECT AUX."U_BXP_CFDI_DESC" FROM "@BXP_CFDI_CAT_REGFIS" AUX WHERE AUX."U_BXP_CFDI_REFI" = SN."U_BXP_REGIMENF"), '') AS "DesRegimenFiscalReceptor", 

CASE WHEN ENC."ObjType" = 15 THEN IFNULL(SN."U_BXP_USOCFDI", 'S01') ELSE
CASE WHEN ENC."ObjType" <> 24 THEN IFNULL(ENC."U_BXP_USOCFDI",SN."U_BXP_USOCFDI") ELSE  'CP01' END END AS "CodUsoCFDI", 

CASE WHEN ENC."ObjType" <> 24 THEN IFNULL((SELECT AUX."U_BXP_CFDI_DESC" FROM "@BXP_CFDI_CAT_USCFDI" AUX WHERE AUX."U_BXP_CFDI_USOC" = SN."U_BXP_USOCFDI"), '') 
	 ELSE 'PagoS' 
END AS "DesUsoCFDI", 
'2.0' AS "PG_VersionComplementoPago", 0 AS "PG_TotalRetencionesIVA", 0 AS "PG_TotalRetencionesISR", 0 AS "PG_TotalRetencionesIEPS", 
0 AS "PG_TotalTrasladosBaseIVA16", 0 AS "PG_TotalTrasladosImpuestoIVA16", 0 AS "PG_TotalTrasladosBaseIVA8", 0 AS "PG_TotalTrasladosImpuestoIVA8", 
0 AS "PG_TotalTrasladosBaseIVA0", 0 AS "PG_TotalTrasladosImpuestoIVA0", 0 AS "PG_TotalTrasladosBaseIVAExento", 0 AS "MontoTotalPagos",

SN."U_BXP_ADDENDA"
/*'' "U_BXP_ADDENDA"*/

FROM "O@TO" ENC 
INNER JOIN "@TO12" DIR ON ENC."DocEntry" = DIR."DocEntry"
INNER JOIN "NNM1" SRS ON (ENC."Series" = SRS."Series") 
LEFT JOIN "OPYM" PGO ON (ENC."PeyMethod" = PGO."PayMethCod") 
INNER JOIN "OCTG" PGC ON (ENC."GroupNum" = PGC."GroupNum") 
INNER JOIN (
			SELECT AUX."DocEntry", CASE WHEN SUM(AUX."PriceBefDi" - AUX."Price") = 0 THEN 0 
										ELSE SUM(AUX."PriceBefDi" - AUX."Price") 
										END "DescuentoLineas" 
			FROM "@TO1" AUX WHERE AUX."DocEntry" = @1 GROUP BY AUX."DocEntry"
			) DET ON (ENC."DocEntry" = DET."DocEntry") 
INNER JOIN "OCRD" SN ON (ENC."CardCode" = SN."CardCode") 
/*LEFT JOIN "CRD1" DSN ON (SN."CardCode" = DSN."CardCode" AND UPPER(DSN."Address") = ENC."PayToCode") AND DSN."AdresType" = 'B'*/
LEFT JOIN "CRD1" DSN ON (SN."CardCode" = DSN."CardCode" AND (DSN."Address") = ENC."PayToCode") AND DSN."AdresType" = 'B'
LEFT JOIN "OCRY" T0 ON DSN."Country" = T0."Code"
INNER JOIN (
			SELECT TOP 1 AUX_DET."DocEntry", AUX_DET."Currency", AUX_DET."Rate" FROM @TO1 AUX_DET WHERE AUX_DET."DocEntry" = @1
			) MDA ON (ENC."DocEntry" = MDA."DocEntry"), 
"OADM" SOC, "ADM1" DSC, 
(SELECT "U_BXP_INM_MODT", "U_BXP_INM_TPAC" FROM "@BXP_INM_CONFIG" WHERE "Code" = 'CON') CON 
WHERE ENC."DocEntry" = @1 AND ENC."CANCELED" = 'N'; 
