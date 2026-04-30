SELECT PGO."DocEntry" AS "Codigo", PGO."LineId" AS "Linea", 
TO_NVARCHAR(IFNULL(PGO."U_BXP_INM_FCHP", CURRENT_DATE), 'YYYY-MM-DD') AS "FechaPago", IFNULL(PGO."U_BXP_INM_FOPA", '') AS "FormaDePagoP", 
IFNULL(PGO."U_BXP_INM_MDAP", '') AS "MonedaP", IFNULL(PGO."U_BXP_INM_TICP", 0) AS "TipoCambioP", IFNULL(PGO."U_BXP_INM_MTOP", 0) AS "Monto", 
IFNULL(PGO."U_BXP_INM_NUMO", '') AS "NumOperacion", IFNULL(PGO."U_BXP_INM_RFCO", '') AS "RfcEmisorCtaOrd", IFNULL(PGO."U_BXP_INM_NBOE", '') AS "NomBancoOrdExt", 
IFNULL(PGO."U_BXP_INM_CUOR", '') AS "CtaOrdenante", IFNULL(PGO."U_BXP_INM_RFCB", '') AS "RfcEmisorCtaBen", IFNULL(PGO."U_BXP_INM_CUBE", '') AS "CtaBeneficiario", 
IFNULL(PGO."U_BXP_INM_TCPG", '') AS "TipoCadPago", IFNULL(PGO."U_BXP_INM_CERP", '') AS "CertPago", IFNULL(PGO."U_BXP_INM_CADP", '') AS "CadPago", 
IFNULL(PGO."U_BXP_INM_SLLP", '') AS "SelloPago" 
FROM "@BXP_INM_PAGS_HEADER" PGO 
WHERE PGO."DocEntry" = @1; 