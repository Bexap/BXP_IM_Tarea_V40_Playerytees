SELECT IFNULL(ENC."U_BXP_INM_DEOR", '') AS "DocEntryOrigen", T2."U_BXP_ADDENDA", CASE WHEN NOT T0."DocEntry" IS NULL THEN 'INVOICE' ELSE CASE WHEN NOT T1."DocEntry" IS NULL THEN 'DEBIT_NOTE' ELSE '' END END "RFPI_EntityType",

CASE WHEN T0."DocEntry" IS NULL THEN T1."DocEntry" ELSE T0."DocEntry" END "DocEntry"
FROM "@BXP_INM_CFDI_HEADER" ENC LEFT JOIN "OINV" T0 ON ENC."U_BXP_INM_DEOR" = CAST(T0."DocEntry" AS NVARCHAR(10)) AND ENC."U_BXP_INM_TDOR" = 'FD'
                                LEFT JOIN "ORIN" T1 ON ENC."U_BXP_INM_DEOR" = CAST(T1."DocEntry" AS NVARCHAR(10)) AND ENC."U_BXP_INM_TDOR" = 'NC'
                                LEFT JOIN "OCRD" T2 ON T0."CardCode" = T2."CardCode" OR T1."CardCode" = T2."CardCode"
WHERE ENC."DocEntry" = @1; 

