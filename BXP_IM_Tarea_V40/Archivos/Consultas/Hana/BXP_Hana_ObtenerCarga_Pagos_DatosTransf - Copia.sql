SELECT TO_NVARCHAR(IFNULL(ENC."TrsfrDate", CURRENT_DATE), 'YYYY-MM-DD') AS "FechaPago", 
'03' AS "FormaDePagoP", 
CASE WHEN ENC."DocCurr" = 'MXP' THEN 'MXN' ELSE CASE WHEN ENC."DocCurr" IN ('MXP', 'MXN') THEN ENC."DocCurr" ELSE CASE WHEN ENC."DiffCurr" = 'N' THEN ENC."DocCurr" ELSE 'MXN' END END END AS "MonedaP", 
CASE WHEN ENC."DocCurr" IN ('MXP', 'MXN') THEN 1 ELSE ENC."SysRate" END AS "TipoCambioP", 
CASE WHEN (ENC."DocCurr" = 'MXP' OR ENC."DocCurr" = 'MXN') OR ENC."DiffCurr" = 'Y' THEN ENC."TrsfrSum" + ENC."BcgSum" ELSE ENC."TrsfrSumFC" + ENC."BcgSumFC" END AS "Monto", 
IFNULL(ENC."TrsfrRef", '') AS "NumOperacion", SN."LicTradNum" AS "RfcEmisorCtaOrd", 
IFNULL(BNC."BankName", '') AS "NomBancoOrdExt", IFNULL(SN."HousBnkAct", '') AS "CtaOrdenante", 
SOC."TaxIdNum" AS "RfcEmisorCtaBen", CTA."DflAccount" AS "CtaBeneficiario"
FROM "ORCT" ENC 
INNER JOIN "OCRD" SN ON (ENC."CardCode" = SN."CardCode") 
LEFT JOIN "OPYM" CTA ON (SN."PymCode" = CTA."PayMethCod") 
LEFT JOIN "ODSC" BNC ON (SN."HouseBank" = BNC."BankCode"), 
"OADM" SOC 
WHERE ENC."DocEntry" = @1 AND ENC."TrsfrSum" > 0

UNION ALL

SELECT TO_NVARCHAR(IFNULL(ENC."TrsfrDate", CURRENT_DATE), 'YYYY-MM-DD') AS "FechaPago", 
'02' AS "FormaDePagoP", 
CASE WHEN ENC."DocCurr" = 'MXP' THEN 'MXN' ELSE CASE WHEN ENC."DocCurr" IN ('MXP', 'MXN') THEN ENC."DocCurr" ELSE CASE WHEN ENC."DiffCurr" = 'N' THEN ENC."DocCurr" ELSE 'MXN' END END END AS "MonedaP", 
CASE WHEN ENC."DocCurr" IN ('MXP', 'MXN') THEN 1 ELSE ENC."SysRate" END AS "TipoCambioP", 
CASE WHEN (ENC."DocCurr" = 'MXP' OR ENC."DocCurr" = 'MXN') OR ENC."DiffCurr" = 'Y' THEN ENC."CheckSum" + ENC."BcgSum" ELSE ENC."CheckSumFC" + ENC."BcgSumFC" END AS "Monto", 
IFNULL(ENC."TrsfrRef", '') AS "NumOperacion", SN."LicTradNum" AS "RfcEmisorCtaOrd", 
IFNULL(BNC."BankName", '') AS "NomBancoOrdExt", IFNULL(SN."HousBnkAct", '') AS "CtaOrdenante", 
SOC."TaxIdNum" AS "RfcEmisorCtaBen", CTA."DflAccount" AS "CtaBeneficiario"
FROM "ORCT" ENC 
INNER JOIN "OCRD" SN ON (ENC."CardCode" = SN."CardCode") 
LEFT JOIN "OPYM" CTA ON (SN."PymCode" = CTA."PayMethCod") 
LEFT JOIN "ODSC" BNC ON (SN."HouseBank" = BNC."BankCode"), 
"OADM" SOC 
WHERE ENC."DocEntry" = @1 AND ENC."CheckSum" > 0

UNION ALL

SELECT TO_NVARCHAR(IFNULL(ENC."TrsfrDate", CURRENT_DATE), 'YYYY-MM-DD') AS "FechaPago", 
'01' AS "FormaDePagoP", 
CASE WHEN ENC."DocCurr" = 'MXP' THEN 'MXN' ELSE CASE WHEN ENC."DocCurr" IN ('MXP', 'MXN') THEN ENC."DocCurr" ELSE CASE WHEN ENC."DiffCurr" = 'N' THEN ENC."DocCurr" ELSE 'MXN' END END END AS "MonedaP", 
CASE WHEN ENC."DocCurr" IN ('MXP', 'MXN') THEN 1 ELSE ENC."SysRate" END AS "TipoCambioP", 
CASE WHEN (ENC."DocCurr" = 'MXP' OR ENC."DocCurr" = 'MXN') OR ENC."DiffCurr" = 'Y' THEN ENC."CashSum" + ENC."BcgSum" ELSE ENC."CashSumFC" + ENC."BcgSumFC" END AS "Monto", 
IFNULL(ENC."TrsfrRef", '') AS "NumOperacion", SN."LicTradNum" AS "RfcEmisorCtaOrd", 
IFNULL(BNC."BankName", '') AS "NomBancoOrdExt", IFNULL(SN."HousBnkAct", '') AS "CtaOrdenante", 
SOC."TaxIdNum" AS "RfcEmisorCtaBen", CTA."DflAccount" AS "CtaBeneficiario"
FROM "ORCT" ENC 
INNER JOIN "OCRD" SN ON (ENC."CardCode" = SN."CardCode") 
LEFT JOIN "OPYM" CTA ON (SN."PymCode" = CTA."PayMethCod") 
LEFT JOIN "ODSC" BNC ON (SN."HouseBank" = BNC."BankCode"), 
"OADM" SOC 
WHERE ENC."DocEntry" = @1 AND ENC."CashSum" > 0

UNION ALL

SELECT TO_NVARCHAR(IFNULL(ENC."TrsfrDate", CURRENT_DATE), 'YYYY-MM-DD') AS "FechaPago", 
'04' AS "FormaDePagoP", 
CASE WHEN ENC."DocCurr" = 'MXP' THEN 'MXN' ELSE CASE WHEN ENC."DocCurr" IN ('MXP', 'MXN') THEN ENC."DocCurr" ELSE CASE WHEN ENC."DiffCurr" = 'N' THEN ENC."DocCurr" ELSE 'MXN' END END END AS "MonedaP", 
CASE WHEN ENC."DocCurr" IN ('MXP', 'MXN') THEN 1 ELSE ENC."SysRate" END AS "TipoCambioP", 
CASE WHEN (ENC."DocCurr" = 'MXP' OR ENC."DocCurr" = 'MXN') OR ENC."DiffCurr" = 'Y' THEN ENC."CreditSum" + ENC."BcgSum" ELSE ENC."CredSumFC" + ENC."BcgSumFC" END AS "Monto", 
IFNULL(ENC."TrsfrRef", '') AS "NumOperacion", SN."LicTradNum" AS "RfcEmisorCtaOrd", 
IFNULL(BNC."BankName", '') AS "NomBancoOrdExt", IFNULL(SN."HousBnkAct", '') AS "CtaOrdenante", 
SOC."TaxIdNum" AS "RfcEmisorCtaBen", CTA."DflAccount" AS "CtaBeneficiario"
FROM "ORCT" ENC 
INNER JOIN "OCRD" SN ON (ENC."CardCode" = SN."CardCode") 
LEFT JOIN "OPYM" CTA ON (SN."PymCode" = CTA."PayMethCod") 
LEFT JOIN "ODSC" BNC ON (SN."HouseBank" = BNC."BankCode"), 
"OADM" SOC 
WHERE ENC."DocEntry" = @1 AND ENC."CreditSum" > 0;  