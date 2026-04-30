SELECT IFNULL(PGO."U_BXP_INM_TIPD", '') AS "TipoDocumento", IFNULL(PGO."U_BXP_INM_DCED", '') AS "DocEntryDocumento", IFNULL(PGO."U_BXP_INM_UIDD", '') AS "IdDocumento", 
IFNULL(PGO."U_BXP_INM_SERD", '') AS "Serie", IFNULL(PGO."U_BXP_INM_FOLD", '') AS "Folio", IFNULL(PGO."U_BXP_INM_MDAD", '') AS "MonedaDR", 
IFNULL(PGO."U_BXP_INM_TPCD", 0) AS "EquivalenciaDR", IFNULL(PGO."U_BXP_INM_NUMP", 0) AS "NumParcialidad", IFNULL(PGO."U_BXP_INM_IPSA", 0) AS "ImpSaldoAnt", 
IFNULL(PGO."U_BXP_INM_IPPD", 0) AS "ImpPagado", IFNULL(PGO."U_BXP_INM_ISIA", 0) AS "ImpSaldoInsoluto", IFNULL(PGO."U_BXP_INM_OIMD", '') AS "ObjetoImpDR",
IFNULL(PGO."VisOrder", 0) AS "VisOrder"
FROM "@BXP_INM_PAGS_DOCREL" PGO 
WHERE PGO."DocEntry" = @1;  