/*Mercancias*/

SELECT T0."DocEntry", T0."DocDate", NULL "U_CPCAMION", NULL "U_CPOPERADOR", NULL "U_NumPermisoSCT", NULL "U_PermSCT", 
       NULL "U_AnioModeloVM", NULL "U_Placas", NULL "U_ConfigVehicular", 
       NULL "U_NumPolizaSeg", NULL "U_NombreAseg", 
       NULL "U_NombreOperador", NULL "U_NumLicencia", NULL "U_RFCOperador", NULL "U_CveTransporte"
FROM OINV T0 /*INNER JOIN "@CPCAMION" T1 ON T0."U_CPCAMION" = T1."Code"
             INNER JOIN "@CPOPERADOR" T2 ON T0."U_CPOPERADOR" = T2."Code"*/

WHERE T0."DocEntry" = @1;