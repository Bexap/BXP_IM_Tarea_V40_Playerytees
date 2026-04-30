/*Mercancias*/

SELECT COUNT(T0."VisOrder") "VisOrder", 'KGM' "UnidadPeso", SUM(T1."BWeight1" * T0."Quantity") "PesoBruto" 
FROM INV1 T0 INNER JOIN OITM T1 ON T0."ItemCode" = T1."ItemCode"
WHERE T0."DocEntry" = @1;