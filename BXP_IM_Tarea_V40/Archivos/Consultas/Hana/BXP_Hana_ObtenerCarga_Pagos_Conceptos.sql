SELECT ENC."DocEntry" AS "Codigo", 0 as "Linea", 
'84' AS "TipoPoS", 
'11' AS "DivisionPoS", 
'15' AS "GrupoPoS", 
'06' AS "ClasePoS", 
'84111506' AS "ClavePoS", 'Pg' AS "NoIdentificacion", 
1 AS "Cantidad", 'ACT' AS "CodUnidad", 
'' AS "DesUnidad", 
'Pago' AS "Descripcion", 
0 AS "PrecioUnitario", 
0 AS "ImporteAntesDescuento", 
0 AS "Descuento", 
'01' AS "ObjImpuesto" 
FROM "O@TO" ENC 
WHERE ENC."DocEntry" = @1; 