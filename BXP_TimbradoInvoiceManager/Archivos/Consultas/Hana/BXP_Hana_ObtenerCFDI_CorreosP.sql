SELECT T1."E_MailL"
FROM "O@TO"  T0 INNER JOIN OCPR T1 ON T0."CardCode" = T1."CardCode"
WHERE T0."DocEntry" = @1 AND (T1."EmlGrpCode" = 'CFDI Pagos' OR T1."EmlGrpCode" = 'CFDi Pagos' OR T1."EmlGrpCode" = 'CFDI Todos' OR T1."EmlGrpCode" = 'CFDi Todos'); 
