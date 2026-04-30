SELECT T1."E_MailL", T2."Email"
FROM "O@TO"  T0 INNER JOIN OCRD T1 ON T0."CardCode" = T1."CardCode"
                INNER JOIN OSLP T2 ON T1."SlpCode" = T2."SlpCode"
WHERE T0."DocEntry" = @1; 
