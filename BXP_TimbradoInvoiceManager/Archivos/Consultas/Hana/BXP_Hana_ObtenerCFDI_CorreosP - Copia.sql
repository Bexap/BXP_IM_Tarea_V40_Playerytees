SELECT T1."E_MailL", '' "Email" 
FROM "O@TO"  T0 INNER JOIN OCPR T1 ON T0."CntctCode" = T1."CntctCode" 

WHERE T0."DocEntry" = @1; 
