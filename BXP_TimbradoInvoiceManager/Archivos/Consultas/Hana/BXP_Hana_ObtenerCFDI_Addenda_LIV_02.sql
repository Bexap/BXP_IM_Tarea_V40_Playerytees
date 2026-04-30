SELECT TOP 1 'ZZZ' "ZZZCode", o."DocTotal" "ZZZtext",
       'ON' "orderIdentificationtype", 
       /*(SELECT TOP 1 T2.NumAtCard  FROM ODLN t2 WHERE T2.DOCENTRY = t1.baseentry) orderIdentificationreferenceIdentification,*/
	   T2."NumAtCard" orderIdentificationreferenceIdentification,
       /*convert (varchar (10), (SELECT TOP 1 T2.docdate  FROM ODLN t2 WHERE T2.DOCENTRY = t1.baseentry), 126) orderIdentificationreferenceDate,*/
	   T2."DocDate" orderIdentificationreferenceDate,
       'ACE' "ATZAdditionalInformationCode", '0' "ATZAdditionalInformationText",
       o."NumAtCard" "DeliveryNotereferenceIdentificacion",
       /*convert (varchar (10), (SELECT TOP 1 T2.docduedate  FROM ODLN t2 WHERE T2.DOCENTRY = t1.baseentry), 126) DeliveryNoteDate*/
	   T2."DocDueDate" "DeliveryNoteDate"
FROM OINV o 
			inner join OCRD oc on o."CardCode" = oc."CardCode"
			inner join INV1 T1 ON o."DocEntry" = T1."DocEntry"
			LEFT JOIN (SELECT T22."DocEntry", T22."NumAtCard", T22."DocDate", T22."DocDueDate" FROM ODLN T22) T2 ON T1."BaseEntry" = T2."DocEntry"

WHERE o."DocEntry" = @1; 
