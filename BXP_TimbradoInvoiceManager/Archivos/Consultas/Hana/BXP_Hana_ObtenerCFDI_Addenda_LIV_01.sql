Select left (upper (nn."SeriesName"), 3) "serie", 'SimpleInvoiceType' "RFP_type",
'1.3.1' "RFP_contentVersion",
'AMC8.1' "RFP_documentStructureVersion", 'ORIGINAL' "RFP_documentStatus",
CASE WHEN 'INV' in ('INV', 'DPI') THEN
		'INVOICE'
WHEN 'INV' = 'RIN' THEN
		'DEBIT_NOTE' END "RFPI_EntityType"
FROM OINV oi inner join NNM1 nn on oi."Series" = nn."Series"
WHERE oi."DocEntry" = @1; 
