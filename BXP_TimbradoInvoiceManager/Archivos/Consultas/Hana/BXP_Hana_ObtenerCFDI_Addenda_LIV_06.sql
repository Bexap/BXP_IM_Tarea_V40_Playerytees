select 'SimpleInvoiceLineItemType' "lineItemSimpleInvoiceLineItemType",
I."ItemCode" "gtin", 'BUYER_ASSIGNED' "alternateTradeItemIdentificationtype",
I."SubCatNum" "alternateTradeItemIdentificationnum",
'ES' "tradeItemDescriptionInformationlanguage",
left (i."Dscription", 35) "tradeItemDescriptionInformationlongText",
it."SalUnitMsr" "unitOfMeasure", 
i."Quantity" "invoicedQuantity",
i."PriceBefDi" "grossPrice", 
i."Price" "netPrice",

'ON' "AdditionalInformationreferenceIdentificationtype",
'VAT' "taxTypeDescription", i."VatPrcnt" "taxPercentage", i."VatSum" "taxAmount",
i."PriceBefDi" * i."Quantity" "totalLineAmountGrossAmount",
i."Price" * i."Quantity" "totalLineAmountNetAmount", 
i."LineTotal" "LineTotal",
i."VisOrder" + 1 "VisOrder"
		--, DL.*
		from INV1 i 
			inner join OINV o on i."DocEntry" = o."DocEntry" 
			inner join OCRD oc on o."CardCode" = oc."CardCode"
			inner join OITM it on i."ItemCode" = it."ItemCode"
where o."DocEntry" = @1
ORDER BY i."VisOrder"; 
