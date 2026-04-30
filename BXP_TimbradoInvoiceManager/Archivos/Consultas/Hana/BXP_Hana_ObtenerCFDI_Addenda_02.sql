Select 'SimpleInvoiceLineItemType' "lineItemSimpleInvoiceLineItemType",
o."DocNum" "gtin", 'BUYER_ASSIGNED' "alternateTradeItemIdentificationtype",
it."ItemCode" "alternateTradeItemIdentificationnum",
'ES' "tradeItemDescriptionInformationlanguage",
left (i."FreeTxt", 35) "tradeItemDescriptionInformationlongText",
ou."UgpCode" "unitOfMeasure", i."Quantity" "invoicedQuantity",
i."Price" grossPrice, 
i."Price" - (i."Price" * (i."DiscPrcnt"/100)) "netPrice",
'ON' "AdditionalInformationreferenceIdentificationtype",
'VAT' "taxTypeDescription", 
i."VatPrcnt" "taxPercentage", 
i."VatSum" "taxAmount",
i."Price" * i."Quantity" "totalLineAmountGrossAmount",
i."LineTotal" - (i."LineTotal" * (i."DiscPrcnt"/100)) "totalLineAmountNetAmount", i."LineTotal", i."VisOrder" + 1 "VisOrder"
from INV1 i inner join OINV o on i."DocEntry" = o."DocEntry"  
            inner join OCRD oc on o."CardCode" = oc."CardCode"
            inner join OITM it on i."ItemCode" = it."ItemCode"
			inner join OUGP ou ON it."UgpEntry" = ou."UgpEntry" 
WHERE o."DocEntry" = @1; 

