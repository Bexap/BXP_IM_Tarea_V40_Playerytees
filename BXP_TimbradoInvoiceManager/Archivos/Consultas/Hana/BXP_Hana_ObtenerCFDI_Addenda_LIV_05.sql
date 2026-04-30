select 'DATE_OF_INVOICE' "paymentTermsEvent", 'REFERENCE_AFTER' "PaymentTermsRelationTime", 'BASIC_NET' "netPaymentTermsType",
'DAYS' "timePeriodDue", og."ExtraDays" "DueTime",
'BILL_BACK' "settlementType", 'ALLOWANCE_GLOBAL' "allowanceChargeType",
'AJ' "specialServicesType", 'INVOICE_VALUE' "ratebase",
oi."DiscPrcnt" "Discpercentage"
from OINV oi inner join OCRD oc on oi."CardCode" = oc."CardCode"
inner join OCTG og on oc."GroupNum" = og."GroupNum"
where oi."DocEntry" = @1; 
