select oc."GlblLocNum" "buyergln", oc."OwnerIdNum" "personOrDepartment", '0000000091067'  "sellergln",
'SELLER_ASSIGNED_IDENTIFIER_FOR_A_PARTY' "selleralternatePartyIdentificationtype",
oc."OwnerIdNum" "selleralternatePartyIdentificationNumber"
from OINV oi inner join OCRD oc on oi."CardCode" = oc."CardCode",
OADM OA, ADM1 dm1
where oi."DocEntry" =  @1;