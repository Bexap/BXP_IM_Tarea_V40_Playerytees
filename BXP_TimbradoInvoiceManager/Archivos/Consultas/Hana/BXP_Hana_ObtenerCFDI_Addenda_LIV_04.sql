SELECT T0."DocCur" "currencyISOCode", T0."DocRate" "RateOfChange", 'BILLING_CURRENCY' "currencyFunction"
FROM OINV T0
WHERE T0."DocEntry" = @1; 