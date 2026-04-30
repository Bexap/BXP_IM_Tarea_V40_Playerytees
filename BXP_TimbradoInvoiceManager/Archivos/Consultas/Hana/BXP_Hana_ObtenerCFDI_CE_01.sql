select n1."ItemCode" "NoIdentificacion",
       it."U_BXP_FRAARENCELARIA" "FraccionArancelaria",
		sum (n1."U_BXP_CANTADUANA") "CantidadAduana",
		n1."U_BXP_UMEDADUANA" "UnidadAduana",
		max (n1."TotalFrgn" / n1."U_BXP_CANTADUANA") "ValorUnitarioAduana",
		sum (n1."TotalFrgn") ValorDolares,
		oi."SysRate",
		IFNULL(mr."FirmName", '') Marca, NULL Modelo, NULL SubModelo, NULL NumeroSerie 
		, min(n1."LineNum") "LineNum"
		from OINV oi inner join INV1 n1
			on oi."DocEntry" = n1."DocEntry"   and  n1."TreeType" <>'I'
		left outer join OITM it
			on n1."ItemCode" = it."ItemCode"
		left outer join OMRC mr
			on it."FirmCode" = mr."FirmCode"
		where n1."DocEntry" = @1  
		group by N1."SubCatNum", n1."ItemCode",
		it."U_BXP_FRAARENCELARIA", n1."U_BXP_UMEDADUANA", oi."SysRate", mr."FirmName";