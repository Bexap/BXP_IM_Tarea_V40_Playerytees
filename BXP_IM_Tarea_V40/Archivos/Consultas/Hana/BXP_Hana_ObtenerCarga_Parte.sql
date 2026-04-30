SELECT 
FNL."DocEntry" AS "Codigo", 
FNL."LineNum" AS "LineaConcepto", 
FNL."CodigoPoS" AS "CodigoPoS", 
FNL."NoIdentificacion" AS "ParteSerieLote", 
FNL."ItemCode" AS "ItemCode",
FNL."Cantidad" AS "Cantidad", 
FNL."CodUnidad" AS "CodUnidad", 
FNL."DesUnidad" AS "DesUnidad", 
FNL."Descripcion" AS "Descripcion", 
FNL."PrecioUnitario" AS "PrecioUnitario", 
(FNL."PrecioUnitario" * FNL."Cantidad") AS "Importe"
FROM ( 
	-- Lotes 
	SELECT 
	ENC."DocEntry" AS "DocEntry", 
	DET."LineNum" AS "LineNum", 
	IFNULL(ART."U_BXP_CLVPRODSRV", '') AS "CodigoPoS", 
	IFNULL(SER."U_BXP_PEDIMENTO",'') AS "NoIdentificacion", 
	IFNULL(ART."ItemCode",'') AS "ItemCode", 
	ABS(INVD."Quantity") AS "Cantidad", 
	/*CASE WHEN IFNULL(CON."U_BXP_INM_CPUM", '01') = '01' THEN IFNULL(ART."U_BXP_INM_CVUD", '') 
		 WHEN IFNULL(CON."U_BXP_INM_CPUM", '01') = '02' THEN IFNULL(ART."SalUnitMsr", '') 
		 WHEN IFNULL(CON."U_BXP_INM_CPUM", '01') = '03' THEN IFNULL(DET."UomCode", '') 
		 WHEN IFNULL(CON."U_BXP_INM_CPUM", '01') = '04' THEN IFNULL(UAR."U_BXP_INM_CVUD", '') 
		 ELSE IFNULL(ART."U_BXP_INM_CVUD", '') 
	END AS "CodUnidad", */
	ART."U_BXP_CLVUND" AS "CodUnidad",
	CASE WHEN IFNULL(CON."U_BXP_INM_CPUM", '01') = '01' THEN (IFNULL((SELECT AUX."U_BXP_CFDI_NOMU" FROM "@BXP_CFDI_CAT_CLVUND" AUX 
																	  WHERE AUX."U_BXP_CFDI_CLVU" = IFNULL(ART."U_BXP_INM_CVUD", '')), '')) 
		 WHEN IFNULL(CON."U_BXP_INM_CPUM", '01') = '02' THEN (IFNULL((SELECT AUX."U_BXP_CFDI_NOMU" FROM "@BXP_CFDI_CAT_CLVUND" AUX 
		 															  WHERE AUX."U_BXP_CFDI_CLVU" = IFNULL(ART."SalUnitMsr", '')), '')) 
		 WHEN IFNULL(CON."U_BXP_INM_CPUM", '01') = '03' THEN (IFNULL((SELECT AUX."U_BXP_CFDI_NOMU" FROM "@BXP_CFDI_CAT_CLVUND" AUX 
		 															  WHERE AUX."U_BXP_CFDI_CLVU" = IFNULL(DET."UomCode", '')), '')) 
		 WHEN IFNULL(CON."U_BXP_INM_CPUM", '01') = '04' THEN (IFNULL((SELECT AUX."U_BXP_CFDI_NOMU" FROM "@BXP_CFDI_CAT_CLVUND" AUX 
		 															  WHERE AUX."U_BXP_CFDI_CLVU" = IFNULL(UAR."U_BXP_INM_CVUD", '')), '')) 
		 ELSE (IFNULL((SELECT AUX."U_BXP_CFDI_NOMU" FROM "@BXP_CFDI_CAT_CLVUND" AUX WHERE AUX."U_BXP_CFDI_CLVU" = IFNULL(ART."U_BXP_INM_CVUD", '')), '')) 
	END AS "DesUnidad", 
	/*('Lote:' || IFNULL(SER."U_BXP_PEDIMENTO",'') 
	|| 
	CASE WHEN LENGTH(IFNULL(SER."MnfSerial",'')) > 0 THEN (' Att1:' || IFNULL(SER."MnfSerial",'')) 
	ELSE '' END 
	|| 
	CASE WHEN LENGTH(IFNULL(SER."LotNumber",'')) > 0 THEN (' Att2:' || IFNULL(SER."LotNumber",'')) 
	ELSE '' END)  AS "Descripcion", */
		ART."ItemName" AS "Descripcion",
	ROUND(DET."PriceBefDi", 6) AS "PrecioUnitario" 
	FROM "O@TO" ENC 
	INNER JOIN "@TO1" DET  ON ENC."DocEntry" = DET."DocEntry" 
	LEFT OUTER JOIN "INV1" DET_AUX  ON DET."BaseEntry" = DET_AUX."DocEntry" AND DET."BaseLine" = DET_AUX."LineNum" AND DET."BaseType" = DET_AUX."ObjType" 
	INNER JOIN "OITM" ART  ON DET."ItemCode" = ART."ItemCode" 
	LEFT OUTER JOIN "OUOM" UAR ON (ART."UgpEntry" = UAR."UomEntry") 
	INNER JOIN "OITL" INVE  ON 
		CASE WHEN IFNULL(DET_AUX."BaseEntry",-1) < 0 THEN 
			CASE 
				WHEN IFNULL(DET."BaseEntry",-1) < 0 THEN DET."DocEntry" 
				ELSE 
					CASE WHEN DET."BaseType" NOT IN ('15','16','13','14','203') THEN DET."DocEntry" ELSE DET."BaseEntry" END 
			END 
		ELSE 
			IFNULL(DET_AUX."BaseEntry",-1) 
		END = INVE."DocEntry" 
		AND 
		CASE WHEN IFNULL(DET_AUX."BaseEntry",-1) < 0 THEN 
				CASE 
					WHEN IFNULL(DET."BaseEntry",-1) < 0 THEN DET."LineNum" 
					ELSE 
						CASE WHEN DET."BaseType" NOT IN ('15','16','13','14','203') THEN DET."LineNum" ELSE DET."BaseLine"  END 
				END 
		ELSE 
			DET_AUX."BaseLine" 
		END = INVE."DocLine" 
		AND 
		CASE WHEN IFNULL(DET_AUX."BaseEntry",-1) < 0 THEN 
				CASE 
					WHEN IFNULL(DET."BaseEntry",-1) < 0 THEN DET."ObjType"   
					ELSE 
						CASE WHEN DET."BaseType" NOT IN ('15','16','13','14','203') THEN DET."ObjType" ELSE DET."BaseType" END    
				END 
		ELSE 
			DET_AUX."BaseType" 
		END = INVE."DocType" 
		AND INVE."StockEff" = 1 AND INVE."ManagedBy" = '10000044' 
	INNER JOIN "ITL1" INVD  ON INVE."LogEntry" = INVD."LogEntry" 
	INNER JOIN "OBTN" SER  ON INVD."SysNumber" = SER."SysNumber" AND INVD."ItemCode" = SER."ItemCode" 
	LEFT OUTER JOIN "@BXP_INM_CONFIG" CON ON (CON."Code" = 'CON') 
	WHERE 
	(ART."ManBtchNum" = 'Y') AND DET."TreeType" IN ('S','N','P') 
	AND 
	ENC."DocEntry" = @1  
	
	UNION ALL
	
	--Series
	SELECT
	ENC."DocEntry" AS "DocEntry",
	DET."LineNum" AS "LineNum", 
	IFNULL(ART."U_BXP_CLVPRODSRV", '') AS "CodigoPoS", 
	IFNULL(SER."U_BXP_PEDIMENTO",'') AS "NoIdentificacion",
	IFNULL(ART."ItemCode",'') AS "ItemCode", 
	ABS(INVD."Quantity") AS "Cantidad", 
	/*CASE WHEN IFNULL(CON."U_BXP_INM_CPUM", '01') = '01' THEN IFNULL(ART."U_BXP_INM_CVUD", '') 
		 WHEN IFNULL(CON."U_BXP_INM_CPUM", '01') = '02' THEN IFNULL(ART."SalUnitMsr", '') 
		 WHEN IFNULL(CON."U_BXP_INM_CPUM", '01') = '03' THEN IFNULL(DET."UomCode", '') 
		 WHEN IFNULL(CON."U_BXP_INM_CPUM", '01') = '04' THEN IFNULL(UAR."U_BXP_INM_CVUD", '') 
		 ELSE IFNULL(ART."U_BXP_INM_CVUD", '') 
	END AS "CodUnidad", */
	ART."U_BXP_CLVUND" AS "CodUnidad",
	CASE WHEN IFNULL(CON."U_BXP_INM_CPUM", '01') = '01' THEN (IFNULL((SELECT AUX."U_BXP_CFDI_NOMU" FROM "@BXP_CFDI_CAT_CLVUND" AUX 
																	  WHERE AUX."U_BXP_CFDI_CLVU" = IFNULL(ART."U_BXP_INM_CVUD", '')), '')) 
		 WHEN IFNULL(CON."U_BXP_INM_CPUM", '01') = '02' THEN (IFNULL((SELECT AUX."U_BXP_CFDI_NOMU" FROM "@BXP_CFDI_CAT_CLVUND" AUX 
		 															  WHERE AUX."U_BXP_CFDI_CLVU" = IFNULL(ART."SalUnitMsr", '')), '')) 
		 WHEN IFNULL(CON."U_BXP_INM_CPUM", '01') = '03' THEN (IFNULL((SELECT AUX."U_BXP_CFDI_NOMU" FROM "@BXP_CFDI_CAT_CLVUND" AUX 
		 															  WHERE AUX."U_BXP_CFDI_CLVU" = IFNULL(DET."UomCode", '')), '')) 
		 WHEN IFNULL(CON."U_BXP_INM_CPUM", '01') = '04' THEN (IFNULL((SELECT AUX."U_BXP_CFDI_NOMU" FROM "@BXP_CFDI_CAT_CLVUND" AUX 
		 															  WHERE AUX."U_BXP_CFDI_CLVU" = IFNULL(UAR."U_BXP_INM_CVUD", '')), '')) 
		 ELSE (IFNULL((SELECT AUX."U_BXP_CFDI_NOMU" FROM "@BXP_CFDI_CAT_CLVUND" AUX WHERE AUX."U_BXP_CFDI_CLVU" = IFNULL(ART."U_BXP_INM_CVUD", '')), '')) 
	END AS "DesUnidad", 
	/*'Serie:' || IFNULL(SER."U_BXP_PEDIMENTO",'')
	||
	CASE WHEN LENGTH(IFNULL(SER."MnfSerial",'')) > 0 THEN (' Att1:' || IFNULL(SER."MnfSerial",''))
	ELSE '' END
	||
	CASE WHEN LENGTH(IFNULL(SER."LotNumber",'')) > 0 THEN (' Att2:' || IFNULL(SER."LotNumber",''))
	ELSE '' END  AS "Descripcion", */
		ART."ItemName" AS "Descripcion",
	ROUND(DET."PriceBefDi", 6) AS "PrecioUnitario" 
	FROM "O@TO" ENC 
	INNER JOIN "@TO1" DET  ON ENC."DocEntry" = DET."DocEntry"
	LEFT OUTER JOIN "INV1" DET_AUX  ON DET."BaseEntry" = DET_AUX."DocEntry" AND DET."BaseLine" = DET_AUX."LineNum" AND DET."BaseType" = DET_AUX."ObjType"
	INNER JOIN "OITM" ART  ON DET."ItemCode" = ART."ItemCode" 
	LEFT OUTER JOIN "OUOM" UAR ON (ART."UgpEntry" = UAR."UomEntry") 
	INNER JOIN "OITL" INVE  ON 
		CASE WHEN IFNULL(DET_AUX."BaseEntry",-1) < 0 THEN
			CASE 
				WHEN IFNULL(DET."BaseEntry",-1) < 0 THEN DET."DocEntry" 
				ELSE 
					CASE WHEN DET."BaseType" NOT IN ('15','16','13','14','203') THEN DET."DocEntry" ELSE DET."BaseEntry" END 
			END 
		ELSE
			IFNULL(DET_AUX."BaseEntry",-1)
		END = INVE."DocEntry"
		AND
		CASE WHEN IFNULL(DET_AUX."BaseEntry",-1) < 0 THEN
				CASE 
					WHEN IFNULL(DET."BaseEntry",-1) < 0 THEN DET."LineNum"  
					ELSE 
						CASE WHEN DET."BaseType" NOT IN ('15','16','13','14','203') THEN DET."LineNum" ELSE DET."BaseLine"  END  
				END 
		ELSE
			DET_AUX."BaseLine" 
		END = INVE."DocLine"
		AND
		CASE WHEN IFNULL(DET_AUX."BaseEntry",-1) < 0 THEN
				CASE 
					WHEN IFNULL(DET."BaseEntry",-1) < 0 THEN DET."ObjType"   
					ELSE 
						CASE WHEN DET."BaseType" NOT IN ('15','16','13','14','203') THEN DET."ObjType" ELSE DET."BaseType" END    
				END 
		ELSE
			DET_AUX."BaseType" 
		END = INVE."DocType" 
		AND INVE."StockEff" = 1 AND INVE."ManagedBy" = '10000045'
	INNER JOIN "ITL1" INVD  ON INVE."LogEntry" = INVD."LogEntry"
	INNER JOIN "OSRN" SER  ON INVD."SysNumber" = SER."SysNumber" AND INVD."ItemCode" = SER."ItemCode" 
	LEFT OUTER JOIN "@BXP_INM_CONFIG" CON ON (CON."Code" = 'CON') 
	WHERE
	(ART."ManSerNum"  = 'Y') AND DET."TreeType" IN ('S','N','P')
	AND
	ENC."DocEntry" = @1  

	UNION ALL
	
	-- Kits sin series ni lotes
	SELECT
	ENC."DocEntry" AS "DocEntry",
	IFNULL((SELECT AUX."LineNum" FROM "INV1" AUX  WHERE AUX."DocEntry" = ENC."DocEntry" AND AUX."TreeType" = 'S' AND AUX."VisOrder" < DET."VisOrder")
	,-1) AS "LineNum", 
	IFNULL(ART."U_BXP_CLVPRODSRV", '') AS "CodigoPoS", 
	DET."ItemCode" AS "NoIdentificacion",
		IFNULL(ART."ItemCode",'') AS "ItemCode", 
	ABS(DET."Quantity") AS "Cantidad", 
	CASE WHEN IFNULL(CON."U_BXP_INM_CPUM", '01') = '01' THEN IFNULL(ART."U_BXP_INM_CVUD", '') 
		 WHEN IFNULL(CON."U_BXP_INM_CPUM", '01') = '02' THEN IFNULL(ART."SalUnitMsr", '') 
		 WHEN IFNULL(CON."U_BXP_INM_CPUM", '01') = '03' THEN IFNULL(DET."UomCode", '') 
		 WHEN IFNULL(CON."U_BXP_INM_CPUM", '01') = '04' THEN IFNULL(UAR."U_BXP_INM_CVUD", '') 
		 ELSE IFNULL(ART."U_BXP_INM_CVUD", '') 
	END AS "CodUnidad", 
	CASE WHEN IFNULL(CON."U_BXP_INM_CPUM", '01') = '01' THEN (IFNULL((SELECT AUX."U_BXP_CFDI_NOMU" FROM "@BXP_CFDI_CAT_CLVUND" AUX 
																	  WHERE AUX."U_BXP_CFDI_CLVU" = IFNULL(ART."U_BXP_INM_CVUD", '')), '')) 
		 WHEN IFNULL(CON."U_BXP_INM_CPUM", '01') = '02' THEN (IFNULL((SELECT AUX."U_BXP_CFDI_NOMU" FROM "@BXP_CFDI_CAT_CLVUND" AUX 
		 															  WHERE AUX."U_BXP_CFDI_CLVU" = IFNULL(ART."SalUnitMsr", '')), '')) 
		 WHEN IFNULL(CON."U_BXP_INM_CPUM", '01') = '03' THEN (IFNULL((SELECT AUX."U_BXP_CFDI_NOMU" FROM "@BXP_CFDI_CAT_CLVUND" AUX 
		 															  WHERE AUX."U_BXP_CFDI_CLVU" = IFNULL(DET."UomCode", '')), '')) 
		 WHEN IFNULL(CON."U_BXP_INM_CPUM", '01') = '04' THEN (IFNULL((SELECT AUX."U_BXP_CFDI_NOMU" FROM "@BXP_CFDI_CAT_CLVUND" AUX 
		 															  WHERE AUX."U_BXP_CFDI_CLVU" = IFNULL(UAR."U_BXP_INM_CVUD", '')), '')) 
		 ELSE (IFNULL((SELECT AUX."U_BXP_CFDI_NOMU" FROM "@BXP_CFDI_CAT_CLVUND" AUX WHERE AUX."U_BXP_CFDI_CLVU" = IFNULL(ART."U_BXP_INM_CVUD", '')), '')) 
	END AS "DesUnidad", 
	/*DET."Dscription" AS "Descripcion", */
		ART."ItemName" AS "Descripcion",
	0 AS "PrecioUnitario" 
	FROM "O@TO" ENC 
	INNER JOIN "@TO1" DET  ON ENC."DocEntry" = DET."DocEntry"
	INNER JOIN "OITM" ART  ON DET."ItemCode" = ART."ItemCode" 
	LEFT OUTER JOIN "OUOM" UAR ON (ART."UgpEntry" = UAR."UomEntry") 
	LEFT OUTER JOIN "@BXP_INM_CONFIG" CON ON (CON."Code" = 'CON') 
	WHERE
	(ART."ManBtchNum" = 'N' AND ART."ManSerNum" = 'N') AND DET."TreeType" IN ('I')
	AND
	ENC."DocEntry" = @1  
	
	UNION ALL 
	
	--Kit con Lotes
	SELECT
	ENC."DocEntry" AS "DocEntry",
	IFNULL((SELECT AUX."LineNum" FROM "INV1" AUX  WHERE AUX."DocEntry" = ENC."DocEntry" AND AUX."TreeType" = 'S' AND AUX."VisOrder" < DET."VisOrder")
	,-1) AS "LineNum", 
	IFNULL(ART."U_BXP_CLVPRODSRV", '') AS "CodigoPoS", 
	DET."ItemCode" || '/' || IFNULL(SER."U_BXP_PEDIMENTO",'') AS "NoIdentificacion",
		IFNULL(ART."ItemCode",'') AS "ItemCode", 
	ABS(INVD."Quantity") AS "Cantidad", 
	CASE WHEN IFNULL(CON."U_BXP_INM_CPUM", '01') = '01' THEN IFNULL(ART."U_BXP_INM_CVUD", '') 
		 WHEN IFNULL(CON."U_BXP_INM_CPUM", '01') = '02' THEN IFNULL(ART."SalUnitMsr", '') 
		 WHEN IFNULL(CON."U_BXP_INM_CPUM", '01') = '03' THEN IFNULL(DET."UomCode", '') 
		 WHEN IFNULL(CON."U_BXP_INM_CPUM", '01') = '04' THEN IFNULL(UAR."U_BXP_INM_CVUD", '') 
		 ELSE IFNULL(ART."U_BXP_INM_CVUD", '') 
	END AS "CodUnidad", 
	CASE WHEN IFNULL(CON."U_BXP_INM_CPUM", '01') = '01' THEN (IFNULL((SELECT AUX."U_BXP_CFDI_NOMU" FROM "@BXP_CFDI_CAT_CLVUND" AUX 
																	  WHERE AUX."U_BXP_CFDI_CLVU" = IFNULL(ART."U_BXP_INM_CVUD", '')), '')) 
		 WHEN IFNULL(CON."U_BXP_INM_CPUM", '01') = '02' THEN (IFNULL((SELECT AUX."U_BXP_CFDI_NOMU" FROM "@BXP_CFDI_CAT_CLVUND" AUX 
		 															  WHERE AUX."U_BXP_CFDI_CLVU" = IFNULL(ART."SalUnitMsr", '')), '')) 
		 WHEN IFNULL(CON."U_BXP_INM_CPUM", '01') = '03' THEN (IFNULL((SELECT AUX."U_BXP_CFDI_NOMU" FROM "@BXP_CFDI_CAT_CLVUND" AUX 
		 															  WHERE AUX."U_BXP_CFDI_CLVU" = IFNULL(DET."UomCode", '')), '')) 
		 WHEN IFNULL(CON."U_BXP_INM_CPUM", '01') = '04' THEN (IFNULL((SELECT AUX."U_BXP_CFDI_NOMU" FROM "@BXP_CFDI_CAT_CLVUND" AUX 
		 															  WHERE AUX."U_BXP_CFDI_CLVU" = IFNULL(UAR."U_BXP_INM_CVUD", '')), '')) 
		 ELSE (IFNULL((SELECT AUX."U_BXP_CFDI_NOMU" FROM "@BXP_CFDI_CAT_CLVUND" AUX WHERE AUX."U_BXP_CFDI_CLVU" = IFNULL(ART."U_BXP_INM_CVUD", '')), '')) 
	END AS "DesUnidad", 
	/*DET."Dscription"  || 
	'Lote:' || IFNULL(SER."U_BXP_PEDIMENTO",'')
	||
	CASE WHEN LENGTH(IFNULL(SER."MnfSerial",'')) > 0 THEN (' Att1:' || IFNULL(SER."MnfSerial",''))
	ELSE '' END
	||
	CASE WHEN LENGTH(IFNULL(SER."LotNumber",'')) > 0 THEN (' Att2:' || IFNULL(SER."LotNumber",''))
	ELSE '' END  AS "Descripcion", */
		ART."ItemName" AS "Descripcion",
	0 AS "PrecioUnitario" 
	FROM "O@TO" ENC 
	INNER JOIN "@TO1" DET  ON ENC."DocEntry" = DET."DocEntry"
	LEFT OUTER JOIN "INV1" DET_AUX  ON DET."BaseEntry" = DET_AUX."DocEntry" AND DET."BaseLine" = DET_AUX."LineNum" AND DET."BaseType" = DET_AUX."ObjType"
	INNER JOIN "OITM" ART  ON DET."ItemCode" = ART."ItemCode" 
	LEFT OUTER JOIN "OUOM" UAR ON (ART."UgpEntry" = UAR."UomEntry") 
	INNER JOIN "OITL" INVE  ON 
	CASE WHEN IFNULL(DET_AUX."BaseEntry",-1) < 0 THEN
			CASE 
				WHEN IFNULL(DET."BaseEntry",-1) < 0 THEN DET."DocEntry" 
				ELSE 
					CASE WHEN DET."BaseType" NOT IN ('15','16','13','14','203') THEN DET."DocEntry" ELSE DET."BaseEntry" END 
			END 
		ELSE
			IFNULL(DET_AUX."BaseEntry",-1)
		END = INVE."DocEntry"
		AND
		CASE WHEN IFNULL(DET_AUX."BaseEntry",-1) < 0 THEN
				CASE 
					WHEN IFNULL(DET."BaseEntry",-1) < 0 THEN DET."LineNum"  
					ELSE 
						CASE WHEN DET."BaseType" NOT IN ('15','16','13','14','203') THEN DET."LineNum" ELSE DET."BaseLine"  END  
				END 
		ELSE
			DET_AUX."BaseLine" 
		END = INVE."DocLine"
		AND
		CASE WHEN IFNULL(DET_AUX."BaseEntry",-1) < 0 THEN
				CASE 
					WHEN IFNULL(DET."BaseEntry",-1) < 0 THEN DET."ObjType"   
					ELSE 
						CASE WHEN DET."BaseType" NOT IN ('15','16','13','14','203') THEN DET."ObjType" ELSE DET."BaseType" END    
				END 
		ELSE 
			DET_AUX."BaseType" 
		END = INVE."DocType" 	
		AND INVE."StockEff" = 1 AND INVE."ManagedBy" = '10000044' 
	INNER JOIN "ITL1" INVD  ON INVE."LogEntry" = INVD."LogEntry" 
	INNER JOIN "OBTN" SER  ON INVD."SysNumber" = SER."SysNumber" AND INVD."ItemCode" = SER."ItemCode"  
	LEFT OUTER JOIN "@BXP_INM_CONFIG" CON ON (CON."Code" = 'CON') 
	WHERE 
	(ART."ManBtchNum" = 'Y') AND DET."TreeType" IN ('I') 
	AND 
	ENC."DocEntry" = @1 
	
	UNION ALL 
	
	-- Kits con Series 
	SELECT 
	ENC."DocEntry" AS "DocEntry", 
	IFNULL((SELECT AUX."LineNum" FROM "INV1" AUX  WHERE AUX."DocEntry" = ENC."DocEntry" AND AUX."TreeType" = 'S' AND AUX."VisOrder" < DET."VisOrder") 
	,-1) AS "LineNum", 
	IFNULL(ART."U_BXP_CLVPRODSRV", '') AS "CodigoPoS", 
	DET."ItemCode" || '/' || IFNULL(SER."U_BXP_PEDIMENTO",'') AS "NoIdentificacion", 
		IFNULL(ART."ItemCode",'') AS "ItemCode", 
	ABS(INVD."Quantity") AS "Cantidad", 
	CASE WHEN IFNULL(CON."U_BXP_INM_CPUM", '01') = '01' THEN IFNULL(ART."U_BXP_INM_CVUD", '') 
		 WHEN IFNULL(CON."U_BXP_INM_CPUM", '01') = '02' THEN IFNULL(ART."SalUnitMsr", '') 
		 WHEN IFNULL(CON."U_BXP_INM_CPUM", '01') = '03' THEN IFNULL(DET."UomCode", '') 
		 WHEN IFNULL(CON."U_BXP_INM_CPUM", '01') = '04' THEN IFNULL(UAR."U_BXP_INM_CVUD", '') 
		 ELSE IFNULL(ART."U_BXP_INM_CVUD", '') 
	END AS "CodUnidad", 
	CASE WHEN IFNULL(CON."U_BXP_INM_CPUM", '01') = '01' THEN (IFNULL((SELECT AUX."U_BXP_CFDI_NOMU" FROM "@BXP_CFDI_CAT_CLVUND" AUX 
																	  WHERE AUX."U_BXP_CFDI_CLVU" = IFNULL(ART."U_BXP_INM_CVUD", '')), '')) 
		 WHEN IFNULL(CON."U_BXP_INM_CPUM", '01') = '02' THEN (IFNULL((SELECT AUX."U_BXP_CFDI_NOMU" FROM "@BXP_CFDI_CAT_CLVUND" AUX 
		 															  WHERE AUX."U_BXP_CFDI_CLVU" = IFNULL(ART."SalUnitMsr", '')), '')) 
		 WHEN IFNULL(CON."U_BXP_INM_CPUM", '01') = '03' THEN (IFNULL((SELECT AUX."U_BXP_CFDI_NOMU" FROM "@BXP_CFDI_CAT_CLVUND" AUX 
		 															  WHERE AUX."U_BXP_CFDI_CLVU" = IFNULL(DET."UomCode", '')), '')) 
		 WHEN IFNULL(CON."U_BXP_INM_CPUM", '01') = '04' THEN (IFNULL((SELECT AUX."U_BXP_CFDI_NOMU" FROM "@BXP_CFDI_CAT_CLVUND" AUX 
		 															  WHERE AUX."U_BXP_CFDI_CLVU" = IFNULL(UAR."U_BXP_INM_CVUD", '')), '')) 
		 ELSE (IFNULL((SELECT AUX."U_BXP_CFDI_NOMU" FROM "@BXP_CFDI_CAT_CLVUND" AUX WHERE AUX."U_BXP_CFDI_CLVU" = IFNULL(ART."U_BXP_INM_CVUD", '')), '')) 
	END AS "DesUnidad",  
	/*DET."Dscription"  || 
	'Serie:' || IFNULL(SER."U_BXP_PEDIMENTO",'') 
	|| 
	CASE WHEN LENGTH(IFNULL(SER."MnfSerial",'')) > 0 THEN (' Att1:' || IFNULL(SER."MnfSerial",'')) 
	ELSE '' END 
	|| 
	CASE WHEN LENGTH(IFNULL(SER."LotNumber",'')) > 0 THEN (' Att2:' || IFNULL(SER."LotNumber",'')) 
	ELSE '' END  AS "Descripcion", */
		ART."ItemName" AS "Descripcion",
	0 AS "PrecioUnitario" 
	FROM "O@TO" ENC 
	INNER JOIN "@TO1" DET  ON ENC."DocEntry" = DET."DocEntry" 
	LEFT OUTER JOIN "INV1" DET_AUX  ON DET."BaseEntry" = DET_AUX."DocEntry" AND DET."BaseLine" = DET_AUX."LineNum" AND DET."BaseType" = DET_AUX."ObjType" 
	INNER JOIN "OITM" ART  ON DET."ItemCode" = ART."ItemCode" 
	LEFT OUTER JOIN "OUOM" UAR ON (ART."UgpEntry" = UAR."UomEntry") 
	INNER JOIN "OITL" INVE  ON 
	CASE WHEN IFNULL(DET_AUX."BaseEntry",-1) < 0 THEN 
			CASE 
				WHEN IFNULL(DET."BaseEntry",-1) < 0 THEN DET."DocEntry" 
				ELSE 
					CASE WHEN DET."BaseType" NOT IN ('15','16','13','14','203') THEN DET."DocEntry" ELSE DET."BaseEntry" END 
			END 
		ELSE 
			IFNULL(DET_AUX."BaseEntry",-1) 
		END = INVE."DocEntry" 
		AND 
		CASE WHEN IFNULL(DET_AUX."BaseEntry",-1) < 0 THEN 
				CASE 
					WHEN IFNULL(DET."BaseEntry",-1) < 0 THEN DET."LineNum" 
					ELSE 
						CASE WHEN DET."BaseType" NOT IN ('15','16','13','14','203') THEN DET."LineNum" ELSE DET."BaseLine"  END 
				END 
		ELSE 
			DET_AUX."BaseLine" 
		END = INVE."DocLine" 
		AND 
		CASE WHEN IFNULL(DET_AUX."BaseEntry",-1) < 0 THEN 
				CASE 
					WHEN IFNULL(DET."BaseEntry",-1) < 0 THEN DET."ObjType" 
					ELSE 
						CASE WHEN DET."BaseType" NOT IN ('15','16','13','14','203') THEN DET."ObjType" ELSE DET."BaseType" END 
				END 
		ELSE 
			DET_AUX."BaseType" 
		END = INVE."DocType" 
		AND INVE."StockEff" = 1 AND INVE."ManagedBy" = '10000045' 
	INNER JOIN "ITL1" INVD  ON INVE."LogEntry" = INVD."LogEntry" 
	INNER JOIN "OSRN" SER  ON INVD."SysNumber" = SER."SysNumber" AND INVD."ItemCode" = SER."ItemCode" 
	LEFT OUTER JOIN "@BXP_INM_CONFIG" CON ON (CON."Code" = 'CON') 
	WHERE 
	(ART."ManSerNum" = 'Y') AND DET."TreeType" IN ('I') 
	AND 
	ENC."DocEntry" = @1   
) FNL 
--WHERE 
--FNL."LineNum" = @2 
ORDER BY FNL."DocEntry", FNL."LineNum"; 
