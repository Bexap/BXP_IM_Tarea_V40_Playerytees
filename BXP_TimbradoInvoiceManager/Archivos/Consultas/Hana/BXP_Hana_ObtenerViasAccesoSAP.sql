SELECT B."WordPath" WORD, A."ExcelPath" EXCEL, B."BitmapPath" IMAGENES, 
B."AttachPath" ANEXOS, B."ExtPath" AMPLIACIONES, A."XmlPath" XML 
FROM "OADM" A 
INNER JOIN "OADP" B ON (1=1)