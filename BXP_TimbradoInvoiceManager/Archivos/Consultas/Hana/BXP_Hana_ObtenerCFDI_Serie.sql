SELECT SRS."SeriesName" AS "Serie", ENC."CardName"
FROM "O@TO" ENC 
INNER JOIN "NNM1" SRS ON (ENC."Series" = SRS."Series") 
WHERE ENC."DocEntry" = @1; 
