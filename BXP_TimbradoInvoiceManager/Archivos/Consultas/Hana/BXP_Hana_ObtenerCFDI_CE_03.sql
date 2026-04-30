select n1."StreetB", n1."StreetNoB", n1."BlockB", n1."CityB", n1."CountyB", n1."StateB", 
       /*CASE WHEN n1."CountryB" = 'US' THEN 'USA' ELSE CASE WHEN n1."CountryB" = 'GP' THEN 'GLP' ELSE n1."CountryB" END END "CountryB", n1."ZipCodeB"*/
       CASE WHEN n1."CountryB" = 'US' THEN 'USA' ELSE CASE WHEN n1."CountryB" = 'GP' THEN 'GLP' ELSE IFNULL(T0."ISO3Code", n1."CountryB") END END "CountryB", n1."ZipCodeB"
from OINV oi inner join INV12 n1 on oi."DocEntry" = n1."DocEntry" 
INNER JOIN OCRY T0 ON n1."CountryB" = T0."Code"
where n1."DocEntry" = @1  
