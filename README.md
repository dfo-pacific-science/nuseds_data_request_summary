NuSEDS data request summary

This repository pulls data from the New Salmon Escapement Database System (NuSEDS) Oracle database into the R environment. Access requires a NuSEDS account.
The R script runs a query to retrieve data on species, escapement, year, and area. Salmon count is selected from the escapement data as spawner > return-to-river > unspecified returns. The data is then summarized into a pivot table and line graph by species, year, and area. An Excel is exported into an Outputs folder which includes tabs with a blank metadata, data, pivot table, and graph.
