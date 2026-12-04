# Extract data from NuSEDS (production) z$_temp_detailed_sen_vw
# Calculate and select counts, pivot and produce graph over time counts

# Jennifer Jung, 2026-09-21
# updates by EA 2026-11-27

# use R project working directory instead
#setwd(dirname(rstudioapi::getActiveDocumentContext()$path))

# Load the libraries
library(DBI)
library(ROracle)
library(tidyverse)
library(ggplot2)
library(openxlsx2)

## Make .Renviron if needed ----
#install.packages("usethis") # Install if you don't have it
#or just load the package
library(usethis)
#usethis::edit_r_environ(scope = "user")
# use project working directory
# only needed the first time
usethis::edit_r_environ(scope = "project")

# Add credentials to the .Renviron
# user=""
# pass=""
# Note: no spaces around '=' and a blank line at the end

# only needed the first time
# Add .Renviron to git ignore if not already there
#usethis::edit_git_ignore(scope = "project")



## 1. Retrieve data from NuSEDS production database ----
# Initialize the Oracle driver
drv <- dbDriver("Oracle")

# Connect to database
con <- dbConnect(drv, username = Sys.getenv("user"), password = Sys.getenv("pass"), dbname = Sys.getenv("prod_db"))

# Retrieve data for analysis
# modify these parameters as needed for individual requests (area, year, species etc)
# Define SQL query
SQLquery <- "
  SELECT area, species, analysis_yr, natural_adult_spawners, natural_jack_spawners, natural_spawners_total, tot_adult_ret_river, tot_jack_ret_river, total_return_to_river, unspecified_returns, no_inspections_used
  FROM NUSEDS_RPT.Z$_TEMP_DETAILED_SEN_VW
  WHERE area in ('11','12','13','15','16','17','18','19','14N','14S','28A','29A')
    AND analysis_yr BETWEEN 2005 AND 2025"

sens_raw <- dbGetQuery(con, SQLquery)

# Disconnect from database when done
dbDisconnect(con)

## 2. Data analysis ----
# Data manipulation: Remove Atlantic salmon, and calculate and add adult + jack columns
sens_add <- sens_raw %>%
  filter(SPECIES != "Atlantic") %>%
  mutate(aj_spawn = ifelse(is.na(NATURAL_ADULT_SPAWNERS) & is.na(NATURAL_JACK_SPAWNERS), NA, rowSums(pick(NATURAL_ADULT_SPAWNERS,NATURAL_JACK_SPAWNERS), na.rm = TRUE)),
         aj_ret = ifelse(is.na(TOT_ADULT_RET_RIVER) & is.na(TOT_JACK_RET_RIVER), NA, rowSums(pick(TOT_ADULT_RET_RIVER,TOT_JACK_RET_RIVER), na.rm = TRUE)))
         
# Salmon count selection: NATURAL_SPAWNERS_TOTAL > ADULT + JACK SPAWNERS > TOTAL_RETURN_TO_RIVER > ADULT + JACK RETURN > UNSPECIFIED_RETURNS
sens_select <- sens_add %>%
  select(AREA, SPECIES, ANALYSIS_YR, NATURAL_ADULT_SPAWNERS, NATURAL_JACK_SPAWNERS, aj_spawn, NATURAL_SPAWNERS_TOTAL, TOT_ADULT_RET_RIVER, TOT_JACK_RET_RIVER, aj_ret, TOTAL_RETURN_TO_RIVER, UNSPECIFIED_RETURNS) %>%
  mutate(
    # 1. Select final value based on priority
    count_value = case_when( # change count_value to SALMON_COUNT
      !is.na(NATURAL_SPAWNERS_TOTAL) ~ NATURAL_SPAWNERS_TOTAL, 
      !is.na(aj_spawn) ~ aj_spawn,
      !is.na(TOTAL_RETURN_TO_RIVER) ~ TOTAL_RETURN_TO_RIVER,
      !is.na(aj_ret) ~ aj_ret,
      !is.na(UNSPECIFIED_RETURNS) ~ UNSPECIFIED_RETURNS,
      TRUE ~ NA
    ),
    # 2. Indicate which column the value came from
    count_source = case_when(
      !is.na(NATURAL_SPAWNERS_TOTAL) ~ "NATURAL_SPAWNERS_TOTAL",
      !is.na(aj_spawn) ~ "ADULT+JACK_SPAWNERS",
      !is.na(TOTAL_RETURN_TO_RIVER) ~ "TOTAL_RETURN_TO_RIVER",
      !is.na(aj_ret) ~ "ADULT+JACK_RETURN",
      !is.na(UNSPECIFIED_RETURNS) ~ "UNSPECIFIED_RETURNS",
      TRUE ~ "NA"),
  ) %>%
  arrange(AREA, SPECIES, ANALYSIS_YR)

# Generate line graph(s)
sens_plot <- sens_select %>%
  filter(!is.na(count_value)) %>%
  group_by(AREA, SPECIES, ANALYSIS_YR) %>%
  summarise(count_value = sum(count_value)) %>%
  ggplot(aes(x = ANALYSIS_YR, y = count_value, colour = AREA)) +
  geom_line(linewidth=0.4) +
  geom_point(size = 0.4) +
  facet_wrap(~ SPECIES, scales = "free_y") +
  scale_y_continuous(labels = scales::comma) +
  labs(x="Year",
       y="Count",
       colour = "Area")+
  theme_minimal() +
  scale_colour_viridis_d(option = "viridis")

## 3. Export to .xlsx ----
# Initiate Excel workbook
wb <- wb_workbook()

# Remove NAs from sens_select and rename columns for the Excel
pivot_xlsx <- sens_select %>%
  select(AREA, SPECIES, ANALYSIS_YR, count_value) %>%
  filter(!is.na(count_value)) %>%
  rename(SALMON_COUNT = count_value)

# Load metadata - edit either before running R or edit output
metadata <-wb_load("Metadata_blank.xlsx") 

# Insert Metadata
wb$clone_worksheet(
  #old = "Sheet1",
  new = "Metadata",
  from = metadata
)

# Insert Data tab
wb <- wb %>%
  wb_add_worksheet("Data") %>%
  wb_add_data(x = pivot_xlsx)

# Insert pivot tab
df_ref <- wb_data(wb, sheet = "Data")

wb <- wb %>%
  wb_add_worksheet("Pivot") %>%
  wb_add_pivot_table(
    x           = df_ref,
    sheet       = "Pivot",
    dims        = "A3",
    rows        = "ANALYSIS_YR",
    cols        = "AREA",
    data        = "SALMON_COUNT",      
    fun         = "sum",           
    slicer      = "SPECIES",       
    pivot_table = "species_pt"     
  ) %>%
  wb_add_slicer(
    x           = df_ref,
    sheet       = "Pivot",
    dims        = "P3:R14",      
    slicer      = "SPECIES",
    pivot_table = "species_pt",    
    params      = list(style = "SlicerStyleLight2") #
  )

# Insert graph tab
print(sens_plot)

wb <- wb %>%
  wb_add_worksheet("Graph") %>%
  wb_add_plot(
    sheet = "Graph",
    width = 10,
    height = 6,
    units = "in",
    dpi = 300
  )

# Export to Excel

# Create the Outputs folder if it doesn't already exist
if (!dir.exists("Outputs")) {
  dir.create("Outputs", recursive = TRUE)
}

# updated to save to relative output folder in working directory
filename = file.path(
  paste0("Outputs/SalmonDatabyArea",
    format(Sys.time(), "%Y%m%d_%H%M"),
    ".xlsx"
  ))

wb_save(wb, filename, overwrite = TRUE) 
