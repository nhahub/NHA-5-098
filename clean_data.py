"""
Egypt Agriculture & Water Project - Data Cleaning Script
=========================================================
This script cleans 6 raw files and saves clean tables ready for modelling.

How to run:
    1. Put this file in the same folder as the 6 raw files
       (or change INPUT_FOLDER below).
    2. Run:  python clean_data.py
    3. The clean files will appear in the folder  cleaned_data/

You need Python 3 and two libraries:  pip install pandas openpyxl
"""

import os
import math
import pandas as pd
import numpy as np

# ------------------------------------------------------------------
# SETTINGS
# ------------------------------------------------------------------
INPUT_FOLDER = "."            # folder that contains the raw files
OUTPUT_FOLDER = "cleaned_data"
os.makedirs(OUTPUT_FOLDER, exist_ok=True)


def path(name):
    """Small helper: build the full path of a raw file."""
    return os.path.join(INPUT_FOLDER, name)


# ==================================================================
# STEP 1: LOAD THE RAW FILES
# ==================================================================
print("STEP 1: Loading files...")
crops = pd.read_csv(path("DimCrops_.csv"))
soil = pd.read_csv(path("DimSoil.csv"))
gov = pd.read_csv(path("DimGovernorate_Egypt.csv"))
prices = pd.read_csv(path("Egypt_Crop_Prices_All94_BestAvailable.csv"))
fact = pd.read_csv(path("fact_Agricultutre_and_Water.csv"))
climate = pd.read_excel(path("FactCllimate.xlsx"))
print("  fact rows:", len(fact), "| climate rows:", len(climate))


# ==================================================================
# STEP 2: REMOVE EXTRA SPACES FROM ALL TEXT COLUMNS
# ==================================================================
print("STEP 2: Removing extra spaces...")
for table in [crops, soil, gov, prices, fact, climate]:
    for column in table.columns:
        if table[column].dtype == "object":
            table[column] = table[column].str.strip()


# ==================================================================
# STEP 3: FIX GOVERNORATE NAMES
# The same governorate was written in different ways in different
# files (Menoufia / Monufia ...). We make one official name for each
# and give every governorate its ID from the DimGovernorate table.
# ==================================================================
print("STEP 3: Fixing governorate names...")

# wrong spelling  ->  official spelling (the one used in DimGovernorate)
name_fixes = {
    "Monufia": "Menoufia",
    "Faiyum": "Fayoum",
    "Kafr El Sheikh": "Kafr El-Sheikh",
    "Asyut": "Assiut",
}

# a "dictionary" that turns a governorate name into its ID
gov_id = dict(zip(gov["Governorate_Name"], gov["Governorate_ID"]))

# apply the fixes to soil and climate, then add the ID column
soil["Governorate_EN"] = soil["Governorate_EN"].replace(name_fixes)
climate["Governorate"] = climate["Governorate"].replace(name_fixes)

soil["Governorate_ID"] = soil["Governorate_EN"].map(gov_id)
climate["Governorate_ID"] = climate["Governorate"].map(gov_id)
fact["Governorate_ID"] = fact["Governorate"].map(gov_id)

# Check: no governorate should be left without an ID
print("  governorates without ID ->",
      soil["Governorate_ID"].isna().sum(),
      climate["Governorate_ID"].isna().sum(),
      fact["Governorate_ID"].isna().sum())


# ==================================================================
# STEP 4: CLEAN THE CROPS AND PRICES TABLES
# ==================================================================
print("STEP 4: Cleaning crops and prices...")

# 4.1 Split text ranges like "120-150" into two number columns
days = crops["Indicative_Growing_Days"].str.extract(r"(\d+)\D+(\d+)").astype(float)
crops["Growing_Days_Min"] = days[0]
crops["Growing_Days_Max"] = days[1]

water = crops["Indicative_Crop_Water_Need_mm_per_season"].str.extract(r"(\d+)\D+(\d+)").astype(float)
crops["Water_Need_mm_Min"] = water[0]
crops["Water_Need_mm_Max"] = water[1]

# 4.2 Add Crop_ID to the price table (we match by crop name)
crop_id = dict(zip(crops["Crop"], crops["Crop_ID"]))
prices["Crop_ID"] = prices["Crop"].map(crop_id)

# 4.3 The crop "Unspecified" has no price -> add an empty row for it
missing = crops[~crops["Crop_ID"].isin(prices["Crop_ID"])]
prices = pd.concat([prices, missing[["Crop_ID", "Crop"]]], ignore_index=True)

# 4.4 Wrong values found while checking the data (fixed one by one)
# Rice needs about 1200-1600 mm of water, not 450-700
crops.loc[crops["Crop_ID"] == "CR003", ["Water_Need_mm_Min", "Water_Need_mm_Max"]] = [1200, 1600]

# Annual summer fodder crops cannot take 365 days to grow
fodder_ids = ["CR026", "CR031", "CR032", "CR033", "CR034"]
crops.loc[crops["Crop_ID"].isin(fodder_ids), ["Growing_Days_Min", "Growing_Days_Max"]] = [60, 120]
crops.loc[crops["Crop_ID"].isin(fodder_ids), ["Water_Need_mm_Min", "Water_Need_mm_Max"]] = [500, 800]

# Date palms handle drought well
is_date = crops["Crop_Group"].str.contains("Date", case=False, na=False)
crops.loc[is_date, "Drought_Sensitivity"] = "Low"

# Grain sorghum had a mixed group ("Grains; Fodder") -> make it Grains only
crops.loc[crops["Crop_ID"] == "CR005", "Crop_Group"] = "Field Crops (Grains)"

# Two prices were copied from the wrong crop (fodder maize / date variety)
prices.loc[prices["Crop_ID"] == "CR031", "Current_Price_EGP_per_Ton"] = 2903
prices.loc[prices["Crop_ID"] == "CR077", "Current_Price_EGP_per_Ton"] = 7850

# Price per kg must always equal price per ton divided by 1000
prices["Current_Price_EGP_per_Kg"] = (prices["Current_Price_EGP_per_Ton"] / 1000).round(3)


# ==================================================================
# STEP 5: CLEAN THE SOIL TABLE
# ==================================================================
print("STEP 5: Cleaning soil...")

# Clay can never be negative. Set it to 1 and shrink sand and silt
# a little so that sand + silt + clay = 100.
bad = soil["Clay_Percent"] < 0
for i in soil[bad].index:
    scale = 99 / (soil.loc[i, "Sand_Percent"] + soil.loc[i, "Silt_Percent"])
    soil.loc[i, "Sand_Percent"] = round(soil.loc[i, "Sand_Percent"] * scale, 1)
    soil.loc[i, "Silt_Percent"] = round(soil.loc[i, "Silt_Percent"] * scale, 1)
    soil.loc[i, "Clay_Percent"] = 1.0
print("  negative clay rows fixed:", bad.sum())


# ==================================================================
# STEP 6: CLEAN THE AGRICULTURE FACT TABLE
# ==================================================================
print("STEP 6: Cleaning the agriculture fact table...")

# 6.1 Short column names (no spaces or | signs)
fact = fact.rename(columns={
    "Old Lands | Area (Feddan)": "Old_Area",
    "Old Lands | Production (Ton)": "Old_Production",
    "New Lands | Area (Feddan)": "New_Area",
    "New Lands | Production (Ton)": "New_Production",
})

# 6.2 Replace names with IDs
season_id = {"Winter Crop": 1, "Summer Crop": 2, "Nile Crop": 3, "Perennial": 4}
fact["Crop_ID"] = fact["Crop"].map(crop_id)
fact["Season_ID"] = fact["Season"].map(season_id)

# 6.3 Same Year + Governorate + Crop + Season appears many times.
#     Add them together so every combination appears only once.
keys = ["Year", "Governorate_ID", "Crop_ID", "Season_ID"]
numbers = ["Old_Area", "Old_Production", "New_Area", "New_Production",
           "Total_Irrigation_Water_m3"]
fact = fact.groupby(keys, as_index=False)[numbers].sum()
print("  rows after removing repeated combinations:", len(fact))

# 6.4 Fix impossible values, first for old lands, then for new lands
for land in ["Old", "New"]:
    area = land + "_Area"
    production = land + "_Production"

    # yield = production per feddan (only for normal rows)
    normal = fact[(fact[area] > 0) & (fact[production] > 0)]
    normal_yield = normal[production] / normal[area]

    # typical (median) yield of each crop
    median_yield = normal_yield.groupby(normal["Crop_ID"]).median()

    # Rule A: area is 0 but production exists -> area = production / typical yield
    has_median = fact["Crop_ID"].map(median_yield).notna()   # crop has a typical yield
    rule_a = (fact[area] == 0) & (fact[production] > 0) & has_median
    fact.loc[rule_a, area] = (fact.loc[rule_a, production]
                              / fact.loc[rule_a, "Crop_ID"].map(median_yield)).round()
    print("  ", land, "- areas fixed (rule A):", rule_a.sum())

    # Rule B: yield much higher than normal for that crop -> cap it.
    # "Much higher" = above Q3 + 3 x (Q3 - Q1)  (the IQR rule)
    q1 = normal_yield.groupby(normal["Crop_ID"]).quantile(0.25)
    q3 = normal_yield.groupby(normal["Crop_ID"]).quantile(0.75)
    how_many = normal_yield.groupby(normal["Crop_ID"]).count()
    limit = q3 + 3 * (q3 - q1)
    limit[how_many < 8] = float("inf")        # too few rows to judge

    current_yield = fact[production] / fact[area].replace(0, np.nan)
    rule_b = (current_yield > fact["Crop_ID"].map(limit)) & (fact[area] > 0)
    fact.loc[rule_b, production] = (fact.loc[rule_b, area]
                                    * fact.loc[rule_b, "Crop_ID"].map(median_yield)).round()
    print("  ", land, "- productions fixed (rule B):", rule_b.sum())

# 6.5 Recalculate the totals and productivity from the fixed numbers
fact["Total_Area"] = fact["Old_Area"] + fact["New_Area"]
fact["Total_Production"] = fact["Old_Production"] + fact["New_Production"]
for name in ["Old", "New", "Total"]:
    fact[name + "_Productivity"] = (fact[name + "_Production"] / fact[name + "_Area"]).round(2)
    fact[name + "_Productivity"] = fact[name + "_Productivity"].fillna(0)

# 6.6 Water used per feddan
fact["Avg_Water_Req_m3_Feddan"] = (fact["Total_Irrigation_Water_m3"] / fact["Total_Area"]).round(0)


# ==================================================================
# STEP 7: CLEAN THE CLIMATE TABLE
# ==================================================================
print("STEP 7: Cleaning climate...")

# 7.1 Better column names (the units were wrong in the original names)
climate = climate.rename(columns={
    "Relative_Humidity_%": "Relative_Humidity_Pct",
    "Solar_Radiation_kW_m2_day": "Solar_Radiation_MJ_m2_day",
    "Precipitation_mm": "Precipitation_mm_per_day",
})

# 7.2 One date column, e.g. 2018 + month 3 -> 201803
climate["Date_Key"] = climate["Year"] * 100 + climate["Month"]

# 7.3 Evapotranspiration was about 100 times too small, so we calculate
#     it again with the FAO-56 Penman-Monteith formula.
#     (We assume wind = 2 m/s and height = 50 m.)
climate = climate.merge(gov[["Governorate_ID", "Latitude"]], on="Governorate_ID")


def calculate_et(row):
    t = row["Avg_Temperature_C"]                     # temperature
    rh = row["Relative_Humidity_Pct"]                # humidity
    rs = row["Solar_Radiation_MJ_m2_day"]            # solar radiation
    lat = math.radians(row["Latitude"])
    day = round(30.4 * row["Month"] - 15)            # middle day of the month

    # radiation at the top of the atmosphere (depends on latitude + day)
    dr = 1 + 0.033 * math.cos(2 * math.pi * day / 365)
    decl = 0.409 * math.sin(2 * math.pi * day / 365 - 1.39)
    ws = math.acos(max(-1, min(1, -math.tan(lat) * math.tan(decl))))
    ra = (24 * 60 / math.pi) * 0.0820 * dr * (
        ws * math.sin(lat) * math.sin(decl) + math.cos(lat) * math.cos(decl) * math.sin(ws))

    # vapour pressure
    es = 0.6108 * math.exp(17.27 * t / (t + 237.3))
    ea = es * rh / 100

    # net radiation
    rso = (0.75 + 2e-5 * 50) * ra
    ratio = max(0.3, min(1.0, rs / rso))
    rnl = 4.903e-9 * (t + 273.16) ** 4 * (0.34 - 0.14 * math.sqrt(ea)) * (1.35 * ratio - 0.35)
    rn = 0.77 * rs - rnl

    # final formula
    slope = 4098 * es / (t + 237.3) ** 2
    pressure = 101.3 * ((293 - 0.0065 * 50) / 293) ** 5.26
    gamma = 0.000665 * pressure
    et = (0.408 * slope * rn + gamma * 900 / (t + 273) * 2 * (es - ea)) / (slope + gamma * (1 + 0.34 * 2))
    return round(max(et, 0.3), 2)


climate["Evapotranspiration_mm_day"] = climate.apply(calculate_et, axis=1)
climate = climate.drop(columns=["Governorate", "Latitude"])


# ==================================================================
# STEP 8: BUILD SMALL LOOKUP TABLES (dimensions)
# ==================================================================
print("STEP 8: Building lookup tables...")

dim_season = pd.DataFrame({"Season_ID": [1, 2, 3, 4],
                           "Season_Name": list(season_id.keys())})

groups = crops[["Crop_Group", "Crop_Category"]].drop_duplicates("Crop_Group").reset_index(drop=True)
groups.insert(0, "CropGroup_ID", range(1, len(groups) + 1))
crops = crops.merge(groups[["CropGroup_ID", "Crop_Group"]], on="Crop_Group")
crops = crops.drop(columns=["Crop_Group", "Crop_Category"])

dim_date = climate[["Date_Key"]].drop_duplicates().sort_values("Date_Key")
dim_date["Year"] = dim_date["Date_Key"] // 100
dim_date["Month"] = dim_date["Date_Key"] % 100

years = sorted(set(fact["Year"]) | set(dim_date["Year"]))
dim_year = pd.DataFrame({"Year": years})
dim_year["Decade"] = (dim_year["Year"] // 10 * 10).astype(str) + "s"


# ==================================================================
# STEP 9: SAVE EVERYTHING
# ==================================================================
print("STEP 9: Saving clean files...")
results = {
    "DimGovernorate": gov, "DimSoil": soil, "DimCrops": crops,
    "DimCropGroup": groups, "DimCropPrice": prices, "DimSeason": dim_season,
    "DimYear": dim_year, "DimDate": dim_date,
    "FactAgriWater": fact, "FactClimate": climate,
}
for name, table in results.items():
    table.to_csv(os.path.join(OUTPUT_FOLDER, name + ".csv"), index=False, encoding="utf-8-sig")
    print("  saved", name, "-", len(table), "rows")

print("Done! Clean files are in the folder:", OUTPUT_FOLDER)
