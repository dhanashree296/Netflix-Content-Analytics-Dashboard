import pandas as pd
import numpy as np
import os
import ast

# =====================================
# 1. IMPORT LIBRARIES AND EXCEL FILE
# =====================================

file_path = "datasets/Netflix_Dataset.xlsx"

sheets = pd.read_excel(
    file_path,
    sheet_name=None
)

print("Excel Workbook Imported Successfully!")
print("Total Sheets:", len(sheets))


# =====================================
# 2. DATA CLEANING
# =====================================

cleaned_sheets = {}

for sheet_name, df in sheets.items():

    print("\nCleaning:", sheet_name)

    # Remove unnecessary index column
    if "index" in df.columns:
        df = df.drop(columns=["index"])

    # Clean column names
    df.columns = (
        df.columns
        .str.strip()
        .str.lower()
        .str.replace(" ", "_")
    )

    # Clean text columns
    for col in df.select_dtypes(include=["object"]).columns:

        df[col] = (
            df[col]
            .astype("string")
            .str.strip()
            .replace("", pd.NA)
        )

    # Remove exact duplicate records
    df = df.drop_duplicates()

    cleaned_sheets[sheet_name] = df

    print("Rows:", df.shape[0])
    print("Columns:", df.shape[1])
    print("Missing Values:")
    print(df.isnull().sum())


# =====================================
# 3. DATA TYPE CONVERSION
# =====================================

# Main Netflix titles data
titles = cleaned_sheets["raw_titles"]

numeric_columns = [
    "release_year",
    "runtime",
    "seasons",
    "imdb_score",
    "imdb_votes"
]

for col in numeric_columns:
    titles[col] = pd.to_numeric(
        titles[col],
        errors="coerce"
    )

# Credits data
credits = cleaned_sheets["raw_credits"]

credits["person_id"] = pd.to_numeric(
    credits["person_id"],
    errors="coerce"
)

# Update cleaned sheets
cleaned_sheets["raw_titles"] = titles
cleaned_sheets["raw_credits"] = credits


# =====================================
# 4. CREATE DATA QUALITY REPORT
# =====================================

quality_report = []

for name, df in cleaned_sheets.items():

    quality_report.append({
        "Sheet_Name": name,
        "Total_Rows": len(df),
        "Total_Columns": len(df.columns),
        "Missing_Values": int(df.isnull().sum().sum()),
        "Duplicate_Rows": int(df.duplicated().sum())
    })

quality_df = pd.DataFrame(quality_report)


# =====================================
# 5. CREATE GENRE BRIDGE TABLE
# =====================================

def parse_list(value):

    if pd.isna(value):
        return []

    try:
        result = ast.literal_eval(str(value))

        if isinstance(result, list):
            return result

    except (ValueError, SyntaxError):
        pass

    return []


genre_data = []

for _, row in titles.iterrows():

    for genre in parse_list(row["genres"]):

        genre_data.append({
            "id": row["id"],
            "genre": genre
        })

genres_df = pd.DataFrame(genre_data)


# =====================================
# 6. CREATE COUNTRY BRIDGE TABLE
# =====================================

country_data = []

for _, row in titles.iterrows():

    for country in parse_list(row["production_countries"]):

        country_data.append({
            "id": row["id"],
            "country": country
        })

countries_df = pd.DataFrame(country_data)


# =====================================
# 7. EXPORT CLEANED EXCEL
# =====================================

os.makedirs("Output", exist_ok=True)

with pd.ExcelWriter(
    "Output/Netflix_Cleaned_Data.xlsx"
) as writer:

    for name, df in cleaned_sheets.items():

        df.to_excel(
            writer,
            sheet_name=name[:31],
            index=False
        )

    quality_df.to_excel(
        writer,
        sheet_name="Data_Quality_Report",
        index=False
    )

    genres_df.to_excel(
        writer,
        sheet_name="Genres_Bridge",
        index=False
    )

    countries_df.to_excel(
        writer,
        sheet_name="Countries_Bridge",
        index=False
    )


# =====================================
# 8. EXPORT CSV FILES FOR POWER BI
# =====================================

titles.to_csv(
    "Output/Netflix_Titles.csv",
    index=False
)

credits.to_csv(
    "Output/Netflix_Credits.csv",
    index=False
)

genres_df.to_csv(
    "Output/Netflix_Genres.csv",
    index=False
)

countries_df.to_csv(
    "Output/Netflix_Countries.csv",
    index=False
)

quality_df.to_csv(
    "Output/Netflix_Quality_Report.csv",
    index=False
)


# =====================================
# 9. FINAL MESSAGE
# =====================================

print("\n================================")
print("NETFLIX DATA CLEANING COMPLETED")
print("================================")

print("Cleaned Excel Created")
print("Power BI CSV Files Created")
print("Data Quality Report Created")

print("\nTotal Titles:", len(titles))
print("Total Credits:", len(credits))
print("Total Genres:", len(genres_df))
print("Total Countries:", len(countries_df))

