#!/usr/bin/env python
# coding: utf-8

# In[ ]:


## FINAL AUTOMATION
import pandas as pd
from datetime import datetime, timedelta
from pathlib import Path
import os

# -------------------------------
# Paths
# -------------------------------
base_path = Path(os.environ.get('FEED_DAILY_DIR', str(Path(__file__).resolve().parents[1] / 'data' / 'daily_variance')))


# Output file
yesterday = (datetime.today() - timedelta(days=1)).strftime("%Y%m%d")
output_file = base_path / f"Final_Comparison_{yesterday}.xlsx"

oracle_file = base_path / f"Oracle_Daily_Feed_validation_{yesterday}.xlsx"
rubik_file  = base_path / f"Rubik_Daily_Feed_Validation_{yesterday}.xlsx"


# -------------------------------
# Helpers
# -------------------------------
def clean_columns(df):
    df.columns = df.columns.str.strip().str.upper()
    return df

def fix_opco_column(df):
    for col in df.columns:
        if col.startswith("OP"):
            df.rename(columns={col: "OPCO"}, inplace=True)
            break
    return df

def clean_opco(df):
    df["OPCO"] = df["OPCO"].astype(str).str.strip().str.upper()
    return df

def clean_table_name(series):
    return (
        series.astype(str)
        .str.upper()
        .str.strip()
        .str.replace("_", "", regex=False)
        .str.replace(" ", "", regex=False)
    )

# -------------------------------
# Load Files
# -------------------------------
base_path.mkdir(parents=True, exist_ok=True)
oracle_xl = pd.ExcelFile(oracle_file)
rubik_xl  = pd.ExcelFile(rubik_file)

sheet_written = False  # ✅ TRACK WRITES

# -------------------------------
# Main
# -------------------------------
with pd.ExcelWriter(output_file, engine="openpyxl") as writer:

    for sheet in oracle_xl.sheet_names:

        if sheet not in rubik_xl.sheet_names:
            continue

        try:
            oracle_df = pd.read_excel(oracle_file, sheet_name=sheet)
            rubik_df  = pd.read_excel(rubik_file, sheet_name=sheet)

            # ✅ Clean
            oracle_df = clean_columns(oracle_df)
            rubik_df  = clean_columns(rubik_df)

            oracle_df = fix_opco_column(oracle_df)
            rubik_df  = fix_opco_column(rubik_df)

            oracle_df = clean_opco(oracle_df)
            rubik_df  = clean_opco(rubik_df)

            # ✅ Rename
            oracle_df = oracle_df.rename(columns={'COUNT_ORACLE': 'ORACLE_COUNT'})
            rubik_df  = rubik_df.rename(columns={'COUNT_RUBIK': 'RUBIK_COUNT'})

            # ✅ Check critical columns
            if not all(col in oracle_df.columns for col in ['OPCO', 'TABLE_NAME', 'ORACLE_COUNT']):
                continue

            if not all(col in rubik_df.columns for col in ['OPCO', 'TABLE_NAME', 'RUBIK_COUNT']):
                continue

            # ✅ Clean TABLE_NAME
            oracle_df['TABLE_NAME_CLEAN'] = clean_table_name(oracle_df['TABLE_NAME'])
            rubik_df['TABLE_NAME_CLEAN']  = clean_table_name(rubik_df['TABLE_NAME'])

            # ✅ Merge
            merged_df = pd.merge(
                oracle_df,
                rubik_df[['OPCO', 'TABLE_NAME_CLEAN', 'RUBIK_COUNT']],
                on=['OPCO', 'TABLE_NAME_CLEAN'],
                how='left'
            )

            # ✅ Numeric conversion
            merged_df['ORACLE_COUNT'] = pd.to_numeric(merged_df['ORACLE_COUNT'], errors='coerce')
            merged_df['RUBIK_COUNT']  = pd.to_numeric(merged_df['RUBIK_COUNT'], errors='coerce')

            # ✅ Difference
            merged_df['DIFFERENCE'] = merged_df['ORACLE_COUNT'] - merged_df['RUBIK_COUNT']

            # ✅ Tagging
            def tagging(diff):
                if pd.isna(diff):
                    return "Mismatch"
                elif diff == 0:
                    return "No mismatch"
                elif abs(diff) > 5000:
                    return ">5000 mismatch"
                else:
                    return "Less mismatch"

            merged_df['TAGGING'] = merged_df['DIFFERENCE'].apply(tagging)

            # ✅ Drop helper
            merged_df.drop(columns=['TABLE_NAME_CLEAN'], inplace=True)

            # ✅ Write
            merged_df.to_excel(writer, sheet_name=sheet, index=False)
            sheet_written = True

        except Exception as e:
            print(f"❌ Error in sheet {sheet}: {e}")

    # ✅ CRITICAL FIX: Ensure at least one sheet exists
    if not sheet_written:
        pd.DataFrame(
            {"Info": ["No valid data found or all sheets skipped"]}
        ).to_excel(writer, sheet_name="Info", index=False)

print(f"✅ Final file created: {output_file}")

