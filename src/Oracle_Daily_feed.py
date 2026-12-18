#!/usr/bin/env python
# coding: utf-8

# In[ ]:


# oracle_feed_merge_Daily
from datetime import datetime, timedelta
from pathlib import Path
import pandas as pd
import re
import traceback
import os
BASE_DIR = Path(__file__).resolve().parents[1]

# -------------------------------
# Settings
# -------------------------------
yesterday = datetime.now() - timedelta(days=1)
timestamp = yesterday.strftime('%Y%m%d')

output_folder = Path(os.environ.get('FEED_DAILY_DIR', str(BASE_DIR / 'data' / 'daily_variance')))
input_folder = Path(os.environ.get('FEED_ORACLE_DIR', str(BASE_DIR / 'data' / 'raw' / 'oracle')))

output_folder.mkdir(parents=True, exist_ok=True)
output_filename = output_folder / f'Oracle_Daily_Feed_validation_{timestamp}.xlsx'

# ✅ OPCO list
valid_opcos = ['MW', 'UG', 'TZ', 'GA', 'ZM', 'TD', 'CG', 'MG', 'SY', 'DRC', 'NE', 'KE']

TEXT_EXTS  = {'.csv', '.tsv', '.txt'}
EXCEL_EXTS = {'.xlsx', '.xls'}

# -------------------------------
# Helpers
# -------------------------------
def extract_opco(name: str):
    name_upper = name.upper()
    for opco in valid_opcos:
        if name_upper.startswith(opco):
            return opco
    return None

def read_text_file(path: Path):
    try:
        return pd.read_csv(path, sep=None, engine='python')
    except Exception:
        return pd.read_csv(path)

def read_any_tabular(path: Path):
    ext = path.suffix.lower()

    if ext in TEXT_EXTS:
        return {path.stem: read_text_file(path)}

    elif ext in EXCEL_EXTS:
        sheets = pd.read_excel(path, sheet_name=None, engine='openpyxl' if ext == '.xlsx' else 'xlrd')
        return {f"{path.stem}_{sheet}": df for sheet, df in sheets.items()}

    else:
        raise ValueError(f"Unsupported file type: {ext}")

# -------------------------------
# Main
# -------------------------------
def merge_any_files_to_excel(input_folder: Path, output_file: Path):

    files = [p for p in input_folder.iterdir() if p.is_file()]
    supported_files = [p for p in files if p.suffix.lower() in TEXT_EXTS.union(EXCEL_EXTS)]

    logs = []
    used_opcos = set()
    wrote_any = False

    if not supported_files:
        with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
            pd.DataFrame({"Message": ["No supported files found"]}).to_excel(
                writer, sheet_name="Info", index=False
            )
        print("⚠️ No supported files found.")
        return

    with pd.ExcelWriter(output_file, engine='openpyxl') as writer:

        for file in sorted(supported_files):
            try:
                sheet_map = read_any_tabular(file)

                for raw_name, df in sheet_map.items():

                    # ✅ Extract OPCO from filename OR sheet
                    opco = extract_opco(raw_name)

                    if not opco:
                        continue  # skip non-matching files

                    if opco in used_opcos:
                        continue  # avoid duplicate sheet overwrite

                    if not isinstance(df, pd.DataFrame):
                        df = pd.DataFrame(df)

                    # ✅ Excel row limit safety
                    if len(df) > 1_048_576:
                        logs.append(f"⚠️ Truncated '{file.name}' ({opco})")
                        df = df.iloc[:1_048_576, :]

                    # ✅ Write with OPCO as sheet name
                    df.to_excel(writer, sheet_name=opco, index=False)

                    used_opcos.add(opco)
                    wrote_any = True

                    logs.append(f"✅ {file.name} → {opco} (rows={len(df)})")

            except Exception as e:
                logs.append(f"❌ Skipped {file.name}: {e}")
                logs.append("   " + "\n   ".join(traceback.format_exc().splitlines()))

        # ✅ Log sheet
        if logs:
            pd.DataFrame({"Log": logs}).to_excel(writer, sheet_name="Info", index=False)

        # ✅ fallback
        if not wrote_any and not logs:
            pd.DataFrame({"Message": ["No valid OPCO files found"]}) \
              .to_excel(writer, sheet_name="Info", index=False)

    print(f"✅ Created: {output_file}")

# Run
if __name__ == "__main__":
    merge_any_files_to_excel(input_folder, output_filename)

