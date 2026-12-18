#!/usr/bin/env python
# coding: utf-8

# In[ ]:


##rubik_merge
from datetime import datetime, timedelta
import pandas as pd
import os
BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

# OPCO list
valid_opcos = ['MW', 'UG', 'TZ', 'GA', 'ZM', 'TD', 'CG', 'MG', 'SY', 'DRC', 'NE', 'KE']

# Get yesterday's date
yesterday = datetime.now() - timedelta(days=1)
timestamp = yesterday.strftime('%Y%m%d')

# Output file
output_folder = os.environ.get('FEED_DAILY_DIR', os.path.join(BASE_DIR, 'data', 'daily_variance'))
os.makedirs(output_folder, exist_ok=True)
output_filename = os.path.join(output_folder, f'Rubik_Daily_Feed_Validation_{timestamp}.xlsx')

# CSV folder
csv_folder = os.environ.get('FEED_RUBIK_DIR', os.path.join(BASE_DIR, 'data', 'raw', 'rubik'))
csv_files = [file for file in os.listdir(csv_folder) if file.endswith('.csv')]

# ✅ Function to extract OPCO from filename
def extract_opco(filename):
    name_upper = filename.upper()
    for opco in valid_opcos:
        if name_upper.startswith(opco):
            return opco
    return None  # ignore if not matching

if not csv_files:
    with pd.ExcelWriter(output_filename, engine='openpyxl') as writer:
        pd.DataFrame({"Message": ["No CSV files found"]}).to_excel(writer, sheet_name="Info", index=False)
    print(f"⚠️ No CSV files found. Created '{output_filename}' with Info sheet.")

else:
    with pd.ExcelWriter(output_filename, engine='openpyxl') as writer:

        sheet_written = False
        used_opcos = set()

        for csv_file in csv_files:
            opco = extract_opco(csv_file)

            # ✅ Skip files not matching OPCO list
            if not opco:
                continue

            # ✅ Avoid duplicate sheet names
            if opco in used_opcos:
                continue

            file_path = os.path.join(csv_folder, csv_file)
            df = pd.read_csv(file_path)

            df.to_excel(writer, sheet_name=opco, index=False)

            used_opcos.add(opco)
            sheet_written = True

        # ✅ If nothing matched
        if not sheet_written:
            pd.DataFrame({"Message": ["No valid OPCO CSV files found"]}) \
              .to_excel(writer, sheet_name="Info", index=False)

    print(f"✅ OPCO-based Excel created: '{output_filename}'")

