#!/usr/bin/env python
# coding: utf-8

# In[47]:


import os
import pandas as pd
from datetime import datetime,timedelta
from pathlib import Path
BASE_DIR = Path(__file__).resolve().parents[1]
DAILY_DIR = Path(os.environ.get("FEED_DAILY_DIR", str(BASE_DIR / "data" / "daily_variance")))
FINAL_DIR = Path(os.environ.get("FEED_FINAL_DIR", str(BASE_DIR / "reports")))

today = datetime.today().strftime("%Y%m%d")
yesterday_str = (datetime.now() - timedelta(days=1)).strftime("%Y%m%d")
##yesterday_str


path = DAILY_DIR / f"Final_Comparison_{yesterday_str}.xlsx"

df = pd.read_excel(path,sheet_name = None)
df = {name: frame for name, frame in df.items() if "TAGGING" in frame.columns}
if not df:
    raise ValueError("No validation worksheets with TAGGING column found")
final_df = pd.concat(df.values(),ignore_index = True)

No_mismatch = final_df[final_df["TAGGING"] == 'No mismatch'].sort_values(by="TABLE_NAME")
Variance_greater_5k = final_df[final_df["TAGGING"] == '>5000 mismatch'].sort_values(by="TABLE_NAME")
Other_mismatch = final_df[final_df["TAGGING"] == "Mismatch"].sort_values(by="TABLE_NAME")
Variance_less_5k = final_df[final_df["TAGGING"] == 'Less mismatch'].sort_values(by="TABLE_NAME")

FINAL_DIR.mkdir(parents=True, exist_ok=True)
output_path = FINAL_DIR / f"Feed_validation_Datalake_{yesterday_str}.xlsx"

with pd.ExcelWriter(output_path,engine='openpyxl') as writer:
    No_mismatch.to_excel(writer,sheet_name="No_mismatch",index= False)
    Other_mismatch.to_excel(writer,sheet_name="Mismatch",index=False)
    Variance_greater_5k.to_excel(writer,sheet_name="Greater_than_5k",index=False)
    Variance_less_5k.to_excel(writer,sheet_name="Less_Variance",index= False)

print("Validation completed")
# No interactive file opening: safe for unattended Task Scheduler runs.


# In[ ]:





# In[ ]:





# In[ ]:





# In[ ]:





# In[ ]:





# In[ ]:





# In[ ]:





# In[ ]:





# In[ ]:





# In[ ]:





# In[ ]:




