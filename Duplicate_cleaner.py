# Python 3.10+
# Purpose: Remove duplicates based on available columns (1 or first 2 columns)
# Author: Florian Demir Style

import pandas as pd
import os


# =============================================================================
# USER INPUT
# =============================================================================
input_excel_path = r"C:\Users\FlorianDemir\Desktop\Desktop- August\Datas\Duplicate_cleaner\Duplicate_cleaner_input_file\Cat1-all together contains - 30 Jan 2026.xlsx"
output_excel_path = r"C:\Users\FlorianDemir\Desktop\Desktop- August\Datas\Duplicate_cleaner\Duplicate_cleaner_output_file\Cat1-all together contains - 27 Apruil 2026_3.xlsx"


# =============================================================================
# VALIDATION
# =============================================================================
if not os.path.exists(input_excel_path):
    raise FileNotFoundError(f"Input file not found: {input_excel_path}")


# =============================================================================
# LOAD EXCEL
# =============================================================================
df = pd.read_excel(input_excel_path)


# =============================================================================
# BASIC CLEANING
# =============================================================================
df.columns = df.columns.astype(str).str.strip()

if df.shape[1] == 0:
    raise ValueError("Excel file has no columns.")


# =============================================================================
# DYNAMIC DUPLICATE LOGIC
# =============================================================================
if df.shape[1] == 1:
    subset_cols = [df.columns[0]]
else:
    subset_cols = [df.columns[0], df.columns[1]]

df_clean = df.drop_duplicates(subset=subset_cols, keep="first")


# =============================================================================
# SAVE OUTPUT
# =============================================================================
df_clean.to_excel(output_excel_path, index=False)

print("Duplicate removal completed.")
print(f"Duplicate check columns: {subset_cols}")
print(f"Rows before: {len(df)}")
print(f"Rows after : {len(df_clean)}")
print(f"Saved to   : {output_excel_path}")
