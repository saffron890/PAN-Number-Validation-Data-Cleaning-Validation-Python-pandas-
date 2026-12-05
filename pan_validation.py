"""
PAN Number Validation: Data Cleaning & Validation (Python / pandas)

Overview
--------
Takes a raw Excel file of 10,000 Permanent Account Numbers (PANs), cleans it,
checks each number against the official PAN format and labels it Valid or
Invalid. Finishes with an Excel report containing the labelled records and a
summary sheet.

A valid PAN looks like AAAAA1234A:
  - 5 letters, then 4 digits, then 1 letter (10 characters in total)
  - no two neighbouring letters or digits can be the same (AABCD, 1123 = invalid)
  - the 5 letters can't run in sequence (ABCDE) and the 4 digits can't either (1234)

Tools: Python, pandas, regex (re), openpyxl
"""

import pandas as pd
import re

# ---------------------------------------------------------------
# 1. LOAD THE DATA
# ---------------------------------------------------------------
df = pd.read_excel("PAN_Number_Validation_Dataset.xlsx")

# Keep the original row count so the final report can account for every record
total_records = len(df)
print("Total records loaded =", total_records)

# ---------------------------------------------------------------
# 2. CLEAN THE DATA
# ---------------------------------------------------------------
# Strip leading/trailing spaces and force everything to uppercase.
# astype("string") means blank cells don't cause errors in the string methods.
df["Pan_Numbers"] = df["Pan_Numbers"].astype("string").str.strip().str.upper()

# Blank strings (left behind after stripping spaces) are treated as missing
df["Pan_Numbers"] = df["Pan_Numbers"].replace("", pd.NA)

# Count the missing values for the report, then remove those rows
missing_cnt = df["Pan_Numbers"].isna().sum()
df = df.dropna(subset=["Pan_Numbers"])

# Count the duplicates for the report, then remove them.
# keep="first" holds on to one copy of each PAN so no valid record is lost.
duplicate_cnt = df.duplicated(subset=["Pan_Numbers"]).sum()
df = df.drop_duplicates(subset=["Pan_Numbers"], keep="first")

print("Missing removed    =", missing_cnt)
print("Duplicates removed =", duplicate_cnt)
print("Records to validate =", len(df))

# ---------------------------------------------------------------
# 3. VALIDATION HELPERS
# ---------------------------------------------------------------
# These are written as one-line generator expressions with any()/all().
# Both stop as soon as the answer is known.

def has_adjacent_repetition(text):
    """True if any two neighbouring characters are the same (e.g. AABCD, 1123)."""
    return any(text[i] == text[i + 1] for i in range(len(text) - 1))

def is_sequential(text):
    """True if every character is exactly one step above the one before it
    (e.g. ABCDE, 1234). Uses ord() to compare character codes."""
    return all(ord(text[i + 1]) - ord(text[i]) == 1 for i in range(len(text) - 1))

# ---------------------------------------------------------------
# 4. MAIN VALIDATION FUNCTION
# ---------------------------------------------------------------
def is_valid_pan(pan):
    # Regex enforces the overall layout: 5 letters + 4 digits + 1 letter.
    # fullmatch also guarantees the length is exactly 10.
    if not re.fullmatch(r"[A-Z]{5}[0-9]{4}[A-Z]", pan):
        return False

    letters = pan[:5]   # the first five letters
    digits = pan[5:9]   # the four digits in the middle

    # No repeated neighbours in either block
    if has_adjacent_repetition(letters) or has_adjacent_repetition(digits):
        return False

    # Neither block can be a straight run (ABCDE / 1234)
    if is_sequential(letters) or is_sequential(digits):
        return False

    return True

# Label every record as valid or invalid
df["status"] = df["Pan_Numbers"].apply(lambda x: "valid" if is_valid_pan(x) else "invalid")

# ---------------------------------------------------------------
# 5. SUMMARY REPORT
# ---------------------------------------------------------------
valid_cnt = (df["status"] == "valid").sum()
invalid_cnt = (df["status"] == "invalid").sum()

# Sanity check: every original record should be accounted for
assert total_records == valid_cnt + invalid_cnt + missing_cnt + duplicate_cnt

df_summary = pd.DataFrame({
    "Total records processed": [total_records],
    "Total valid PANs": [valid_cnt],
    "Total invalid PANs": [invalid_cnt],
    "Total missing PANs": [missing_cnt],
    "Duplicates removed": [duplicate_cnt],
})

print(df_summary.to_string(index=False))

# ---------------------------------------------------------------
# 6. EXPORT RESULTS
# ---------------------------------------------------------------
# One workbook, two sheets: every labelled record, plus the summary
with pd.ExcelWriter("pan_validation_result_final.xlsx") as writer:
    df.to_excel(writer, sheet_name="PAN validations", index=False)
    df_summary.to_excel(writer, sheet_name="SUMMARY", index=False)
