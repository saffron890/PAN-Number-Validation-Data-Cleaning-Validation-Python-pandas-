# PAN Number Validation: Data Cleaning & Validation in Python

Cleaning and validating 10,000 Indian Permanent Account Numbers (PANs)
using pandas and regex, then labelling each one as valid or invalid.

# The problem
Clean and validate a dataset of 10,000 Indian Permanent Account Numbers (PANs),
then label each one as **Valid** or **Invalid**.

**Cleaning:** handle missing values, remove duplicates, trim stray spaces and
convert everything to uppercase.

**A valid PAN** is 10 characters in the format `AAAAA1234A`:
- 5 letters, then 4 digits, then 1 letter
- no two neighbouring letters or digits can be the same (`AABCD`, `1123` are invalid)
- the 5 letters and the 4 digits can't run in sequence (`ABCDE`, `1234` are invalid)

**Output:** a summary report with the total records processed, valid PANs, invalid
PANs, and missing PANs.

--------------------------------------------------------------------------------------------

## What I did
- Loaded the raw Excel file into a pandas DataFrame
- Removed stray spaces and standardised every PAN to uppercase
- Removed 967 blank records and 8 duplicates, counting each one so every record is accounted for
- Used a regex to check the AAAAA1234A layout, plus custom rules to reject repeated
  neighbouring characters and straight sequences (ABCDE, 1234) in the letters and the digits
- Exported the labelled records and a summary sheet to Excel

## Results
| Metric | Count |
|---|---|
| Total records processed | 10,000 |
| Missing (blank) PANs | 967 |
| Duplicates removed | 8 |
| Valid PANs | 3,186 |
| Invalid PANs | 5,839 |

Of the 9,025 unique PANs checked, about 35% were valid and 65% invalid.

## How to run it
pip install pandas openpyxl
python3 pan_validation.py

## What I learned
- Writing compact validation rules with `any()` and `all()`
- Testing my own logic: my first version ran the sequence check across the whole PAN
  instead of the letters and digits separately, which let 7 invalid PANs through.
  Fixing it taught me to check edge cases.
- Keeping a running count and adding a check so the totals always add up

## Tools
Python, pandas, openpyxl, regex (`re`)
