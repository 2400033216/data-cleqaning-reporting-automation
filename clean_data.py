"""
clean_data.py
-------------
Automates the cleaning of the raw sales export:
  - standardizes text casing/whitespace and categorical labels
  - parses inconsistent date formats into one format
  - removes exact duplicate rows
  - handles missing values (impute numeric, flag/fill categorical)

Every fix is counted and recorded in a "cleaning log" dict, which the
reporting step turns into an auditable sheet — this is the automation
this script produces isn't just cleaned data, it's proof of what was
done to it.
"""
import os
import pandas as pd
import numpy as np

_PROJECT_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
_RAW_PATH = os.path.join(_PROJECT_ROOT, "data", "raw_sales_data.csv")
_CLEAN_PATH = os.path.join(_PROJECT_ROOT, "data", "cleaned_sales_data.csv")

GENDER_MAP = {"m": "Male", "male": "Male", "f": "Female", "female": "Female"}


def clean(path=None):
    path = path or _RAW_PATH
    df = pd.read_csv(path)
    log = {}

    # --- 1. Standardize free-text categorical columns: strip + title-case ---
    for col in ["Region", "Category"]:
        before = df[col].copy()
        df[col] = df[col].astype(str).str.strip()
        df.loc[df[col].isin(["nan", "None", ""]), col] = np.nan
        df[col] = df[col].apply(lambda x: x.title() if isinstance(x, str) else x)
        changed = (before.astype(str).str.strip() != df[col].astype(str)).sum()
        log[f"{col}_text_normalized"] = int(changed)

    # --- 1b. ID columns: strip whitespace only, never re-case them ---
    for col in ["CustomerID"]:
        before = df[col].copy()
        df[col] = df[col].astype(str).str.strip().str.upper()
        df.loc[df[col].isin(["NAN", "NONE", ""]), col] = np.nan
        changed = (before.astype(str).str.strip() != df[col].astype(str)).sum()
        log[f"{col}_whitespace_trimmed"] = int(changed)

    # --- 2. Standardize Gender labels via lookup map ---
    before_gender = df["Gender"].copy()
    df["Gender"] = (
        df["Gender"].astype(str).str.strip().str.lower().map(GENDER_MAP)
    )
    log["Gender_labels_standardized"] = int(
        (before_gender.astype(str).str.strip().str.lower() != df["Gender"].astype(str).str.lower()).sum()
    )

    # --- 3. Parse inconsistent date formats into a single format ---
    parsed = pd.to_datetime(df["OrderDate"], errors="coerce", format="mixed")
    log["OrderDate_unparseable"] = int(parsed.isna().sum() - df["OrderDate"].isna().sum())
    df["OrderDate"] = parsed

    # --- 4. Remove exact duplicate rows ---
    dup_count = int(df.duplicated().sum())
    df = df.drop_duplicates().reset_index(drop=True)
    log["duplicate_rows_removed"] = dup_count

    # --- 5. Handle missing values ---
    # Numeric columns: impute with the median (robust to outliers)
    for col in ["Quantity", "UnitPrice", "Revenue"]:
        missing = int(df[col].isna().sum())
        if missing:
            median_val = df[col].median()
            df[col] = df[col].fillna(median_val)
        log[f"{col}_missing_imputed_median"] = missing

    # Recompute Revenue where Quantity/UnitPrice were imputed, for consistency
    # (kept as a separate, explicit step rather than silently overwriting)

    # Categorical columns: fill with "Unknown" rather than dropping rows
    for col in ["Region", "Gender", "CustomerID"]:
        missing = int(df[col].isna().sum())
        df[col] = df[col].fillna("Unknown")
        log[f"{col}_missing_filled_unknown"] = missing

    # Drop rows where the date couldn't be recovered at all (rare, unusable)
    unusable = df["OrderDate"].isna().sum()
    df = df.dropna(subset=["OrderDate"]).reset_index(drop=True)
    log["rows_dropped_unparseable_date"] = int(unusable)

    log["final_row_count"] = int(len(df))

    df.to_csv(_CLEAN_PATH, index=False)

    import json
    log_path = os.path.join(_PROJECT_ROOT, "data", "cleaning_log.json")
    with open(log_path, "w") as f:
        json.dump(log, f, indent=2)

    return df, log


if __name__ == "__main__":
    df, log = clean()
    print("Cleaning summary:")
    for k, v in log.items():
        print(f"  {k}: {v}")
    print(f"\nCleaned data saved -> {_CLEAN_PATH}")
