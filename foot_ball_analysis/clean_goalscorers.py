"""
Data cleaning and preparation pipeline for goalscorers.csv.

This script works only on a copy of goalscorers.csv.
It uses former_names.csv only to standardize historical team names.
"""

from pathlib import Path
import shutil
import sys
import pandas as pd


# Relative file paths
ORIGINAL_FILE = Path("goalscorers.csv")
WORKING_FILE = Path("goalscorers_working.csv")
FORMER_NAMES_FILE = Path("former_names.csv")
OUTPUT_FILE = Path("goalscorers_clean.csv")

# Expected columns in goalscorers.csv
REQUIRED_COLUMNS = [
    "date",
    "home_team",
    "away_team",
    "team",
    "scorer",
    "minute",
    "own_goal",
    "penalty",
    "assist",
]


def copy_original_file(source_path: Path, working_path: Path) -> Path:
    """
    Copy the original CSV file to a working copy.

    Args:
        source_path: Path to the original goalscorers.csv file.
        working_path: Path where the working copy will be saved.

    Returns:
        Path to the working copy.
    """
    print("=" * 60)
    print("STEP 0: COPY ORIGINAL FILE")
    print("=" * 60)

    if not source_path.exists():
        raise FileNotFoundError(
            f"Original file not found: '{source_path}'. "
            "Place goalscorers.csv in the script folder."
        )

    # Work only on the copy, so the original file never changes.
    shutil.copy(source_path, working_path)
    print(f"Copied '{source_path}' to '{working_path}'.")
    print("Original file will not be modified.\n")
    return working_path


def load_and_inspect_data(file_path: Path) -> pd.DataFrame:
    """
    Load the working CSV file and print an initial quality report.

    Args:
        file_path: Path to the working copy of goalscorers.csv.

    Returns:
        Loaded pandas DataFrame.
    """
    print("=" * 60)
    print("STEP 1: LOAD AND INITIAL INSPECTION")
    print("=" * 60)

    if not file_path.exists():
        raise FileNotFoundError(f"Working file not found: '{file_path}'.")

    df = pd.read_csv(file_path)

    # Check that all expected columns exist before cleaning starts.
    missing_cols = [col for col in REQUIRED_COLUMNS if col not in df.columns]
    if missing_cols:
        raise ValueError(
            f"Missing required columns in '{file_path}': {missing_cols}"
        )

    print(f"Row count: {len(df):,}")
    print(f"Column count: {df.shape[1]}")
    print("\nData types and missing value percentages:")

    report = pd.DataFrame({
        "dtype": df.dtypes.astype(str),
        "missing_count": df.isna().sum(),
        "missing_pct": (df.isna().mean() * 100).round(2),
    })
    print(report.to_string())
    print()
    return df


def handle_duplicates(df: pd.DataFrame) -> pd.DataFrame:
    """
    Remove invalid duplicate goals while keeping valid multi-goal records.

    Args:
        df: Input DataFrame.

    Returns:
        DataFrame with invalid duplicates removed.
    """
    print("=" * 60)
    print("STEP 2: HANDLE DUPLICATES")
    print("=" * 60)

    # Invalid duplicate rule:
    # The same player scoring for the same team in the same match
    # at the exact same minute is a duplicate record.
    duplicate_subset = [
        "date",
        "home_team",
        "away_team",
        "team",
        "scorer",
        "minute",
    ]

    # Valid case:
    # The same player can score two or more goals in the same match
    # at different minutes (for example, a brace or hat-trick).
    # Must keep all of those rows.
    valid_multi_goal_subset = [
        "date",
        "home_team",
        "away_team",
        "team",
        "scorer",
    ]

    rows_before = len(df)
    dup_mask = df.duplicated(subset=duplicate_subset, keep="first")
    dup_count = int(dup_mask.sum())

    # Drop only exact duplicates and keep the first occurrence.
    df_clean = df.loc[~dup_mask].copy()
    rows_after = len(df_clean)

    # Count valid multi-goal rows kept in the cleaned table.
    valid_multi_goal_rows = int(
        df_clean.duplicated(subset=valid_multi_goal_subset, keep=False).sum()
    )

    print(f"Before - Total rows: {rows_before:,}")
    print(f"Before - Invalid duplicates found: {dup_count:,}")
    print(f"After  - Invalid duplicates removed: {dup_count:,}")
    print(f"After  - Total rows: {rows_after:,}")
    print(
        f"Check  - Valid multi-goal rows kept (same match, different minutes): "
        f"{valid_multi_goal_rows:,}\n"
    )
    return df_clean


def handle_missing_values(df: pd.DataFrame) -> pd.DataFrame:
    """
    Inspect and clean missing values in 'assist' and 'minute' only.

    Args:
        df: Input DataFrame.

    Returns:
        DataFrame with cleaned 'assist', numeric 'minute', and 'minute_raw'.
    """
    print("=" * 60)
    print("STEP 3: HANDLE MISSING VALUES (assist & minute)")
    print("=" * 60)

    df = df.copy()

    # Convert blank text values (like "" or "   ") to missing values first.
    assist_raw = df["assist"].astype("string").str.strip().replace("", pd.NA)
    minute_str = df["minute"].astype("string").str.strip().replace("", pd.NA)

    # Calculate missing percentages for assist and minute only (Before).
    assist_missing_before = int(assist_raw.isna().sum())
    assist_pct_before = round(assist_raw.isna().mean() * 100, 2)
    minute_missing_before = int(minute_str.isna().sum())
    minute_pct_before = round(minute_str.isna().mean() * 100, 2)

    print("Before:")
    print(f"  - assist missing: {assist_missing_before:,} ({assist_pct_before}%)")
    print(f"  - minute missing: {minute_missing_before:,} ({minute_pct_before}%)")

    # 1) Clean 'assist':
    # Decision: replace missing values with "Unknown" instead of dropping rows.
    # Reason: dropping rows would remove real goals and break team/player totals.
    # Filling with "Unknown" also stops pandas groupby() from hiding missing values.
    # Analysis note: filter out "Unknown" when ranking top assist providers.
    df["assist"] = assist_raw.fillna("Unknown")

    # 2) Clean 'minute':
    # First, keep the original value in 'minute_raw' so stoppage-time info
    # like "45+2" or "90+3" is not lost.
    df["minute_raw"] = minute_str

    # Remove trailing ".0" from float-like text (for example, "45.0" -> "45").
    minute_no_decimal = minute_str.str.replace(r"\.0$", "", regex=True)

    # Count values that include stoppage time (such as "45+2" or "90+3").
    stoppage_mask = minute_no_decimal.str.match(r"^\d+\s*\+\s*\d+$", na=False)
    stoppage_count = int(stoppage_mask.sum())

    # Extract the base numeric minute before any '+' sign.
    # Example: "45+2" -> 45, "90+3" -> 90, "12" -> 12.
    base_minute_str = minute_no_decimal.str.extract(
        r"^(\d+)(?:\s*\+\s*\d+)?$", expand=False
    )
    df["minute"] = pd.to_numeric(base_minute_str, errors="coerce").astype("Int64")

    # Count non-empty values that could not be parsed as valid minutes.
    unparsed_minute_count = int((minute_str.notna() & df["minute"].isna()).sum())

    # Decision: keep missing 'minute' values as Null (pd.NA) and do not drop rows.
    # Reason: these rows are still valid goals for match and scorer counts.
    # Should only exclude Null minutes when doing time-based analysis.
    # Guessing a median minute would give false results in timing charts.
    assist_missing_after = int(df["assist"].isna().sum())
    assist_pct_after = round(df["assist"].isna().mean() * 100, 2)
    minute_missing_after = int(df["minute"].isna().sum())
    minute_pct_after = round(df["minute"].isna().mean() * 100, 2)

    print("After:")
    print(f"  - assist missing: {assist_missing_after:,} ({assist_pct_after}%)")
    print(f"  - minute missing: {minute_missing_after:,} ({minute_pct_after}%)")
    print(f"  - Stoppage-time strings parsed (e.g. 45+2, 90+3): {stoppage_count:,}")
    print(f"  - Invalid non-empty minute values set to Null: {unparsed_minute_count:,}")
    print(f"  - Total rows kept (no rows dropped): {len(df):,}\n")
    return df


def resolve_historical_names(
    df: pd.DataFrame, former_names_path: Path
) -> pd.DataFrame:
    """
    Standardize historical team names using former_names.csv.

    Args:
        df: Input DataFrame.
        former_names_path: Path to former_names.csv (columns: current, former).

    Returns:
        DataFrame with unified team names in home_team, away_team, and team.
    """
    print("=" * 60)
    print("STEP 4: RESOLVE HISTORICAL TEAM NAMES")
    print("=" * 60)

    if not former_names_path.exists():
        raise FileNotFoundError(
            f"Reference file not found: '{former_names_path}'. "
            "Place former_names.csv in the script folder."
        )

    ref_df = pd.read_csv(former_names_path)

    # Check that the reference table has the two required columns.
    required_ref_cols = ["current", "former"]
    missing_ref_cols = [c for c in required_ref_cols if c not in ref_df.columns]
    if missing_ref_cols:
        raise ValueError(
            f"Missing required columns in '{former_names_path}': {missing_ref_cols}"
        )

    # Drop incomplete mapping rows to keep matching safe.
    ref_clean = ref_df[required_ref_cols].dropna().copy()
    ref_clean["former"] = ref_clean["former"].astype(str)
    ref_clean["current"] = ref_clean["current"].astype(str)

    # Check for ambiguous mappings (one former name pointing to multiple current names).
    exact_groups = ref_clean.groupby("former")["current"].nunique()
    ambiguous_exact = sorted(exact_groups[exact_groups > 1].index.tolist())

    ref_clean["former_trimmed"] = ref_clean["former"].str.strip()
    ref_clean["current_trimmed"] = ref_clean["current"].str.strip()
    trimmed_groups = ref_clean.groupby("former_trimmed")["current_trimmed"].nunique()
    ambiguous_trimmed = sorted(trimmed_groups[trimmed_groups > 1].index.tolist())

    if ambiguous_exact or ambiguous_trimmed:
        print("Warning - Ambiguous mappings found in former_names.csv (skipped):")
        if ambiguous_exact:
            print(f"  - Exact ambiguous names: {ambiguous_exact}")
        if ambiguous_trimmed:
            print(f"  - Trimmed ambiguous names: {ambiguous_trimmed}")
    else:
        print("No ambiguous mappings found in former_names.csv.")

    # Build safe lookup dictionaries (excluding any ambiguous keys).
    safe_exact_df = ref_clean[~ref_clean["former"].isin(ambiguous_exact)]
    exact_map = dict(zip(safe_exact_df["former"], safe_exact_df["current_trimmed"]))

    safe_trimmed_df = ref_clean[
        ~ref_clean["former_trimmed"].isin(ambiguous_trimmed)
    ]
    trimmed_map = dict(
        zip(safe_trimmed_df["former_trimmed"], safe_trimmed_df["current_trimmed"])
    )

    # Lowercase lookup is used only to detect case-only near-misses for logging.
    lower_keys = set(safe_trimmed_df["former_trimmed"].str.lower())

    df = df.copy()
    team_columns = ["home_team", "away_team", "team"]

    for col in team_columns:
        series = df[col].astype("string")
        unique_before = series.nunique(dropna=True)

        # Stage 1: exact match first.
        exact_mask = series.isin(exact_map).fillna(False)
        exact_replaced = int(exact_mask.sum())
        updated = series.copy()
        updated.loc[exact_mask] = series.loc[exact_mask].map(exact_map)

        # Stage 2: trimmed match only for values not matched in Stage 1.
        trimmed_series = series.str.strip()
        trimmed_mask = (~exact_mask) & trimmed_series.isin(trimmed_map).fillna(False)
        trimmed_replaced = int(trimmed_mask.sum())
        updated.loc[trimmed_mask] = trimmed_series.loc[trimmed_mask].map(trimmed_map)

        # Detect case-only mismatches so the engineer can review them manually.
        not_matched_mask = (~exact_mask) & (~trimmed_mask) & series.notna()
        case_near_miss_mask = (
            not_matched_mask
            & trimmed_series.str.lower().isin(lower_keys).fillna(False)
        )
        case_near_misses = sorted(
            series.loc[case_near_miss_mask].unique().tolist()
        )

        # Clean outer whitespace on all remaining values for consistency.
        updated = updated.str.strip()
        df[col] = updated

        unique_after = df[col].nunique(dropna=True)
        total_replaced = exact_replaced + trimmed_replaced

        # Unmatched names are mostly modern team names that never changed.
        unmatched_unique = sorted(
            series.loc[not_matched_mask].str.strip().unique().tolist()
        )

        print(f"\nColumn '{col}':")
        print(f"  - Before unique teams: {unique_before:,}")
        print(f"  - Replaced (exact match): {exact_replaced:,}")
        print(f"  - Replaced (after trim): {trimmed_replaced:,}")
        print(f"  - Total replaced: {total_replaced:,}")
        print(f"  - After unique teams: {unique_after:,}")
        print(
            f"  - Unique values not matched in former_names.csv: "
            f"{len(unmatched_unique):,} (sample: {unmatched_unique[:5]})"
        )
        if case_near_misses:
            print(
                f"  - Warning (case-only near-misses not auto-changed): "
                f"{case_near_misses}"
            )

    print()
    return df


def engineer_features(df: pd.DataFrame) -> pd.DataFrame:
    """
    Create date features, 15-minute buckets, and clean boolean columns.

    Args:
        df: Input DataFrame.

    Returns:
        DataFrame with 'year', 'decade', 'minute_bucket', and clean booleans.
    """
    print("=" * 60)
    print("STEP 5: FEATURE ENGINEERING")
    print("=" * 60)

    df = df.copy()

    # 1) Convert 'date' to datetime and extract 'year' and 'decade'.
    date_missing_before = int(df["date"].isna().sum())
    df["date"] = pd.to_datetime(df["date"], errors="coerce")
    date_missing_after = int(df["date"].isna().sum())
    invalid_dates = date_missing_after - date_missing_before

    df["year"] = df["date"].dt.year.astype("Int64")
    df["decade"] = ((df["year"] // 10) * 10).astype("Int64")

    print("Date conversion:")
    print(f"  - Before missing dates: {date_missing_before:,}")
    print(f"  - After missing/invalid dates: {date_missing_after:,}")
    print(f"  - Unparseable date values found: {invalid_dates:,}")

    # 2) Build 'minute_bucket' using the cleaned numeric minute.
    # Stoppage time in the first half ("45+2") stays in "31-45".
    # Stoppage time after 90 ("90+3") and extra time (> 90) go to "+90".
    minute_num = df["minute"]
    is_stoppage_90 = (
        df["minute_raw"]
        .astype("string")
        .str.strip()
        .str.match(r"^90\s*\+\s*\d+$", na=False)
    )

    buckets = pd.Series(pd.NA, index=df.index, dtype="string")
    buckets = buckets.mask(((minute_num >= 1) & (minute_num <= 15)).fillna(False), "1-15")
    buckets = buckets.mask(((minute_num >= 16) & (minute_num <= 30)).fillna(False), "16-30")
    buckets = buckets.mask(((minute_num >= 31) & (minute_num <= 45)).fillna(False), "31-45")
    buckets = buckets.mask(((minute_num >= 46) & (minute_num <= 60)).fillna(False), "46-60")
    buckets = buckets.mask(((minute_num >= 61) & (minute_num <= 75)).fillna(False), "61-75")
    buckets = buckets.mask(
        ((minute_num >= 76) & (minute_num <= 90) & (~is_stoppage_90)).fillna(False),
        "76-90",
    )
    buckets = buckets.mask(((minute_num > 90) | is_stoppage_90).fillna(False), "+90")

    df["minute_bucket"] = buckets

    out_of_range_minutes = int((minute_num < 1).fillna(False).sum())
    print("\nMinute buckets:")
    print(f"  - Out-of-range minutes (< 1) left as Null: {out_of_range_minutes:,}")
    print(f"  - Missing minute_bucket count: {int(df['minute_bucket'].isna().sum()):,}")
    print("  - Distribution:")
    print(df["minute_bucket"].value_counts(dropna=False).to_string())

    # 3) Standardize 'own_goal' and 'penalty' to clean nullable Boolean values.
    bool_map = {
        "true": True,
        "1": True,
        "1.0": True,
        "yes": True,
        "y": True,
        "t": True,
        "نعم": True,
        "false": False,
        "0": False,
        "0.0": False,
        "no": False,
        "n": False,
        "f": False,
        "لا": False,
    }

    print("\nBoolean columns standardization:")
    for col in ["own_goal", "penalty"]:
        before_dtype = str(df[col].dtype)
        before_missing = int(df[col].isna().sum())
        before_unique = df[col].dropna().unique().tolist()[:10]

        normalized = df[col].astype("string").str.strip().str.lower()
        mapped = normalized.map(bool_map).astype("boolean")

        invalid_bool_count = int((normalized.notna() & mapped.isna()).sum())
        df[col] = mapped

        after_dtype = str(df[col].dtype)
        after_missing = int(df[col].isna().sum())

        print(f"  Column '{col}':")
        print(f"    - Before: dtype={before_dtype}, missing={before_missing:,}, sample_values={before_unique}")
        print(f"    - After : dtype={after_dtype}, missing={after_missing:,}, invalid_converted_to_null={invalid_bool_count:,}")
        print(f"    - Counts: {df[col].value_counts(dropna=False).to_dict()}")

    print()
    return df


def create_match_key(df: pd.DataFrame) -> pd.DataFrame:
    """
    Create a composite match_key from date, home_team, and away_team.

    Args:
        df: Input DataFrame.

    Returns:
        DataFrame with the new 'match_key' column.
    """
    print("=" * 60)
    print("STEP 6: CREATE COMPOSITE MATCH KEY")
    print("=" * 60)

    df = df.copy()
    cols_before = df.shape[1]

    # Prepare clean text parts for the composite key.
    date_part = df["date"].dt.strftime("%Y-%m-%d").astype("string")
    home_part = (
        df["home_team"]
        .astype("string")
        .str.strip()
        .str.replace(r"\s+", " ", regex=True)
        .str.lower()
    )
    away_part = (
        df["away_team"]
        .astype("string")
        .str.strip()
        .str.replace(r"\s+", " ", regex=True)
        .str.lower()
    )

    # This composite key will be used to join this file with other tables
    # in the next step
    df["match_key"] = date_part + "_" + home_part + "_" + away_part

    cols_after = df.shape[1]
    missing_keys = int(df["match_key"].isna().sum())
    unique_matches = df["match_key"].nunique(dropna=True)

    print(f"Before - Column count: {cols_before}")
    print(f"After  - Column count: {cols_after}")
    print(f"Total rows: {len(df):,}")
    print(f"Unique match_key values: {unique_matches:,}")
    print(f"Missing match_key values: {missing_keys:,}")
    print(f"Sample match_key values: {df['match_key'].dropna().head(3).tolist()}\n")
    return df


def export_clean_data(df: pd.DataFrame, output_path: Path) -> None:
    """
    Export the cleaned DataFrame to UTF-8-SIG CSV and print the final summary.

    Args:
        df: Cleaned DataFrame.
        output_path: Destination path for goalscorers_clean.csv.
    """
    print("=" * 60)
    print("STEP 7: EXPORT CLEAN DATA & FINAL SUMMARY")
    print("=" * 60)

    # Order columns: cleaned original columns first, then derived columns.
    derived_columns = [
        "minute_raw",
        "year",
        "decade",
        "minute_bucket",
        "match_key",
    ]
    final_columns = REQUIRED_COLUMNS + [
        col for col in derived_columns if col in df.columns
    ]
    df_final = df[final_columns].copy()

    # Export with utf-8-sig so Excel and Arabic/international text open cleanly.
    df_final.to_csv(output_path, index=False, encoding="utf-8-sig")

    added_columns = [col for col in df_final.columns if col not in REQUIRED_COLUMNS]

    print(f"Exported clean file to: '{output_path}'")
    print(f"Final table shape: {df_final.shape}")
    print(f"Final row count: {len(df_final):,}")
    print(f"New columns added: {added_columns}")
    print("Pipeline completed successfully.")


def main() -> None:
    """Run all cleaning steps in order on a working copy of goalscorers.csv."""
    try:
        working_path = copy_original_file(ORIGINAL_FILE, WORKING_FILE)
        df = load_and_inspect_data(working_path)
        df = handle_duplicates(df)
        df = handle_missing_values(df)
        df = resolve_historical_names(df, FORMER_NAMES_FILE)
        df = engineer_features(df)
        df = create_match_key(df)
        export_clean_data(df, OUTPUT_FILE)
    except (FileNotFoundError, ValueError, pd.errors.EmptyDataError) as err:
        print(f"\n[ERROR] Pipeline stopped: {err}", file=sys.stderr)
        sys.exit(1)


if __name__ == "__main__":
    main()