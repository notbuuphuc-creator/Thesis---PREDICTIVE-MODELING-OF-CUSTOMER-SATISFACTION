import pandas as pd
import numpy as np
import re

# =========================================
# LOAD DATA
# =========================================

print("Loading data...")
df = pd.read_excel("log_newest.xlsx")
total_raw = len(df)

print("=" * 60)
print("DATA FILTERING REPORT")
print("=" * 60)
print(f"\nTotal raw rows: {total_raw:,}")

# =========================================
# STEP 1: Keep only delivery orders
# Filter: loai_giao_hang must have a value
# This also ensures ngay_don_hang is populated (0% null after this filter)
# =========================================

df = df[df["loai_giao_hang"].notna()].copy()
after_delivery_type = len(df)
print(f"\nAfter keeping delivery orders (loai_giao_hang not null):")
print(f"  Remaining : {after_delivery_type:,}  ({after_delivery_type/total_raw*100:.1f}%)")
print(f"  Removed   : {total_raw - after_delivery_type:,}")
print(f"  Breakdown : {df['loai_giao_hang'].value_counts().to_dict()}")

# =========================================
# STEP 2: Remove orders without actual delivery time (store-to-store transfers)
# =========================================

df = df[df["thoi_gian_giao"].notna()].copy()
after_delivery_filter = len(df)
print(f"\nAfter removing missing thoi_gian_giao:")
print(f"  Remaining : {after_delivery_filter:,}  ({after_delivery_filter/total_raw*100:.1f}%)")
print(f"  Removed   : {after_delivery_type - after_delivery_filter:,}")

# =========================================
# STEP 3: Remove non-retail stores
# =========================================

STORE_COL = "cua_hang"

exclude_patterns = [
    r"B2B",
    r"shop\s*online",
    r"shoponline",
    r"PBH",
    r"phòng\s*bảo\s*hành",
    r"bảo\s*hành",
    r"kho",
    r"warehouse",
    r"trung\s*tâm",
    r"TTBH",
    r"nội\s*bộ",
    r"internal",
    r"test",
    r"demo",
    r"\bHO\b",   # Full-word match: avoids province codes like THO, BHO, PHO
    r"văn\s*phòng",
    r"VP\b",
    r"logistics",
    r"phân\s*phối",
    r"đối\s*tác",
    r"partner",
    r"wholesale",
    r"sỉ\b",
    r"corporate",
    r"doanh\s*nghiệp",
]

exclude_regex = "|".join(exclude_patterns)
excluded_mask = df[STORE_COL].str.contains(exclude_regex, case=False, na=False, regex=True)

excluded_stores = df[excluded_mask][STORE_COL].unique()
if len(excluded_stores) > 0:
    print(f"\nNon-retail stores excluded ({len(excluded_stores)}):")
    for s in sorted(excluded_stores)[:20]:
        print(f"  - {s}: {(df[STORE_COL] == s).sum():,} orders")
    if len(excluded_stores) > 20:
        print(f"  ... and {len(excluded_stores) - 20} more")

df = df[~excluded_mask].copy()
after_store_filter = len(df)
print(f"\nAfter removing non-retail stores:")
print(f"  Remaining : {after_store_filter:,}  ({after_store_filter/total_raw*100:.1f}%)")
print(f"  Removed   : {after_delivery_filter - after_store_filter:,}")

# =========================================
# STEP 4: Parse datetimes
# =========================================

# Columns may be stored as Excel serial date floats or UTC string timestamps.
# Detect and handle both formats.
def parse_date_col(series):
    """
    Parse datetime columns that contain strings like '2025-09-28 11:39:36.633 UTC'.
    Pandas cannot parse the trailing ' UTC' suffix directly, so strip it first
    then localize to UTC.
    """
    if pd.api.types.is_float_dtype(series):
        # Excel serial number: days since 1899-12-30
        excel_epoch = pd.Timestamp("1899-12-30")
        parsed = excel_epoch + pd.to_timedelta(series, unit="D")
        return parsed.dt.tz_localize("UTC")
    else:
        # Strip trailing ' UTC' / '+00:00' / 'Z' timezone labels, then localize
        clean = (
            series.astype(str)
            .str.replace(r"\s*UTC$", "", regex=True)
            .str.replace(r"\+00:00$", "", regex=True)
            .str.replace(r"Z$", "", regex=True)
            .str.strip()
        )
        # Replace 'nan' strings (from NaN rows) back to NaN
        clean = clean.where(series.notna(), other=np.nan)
        # format='mixed' (pandas 2.0+) parses each element independently,
        # handling the mix of '2025-09-27 00:01:21' and '2025-09-28 11:39:36.633'
        parsed = pd.to_datetime(clean, format="mixed", dayfirst=False, errors="coerce")
        return parsed.dt.tz_localize("UTC")

for col in ["ngay_don_hang", "thoi_gian_giao", "giao_hang_truoc"]:
    df[col] = parse_date_col(df[col])

# Drop rows where essential timestamps are still null after parsing
required_cols = ["ngay_don_hang", "thoi_gian_giao"]
bad_dates_mask = df[required_cols].isna().any(axis=1)
dropped = bad_dates_mask.sum()
if dropped > 0:
    print(f"\nDropped {dropped:,} rows with unparseable dates in {required_cols}")
    print(f"  null ngay_don_hang : {df['ngay_don_hang'].isna().sum():,}")
    print(f"  null thoi_gian_giao: {df['thoi_gian_giao'].isna().sum():,}")
    print(f"  tinh_trang_don of dropped rows:")
    print(df[bad_dates_mask]["tinh_trang_don"].value_counts().to_string())
df = df[~bad_dates_mask].copy()

# =========================================
# STEP 5: Final dataset summary
# =========================================

unique_stores = df[STORE_COL].nunique()
print(f"\n{'=' * 60}")
print("FINAL FILTERED DATASET")
print("=" * 60)
print(f"Orders         : {len(df):,}  ({len(df)/total_raw*100:.1f}% of raw)")
print(f"Unique stores  : {unique_stores}")
print(f"Date range     : {df['ngay_don_hang'].min().date()} to {df['ngay_don_hang'].max().date()}")
print("=" * 60)

# =========================================
# STEP 6: Row-level feature engineering
# =========================================

# Month bucket (from order date)
df["month"] = df["ngay_don_hang"].dt.to_period("M")

# Delivery speed: order creation → actual delivery
df["delivery_speed_hours"] = (
    df["thoi_gian_giao"] - df["ngay_don_hang"]
).dt.total_seconds() / 3600

# Negative speeds are data errors — nullify them
df.loc[df["delivery_speed_hours"] < 0, "delivery_speed_hours"] = np.nan

# On-time flags (only meaningful when giao_hang_truoc is present)
has_promise = df["giao_hang_truoc"].notna()
df["is_ontime"] = np.where(has_promise, df["thoi_gian_giao"] <= df["giao_hang_truoc"], np.nan)
df["is_late"]   = np.where(has_promise, df["thoi_gian_giao"] >  df["giao_hang_truoc"], np.nan)

# Delay hours (positive = late, 0 = on-time/early)
df["delay_hours"] = np.where(
    has_promise & (df["thoi_gian_giao"] > df["giao_hang_truoc"]),
    (df["thoi_gian_giao"] - df["giao_hang_truoc"]).dt.total_seconds() / 3600,
    np.nan,
)

# Promise gap (negative = early, positive = late)
df["promise_gap_hours"] = np.where(
    has_promise,
    (df["thoi_gian_giao"] - df["giao_hang_truoc"]).dt.total_seconds() / 3600,
    np.nan,
)

# =========================================
# STEP 7: Aggregate into feature table (store × month)
# =========================================

agg_result = df.groupby([STORE_COL, "month"]).agg(
    # Delivery speed (mean & median only — p90 dropped)
    speed_mean_hours=("delivery_speed_hours", "mean"),
    speed_median_hours=("delivery_speed_hours", "median"),
    # Denominator for rates (kept internally, dropped from final output)
    _orders_with_promise=("giao_hang_truoc", "count"),
    _ontime_count=("is_ontime", "sum"),
    _late_count=("is_late", "sum"),
    # Delay stats (late orders only)
    delay_mean_hours=("delay_hours", "mean"),
    delay_max_hours=("delay_hours", "max"),
    # Promise gap (all orders with promise)
    promise_gap_mean_hours=("promise_gap_hours", "mean"),
).reset_index()

# Derived rate columns (normalized — counts dropped)
agg_result["ontime_rate"] = agg_result["_ontime_count"] / agg_result["_orders_with_promise"]
agg_result["late_rate"]   = agg_result["_late_count"]   / agg_result["_orders_with_promise"]

# Drop internal helper columns
agg_result.drop(columns=["_orders_with_promise", "_ontime_count", "_late_count"], inplace=True)

# Drop 2025-09 (partial / incomplete month)
agg_result = agg_result[agg_result["month"].astype(str) != "2025-09"].reset_index(drop=True)

# delay stats are NaN when no orders were late (= 0 delay) — fill with 0
agg_result["delay_mean_hours"] = agg_result["delay_mean_hours"].fillna(0)
agg_result["delay_max_hours"]  = agg_result["delay_max_hours"].fillna(0)

# Round float columns for readability
float_cols = [c for c in agg_result.columns if agg_result[c].dtype == float]
agg_result[float_cols] = agg_result[float_cols].round(2)

# =========================================
# STEP 8: Save output
# =========================================

output_path = "delivery_features.xlsx"
agg_result.to_excel(output_path, index=False)

print(f"\nFeature table saved -> {output_path}")
print(f"Shape: {agg_result.shape[0]:,} rows × {agg_result.shape[1]} columns")
print(f"\nColumns:")
for col in agg_result.columns:
    print(f"  {col}")

print(f"\nPreview (first 5 rows):")
print(agg_result.head().to_string())
