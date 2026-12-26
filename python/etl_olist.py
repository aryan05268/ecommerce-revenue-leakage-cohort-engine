"""Olist E-Commerce ETL Pipeline with synthetic flaw injection & defensive cleaning.

Workflow:
1. Extract 7 Olist CSVs from data/raw/ and left-join products with category translations.
2. Inject deterministic worst-case data flaws (inject_messy_flaws, seed=42) and save
   dirty snapshots to data/dirty/.
3. Standardize, defensively clean, and quarantine invalid records into
   data_quality_errors. Save cleaned snapshots and error log to data/processed/.
4. Load all 6 staging tables plus data_quality_errors into MySQL via SQLAlchemy.
5. Print a before-vs-after audit summary per table and per error type.
"""

from __future__ import annotations

import os
from datetime import datetime, timezone
from pathlib import Path

import numpy as np
import pandas as pd
from dotenv import load_dotenv
from sqlalchemy import create_engine

PROJECT_ROOT = Path(__file__).resolve().parent.parent
RAW_DIR = PROJECT_ROOT / "data" / "raw"
DIRTY_DIR = PROJECT_ROOT / "data" / "dirty"
PROCESSED_DIR = PROJECT_ROOT / "data" / "processed"

SEED = 42
CHUNKSIZE = 2000


def strip_text(series: pd.Series, lowercase: bool = False) -> pd.Series:
    """Strip leading/trailing whitespace while preserving missing values."""
    cleaned = series.astype("string").str.strip()
    if lowercase:
        cleaned = cleaned.str.lower()
    cleaned = cleaned.replace("", pd.NA)
    return cleaned.astype(object).where(cleaned.notna(), np.nan)


def clean_currency(series: pd.Series) -> pd.Series:
    """Strip currency symbols ('R$') and spaces, then coerce to float64."""
    cleaned = (
        series.astype("string")
        .str.replace("R$", "", regex=False)
        .str.replace(" ", "", regex=False)
        .str.strip()
    )
    numeric = pd.to_numeric(cleaned, errors="coerce")
    return pd.Series(
        numeric.to_numpy(dtype="float64", na_value=np.nan),
        index=series.index,
    )


def make_error_records(
    record_ids: pd.Series,
    table_name: str,
    error_type: str,
    logged_at: str,
) -> pd.DataFrame:
    """Build a standardized quarantine DataFrame for data_quality_errors."""
    if len(record_ids) == 0:
        return pd.DataFrame(
            columns=["record_id", "table_name", "error_type", "logged_at"]
        )
    return pd.DataFrame(
        {
            "record_id": record_ids.fillna("NULL").astype(str).to_numpy(),
            "table_name": table_name,
            "error_type": error_type,
            "logged_at": logged_at,
        }
    )


def extract_raw_data(raw_dir: Path = RAW_DIR) -> dict[str, pd.DataFrame]:
    """Read raw Olist CSV files and enrich products with English category names."""
    orders = pd.read_csv(raw_dir / "olist_orders_dataset.csv")
    order_items = pd.read_csv(raw_dir / "olist_order_items_dataset.csv")
    customers = pd.read_csv(raw_dir / "olist_customers_dataset.csv")
    products = pd.read_csv(raw_dir / "olist_products_dataset.csv")
    translations = pd.read_csv(raw_dir / "product_category_name_translation.csv")
    payments = pd.read_csv(raw_dir / "olist_order_payments_dataset.csv")
    reviews = pd.read_csv(raw_dir / "olist_order_reviews_dataset.csv")

    products = products.merge(
        translations[["product_category_name", "product_category_name_english"]],
        on="product_category_name",
        how="left",
    )
    products["product_category_name_english"] = (
        products["product_category_name_english"].fillna("uncategorized")
    )

    return {
        "orders": orders,
        "order_items": order_items,
        "customers": customers,
        "products": products,
        "payments": payments,
        "reviews": reviews,
    }


def inject_messy_flaws(
    raw_tables: dict[str, pd.DataFrame],
    seed: int = SEED,
) -> dict[str, pd.DataFrame]:
    """Inject realistic worst-case data flaws into orders, order_items, and reviews."""
    rng = np.random.default_rng(seed)

    dirty_tables = {name: df.copy() for name, df in raw_tables.items()}

    # --- Orders ---
    orders = dirty_tables["orders"].copy()
    # Cast mutated columns to object so string flaws can be injected cleanly on pandas 2.x/3.x
    for col in ("order_id", "order_status", "order_purchase_timestamp", "order_delivered_customer_date"):
        orders[col] = orders[col].astype(object)

    # 0.5% duplicate order_ids
    n_dups = max(1, int(round(len(orders) * 0.005)))
    dup_rows = orders.sample(n=n_dups, random_state=seed)
    orders = pd.concat([orders, dup_rows], ignore_index=True)

    n_orders = len(orders)

    # 0.3% corrupted delivery dates ('2010-01-01 00:00:00')
    n_bad_deliv = max(1, int(round(n_orders * 0.003)))
    bad_deliv_idx = rng.choice(n_orders, size=n_bad_deliv, replace=False)
    orders.loc[bad_deliv_idx, "order_delivered_customer_date"] = "2010-01-01 00:00:00"

    # 0.2% unparseable ('INVALID_DATE') and future ('2099-01-01 00:00:00') purchase dates
    n_bad_purchase = max(2, int(round(n_orders * 0.002)))
    bad_purchase_idx = rng.choice(n_orders, size=n_bad_purchase, replace=False)
    half_purchase = n_bad_purchase // 2
    orders.loc[bad_purchase_idx[:half_purchase], "order_purchase_timestamp"] = "INVALID_DATE"
    orders.loc[bad_purchase_idx[half_purchase:], "order_purchase_timestamp"] = "2099-01-01 00:00:00"

    # 1.0% dirty order_status casing/whitespace (' DELIVERED ', 'Canceled')
    n_dirty_status = max(2, int(round(n_orders * 0.01)))
    dirty_status_idx = rng.choice(n_orders, size=n_dirty_status, replace=False)
    dirty_status_vals = rng.choice([" DELIVERED ", "Canceled"], size=n_dirty_status)
    orders.loc[dirty_status_idx, "order_status"] = dirty_status_vals

    # 0.5% leading/trailing spaces on order_id
    n_ws_id = max(1, int(round(n_orders * 0.005)))
    ws_id_idx = rng.choice(n_orders, size=n_ws_id, replace=False)
    pads = rng.choice(["left", "right", "both"], size=n_ws_id)
    orders.loc[ws_id_idx, "order_id"] = [
        f"  {val}" if p == "left" else f"{val}  " if p == "right" else f" {val} "
        for val, p in zip(orders.loc[ws_id_idx, "order_id"].astype(str), pads)
    ]

    dirty_tables["orders"] = orders

    # --- Order Items ---
    items = dirty_tables["order_items"].copy()
    items["price"] = items["price"].astype(object)
    items["freight_value"] = items["freight_value"].astype(object)
    items["product_id"] = items["product_id"].astype(object)
    items["order_id"] = items["order_id"].astype(object)

    n_items = len(items)

    # Disjoint index pool for 0.3% string-poisoned prices + 0.3% negative prices
    n_str_price = max(2, int(round(n_items * 0.003)))
    n_neg_price = max(1, int(round(n_items * 0.003)))
    price_flaw_idx = rng.choice(n_items, size=n_str_price + n_neg_price, replace=False)
    str_price_idx = price_flaw_idx[:n_str_price]
    neg_price_idx = price_flaw_idx[n_str_price:]

    items.loc[str_price_idx, "price"] = rng.choice(["N/A", "R$ 99.90"], size=n_str_price)
    orig_prices = pd.to_numeric(items.loc[neg_price_idx, "price"], errors="coerce").fillna(50.0)
    items.loc[neg_price_idx, "price"] = -orig_prices.abs()

    # 0.5% null product_ids
    n_null_sku = max(1, int(round(n_items * 0.005)))
    null_sku_idx = rng.choice(n_items, size=n_null_sku, replace=False)
    items.loc[null_sku_idx, "product_id"] = np.nan

    # 50 completely orphaned rows with fake order_ids ('ORPHAN_ORDER_...')
    orphan_template = raw_tables["order_items"].sample(n=50, random_state=seed).copy()
    orphan_template["price"] = orphan_template["price"].astype(object)
    orphan_template["freight_value"] = orphan_template["freight_value"].astype(object)
    orphan_template["order_id"] = [f"ORPHAN_ORDER_{i:04d}" for i in range(1, 51)]
    items = pd.concat([items, orphan_template], ignore_index=True)

    dirty_tables["order_items"] = items

    # --- Reviews ---
    reviews = dirty_tables["reviews"].copy()
    n_reviews = len(reviews)
    n_bad_score = max(2, int(round(n_reviews * 0.003)))
    bad_score_idx = rng.choice(n_reviews, size=n_bad_score, replace=False)
    reviews.loc[bad_score_idx, "review_score"] = rng.choice([0, 99], size=n_bad_score)

    dirty_tables["reviews"] = reviews

    return dirty_tables


def save_dirty_snapshots(
    dirty_tables: dict[str, pd.DataFrame],
    dirty_dir: Path = DIRTY_DIR,
) -> None:
    """Persist dirty orders, order_items, and reviews CSV snapshots."""
    dirty_dir.mkdir(parents=True, exist_ok=True)
    dirty_tables["orders"].to_csv(dirty_dir / "dirty_orders.csv", index=False)
    dirty_tables["order_items"].to_csv(dirty_dir / "dirty_order_items.csv", index=False)
    dirty_tables["reviews"].to_csv(dirty_dir / "dirty_reviews.csv", index=False)


def clean_and_quarantine(
    dirty_tables: dict[str, pd.DataFrame],
) -> tuple[dict[str, pd.DataFrame], pd.DataFrame]:
    """Standardize fields, quarantine invalid rows, and return clean tables + error log."""
    logged_at = datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M:%S")
    error_frames: list[pd.DataFrame] = []

    # 1. Clean & standardize secondary tables first (IDs only)
    customers = dirty_tables["customers"].copy()
    customers["customer_id"] = strip_text(customers["customer_id"])

    products = dirty_tables["products"].copy()
    products["product_id"] = strip_text(products["product_id"])
    products["product_category_name_english"] = (
        products["product_category_name_english"].fillna("uncategorized")
    )

    payments = dirty_tables["payments"].copy()
    payments["order_id"] = strip_text(payments["order_id"])

    # 2. Clean Orders
    orders = dirty_tables["orders"].copy()
    orders["order_id"] = strip_text(orders["order_id"])
    orders["customer_id"] = strip_text(orders["customer_id"])
    orders["order_status"] = strip_text(orders["order_status"], lowercase=True)

    order_date_cols = [
        "order_purchase_timestamp",
        "order_approved_at",
        "order_delivered_carrier_date",
        "order_delivered_customer_date",
        "order_estimated_delivery_date",
    ]
    for col in order_date_cols:
        orders[col] = pd.to_datetime(orders[col], errors="coerce")

    # Quarantine duplicate order_ids (keep first occurrence)
    dup_mask = orders.duplicated(subset=["order_id"], keep="first")
    error_frames.append(
        make_error_records(
            orders.loc[dup_mask, "order_id"],
            "stg_orders",
            "DUPLICATE_ORDER_ID",
            logged_at,
        )
    )
    orders = orders.loc[~dup_mask].copy()

    # Quarantine unparseable or future purchase dates
    now_ts = pd.Timestamp.now()
    bad_purchase_mask = (
        orders["order_purchase_timestamp"].isna()
        | (orders["order_purchase_timestamp"] > now_ts)
    )
    error_frames.append(
        make_error_records(
            orders.loc[bad_purchase_mask, "order_id"],
            "stg_orders",
            "UNPARSEABLE_OR_FUTURE_PURCHASE_DATE",
            logged_at,
        )
    )
    orders = orders.loc[~bad_purchase_mask].copy()

    # Quarantine invalid delivery timestamps (delivered before purchase or pre-2016)
    bad_delivery_mask = orders["order_delivered_customer_date"].notna() & (
        (orders["order_delivered_customer_date"] < orders["order_purchase_timestamp"])
        | (orders["order_delivered_customer_date"] < pd.Timestamp("2016-01-01"))
    )
    error_frames.append(
        make_error_records(
            orders.loc[bad_delivery_mask, "order_id"],
            "stg_orders",
            "INVALID_DELIVERY_TIMESTAMP",
            logged_at,
        )
    )
    orders = orders.loc[~bad_delivery_mask].reset_index(drop=True)

    # 3. Clean Order Items
    items = dirty_tables["order_items"].copy()
    items["order_id"] = strip_text(items["order_id"])
    items["product_id"] = strip_text(items["product_id"])
    items["shipping_limit_date"] = pd.to_datetime(items["shipping_limit_date"], errors="coerce")
    items["price"] = clean_currency(items["price"])
    items["freight_value"] = clean_currency(items["freight_value"])

    item_record_id = (
        items["order_id"].fillna("NULL").astype(str)
        + ":"
        + items["order_item_id"].fillna("NULL").astype(str)
    )

    # Quarantine null product_ids
    null_sku_mask = items["product_id"].isna()
    error_frames.append(
        make_error_records(
            item_record_id.loc[null_sku_mask],
            "stg_order_items",
            "NULL_SKU_ID",
            logged_at,
        )
    )
    items = items.loc[~null_sku_mask].copy()
    item_record_id = item_record_id.loc[~null_sku_mask]

    # Quarantine non-positive or corrupt prices
    bad_price_mask = items["price"].isna() | (items["price"] <= 0)
    error_frames.append(
        make_error_records(
            item_record_id.loc[bad_price_mask],
            "stg_order_items",
            "NON_POSITIVE_OR_CORRUPT_PRICE",
            logged_at,
        )
    )
    items = items.loc[~bad_price_mask].copy()
    item_record_id = item_record_id.loc[~bad_price_mask]

    # Quarantine orphaned order items against cleaned stg_orders
    valid_order_ids = set(orders["order_id"].dropna())
    orphan_mask = ~items["order_id"].isin(valid_order_ids)
    error_frames.append(
        make_error_records(
            item_record_id.loc[orphan_mask],
            "stg_order_items",
            "ORPHAN_ORDER_ITEM",
            logged_at,
        )
    )
    items = items.loc[~orphan_mask].reset_index(drop=True)

    # 4. Clean Reviews
    reviews = dirty_tables["reviews"].copy()
    reviews["order_id"] = strip_text(reviews["order_id"])
    reviews["review_creation_date"] = pd.to_datetime(
        reviews["review_creation_date"], errors="coerce"
    )
    reviews["review_answer_timestamp"] = pd.to_datetime(
        reviews["review_answer_timestamp"], errors="coerce"
    )
    score_num = pd.to_numeric(reviews["review_score"], errors="coerce")
    bad_review_mask = ~score_num.isin([1, 2, 3, 4, 5])
    error_frames.append(
        make_error_records(
            reviews.loc[bad_review_mask, "review_id"],
            "stg_reviews",
            "INVALID_REVIEW_SCORE",
            logged_at,
        )
    )
    reviews = reviews.loc[~bad_review_mask].copy()
    reviews["review_score"] = score_num.loc[~bad_review_mask].astype("int64")
    reviews = reviews.reset_index(drop=True)

    clean_tables = {
        "orders": orders,
        "order_items": items,
        "customers": customers,
        "products": products,
        "payments": payments,
        "reviews": reviews,
    }

    data_quality_errors = pd.concat(error_frames, ignore_index=True)
    return clean_tables, data_quality_errors


def save_clean_snapshots(
    clean_tables: dict[str, pd.DataFrame],
    dq_errors: pd.DataFrame,
    processed_dir: Path = PROCESSED_DIR,
) -> None:
    """Export all 6 cleaned DataFrames and data_quality_errors to data/processed/."""
    processed_dir.mkdir(parents=True, exist_ok=True)
    for name, df in clean_tables.items():
        df.to_csv(processed_dir / f"clean_{name}.csv", index=False)
    dq_errors.to_csv(processed_dir / "data_quality_errors.csv", index=False)


def load_to_mysql(
    clean_tables: dict[str, pd.DataFrame],
    dq_errors: pd.DataFrame,
) -> None:
    """Load the 6 staging tables and data_quality_errors into MySQL."""
    load_dotenv(PROJECT_ROOT / ".env")
    db_uri = os.getenv("DB_URI")
    if not db_uri:
        raise ValueError("DB_URI is not set in .env")

    engine = create_engine(db_uri, pool_pre_ping=True)

    table_map = {
        "stg_orders": clean_tables["orders"],
        "stg_order_items": clean_tables["order_items"],
        "stg_customers": clean_tables["customers"],
        "stg_products": clean_tables["products"],
        "stg_payments": clean_tables["payments"],
        "stg_reviews": clean_tables["reviews"],
        "data_quality_errors": dq_errors,
    }

    try:
        for table_name, df in table_map.items():
            df.to_sql(
                name=table_name,
                con=engine,
                if_exists="replace",
                index=False,
                chunksize=CHUNKSIZE,
            )
            print(f"[MySQL] Loaded {table_name}: {len(df):,} rows")
    finally:
        engine.dispose()


def print_audit_summary(
    raw_tables: dict[str, pd.DataFrame],
    dirty_tables: dict[str, pd.DataFrame],
    clean_tables: dict[str, pd.DataFrame],
    dq_errors: pd.DataFrame,
) -> None:
    """Print before-vs-after audit tables per table and per error type."""
    print("\n" + "=" * 78)
    print("ETL AUDIT SUMMARY - PER TABLE")
    print("=" * 78)
    header = f"{'Table':<22} {'Raw Rows':>12} {'Dirty Rows':>12} {'Clean Rows':>12} {'Quarantined':>12}"
    print(header)
    print("-" * 78)

    total_raw = 0
    total_dirty = 0
    total_clean = 0
    total_quar = 0

    for name in ("orders", "order_items", "customers", "products", "payments", "reviews"):
        stg_name = f"stg_{name}"
        r_cnt = len(raw_tables[name])
        d_cnt = len(dirty_tables[name])
        c_cnt = len(clean_tables[name])
        q_cnt = int((dq_errors["table_name"] == stg_name).sum())

        total_raw += r_cnt
        total_dirty += d_cnt
        total_clean += c_cnt
        total_quar += q_cnt

        print(f"{stg_name:<22} {r_cnt:>12,} {d_cnt:>12,} {c_cnt:>12,} {q_cnt:>12,}")

    print("-" * 78)
    print(f"{'TOTAL':<22} {total_raw:>12,} {total_dirty:>12,} {total_clean:>12,} {total_quar:>12,}")

    print("\n" + "=" * 78)
    print("ETL AUDIT SUMMARY - QUARANTINED ROWS BY ERROR TYPE")
    print("=" * 78)
    print(f"{'Table':<20} {'Error Type':<42} {'Quarantined':>12}")
    print("-" * 78)

    if dq_errors.empty:
        print(f"{'(none)':<20} {'No data quality errors logged':<42} {0:>12,}")
    else:
        breakdown = (
            dq_errors.groupby(["table_name", "error_type"], as_index=False)
            .size()
            .sort_values(["table_name", "error_type"])
        )
        for row in breakdown.itertuples(index=False):
            print(f"{row.table_name:<20} {row.error_type:<42} {row.size:>12,}")

    print("-" * 78)
    print(f"{'TOTAL QUARANTINED':<63} {len(dq_errors):>12,}")
    print("=" * 78 + "\n")


def main() -> None:
    print("[1/5] Extracting raw Olist datasets from data/raw/...")
    raw_tables = extract_raw_data(RAW_DIR)

    print(f"[2/5] Injecting worst-case flaws (seed={SEED}) and saving dirty snapshots...")
    dirty_tables = inject_messy_flaws(raw_tables, seed=SEED)
    save_dirty_snapshots(dirty_tables, DIRTY_DIR)

    print("[3/5] Cleaning, standardizing, quarantining bad rows, and saving clean snapshots...")
    clean_tables, dq_errors = clean_and_quarantine(dirty_tables)
    save_clean_snapshots(clean_tables, dq_errors, PROCESSED_DIR)

    print("[4/5] Loading staging tables and data_quality_errors into MySQL...")
    load_to_mysql(clean_tables, dq_errors)

    print("[5/5] Printing audit summary...")
    print_audit_summary(raw_tables, dirty_tables, clean_tables, dq_errors)


if __name__ == "__main__":
    main()
