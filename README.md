# E-Commerce Retention Tracker Pipeline

An end-to-end data engineering and analytics pipeline built on the **Olist Brazilian E-Commerce** dataset. It demonstrates reproducible ingestion, synthetic worst-case data flaw injection, defensive cleaning with quarantine logging, MySQL staging loads, and downstream SQL / Excel / Power BI retention analysis.

## Project Structure

```text
E-Comm retention tracker pipeline/
├── data/
│   ├── raw/                  # Source Olist CSV datasets (gitignored)
│   ├── dirty/                # Snapshots after synthetic flaw injection
│   │   ├── dirty_orders.csv
│   │   ├── dirty_order_items.csv
│   │   └── dirty_reviews.csv
│   └── processed/            # Cleaned datasets & quarantine error log
│       ├── clean_orders.csv
│       ├── clean_order_items.csv
│       ├── clean_customers.csv
│       ├── clean_products.csv
│       ├── clean_payments.csv
│       ├── clean_reviews.csv
│       └── data_quality_errors.csv
├── python/
│   └── etl_olist.py          # Main ETL, flaw injection, cleaning & MySQL loader
├── sql/                      # Retention & cohort SQL scripts (upcoming)
├── excel/                    # Excel analysis workbooks (upcoming)
├── powerbi/                  # Power BI dashboards (upcoming)
├── .env.example              # Placeholder database connection configuration
├── .gitignore
└── README.md
```

## Tech Stack

- **Python** — `pandas`, `numpy`, `sqlalchemy`, `pymysql`, `python-dotenv`
- **Database** — MySQL (staging tables loaded via SQLAlchemy)
- **Analytics (upcoming)** — SQL, Excel, Power BI

## Setup

### 1. Create and activate the virtual environment (PowerShell)

```powershell
python -m venv venv
.\venv\Scripts\Activate.ps1
```

### 2. Install dependencies

```powershell
pip install pandas numpy sqlalchemy pymysql python-dotenv
```

### 3. Configure environment variables

Copy `.env.example` to `.env` and set your MySQL connection string:

```env
DB_URI=mysql+pymysql://username:password@localhost:3306/ecommerce_retention
```

> **Note:** Place the Olist CSV datasets in `data/raw/` before running the pipeline (raw CSVs are excluded from Git via `.gitignore`).

## Running the ETL Pipeline

```powershell
.\venv\Scripts\python.exe python\etl_olist.py
```

## Pipeline Overview (`python/etl_olist.py`)

1. **Extract**
   Reads 7 Olist CSVs from `data/raw/`:
   - `olist_orders_dataset.csv`
   - `olist_order_items_dataset.csv`
   - `olist_customers_dataset.csv`
   - `olist_products_dataset.csv` + `product_category_name_translation.csv` (left-joined on `product_category_name`; missing English names filled with `'uncategorized'`, producing the 6th staging table `stg_products`)
   - `olist_order_payments_dataset.csv`
   - `olist_order_reviews_dataset.csv`

2. **Worst-Case Flaw Injection (`inject_messy_flaws`, `seed=42`)**
   Deliberately corrupts copies of key tables and saves snapshots to `data/dirty/`:
   - **Orders:** `0.5%` duplicate `order_id`s, `0.3%` corrupted delivery timestamps (`2010-01-01 00:00:00`), `0.2%` invalid/future purchase dates (`INVALID_DATE`, `2099-01-01 00:00:00`), `1.0%` messy `order_status` casing/whitespace (` DELIVERED `, `Canceled`), and `0.5%` padded `order_id`s.
   - **Order Items:** `0.3%` string-poisoned prices (`N/A`, `R$ 99.90`), `0.3%` negative prices, `0.5%` null `product_id`s, and `50` orphaned rows (`ORPHAN_ORDER_...`).
   - **Reviews:** `0.3%` out-of-range `review_score` values (`0`, `99`).

3. **Defensive Cleaning & Quarantine**
   - Strips whitespace from ID columns (`order_id`, `customer_id`, `product_id`) and lowercases/strips `order_status`.
   - Parses date columns with `pd.to_datetime(..., errors='coerce')`.
   - Strips `'R$'` and spaces from `price` / `freight_value` and coerces to `float64` (recovering values like `'R$ 99.90'` as `99.9`).
   - Quarantines invalid rows into `data_quality_errors` (`record_id`, `table_name`, `error_type`, `logged_at`) with error types:
     - `DUPLICATE_ORDER_ID`
     - `UNPARSEABLE_OR_FUTURE_PURCHASE_DATE`
     - `INVALID_DELIVERY_TIMESTAMP`
     - `NULL_SKU_ID`
     - `NON_POSITIVE_OR_CORRUPT_PRICE`
     - `ORPHAN_ORDER_ITEM` (validated against cleaned `stg_orders`)
     - `INVALID_REVIEW_SCORE` (outside `1`–`5`)
   - Saves all 6 cleaned CSVs and `data_quality_errors.csv` to `data/processed/`.

4. **Load to MySQL**
   Loads `stg_orders`, `stg_order_items`, `stg_customers`, `stg_products`, `stg_payments`, `stg_reviews`, and `data_quality_errors` with `if_exists='replace'`, `index=False`, and `chunksize=2000`.

5. **Audit Summary**
   Prints before-vs-after row counts per staging table and a quarantine breakdown by error type:

   ```text
   Table                      Raw Rows   Dirty Rows   Clean Rows  Quarantined
   ------------------------------------------------------------------------------
   stg_orders                   99,441       99,938       98,945          993
   stg_order_items             112,650      112,700      111,025        1,675
   stg_customers                99,441       99,441       99,441            0
   stg_products                 32,951       32,951       32,951            0
   stg_payments                103,886      103,886      103,886            0
   stg_reviews                  99,224       99,224       98,926          298
   ------------------------------------------------------------------------------
   TOTAL                       547,593      548,140      545,174        2,966
   ```

   ```text
   Table                Error Type                                  Quarantined
   ------------------------------------------------------------------------------
   stg_order_items      NON_POSITIVE_OR_CORRUPT_PRICE                       498
   stg_order_items      NULL_SKU_ID                                         563
   stg_order_items      ORPHAN_ORDER_ITEM                                   614
   stg_orders           DUPLICATE_ORDER_ID                                  497
   stg_orders           INVALID_DELIVERY_TIMESTAMP                          297
   stg_orders           UNPARSEABLE_OR_FUTURE_PURCHASE_DATE                 199
   stg_reviews          INVALID_REVIEW_SCORE                                298
   ------------------------------------------------------------------------------
   TOTAL QUARANTINED                                                      2,966
   ```

   *Why 6 staging tables from 7 CSVs?* `product_category_name_translation.csv` is a lookup table left-joined into `stg_products` rather than stored as a standalone table.

## Notes

- Two extra Olist files (`olist_geolocation_dataset.csv` and `olist_sellers_dataset.csv`) may exist in `data/raw/` and are not currently ingested by `etl_olist.py`.
- All flaw injection uses a fixed random seed (`seed=42`) so outputs and audit counts are reproducible.
