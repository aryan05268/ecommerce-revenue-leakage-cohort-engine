-- ============================================================================
-- 01_star_schema.sql
-- Builds the Star Schema (dimensions + fact table) in MySQL from the cleaned
-- staging tables loaded by python/etl_olist.py.
--
-- Re-runnable: each table is dropped before being recreated.
-- Note on MySQL string typing:
--   Pandas to_sql() stores string columns as TEXT, which cannot be indexed
--   directly without a prefix length. All ID columns are explicitly defined
--   as VARCHAR(50) in CREATE TABLE and cast via CHAR(50) in SELECT (MySQL
--   does not allow VARCHAR inside CAST()).
-- ============================================================================

USE ecommerce_retention;

-- ----------------------------------------------------------------------------
-- 1. dim_customers
-- Grain: one row per distinct customer_unique_id.
-- Keeps each customer's latest city, state, and zip prefix ordered by
-- stg_orders.order_purchase_timestamp DESC.
-- Uses LEFT JOIN so customers whose orders were quarantined during ETL are
-- retained (MySQL sorts NULL timestamps last on DESC, so any valid order wins).
-- ----------------------------------------------------------------------------
DROP TABLE IF EXISTS dim_customers;

CREATE TABLE dim_customers (
    customer_unique_id       VARCHAR(50)  NOT NULL,
    customer_city            VARCHAR(100) NULL,
    customer_state           CHAR(2)      NULL,
    customer_zip_code_prefix INT          NULL,
    PRIMARY KEY (customer_unique_id)
);

INSERT INTO dim_customers (
    customer_unique_id,
    customer_city,
    customer_state,
    customer_zip_code_prefix
)
WITH ranked_customers AS (
    SELECT
        CAST(c.customer_unique_id AS CHAR(50)) AS customer_unique_id,
        c.customer_city,
        c.customer_state,
        c.customer_zip_code_prefix,
        ROW_NUMBER() OVER (
            PARTITION BY CAST(c.customer_unique_id AS CHAR(50))
            ORDER BY o.order_purchase_timestamp DESC, c.customer_id DESC
        ) AS rn
    FROM stg_customers AS c
    LEFT JOIN stg_orders AS o
        ON c.customer_id = o.customer_id
)
SELECT
    customer_unique_id,
    customer_city,
    customer_state,
    customer_zip_code_prefix
FROM ranked_customers
WHERE rn = 1;

-- ----------------------------------------------------------------------------
-- 2. dim_products
-- Grain: one row per distinct product_id.
-- ----------------------------------------------------------------------------
DROP TABLE IF EXISTS dim_products;

CREATE TABLE dim_products (
    product_id        VARCHAR(50)  NOT NULL,
    category          VARCHAR(100) NULL,
    product_weight_g  DOUBLE       NULL,
    product_length_cm DOUBLE       NULL,
    product_height_cm DOUBLE       NULL,
    product_width_cm  DOUBLE       NULL,
    PRIMARY KEY (product_id)
);

INSERT INTO dim_products (
    product_id,
    category,
    product_weight_g,
    product_length_cm,
    product_height_cm,
    product_width_cm
)
SELECT DISTINCT
    CAST(product_id AS CHAR(50)) AS product_id,
    product_category_name_english AS category,
    product_weight_g,
    product_length_cm,
    product_height_cm,
    product_width_cm
FROM stg_products;

-- ----------------------------------------------------------------------------
-- 3. dim_date
-- Grain: one row per calendar date spanning MIN to MAX purchase date in
-- stg_orders.
-- ----------------------------------------------------------------------------
SET SESSION cte_max_recursion_depth = 2000;

DROP TABLE IF EXISTS dim_date;

CREATE TABLE dim_date (
    date_key    INT         NOT NULL,
    full_date   DATE        NOT NULL,
    `year`      INT         NOT NULL,
    `quarter`   TINYINT     NOT NULL,
    `month`     TINYINT     NOT NULL,
    month_name  VARCHAR(15) NOT NULL,
    `year_month` CHAR(7)    NOT NULL,
    is_weekend  TINYINT(1)  NOT NULL,
    PRIMARY KEY (date_key),
    INDEX idx_dim_date_full_date (full_date)
);

INSERT INTO dim_date (
    date_key,
    full_date,
    `year`,
    `quarter`,
    `month`,
    month_name,
    `year_month`,
    is_weekend
)
WITH RECURSIVE date_bounds AS (
    SELECT
        MIN(DATE(order_purchase_timestamp)) AS min_date,
        MAX(DATE(order_purchase_timestamp)) AS max_date
    FROM stg_orders
),
calendar AS (
    SELECT
        min_date AS full_date,
        max_date
    FROM date_bounds
    UNION ALL
    SELECT
        DATE_ADD(full_date, INTERVAL 1 DAY),
        max_date
    FROM calendar
    WHERE full_date < max_date
)
SELECT
    CAST(DATE_FORMAT(full_date, '%Y%m%d') AS UNSIGNED) AS date_key,
    full_date,
    YEAR(full_date) AS `year`,
    QUARTER(full_date) AS `quarter`,
    MONTH(full_date) AS `month`,
    MONTHNAME(full_date) AS month_name,
    DATE_FORMAT(full_date, '%Y-%m') AS `year_month`,
    CASE
        WHEN DAYOFWEEK(full_date) IN (1, 7) THEN 1
        ELSE 0
    END AS is_weekend
FROM calendar;

-- ----------------------------------------------------------------------------
-- 4. fact_orders
-- Grain: one row per order item (order_id, order_item_id).
-- stg_payments and stg_reviews are pre-aggregated to order_id before joining
-- to prevent row fan-out, and joined with LEFT JOIN so orders without payments
-- or reviews are retained.
-- ----------------------------------------------------------------------------
DROP TABLE IF EXISTS fact_orders;

CREATE TABLE fact_orders (
    order_id             VARCHAR(50)    NOT NULL,
    order_item_id        INT            NOT NULL,
    customer_unique_id   VARCHAR(50)    NOT NULL,
    product_id           VARCHAR(50)    NOT NULL,
    order_status         VARCHAR(30)    NULL,
    purchase_date        DATE           NOT NULL,
    price                DECIMAL(12, 2) NOT NULL,
    freight_value        DECIMAL(12, 2) NOT NULL,
    total_item_value     DECIMAL(12, 2) NOT NULL,
    order_payment_value  DECIMAL(12, 2) NULL,
    review_score         DECIMAL(4, 2)  NULL,
    delivery_days        INT            NULL,
    is_late_delivery     TINYINT(1)     NOT NULL,
    PRIMARY KEY (order_id, order_item_id),
    INDEX idx_fact_orders_customer_unique_id (customer_unique_id),
    INDEX idx_fact_orders_product_id (product_id),
    INDEX idx_fact_orders_purchase_date (purchase_date)
);

INSERT INTO fact_orders (
    order_id,
    order_item_id,
    customer_unique_id,
    product_id,
    order_status,
    purchase_date,
    price,
    freight_value,
    total_item_value,
    order_payment_value,
    review_score,
    delivery_days,
    is_late_delivery
)
WITH order_payments AS (
    SELECT
        CAST(order_id AS CHAR(50)) AS order_id,
        ROUND(SUM(payment_value), 2) AS order_payment_value
    FROM stg_payments
    GROUP BY CAST(order_id AS CHAR(50))
),
order_reviews AS (
    SELECT
        CAST(order_id AS CHAR(50)) AS order_id,
        ROUND(AVG(review_score), 2) AS review_score
    FROM stg_reviews
    GROUP BY CAST(order_id AS CHAR(50))
)
SELECT
    CAST(oi.order_id AS CHAR(50)) AS order_id,
    oi.order_item_id,
    CAST(c.customer_unique_id AS CHAR(50)) AS customer_unique_id,
    CAST(oi.product_id AS CHAR(50)) AS product_id,
    o.order_status,
    DATE(o.order_purchase_timestamp) AS purchase_date,
    ROUND(oi.price, 2) AS price,
    ROUND(oi.freight_value, 2) AS freight_value,
    ROUND(oi.price + oi.freight_value, 2) AS total_item_value,
    op.order_payment_value,
    orv.review_score,
    DATEDIFF(o.order_delivered_customer_date, o.order_purchase_timestamp) AS delivery_days,
    CASE
        WHEN o.order_delivered_customer_date > o.order_estimated_delivery_date THEN 1
        ELSE 0
    END AS is_late_delivery
FROM stg_order_items AS oi
INNER JOIN stg_orders AS o
    ON oi.order_id = o.order_id
INNER JOIN stg_customers AS c
    ON o.customer_id = c.customer_id
LEFT JOIN order_payments AS op
    ON oi.order_id = op.order_id
LEFT JOIN order_reviews AS orv
    ON oi.order_id = orv.order_id;
