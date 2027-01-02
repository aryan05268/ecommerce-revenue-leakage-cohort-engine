-- ============================================================================
-- 02_analytical_views.sql
-- Builds 3 analytical views on top of the Star Schema (fact_orders,
-- dim_customers, dim_products, dim_date) for MySQL 8+.
--
-- Re-runnable: uses CREATE OR REPLACE VIEW.
-- Grain discipline: always sums total_item_value (never order_payment_value)
-- to respect fact_orders' order-item grain and prevent double-counting.
-- ============================================================================

USE ecommerce_retention;
SET NAMES utf8mb4 COLLATE utf8mb4_0900_ai_ci;

-- ----------------------------------------------------------------------------
-- 1. vw_cohort_retention
-- Monthly customer retention cohorts based on delivered orders.
-- cohort_month is cast to DATE (YYYY-MM-01) so BI tools (Power BI / Excel)
-- recognize it as a true date column rather than text.
-- ----------------------------------------------------------------------------
CREATE OR REPLACE VIEW vw_cohort_retention AS
WITH delivered_orders AS (
    SELECT
        customer_unique_id,
        CAST(DATE_FORMAT(purchase_date, '%Y-%m-01') AS DATE) AS order_month,
        total_item_value
    FROM fact_orders
    WHERE order_status = 'delivered'
),
customer_cohorts AS (
    SELECT
        customer_unique_id,
        CAST(DATE_FORMAT(MIN(purchase_date), '%Y-%m-01') AS DATE) AS cohort_month
    FROM fact_orders
    WHERE order_status = 'delivered'
    GROUP BY customer_unique_id
),
cohort_activity AS (
    SELECT
        c.cohort_month,
        TIMESTAMPDIFF(MONTH, c.cohort_month, o.order_month) AS months_since_first_purchase,
        COUNT(DISTINCT o.customer_unique_id) AS active_customers,
        ROUND(SUM(o.total_item_value), 2) AS cohort_revenue
    FROM delivered_orders AS o
    INNER JOIN customer_cohorts AS c
        ON o.customer_unique_id = c.customer_unique_id
    GROUP BY
        c.cohort_month,
        TIMESTAMPDIFF(MONTH, c.cohort_month, o.order_month)
),
cohort_sizes AS (
    SELECT
        cohort_month,
        active_customers AS cohort_size
    FROM cohort_activity
    WHERE months_since_first_purchase = 0
)
SELECT
    ca.cohort_month,
    ca.months_since_first_purchase,
    ca.active_customers,
    cs.cohort_size,
    ROUND(100.0 * ca.active_customers / NULLIF(cs.cohort_size, 0), 2) AS retention_rate_pct,
    ca.cohort_revenue
FROM cohort_activity AS ca
INNER JOIN cohort_sizes AS cs
    ON ca.cohort_month = cs.cohort_month;

-- ----------------------------------------------------------------------------
-- 2. vw_rfm_segments
-- Customer-level RFM metrics, scores, and segments on delivered orders.
-- Uses MAX(purchase_date) from fact_orders as a dynamic reference date
-- (instead of CURDATE()) so recency remains accurate for historical snapshots.
-- f_score uses explicit tiers to handle Olist's heavy one-time buyer skew.
-- ----------------------------------------------------------------------------
CREATE OR REPLACE VIEW vw_rfm_segments AS
WITH ref_date_cte AS (
    SELECT
        MAX(purchase_date) AS ref_date
    FROM fact_orders
),
customer_rfm AS (
    SELECT
        f.customer_unique_id,
        c.customer_state,
        DATEDIFF(r.ref_date, MAX(f.purchase_date)) AS recency_days,
        COUNT(DISTINCT f.order_id) AS frequency,
        ROUND(SUM(f.total_item_value), 2) AS monetary
    FROM fact_orders AS f
    CROSS JOIN ref_date_cte AS r
    LEFT JOIN dim_customers AS c
        ON f.customer_unique_id = c.customer_unique_id
    WHERE f.order_status = 'delivered'
    GROUP BY
        f.customer_unique_id,
        c.customer_state,
        r.ref_date
),
scored_rfm AS (
    SELECT
        customer_unique_id,
        customer_state,
        recency_days,
        frequency,
        monetary,
        NTILE(5) OVER (ORDER BY recency_days DESC) AS r_score,
        CASE
            WHEN frequency >= 3 THEN 5
            WHEN frequency = 2 THEN 3
            ELSE 1
        END AS f_score,
        NTILE(5) OVER (ORDER BY monetary ASC) AS m_score
    FROM customer_rfm
)
SELECT
    customer_unique_id,
    customer_state,
    recency_days,
    frequency,
    monetary,
    r_score,
    f_score,
    m_score,
    CASE
        WHEN f_score >= 3 AND r_score >= 4 AND m_score >= 4 THEN 'Champions'
        WHEN f_score >= 3 THEN 'Loyal Repeat'
        WHEN f_score = 1 AND m_score >= 4 AND r_score >= 3 THEN 'Big-Ticket One-Timers'
        WHEN f_score = 1 AND r_score >= 4 THEN 'Recent One-Timers'
        WHEN r_score IN (2, 3) THEN 'At Risk'
        ELSE 'Hibernating / Lost'
    END AS rfm_segment
FROM scored_rfm;

-- ----------------------------------------------------------------------------
-- 3. vw_revenue_leakage
-- Monthly revenue, cancellation leakage, late-delivery and low-review
-- revenue at risk by product category.
-- `year_month` (and `year`, `quarter`) are backticked as reserved keywords
-- or for clarity matching dim_date.
-- ----------------------------------------------------------------------------
CREATE OR REPLACE VIEW vw_revenue_leakage AS
SELECT
    d.`year_month`,
    d.`year`,
    d.`quarter`,
    p.category,
    COUNT(DISTINCT f.order_id) AS total_orders,
    COUNT(*) AS total_items,
    ROUND(SUM(f.total_item_value), 2) AS gross_gmv,
    ROUND(SUM(CASE
        WHEN f.order_status = 'delivered' THEN f.total_item_value
        ELSE 0
    END), 2) AS realized_revenue,
    ROUND(SUM(CASE
        WHEN f.order_status IN ('canceled', 'unavailable') THEN f.total_item_value
        ELSE 0
    END), 2) AS canceled_leakage,
    ROUND(SUM(CASE
        WHEN f.order_status = 'delivered' AND f.is_late_delivery = 1 THEN f.total_item_value
        ELSE 0
    END), 2) AS late_delivery_at_risk_rev,
    ROUND(SUM(CASE
        WHEN f.order_status = 'delivered' AND f.review_score <= 2 THEN f.total_item_value
        ELSE 0
    END), 2) AS low_review_at_risk_rev,
    ROUND(
        100.0 * SUM(CASE
            WHEN f.order_status = 'delivered' AND f.is_late_delivery = 1 THEN 1
            ELSE 0
        END) / NULLIF(SUM(CASE
            WHEN f.order_status = 'delivered' THEN 1
            ELSE 0
        END), 0),
        2
    ) AS late_delivery_rate_pct,
    ROUND(AVG(f.review_score), 2) AS avg_review_score
FROM fact_orders AS f
LEFT JOIN dim_products AS p
    ON f.product_id = p.product_id
LEFT JOIN dim_date AS d
    ON f.purchase_date = d.full_date
GROUP BY
    d.`year_month`,
    d.`year`,
    d.`quarter`,
    p.category;
