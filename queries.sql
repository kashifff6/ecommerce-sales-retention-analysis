-- E-commerce analysis queries (SQLite dialect; window functions need SQLite >= 3.25)
-- Each block starts with "-- name: <id>" and is executed by run_analysis.py.

-- name: setup
DROP VIEW IF EXISTS order_revenue;
CREATE VIEW order_revenue AS
SELECT o.order_id, o.customer_id, o.order_date, o.status, o.promised_date, o.delivered_date,
       c.state, SUM(oi.price * oi.quantity) AS revenue
FROM orders o
JOIN customers c   ON c.customer_id = o.customer_id
JOIN order_items oi ON oi.order_id = o.order_id
GROUP BY o.order_id;

-- name: kpis
-- Headline numbers: customer base, repeat rate, cancellations, average review
WITH c AS (
  SELECT customer_id, COUNT(*) AS n FROM orders WHERE status = 'delivered' GROUP BY customer_id
)
SELECT COUNT(*) AS customers,
       ROUND(100.0 * SUM(CASE WHEN n > 1 THEN 1 ELSE 0 END) / COUNT(*), 1) AS repeat_rate_pct,
       (SELECT ROUND(100.0 * SUM(status = 'cancelled') / COUNT(*), 1) FROM orders) AS cancel_rate_pct,
       (SELECT ROUND(AVG(score), 2) FROM reviews) AS avg_review
FROM c;

-- name: monthly_revenue
-- Monthly orders and revenue with month-over-month growth (LAG window function)
WITH m AS (
  SELECT strftime('%Y-%m', order_date) AS month,
         COUNT(*) AS orders,
         ROUND(SUM(revenue), 2) AS revenue
  FROM order_revenue
  WHERE status = 'delivered'
  GROUP BY 1
)
SELECT month, orders, revenue,
       ROUND(100.0 * (revenue - LAG(revenue) OVER (ORDER BY month))
             / LAG(revenue) OVER (ORDER BY month), 1) AS mom_growth_pct
FROM m
ORDER BY month;

-- name: category_revenue
-- Which product categories drive revenue?
SELECT p.category,
       COUNT(DISTINCT oi.order_id) AS orders,
       SUM(oi.quantity) AS units,
       ROUND(SUM(oi.price * oi.quantity), 2) AS revenue
FROM order_items oi
JOIN orders o   ON o.order_id = oi.order_id
JOIN products p ON p.product_id = oi.product_id
WHERE o.status = 'delivered'
GROUP BY p.category
ORDER BY revenue DESC;

-- name: state_delivery
-- Delivery performance by state: speed, late share and customer satisfaction
SELECT r.state,
       COUNT(*) AS orders,
       ROUND(SUM(r.revenue), 2) AS revenue,
       ROUND(AVG(julianday(r.delivered_date) - julianday(r.order_date)), 2) AS avg_delivery_days,
       SUM(CASE WHEN r.delivered_date > r.promised_date THEN 1 ELSE 0 END) AS late_orders,
       ROUND(AVG(rv.score), 2) AS avg_review
FROM order_revenue r
LEFT JOIN reviews rv ON rv.order_id = r.order_id
WHERE r.status = 'delivered'
GROUP BY r.state
ORDER BY 1.0 * SUM(CASE WHEN r.delivered_date > r.promised_date THEN 1 ELSE 0 END) / COUNT(*) DESC;

-- name: late_vs_reviews
-- Does late delivery hurt customer reviews?
SELECT CASE WHEN r.delivered_date > r.promised_date THEN 'Late' ELSE 'On time' END AS delivery,
       COUNT(rv.score) AS reviews,
       ROUND(AVG(rv.score), 2) AS avg_score,
       ROUND(100.0 * SUM(CASE WHEN rv.score <= 2 THEN 1 ELSE 0 END) / COUNT(rv.score), 1) AS pct_low_reviews
FROM order_revenue r
JOIN reviews rv ON rv.order_id = r.order_id
WHERE r.status = 'delivered'
GROUP BY 1
ORDER BY 1;

-- name: rfm
-- RFM segmentation. Reference date = 2025-01-01.
-- R: quartile of recency (4 = most recent). F: order-count bands. M: quartile of spend.
WITH cust AS (
  SELECT customer_id,
         CAST(julianday('2025-01-01') - julianday(MAX(order_date)) AS INT) AS recency,
         COUNT(*) AS frequency,
         SUM(revenue) AS monetary
  FROM order_revenue
  WHERE status = 'delivered'
  GROUP BY customer_id
),
scored AS (
  SELECT *,
         NTILE(4) OVER (ORDER BY recency DESC) AS r,
         CASE WHEN frequency >= 4 THEN 4 WHEN frequency = 3 THEN 3
              WHEN frequency = 2 THEN 2 ELSE 1 END AS f,
         NTILE(4) OVER (ORDER BY monetary) AS m
  FROM cust
),
seg AS (
  SELECT *,
         CASE WHEN f >= 3 AND r >= 3 THEN 'Champions'
              WHEN f >= 3              THEN 'Loyal'
              WHEN r >= 3              THEN 'Recent / Promising'
              WHEN f = 2               THEN 'At Risk'
              ELSE 'Lost / Hibernating' END AS segment
  FROM scored
)
SELECT segment,
       COUNT(*) AS customers,
       ROUND(AVG(recency), 0) AS avg_recency_days,
       ROUND(AVG(frequency), 2) AS avg_orders,
       ROUND(SUM(monetary), 2) AS revenue
FROM seg
GROUP BY segment
ORDER BY revenue DESC;

-- name: cohort
-- Monthly cohort retention: customers grouped by month of first order,
-- counted by how many months later they bought again.
WITH first_orders AS (
  SELECT customer_id, strftime('%Y-%m', MIN(order_date)) AS cohort
  FROM orders WHERE status = 'delivered' GROUP BY customer_id
),
activity AS (
  SELECT DISTINCT customer_id, strftime('%Y-%m', order_date) AS ym
  FROM orders WHERE status = 'delivered'
)
SELECT f.cohort,
       (CAST(substr(a.ym, 1, 4) AS INT) - CAST(substr(f.cohort, 1, 4) AS INT)) * 12
         + CAST(substr(a.ym, 6, 2) AS INT) - CAST(substr(f.cohort, 6, 2) AS INT) AS month_offset,
       COUNT(DISTINCT a.customer_id) AS active_customers
FROM first_orders f
JOIN activity a ON a.customer_id = f.customer_id
GROUP BY 1, 2
ORDER BY 1, 2;
