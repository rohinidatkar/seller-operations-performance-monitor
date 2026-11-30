-- Seller operations metrics on the Olist schema (SQLite dialect).
-- Tables expected: orders, order_items, order_reviews, sellers

DROP VIEW IF EXISTS seller_orders;
CREATE VIEW seller_orders AS          -- one row per (order, seller)
SELECT DISTINCT oi.seller_id, o.order_id, o.order_status,
       o.order_purchase_timestamp       AS purchased,
       o.order_delivered_customer_date  AS delivered,
       o.order_estimated_delivery_date  AS estimated
FROM order_items oi
JOIN orders o ON o.order_id = oi.order_id;

DROP VIEW IF EXISTS order_review;
CREATE VIEW order_review AS           -- some orders have several reviews: average them
SELECT order_id, AVG(review_score) AS score FROM order_reviews GROUP BY order_id;

DROP VIEW IF EXISTS seller_metrics;
CREATE VIEW seller_metrics AS
WITH mx AS (SELECT MAX(order_purchase_timestamp) AS max_ts FROM orders),
base AS (
  SELECT so.seller_id, so.order_id, r.score,
         CASE WHEN so.order_status = 'delivered' AND so.delivered IS NOT NULL THEN 1 ELSE 0 END AS is_delivered,
         CASE WHEN so.order_status = 'delivered' AND so.delivered > so.estimated THEN 1 ELSE 0 END AS is_late,
         CASE WHEN so.order_status = 'canceled' THEN 1 ELSE 0 END AS is_cancelled,
         julianday(so.delivered) - julianday(so.purchased) AS delivery_days,
         CASE WHEN so.purchased >= date((SELECT max_ts FROM mx), '-90 day') THEN 1 ELSE 0 END AS is_recent
  FROM seller_orders so
  LEFT JOIN order_review r ON r.order_id = so.order_id
)
SELECT s.seller_id, s.seller_state, s.seller_city,
       COUNT(b.order_id)                                          AS orders,
       COALESCE(SUM(b.is_delivered), 0)                           AS delivered_orders,
       COALESCE(SUM(b.is_late), 0)                                AS late_orders,
       COALESCE(SUM(b.is_cancelled), 0)                           AS cancelled_orders,
       ROUND(AVG(CASE WHEN b.is_delivered = 1 THEN b.delivery_days END), 2) AS avg_delivery_days,
       ROUND(AVG(b.score), 2)                                     AS avg_review_score,
       COALESCE(SUM(CASE WHEN b.is_recent = 1 THEN b.is_delivered END), 0) AS recent_delivered,
       COALESCE(SUM(CASE WHEN b.is_recent = 1 THEN b.is_late END), 0)      AS recent_late,
       COALESCE(SUM(CASE WHEN b.is_recent = 0 THEN b.is_delivered END), 0) AS prior_delivered,
       COALESCE(SUM(CASE WHEN b.is_recent = 0 THEN b.is_late END), 0)      AS prior_late
FROM sellers s
JOIN base b ON b.seller_id = s.seller_id
GROUP BY s.seller_id, s.seller_state, s.seller_city;
