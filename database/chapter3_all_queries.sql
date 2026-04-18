-- =============================================================================
-- Chapter 3 – All queries for the report (Online Shopping / onlineshop DB)
-- Run after: USE onlineshop;
-- MySQL/MariaDB. Port in this project is often 3307 (see db.php).
-- =============================================================================

-- Optional one-time objects for constraints / triggers / cursors (safe names)
-- Run this block once; re-run DROPs if you need a clean retry.

DROP PROCEDURE IF EXISTS sp_ch3_cursor_product_prices;
DROP TRIGGER IF EXISTS trg_ch3_order_lines_after_update;
DROP VIEW IF EXISTS vw_ch3_category_product_summary;
DROP TABLE IF EXISTS ch3_cursor_demo;
DROP TABLE IF EXISTS ch3_trigger_log;
DROP TABLE IF EXISTS ch3_order_lines;

-- -----------------------------------------------------------------------------
-- 3.1 – Constraints: create helper table with FK + CHECK + UNIQUE demo
-- -----------------------------------------------------------------------------
CREATE TABLE ch3_order_lines (
  line_id INT AUTO_INCREMENT PRIMARY KEY,
  product_id INT NOT NULL,
  qty INT NOT NULL,
  note VARCHAR(100) DEFAULT NULL,
  CONSTRAINT fk_ch3_order_lines_product FOREIGN KEY (product_id) REFERENCES products (product_id),
  CONSTRAINT chk_ch3_order_lines_qty CHECK (qty > 0),
  CONSTRAINT uq_ch3_order_lines_note UNIQUE (note)
) ENGINE=InnoDB DEFAULT CHARSET=latin1;

-- 3.1 Q1 – List constraints for a table (replace table name as needed)
SELECT CONSTRAINT_NAME, CONSTRAINT_TYPE
FROM information_schema.TABLE_CONSTRAINTS
WHERE TABLE_SCHEMA = DATABASE() AND TABLE_NAME = 'ch3_order_lines'
ORDER BY CONSTRAINT_TYPE, CONSTRAINT_NAME;

-- 3.1 Q2 – Add another CHECK (MySQL 8.0.16+ / MariaDB 10.2.1+)
ALTER TABLE ch3_order_lines
  ADD CONSTRAINT chk_ch3_order_lines_qty_max CHECK (qty <= 1000);

-- 3.1 Q3 – Verify column-level NOT NULL / indexes (SHOW CREATE)
SHOW CREATE TABLE ch3_order_lines\G

-- -----------------------------------------------------------------------------
-- 3.2 – Aggregates (uses existing tables only)
-- -----------------------------------------------------------------------------

-- 3.2 Q1 – Count products per category
SELECT c.cat_id, c.cat_title, COUNT(p.product_id) AS product_count
FROM categories c
LEFT JOIN products p ON p.product_cat = c.cat_id
GROUP BY c.cat_id, c.cat_title
ORDER BY product_count DESC;

-- 3.2 Q2 – Average and max price per brand
SELECT b.brand_id, b.brand_title,
       ROUND(AVG(p.product_price), 2) AS avg_price,
       MAX(p.product_price) AS max_price
FROM brands b
LEFT JOIN products p ON p.product_brand = b.brand_id
GROUP BY b.brand_id, b.brand_title
HAVING COUNT(p.product_id) > 0
ORDER BY avg_price DESC;

-- 3.2 Q3 – Order line totals from order_products
SELECT oi.order_id, oi.user_id, SUM(op.qty) AS total_qty, SUM(op.amt) AS line_total
FROM orders_info oi
JOIN order_products op ON op.order_id = oi.order_id
GROUP BY oi.order_id, oi.user_id
HAVING SUM(op.amt) > 0;

-- -----------------------------------------------------------------------------
-- 3.3 – Sets (UNION / INTERSECT-style / EXCEPT-style)
-- -----------------------------------------------------------------------------

-- 3.3 Q1 – UNION: product IDs from two price bands (electronics cat_id = 1)
(SELECT product_id, product_title, product_price FROM products WHERE product_cat = 1 AND product_price < 10000)
UNION
(SELECT product_id, product_title, product_price FROM products WHERE product_cat = 1 AND product_price >= 30000)
ORDER BY product_price;

-- 3.3 Q2 – INTERSECT equivalent: IDs in category 1 AND price > 5000
SELECT product_id, product_title, product_price
FROM products
WHERE product_cat = 1
  AND product_id IN (SELECT product_id FROM products WHERE product_price > 5000);

-- 3.3 Q3 – EXCEPT / MINUS equivalent: users in user_info not in completed orders
SELECT u.user_id, u.first_name, u.email
FROM user_info u
WHERE u.user_id NOT IN (
  SELECT DISTINCT o.user_id FROM orders o WHERE o.p_status = 'Completed'
);

-- -----------------------------------------------------------------------------
-- 3.4 – Subqueries
-- -----------------------------------------------------------------------------

-- 3.4 Q1 – IN subquery: products priced above category average (cat 1)
SELECT product_id, product_title, product_price
FROM products
WHERE product_cat = 1
  AND product_price > (SELECT AVG(product_price) FROM products WHERE product_cat = 1);

-- 3.4 Q2 – EXISTS: categories that have at least one product above 20000
SELECT c.cat_id, c.cat_title
FROM categories c
WHERE EXISTS (
  SELECT 1 FROM products p WHERE p.product_cat = c.cat_id AND p.product_price > 20000
);

-- 3.4 Q3 – Correlated: per brand, products priced above that brand’s average
SELECT p.product_id, p.product_brand, p.product_title, p.product_price,
       (SELECT AVG(p2.product_price) FROM products p2 WHERE p2.product_brand = p.product_brand) AS brand_avg
FROM products p
WHERE p.product_price > (
  SELECT AVG(p2.product_price) FROM products p2 WHERE p2.product_brand = p.product_brand
);

-- -----------------------------------------------------------------------------
-- 3.5 – Joins
-- -----------------------------------------------------------------------------

-- 3.5 Q1 – Inner join: product + category + brand
SELECT p.product_id, p.product_title, p.product_price,
       c.cat_title, b.brand_title
FROM products p
INNER JOIN categories c ON c.cat_id = p.product_cat
INNER JOIN brands b ON b.brand_id = p.product_brand
WHERE p.product_id <= 10
ORDER BY p.product_id;

-- 3.5 Q2 – Left join: all categories, count products
SELECT c.cat_id, c.cat_title, COUNT(p.product_id) AS products_in_cat
FROM categories c
LEFT JOIN products p ON p.product_cat = c.cat_id
GROUP BY c.cat_id, c.cat_title
ORDER BY c.cat_id;

-- 3.5 Q3 – Orders + user + product titles (multi join)
SELECT o.order_id, o.user_id, o.qty, o.p_status,
       u.first_name, u.email,
       pr.product_title
FROM orders o
JOIN user_info u ON u.user_id = o.user_id
JOIN products pr ON pr.product_id = o.product_id;

-- -----------------------------------------------------------------------------
-- 3.6 – Views
-- -----------------------------------------------------------------------------

CREATE OR REPLACE VIEW vw_ch3_category_product_summary AS
SELECT c.cat_id, c.cat_title,
       COUNT(p.product_id) AS num_products,
       MIN(p.product_price) AS min_price,
       MAX(p.product_price) AS max_price
FROM categories c
LEFT JOIN products p ON p.product_cat = c.cat_id
GROUP BY c.cat_id, c.cat_title;

-- 3.6 Q1 – Query the view
SELECT * FROM vw_ch3_category_product_summary ORDER BY num_products DESC;

-- 3.6 Q2 – Filter view (electronics only – cat_id 1)
SELECT * FROM vw_ch3_category_product_summary WHERE cat_id = 1;

-- 3.6 Q3 – Join view to brands via products (example using base tables + view)
SELECT v.cat_title, v.num_products, v.max_price
FROM vw_ch3_category_product_summary v
WHERE v.num_products > 5;

-- -----------------------------------------------------------------------------
-- 3.7 – Triggers
-- -----------------------------------------------------------------------------

CREATE TABLE ch3_trigger_log (
  log_id INT AUTO_INCREMENT PRIMARY KEY,
  product_id INT NOT NULL,
  old_qty INT,
  new_qty INT,
  logged_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
) ENGINE=InnoDB DEFAULT CHARSET=latin1;

DELIMITER $$
CREATE TRIGGER trg_ch3_order_lines_after_update
AFTER UPDATE ON ch3_order_lines
FOR EACH ROW
BEGIN
  INSERT INTO ch3_trigger_log (product_id, old_qty, new_qty)
  VALUES (NEW.product_id, OLD.qty, NEW.qty);
END$$
DELIMITER ;

-- Seed one row for demo (pick existing product_id, e.g. 1)
INSERT INTO ch3_order_lines (product_id, qty, note) VALUES (1, 2, 'demo-line-1');

-- 3.7 Q1 – Fire trigger
UPDATE ch3_order_lines SET qty = 5 WHERE note = 'demo-line-1';

-- 3.7 Q2 – Show log
SELECT * FROM ch3_trigger_log ORDER BY log_id DESC;

-- 3.7 Q3 – Show triggers on table
SHOW TRIGGERS LIKE 'ch3_order_lines';

-- -----------------------------------------------------------------------------
-- 3.8 – Cursor (inside stored procedure)
-- -----------------------------------------------------------------------------

CREATE TABLE ch3_cursor_demo (
  id INT AUTO_INCREMENT PRIMARY KEY,
  product_id INT NOT NULL,
  summary_line VARCHAR(255) NOT NULL
) ENGINE=InnoDB DEFAULT CHARSET=latin1;

DELIMITER $$
CREATE PROCEDURE sp_ch3_cursor_product_prices(IN cat_id INT)
BEGIN
  DECLARE done INT DEFAULT 0;
  DECLARE v_pid INT;
  DECLARE v_title VARCHAR(255);
  DECLARE v_price INT;
  DECLARE cur CURSOR FOR
    SELECT product_id, product_title, product_price
    FROM products
    WHERE product_cat = cat_id AND product_price > 5000;
  DECLARE CONTINUE HANDLER FOR NOT FOUND SET done = 1;

  OPEN cur;
  read_loop: LOOP
    FETCH cur INTO v_pid, v_title, v_price;
    IF done = 1 THEN
      LEAVE read_loop;
    END IF;
    INSERT INTO ch3_cursor_demo (product_id, summary_line)
    VALUES (v_pid, CONCAT(v_title, ' — ', v_price));
  END LOOP;
  CLOSE cur;
END$$
DELIMITER ;

-- Clear previous demo rows if re-running
DELETE FROM ch3_cursor_demo;

-- 3.8 Q1 – Run procedure (category 1 = Electronics)
CALL sp_ch3_cursor_product_prices(1);

-- 3.8 Q2 – Show cursor output table
SELECT * FROM ch3_cursor_demo;

-- 3.8 Q3 – Row count inserted
SELECT COUNT(*) AS rows_from_cursor FROM ch3_cursor_demo;
