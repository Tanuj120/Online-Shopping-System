"""Generate CHAPTER3_Complex_Queries.docx for the DBMS report. Run: python generate_chapter3_docx.py"""
from docx import Document
from docx.shared import Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH

RED = RGBColor(0xC0, 0x00, 0x00)

OUT = r"c:\xampp\htdocs\online-shopping-system\CHAPTER3_Complex_Queries.docx"

SECTIONS = [
    (
        "3.1 Adding Constraints and queries based on constraints",
        [
            (
                "List all constraint names and types defined on the helper table ch3_order_lines (PRIMARY KEY, FOREIGN KEY, CHECK, UNIQUE).",
                """SELECT CONSTRAINT_NAME, CONSTRAINT_TYPE
FROM information_schema.TABLE_CONSTRAINTS
WHERE TABLE_SCHEMA = DATABASE() AND TABLE_NAME = 'ch3_order_lines'
ORDER BY CONSTRAINT_TYPE, CONSTRAINT_NAME;""",
            ),
            (
                "Add an additional CHECK constraint so that qty cannot exceed 1000, and show the ALTER TABLE statement used.",
                """ALTER TABLE ch3_order_lines
  ADD CONSTRAINT chk_ch3_order_lines_qty_max CHECK (qty <= 1000);""",
            ),
            (
                "Show the full table definition including constraints after the changes (use SHOW CREATE TABLE).",
                """SHOW CREATE TABLE ch3_order_lines;""",
            ),
        ],
    ),
    (
        "3.2 Queries based on Aggregate Functions",
        [
            (
                "How many products are listed under each category? Show category id, title, and product count.",
                """SELECT c.cat_id, c.cat_title, COUNT(p.product_id) AS product_count
FROM categories c
LEFT JOIN products p ON p.product_cat = c.cat_id
GROUP BY c.cat_id, c.cat_title
ORDER BY product_count DESC;""",
            ),
            (
                "For each brand, compute the average and maximum product price (only brands that have at least one product).",
                """SELECT b.brand_id, b.brand_title,
       ROUND(AVG(p.product_price), 2) AS avg_price,
       MAX(p.product_price) AS max_price
FROM brands b
LEFT JOIN products p ON p.product_brand = b.brand_id
GROUP BY b.brand_id, b.brand_title
HAVING COUNT(p.product_id) > 0
ORDER BY avg_price DESC;""",
            ),
            (
                "For each order in orders_info, compute total quantity and total amount from order_products; show only orders with a positive total amount.",
                """SELECT oi.order_id, oi.user_id, SUM(op.qty) AS total_qty, SUM(op.amt) AS line_total
FROM orders_info oi
JOIN order_products op ON op.order_id = oi.order_id
GROUP BY oi.order_id, oi.user_id
HAVING SUM(op.amt) > 0;""",
            ),
        ],
    ),
    (
        "3.3 Complex queries based on Sets",
        [
            (
                "Use UNION to combine two SELECTs: electronics products (category 1) with price under 10000, and electronics products with price 30000 or more.",
                """(SELECT product_id, product_title, product_price FROM products WHERE product_cat = 1 AND product_price < 10000)
UNION
(SELECT product_id, product_title, product_price FROM products WHERE product_cat = 1 AND product_price >= 30000)
ORDER BY product_price;""",
            ),
            (
                "Write an INTERSECT-style query (using IN): list product IDs in category 1 that also have price greater than 5000.",
                """SELECT product_id, product_title, product_price
FROM products
WHERE product_cat = 1
  AND product_id IN (SELECT product_id FROM products WHERE product_price > 5000);""",
            ),
            (
                "Write an EXCEPT / MINUS-style query: list users who registered in user_info but have no completed order in orders.",
                """SELECT u.user_id, u.first_name, u.email
FROM user_info u
WHERE u.user_id NOT IN (
  SELECT DISTINCT o.user_id FROM orders o WHERE o.p_status = 'Completed'
);""",
            ),
        ],
    ),
    (
        "3.4 Complex queries based on Subqueries",
        [
            (
                "List all products in category 1 whose price is above the average price for that category (IN / comparison with subquery).",
                """SELECT product_id, product_title, product_price
FROM products
WHERE product_cat = 1
  AND product_price > (SELECT AVG(product_price) FROM products WHERE product_cat = 1);""",
            ),
            (
                "List categories that have at least one product priced above 20000 using EXISTS.",
                """SELECT c.cat_id, c.cat_title
FROM categories c
WHERE EXISTS (
  SELECT 1 FROM products p WHERE p.product_cat = c.cat_id AND p.product_price > 20000
);""",
            ),
            (
                "List products whose price is above the average price for the same brand (correlated subquery).",
                """SELECT p.product_id, p.product_brand, p.product_title, p.product_price,
       (SELECT AVG(p2.product_price) FROM products p2 WHERE p2.product_brand = p.product_brand) AS brand_avg
FROM products p
WHERE p.product_price > (
  SELECT AVG(p2.product_price) FROM products p2 WHERE p2.product_brand = p.product_brand
);""",
            ),
        ],
    ),
    (
        "3.5 Complex queries based on Joins",
        [
            (
                "Inner join products with categories and brands; show product id, title, price, category name, and brand name.",
                """SELECT p.product_id, p.product_title, p.product_price,
       c.cat_title, b.brand_title
FROM products p
INNER JOIN categories c ON c.cat_id = p.product_cat
INNER JOIN brands b ON b.brand_id = p.product_brand
WHERE p.product_id <= 10
ORDER BY p.product_id;""",
            ),
            (
                "Left join all categories to products and count how many products exist in each category.",
                """SELECT c.cat_id, c.cat_title, COUNT(p.product_id) AS products_in_cat
FROM categories c
LEFT JOIN products p ON p.product_cat = c.cat_id
GROUP BY c.cat_id, c.cat_title
ORDER BY c.cat_id;""",
            ),
            (
                "Join orders with user_info and products to show order id, user name, email, quantity, status, and product title.",
                """SELECT o.order_id, o.user_id, o.qty, o.p_status,
       u.first_name, u.email,
       pr.product_title
FROM orders o
JOIN user_info u ON u.user_id = o.user_id
JOIN products pr ON pr.product_id = o.product_id;""",
            ),
        ],
    ),
    (
        "3.6 Complex queries based on views",
        [
            (
                "Create a view vw_ch3_category_product_summary that shows category id, title, min/max price, and number of products.",
                """CREATE OR REPLACE VIEW vw_ch3_category_product_summary AS
SELECT c.cat_id, c.cat_title,
       COUNT(p.product_id) AS num_products,
       MIN(p.product_price) AS min_price,
       MAX(p.product_price) AS max_price
FROM categories c
LEFT JOIN products p ON p.product_cat = c.cat_id
GROUP BY c.cat_id, c.cat_title;""",
            ),
            (
                "Select all rows from the view, ordered by number of products descending.",
                """SELECT * FROM vw_ch3_category_product_summary ORDER BY num_products DESC;""",
            ),
            (
                "Query the view to show only categories where more than five products exist.",
                """SELECT v.cat_title, v.num_products, v.max_price
FROM vw_ch3_category_product_summary v
WHERE v.num_products > 5;""",
            ),
        ],
    ),
    (
        "3.7 Complex queries based on Triggers",
        [
            (
                "Create tables ch3_trigger_log and an AFTER UPDATE trigger on ch3_order_lines that logs old and new qty to ch3_trigger_log.",
                """CREATE TABLE ch3_trigger_log (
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
DELIMITER ;""",
            ),
            (
                "Insert a row into ch3_order_lines (product_id, qty, unique note), then UPDATE qty to fire the trigger; show the log table.",
                """INSERT INTO ch3_order_lines (product_id, qty, note) VALUES (1, 2, 'demo-line-1');
UPDATE ch3_order_lines SET qty = 5 WHERE note = 'demo-line-1';
SELECT * FROM ch3_trigger_log ORDER BY log_id DESC;""",
            ),
            (
                "List triggers defined on ch3_order_lines using SHOW TRIGGERS.",
                """SHOW TRIGGERS LIKE 'ch3_order_lines';""",
            ),
        ],
    ),
    (
        "3.8 Complex queries based on Cursors",
        [
            (
                "Create a stored procedure that uses a cursor to read products in a given category with price > 5000 and insert summary lines into ch3_cursor_demo.",
                """DELIMITER $$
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
DELIMITER ;""",
            ),
            (
                "Execute the procedure for category 1 (Electronics) and display rows inserted into ch3_cursor_demo.",
                """DELETE FROM ch3_cursor_demo;
CALL sp_ch3_cursor_product_prices(1);
SELECT * FROM ch3_cursor_demo;""",
            ),
            (
                "Show how many rows were produced by the cursor loop.",
                """SELECT COUNT(*) AS rows_from_cursor FROM ch3_cursor_demo;""",
            ),
        ],
    ),
]


def add_red_label(doc, text):
    p = doc.add_paragraph()
    r = p.add_run(text)
    r.bold = True
    r.font.size = Pt(11)
    r.font.color.rgb = RED


def add_sql_block(doc, sql):
    p = doc.add_paragraph()
    p.style = "No Spacing"
    r = p.add_run(sql)
    r.font.name = "Consolas"
    r.font.size = Pt(9)


def main():
    doc = Document()
    t = doc.add_heading("CHAPTER 3", level=0)
    t.alignment = WD_ALIGN_PARAGRAPH.CENTER

    st = doc.add_paragraph()
    st.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = st.add_run(
        "Complex queries based on the concepts of constraints, sets, joins, views, Triggers and Cursors."
    )
    r.italic = True

    doc.add_paragraph()
    p1 = doc.add_paragraph()
    r1 = p1.add_run("(min 3 questions with queries for all topics)")
    r1.font.color.rgb = RED
    p2 = doc.add_paragraph()
    r2 = p2.add_run(
        "< create complex queries based on the sub-topic with questions and SQL statement with output >"
    )
    r2.font.color.rgb = RED

    doc.add_paragraph(
        "Database: onlineshop (same as your PHP project). Run the script database/chapter3_all_queries.sql "
        "once before screenshots so tables, views, triggers, and procedures exist."
    )

    for section_title, items in SECTIONS:
        doc.add_heading(section_title, level=1)
        for q_idx, (question, sql) in enumerate(items, start=1):
            add_red_label(doc, "Question:")
            doc.add_paragraph(question)
            add_red_label(doc, "SQL Statement:")
            add_sql_block(doc, sql.strip())
            add_red_label(doc, "Output:")
            doc.add_paragraph(
                "[Paste screenshot of MySQL Workbench or mysql command-line output (query + result)]"
            )
            doc.add_paragraph()

    doc.save(OUT)
    print("Wrote:", OUT)


if __name__ == "__main__":
    main()
