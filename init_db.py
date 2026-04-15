"""
Database initialization script for Wholesale Management System.

Bu script, PostgreSQL veritabanındaki tabloları aşağıdaki şemaya göre
oluşturur (yoksa) ve örnek veriler ekler. Şema, senin pgAdmin'de gösterdiğin
tablolarla uyumludur:
- customer, customer_address
- supplier, supplier_address
- stock, stock_category
- transaction
"""

import psycopg2
import secrets
from db_config import DB_CONFIG


def init_database():
    """Create database tables (matching current schema) and insert sample data."""
    try:
        conn = psycopg2.connect(**DB_CONFIG)
        cur = conn.cursor()

        # ================== TABLE DEFINITIONS ==================
        # CUSTOMER
        cur.execute(
            """
            CREATE TABLE IF NOT EXISTS customer (
                customer_id SERIAL PRIMARY KEY,
                name VARCHAR(100) NOT NULL,
                company_name VARCHAR(100),
                phone_no VARCHAR(30),
                email VARCHAR(120),
                pending_amount NUMERIC(12, 2) NOT NULL DEFAULT 0 CHECK (pending_amount >= 0),
                registration_date DATE DEFAULT CURRENT_DATE
            )
            """
        )

        # CUSTOMER ADDRESS
        cur.execute(
            """
            CREATE TABLE IF NOT EXISTS customer_address (
                address_id SERIAL PRIMARY KEY,
                customer_id INTEGER REFERENCES customer(customer_id) ON DELETE CASCADE,
                address_type VARCHAR(30) NOT NULL,
                address TEXT NOT NULL
            )
            """
        )

        # SUPPLIER
        cur.execute(
            """
            CREATE TABLE IF NOT EXISTS supplier (
                supplier_id SERIAL PRIMARY KEY,
                name VARCHAR(50) NOT NULL,
                company_name VARCHAR(50),
                contact_no VARCHAR(30),
                email VARCHAR(120),
                image TEXT
            )
            """
        )

        # SUPPLIER ADDRESS
        cur.execute(
            """
            CREATE TABLE IF NOT EXISTS supplier_address (
                address_id SERIAL PRIMARY KEY,
                supplier_id INTEGER REFERENCES supplier(supplier_id) ON DELETE CASCADE,
                address_type VARCHAR(20) NOT NULL,
                address TEXT NOT NULL
            )
            """
        )

        # STOCK
        cur.execute(
            """
            CREATE TABLE IF NOT EXISTS stock (
                stock_id SERIAL PRIMARY KEY,
                name VARCHAR(100) NOT NULL,
                quantity INTEGER NOT NULL DEFAULT 0 CHECK (quantity >= 0),
                buying_price NUMERIC(12, 2) NOT NULL DEFAULT 0.01 CHECK (buying_price > 0),
                selling_price NUMERIC(12, 2) NOT NULL DEFAULT 0.01 CHECK (selling_price > 0),
                min_quantity INTEGER NOT NULL DEFAULT 1 CHECK (min_quantity > 0)
            )
            """
        )
        # Eski kurulumlarda kalan image sütununu kaldır (ürün fotoğrafı kullanılmıyor)
        cur.execute("ALTER TABLE stock DROP COLUMN IF EXISTS image")
        # Bazı eski şemalarda stock_id için otomatik artan default olmayabiliyor.
        # Bu durumda INSERT işlemlerinde stock_id NULL hatası oluşur; burada güvenceye al.
        cur.execute(
            """
            DO $$
            DECLARE
                next_id BIGINT;
            BEGIN
                IF NOT EXISTS (
                    SELECT 1
                    FROM information_schema.columns
                    WHERE table_schema = 'public'
                      AND table_name = 'stock'
                      AND column_name = 'stock_id'
                      AND (is_identity = 'YES' OR column_default IS NOT NULL)
                ) THEN
                    CREATE SEQUENCE IF NOT EXISTS stock_stock_id_seq;
                    SELECT COALESCE(MAX(stock_id), 0) + 1 INTO next_id FROM stock;
                    PERFORM setval('stock_stock_id_seq', next_id, false);
                    ALTER TABLE stock
                    ALTER COLUMN stock_id
                    SET DEFAULT nextval('stock_stock_id_seq');
                END IF;
            END$$;
            """
        )

        # STOCK CATEGORY
        cur.execute(
            """
            CREATE TABLE IF NOT EXISTS stock_category (
                stock_id INTEGER REFERENCES stock(stock_id) ON DELETE CASCADE,
                category VARCHAR(50) NOT NULL,
                PRIMARY KEY (stock_id, category)
            )
            """
        )

        # TRANSACTION
        cur.execute(
            """
            CREATE TABLE IF NOT EXISTS transaction (
                transaction_id SERIAL PRIMARY KEY,
                transaction_type VARCHAR(3) NOT NULL,
                stock_id INTEGER REFERENCES stock(stock_id) ON DELETE SET NULL,
                supplier_id INTEGER REFERENCES supplier(supplier_id) ON DELETE SET NULL,
                customer_id INTEGER REFERENCES customer(customer_id) ON DELETE SET NULL,
                quantity INTEGER NOT NULL CHECK (quantity > 0),
                unit_cost NUMERIC(12, 2) NOT NULL CHECK (unit_cost > 0),
                unit_price NUMERIC(12, 2) NOT NULL CHECK (unit_price > 0),
                transaction_date TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                status VARCHAR(20) NOT NULL DEFAULT 'COMPLETED'
            )
            """
        )
        # Eski örnek veriler / varsayılan: COMPLETE → arayüz ile uyumlu COMPLETED
        cur.execute("UPDATE transaction SET status = 'COMPLETED' WHERE status = 'COMPLETE'")
        cur.execute(
            "ALTER TABLE transaction ALTER COLUMN status SET DEFAULT 'COMPLETED'"
        )

        # ---- Data normalization for existing rows before adding strict constraints ----
        cur.execute("UPDATE stock SET quantity = 0 WHERE quantity < 0")
        cur.execute("UPDATE stock SET min_quantity = 1 WHERE min_quantity <= 0")
        cur.execute("UPDATE stock SET buying_price = 0.01 WHERE buying_price <= 0")
        cur.execute("UPDATE stock SET selling_price = 0.01 WHERE selling_price <= 0")
        cur.execute("UPDATE customer SET pending_amount = 0 WHERE pending_amount < 0")
        cur.execute("UPDATE transaction SET quantity = 1 WHERE quantity <= 0")
        cur.execute("UPDATE transaction SET unit_cost = 0.01 WHERE unit_cost <= 0")
        cur.execute("UPDATE transaction SET unit_price = 0.01 WHERE unit_price <= 0")

        # ---- Enforce DB-level guards for zero/negative values (idempotent) ----
        def ensure_check_constraint(table_name, constraint_name, expression):
            cur.execute(
                """
                DO $$
                BEGIN
                    IF NOT EXISTS (
                        SELECT 1 FROM pg_constraint WHERE conname = %s
                    ) THEN
                        EXECUTE format(
                            'ALTER TABLE %I ADD CONSTRAINT %I CHECK (%s)',
                            %s, %s, %s
                        );
                    END IF;
                END$$;
                """,
                (constraint_name, table_name, constraint_name, expression),
            )

        constraints = [
            ("stock", "ck_stock_quantity_nonnegative", "quantity >= 0"),
            ("stock", "ck_stock_min_quantity_positive", "min_quantity > 0"),
            ("stock", "ck_stock_buying_price_positive", "buying_price > 0"),
            ("stock", "ck_stock_selling_price_positive", "selling_price > 0"),
            ("customer", "ck_customer_pending_amount_nonnegative", "pending_amount >= 0"),
            ("transaction", "ck_transaction_quantity_positive", "quantity > 0"),
            ("transaction", "ck_transaction_unit_cost_positive", "unit_cost > 0"),
            ("transaction", "ck_transaction_unit_price_positive", "unit_price > 0"),
        ]
        for table_name, constraint_name, expression in constraints:
            ensure_check_constraint(table_name, constraint_name, expression)

        # PAYMENT / PAYMENT_DETAIL tabloları artık kullanılmıyor, bu yüzden oluşturulmuyor.

        # Indexes for faster queries on transaction table
        transaction_indexes = [
            ("idx_transaction_date", "transaction_date"),
            ("idx_transaction_stock", "stock_id"),
            ("idx_transaction_customer", "customer_id"),
            ("idx_transaction_supplier", "supplier_id"),
        ]
        for index_name, column_name in transaction_indexes:
            cur.execute(
                f"""
                CREATE INDEX IF NOT EXISTS {index_name}
                ON transaction ({column_name})
                """
            )

        conn.commit()
        print("[OK] Database tables created / verified successfully!")

        # ================== SAMPLE DATA ==================
        # Insert sample data only if main tables are empty
        cur.execute("SELECT COUNT(*) FROM stock")
        stock_count = cur.fetchone()[0]
        cur.execute("SELECT COUNT(*) FROM customer")
        customer_count = cur.fetchone()[0]
        cur.execute("SELECT COUNT(*) FROM supplier")
        supplier_count = cur.fetchone()[0]

        if stock_count == 0 or customer_count == 0 or supplier_count == 0:
            print("[INFO] Inserting sample data...")

            # Sample customers
            if customer_count == 0:
                sample_customers = [
                    ("Ahmet Yılmaz", "Tech Solutions A.Ş.", "+90 555 123 4567", "ahmet@example.com", "İstanbul, Türkiye"),
                    ("Ayşe Demir", "Digital Corp", "+90 555 234 5678", "ayse@example.com", "Ankara, Türkiye"),
                    ("Mehmet Kaya", "Innovation Ltd.", "+90 555 345 6789", "mehmet@example.com", "İzmir, Türkiye"),
                    ("Fatma Şahin", "Smart Business", "+90 555 456 7890", "fatma@example.com", "Bursa, Türkiye"),
                    ("Ali Çelik", "Future Systems", "+90 555 567 8901", "ali@example.com", "Antalya, Türkiye"),
                ]

                for name, company, phone, email, address in sample_customers:
                    # pending_amount default 0, registration_date default CURRENT_DATE
                    cur.execute(
                        """
                        INSERT INTO customer (name, company_name, phone_no, email, pending_amount)
                        VALUES (%s, %s, %s, %s, %s)
                        RETURNING customer_id
                        """,
                        (name, company, phone, email, 0),
                    )
                    customer_id = cur.fetchone()[0]
                    # Default address type "HOME"
                    cur.execute(
                        """
                        INSERT INTO customer_address (customer_id, address_type, address)
                        VALUES (%s, %s, %s)
                        """,
                        (customer_id, "HOME", address),
                    )

                print("[OK] Sample customers inserted!")

            # Sample suppliers
            if supplier_count == 0:
                sample_suppliers = [
                    ("Global Electronics", "Global Electronics Ltd.", "+90 212 111 2233", "info@globalelec.com", "İstanbul, Türkiye"),
                    ("Tech Supply Co.", "Tech Supply Company", "+90 312 222 3344", "contact@techsupply.com", "Ankara, Türkiye"),
                    ("Wholesale Distributors", "Wholesale Distributors Inc.", "+90 232 333 4455", "sales@wholesale.com", "İzmir, Türkiye"),
                    ("Premium Hardware", "Premium Hardware Corp", "+90 224 444 5566", "info@premiumhw.com", "Bursa, Türkiye"),
                    ("Best Components", "Best Components A.Ş.", "+90 242 555 6677", "contact@bestcomp.com", "Antalya, Türkiye"),
                ]

                for name, company, phone, email, address in sample_suppliers:
                    cur.execute(
                        """
                        INSERT INTO supplier (name, company_name, contact_no, email)
                        VALUES (%s, %s, %s, %s)
                        RETURNING supplier_id
                        """,
                        (name, company, phone, email),
                    )
                    supplier_id = cur.fetchone()[0]
                    cur.execute(
                        """
                        INSERT INTO supplier_address (supplier_id, address_type, address)
                        VALUES (%s, %s, %s)
                        """,
                        (supplier_id, "MAIN", address),
                    )

                print("[OK] Sample suppliers inserted!")

            # Sample stock
            if stock_count == 0:
                sample_stock = [
                    ("Laptop", 50, 800.00, 1100.00, 10),
                    ("Mouse", 200, 15.00, 30.00, 50),
                    ("Keyboard", 150, 45.00, 80.00, 30),
                    ("Monitor", 75, 300.00, 500.00, 15),
                    ("Headphones", 100, 60.00, 120.00, 20),
                ]

                for name, qty, buying_price, selling_price, min_qty in sample_stock:
                    cur.execute(
                        """
                        INSERT INTO stock (name, quantity, buying_price, selling_price, min_quantity)
                        VALUES (%s, %s, %s, %s, %s)
                        """,
                        (name, qty, buying_price, selling_price, min_qty),
                    )

                print("[OK] Sample stock inserted!")

            # Sample transactions (IN / OUT) based on stock & customers/suppliers
            cur.execute("SELECT stock_id, name, buying_price FROM stock")
            stocks = cur.fetchall()
            cur.execute("SELECT customer_id FROM customer")
            customers = [row[0] for row in cur.fetchall()]
            cur.execute("SELECT supplier_id FROM supplier")
            suppliers = [row[0] for row in cur.fetchall()]

            from datetime import datetime, timedelta
            from decimal import Decimal

            def safe_randint(min_value, max_value):
                return secrets.randbelow(max_value - min_value + 1) + min_value

            def safe_choice(items):
                if not items:
                    return None
                return items[secrets.randbelow(len(items))]

            def safe_uniform(min_value, max_value, decimals=4):
                scale = 10**decimals
                min_scaled = int(min_value * scale)
                max_scaled = int(max_value * scale)
                return safe_randint(min_scaled, max_scaled) / scale

            for stock_id, name, buying_price in stocks:
                cost_float = float(buying_price)

                # IN transactions (purchases from suppliers)
                for _ in range(3):
                    date = datetime.now() - timedelta(days=safe_randint(1, 60))
                    unit_cost = Decimal(str(cost_float))
                    unit_price = unit_cost  # purchase price
                    supplier_id = safe_choice(suppliers)
                    cur.execute(
                        """
                        INSERT INTO transaction
                        (transaction_type, stock_id, supplier_id, quantity, unit_cost, unit_price, transaction_date, status)
                        VALUES ('IN', %s, %s, %s, %s, %s, %s, 'COMPLETED')
                        """,
                        (stock_id, supplier_id, safe_randint(10, 50), unit_cost, unit_price, date),
                    )

                # OUT transactions (sales to customers)
                for _ in range(5):
                    date = datetime.now() - timedelta(days=safe_randint(1, 60))
                    unit_cost = Decimal(str(cost_float))
                    sale_factor = 1.2 + safe_uniform(0, 0.3)  # 20–50% margin
                    unit_price = Decimal(str(cost_float * sale_factor))
                    customer_id = safe_choice(customers)
                    cur.execute(
                        """
                        INSERT INTO transaction
                        (transaction_type, stock_id, customer_id, quantity, unit_cost, unit_price, transaction_date, status)
                        VALUES ('OUT', %s, %s, %s, %s, %s, %s, 'COMPLETED')
                        """,
                        (stock_id, customer_id, safe_randint(1, 20), unit_cost, unit_price, date),
                    )

            conn.commit()
            print("[OK] Sample transactions inserted successfully!")
        else:
            print("[INFO] Database already contains data, skipping sample data insertion.")

        cur.close()
        conn.close()

    except psycopg2.Error as e:
        print(f"[ERROR] Database error: {e}")
        raise
    except Exception as e:
        print(f"[ERROR] Error: {e}")
        raise


if __name__ == "__main__":
    print("Initializing database...")
    init_database()
    print("Database initialization complete!")

