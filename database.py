
import sqlite3

DB_NAME = "inventory.db"


def get_connection():
    return sqlite3.connect(DB_NAME)


def create_tables():
    conn = get_connection()
    cursor = conn.cursor()

    # Product inventory table
    cursor.execute("""
        CREATE TABLE IF NOT EXISTS products (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            name TEXT NOT NULL,
            category TEXT,
            stock INTEGER NOT NULL,
            price REAL NOT NULL,
            min_stock INTEGER NOT NULL
        )
    """)

    # Sales records table
    cursor.execute("""
        CREATE TABLE IF NOT EXISTS sales (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            product_id INTEGER,
            quantity INTEGER NOT NULL,
            sale_date TEXT NOT NULL,
            FOREIGN KEY (product_id) REFERENCES products(id)
        )
    """)

    conn.commit()
    conn.close()


def add_sample_products():
    conn = get_connection()
    cursor = conn.cursor()

    cursor.execute("SELECT COUNT(*) FROM products")
    count = cursor.fetchone()[0]

    if count == 0:
        products = [
            ("LG Refrigerator", "Refrigerator", 15, 35000, 5),
            ("Samsung Washing Machine", "Washing Machine", 10, 28000, 4),
            ("Voltas AC", "Air Conditioner", 8, 42000, 3),
            ("Sony LED TV", "Electronics", 12, 30000, 4),
            ("Whirlpool Microwave", "Kitchen Appliance", 5, 12000, 2)
        ]

        cursor.executemany("""
            INSERT INTO products
            (name, category, stock, price, min_stock)
            VALUES (?, ?, ?, ?, ?)
        """, products)

    conn.commit()
    conn.close()
