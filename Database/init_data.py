import sqlite3
import os

# Always create DB in same folder as app.py
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DB_PATH = os.path.join(BASE_DIR, "data_virt_v0_1.db")

conn = sqlite3.connect(DB_PATH)
cursor = conn.cursor()

print("✅ Database connected successfully!")

# ---------------- USERS TABLE ----------------
cursor.execute("""
CREATE TABLE IF NOT EXISTS users (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    name TEXT NOT NULL,
    email TEXT UNIQUE NOT NULL,
    password TEXT NOT NULL,
    mobile TEXT NOT NULL
);
""")

# ---------------- DATASETS TABLE ----------------
cursor.execute("""
CREATE TABLE IF NOT EXISTS datasets (
    data_id INTEGER PRIMARY KEY AUTOINCREMENT,
    user_id INTEGER NOT NULL,
    file_name TEXT NOT NULL,
    file_path TEXT NOT NULL,
    date TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
    FOREIGN KEY (user_id) REFERENCES users(id)
);
""")

# ---------------- IMAGES TABLE ----------------
cursor.execute("""
CREATE TABLE IF NOT EXISTS images (
    img_id INTEGER PRIMARY KEY AUTOINCREMENT,
    user_id INTEGER NOT NULL,
    data_id INTEGER NOT NULL,
    img_name TEXT NOT NULL,
    FOREIGN KEY (user_id) REFERENCES users(id),
    FOREIGN KEY (data_id) REFERENCES datasets(data_id)
);
""")

conn.commit()
conn.close()

print("✅ All tables created successfully!")
print("📍 Database location:", DB_PATH)
