import sqlite3
import csv
import os

DB_PATH  = r"D:\Hindi\Database\shabdavali.db"
CSV_PATH = r"D:\Hindi\Database\shabdavali.csv"

def export_to_csv(db_path: str, csv_path: str):
    conn = sqlite3.connect(db_path)
    cursor = conn.execute("SELECT * FROM shabdavali")
    columns = [desc[0] for desc in cursor.description]

    rows = cursor.fetchall()
    conn.close()

    with open(csv_path, "w", newline="", encoding="utf-8-sig") as f:
        writer = csv.writer(f)
        writer.writerow(columns)
        writer.writerows(rows)

    print(f"Exported {len(rows)} rows to {csv_path}")

if __name__ == "__main__":
    if not os.path.exists(DB_PATH):
        print(f"Database not found: {DB_PATH}")
    else:
        export_to_csv(DB_PATH, CSV_PATH)
