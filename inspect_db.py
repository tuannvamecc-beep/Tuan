import json
from db import get_conn

with get_conn() as conn:
    print("=== PROJECTS ===")
    for table in ["items", "production_items", "painting_items"]:
        projects = [r[0] for r in conn.execute(f"SELECT DISTINCT project FROM {table}").fetchall()]
        print(f"Table {table} projects: {projects}")

    print("\n=== STATUS COUNTS IN items (Warehouse/Handover) ===")
    counts = conn.execute("SELECT status, COUNT(*) FROM items GROUP BY status").fetchall()
    for status, count in counts:
        print(f"  {status}: {count}")

    print("\n=== STATUS COUNTS IN production_items ===")
    counts = conn.execute("SELECT status, COUNT(*) FROM production_items GROUP BY status").fetchall()
    for status, count in counts:
        print(f"  {status}: {count}")

    print("\n=== STATUS COUNTS IN painting_items ===")
    counts = conn.execute("SELECT status, COUNT(*) FROM painting_items GROUP BY status").fetchall()
    for status, count in counts:
        print(f"  {status}: {count}")

    print("\n=== SAMPLE PENDING/EXPORT/PACKING ITEMS IN items ===")
    items = conn.execute(
        "SELECT qr_id, project, item, status, import_date, export_date, delivery, packing_no "
        "FROM items WHERE status IN ('PENDING', 'EXPORT', 'PACKING') LIMIT 10"
    ).fetchall()
    for item in items:
        print(f"  {dict(item)}")

    print("\n=== SAMPLE ITEMS IN production_items ===")
    items = conn.execute(
        "SELECT qr_id, project, item, status, import_date, export_date, date_shop_out "
        "FROM production_items LIMIT 5"
    ).fetchall()
    for item in items:
        print(f"  {dict(item)}")

    print("\n=== SAMPLE ITEMS IN painting_items ===")
    items = conn.execute(
        "SELECT qr_id, project, item, status, import_date, export_date "
        "FROM painting_items LIMIT 5"
    ).fetchall()
    for item in items:
        print(f"  {dict(item)}")
