from db import get_conn
with get_conn() as conn:
    row = conn.execute("SELECT * FROM production_items WHERE item='BM-1'").fetchone()
    print("PROD:", dict(row) if row else "None")
    
    row2 = conn.execute("SELECT * FROM items WHERE item='BM-1'").fetchone()
    print("ITEMS:", dict(row2) if row2 else "None")
    
    row3 = conn.execute("SELECT * FROM painting_items WHERE item='BM-1'").fetchone()
    print("PAINTING:", dict(row3) if row3 else "None")
