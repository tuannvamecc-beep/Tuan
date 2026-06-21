from db import get_conn
import json
with get_conn() as conn:
    print(json.dumps([dict(r) for r in conn.execute("PRAGMA table_info(production_items)").fetchall()]))