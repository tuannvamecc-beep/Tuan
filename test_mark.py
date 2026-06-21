from db import get_conn
import traceback
try:
    with get_conn() as conn:
        qr_id = 'U305/BM-1'
        field = 'date_welding'
        date = '2026-06-20'
        # mark_stage logic
        row = conn.execute("SELECT * FROM production_items WHERE qr_id=?", (qr_id,)).fetchone()
        row = dict(row)
        order = ["date_start","date_fitup","date_welding","date_shop_out"]
        idx = order.index(field)
        if idx > 0 and not row.get(order[idx-1]):
            print("ERROR: Cần hoàn thành trước")
        elif row.get(field):
            print("ERROR: Đã đánh dấu")
        else:
            conn.execute(f"UPDATE production_items SET {field}=?, updated_at=? WHERE qr_id=?",
                     (date, '2026-06-20', qr_id))
            print("SUCCESS")
except Exception as e:
    print(traceback.format_exc())