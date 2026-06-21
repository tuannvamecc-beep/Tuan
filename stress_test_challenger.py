"""
stress_test_challenger.py — Stress tests and verification script for QR ERP standardization issues.
This script demonstrates the three major bugs/loopholes identified in the implementation:
1. Painting status stuck in 'WAITING' when DATE_SHOP_OUT is loaded/synced from Excel.
2. Painting progress (import/export dates) not synced back to Excel in production-module-aware sync.
3. Duplicate 'công đoạn' headers and data loss when Excel has both REMARK and CÔNG ĐOẠN.
"""
import os
import shutil
import sqlite3
import pandas as pd
import openpyxl
import config
import db
import main
import ingest

def setup_temp_workspace():
    print("Setting up temporary isolated workspace...")
    temp_dir = os.path.join(os.path.abspath("."), "temp_stress_test")
    if os.path.exists(temp_dir):
        shutil.rmtree(temp_dir)
    os.makedirs(temp_dir)

    # Monkeypatch paths
    config.PROJECTS_DIR = os.path.join(temp_dir, "projects")
    config.BACKUP_DIR = os.path.join(config.PROJECTS_DIR, "backup")
    config.DEL_BAK_DIR = os.path.join(config.PROJECTS_DIR, "deleted_backup")
    config.DB_DIR = os.path.join(temp_dir, "db")
    config.DB_FILE = os.path.join(config.DB_DIR, "master")
    db.DB_FILE = config.DB_FILE

    for d in [config.PROJECTS_DIR, config.BACKUP_DIR, config.DEL_BAK_DIR, config.DB_DIR]:
        os.makedirs(d, exist_ok=True)

    # Reinit DB
    if hasattr(db._pool, "conn"):
        try: db._pool.conn.close()
        except: pass
        delattr(db._pool, "conn")
    db.init_db()
    ingest.invalidate_all_cache()
    return temp_dir

def create_test_excel(project_name, columns, rows):
    path = os.path.join(config.PROJECTS_DIR, f"{project_name}.xlsx")
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = config.SHEET_NAME
    
    # Header row is 3 (skiprows=3), header on row 4
    for r in range(1, config.HEADER_ROW + 1):
        for c in range(1, len(columns) + 1):
            ws.cell(row=r, column=c, value="")
            
    for c_idx, col in enumerate(columns, 1):
        ws.cell(row=config.HEADER_ROW + 1, column=c_idx, value=col)
        
    for r_idx, row_data in enumerate(rows, config.HEADER_ROW + 2):
        for c_idx, val in enumerate(row_data, 1):
            ws.cell(row=r_idx, column=c_idx, value=val)
            
    wb.save(path)
    wb.close()
    return path

def run_bug1_test():
    print("\n--- Running Test for Bug 1: Sync stuck in WAITING ---")
    proj = "BUG1_PROJ"
    # Create Excel project with DATE_SHOP_OUT populated
    create_test_excel(proj, 
        ["PROJECT", "ITEM", "QUANTITY", "REMARK", "DATE_SHOP_OUT"], 
        [[proj, "ITEM1", 1, "Go to Painting", "2026-06-21"]]
    )
    
    # Sync Excel -> DB
    df = ingest.read_project_cached(proj)
    db.sync_project_to_db(proj, df, module_name="production")
    
    # Check status in DB
    with db.get_conn() as conn:
        prod_row = conn.execute("SELECT * FROM production_items WHERE project=?", (proj,)).fetchone()
        paint_row = conn.execute("SELECT * FROM painting_items WHERE project=?", (proj,)).fetchone()
        
    print(f"Production item date_shop_out: {prod_row['date_shop_out']}")
    print(f"Painting item status: {paint_row['status']}")
    
    # Assert painting status is NOT stuck in WAITING (Bug 1 fixed: no longer stuck in WAITING)
    assert paint_row['status'] == 'PENDING', "Expected status to be PENDING since DATE_SHOP_OUT is set"
    
    # Try to scan update (import date)
    print("Simulating QR scan update to import_date in painting...")
    main.update_item_status_db(f"{proj}/ITEM1", "IMPORT", "2026-06-21")
    with db.get_conn() as conn:
        paint_row_after = conn.execute("SELECT * FROM painting_items WHERE project=?", (proj,)).fetchone()
    assert paint_row_after['status'] == 'IMPORT', "Expected status to be updated to IMPORT"
    print("SUCCESS: Updated status as expected since the item was in PENDING status.")

def run_bug2_test():
    print("\n--- Running Test for Bug 2: Missing painting dates in production Excel sync ---")
    proj = "BUG2_PROJ"
    # Create Excel project
    create_test_excel(proj, 
        ["PROJECT", "ITEM", "QUANTITY", "REMARK", "IMPORT", "EXPORT"], 
        [[proj, "ITEM1", 1, "Go to Painting", "", ""]]
    )
    
    # Sync Excel -> DB
    df = ingest.read_project_cached(proj)
    db.sync_project_to_db(proj, df, module_name="production")
    
    # Simulate marking shop out (which changes painting items status to PENDING)
    with db.get_conn() as conn:
        conn.execute("UPDATE production_items SET date_shop_out='2026-06-21', qc_status='PASS' WHERE project=?", (proj,))
        conn.execute("UPDATE painting_items SET status='PENDING' WHERE project=?", (proj,))
        
    # Simulate scanning painting import/export
    main.update_item_status_db(f"{proj}/ITEM1", "IMPORT", "2026-06-21")
    main.update_item_status_db(f"{proj}/ITEM1", "EXPORT", "2026-06-21")
    
    with db.get_conn() as conn:
        paint_row = conn.execute("SELECT * FROM painting_items WHERE project=?", (proj,)).fetchone()
        prod_row = conn.execute("SELECT * FROM production_items WHERE project=?", (proj,)).fetchone()
        
    print(f"Painting DB dates: import={paint_row['import_date']}, export={paint_row['export_date']}")
    print(f"Production DB dates: import={prod_row['import_date']}, export={prod_row['export_date']}")
    
    # Run sync DB -> Excel (using default module selection which resolves to "production")
    print("Running DB to Excel sync...")
    main.midnight_sync_job()
    
    excel_file = os.path.join(config.PROJECTS_DIR, f"{proj}.xlsx")
    df_excel = pd.read_excel(excel_file, skiprows=config.HEADER_ROW)
    print(f"Excel values after sync: IMPORT={df_excel.iloc[0]['IMPORT']}, EXPORT={df_excel.iloc[0]['EXPORT']}")
    
    # Assert that the painting dates were successfully synced back to Excel
    assert df_excel.iloc[0]['IMPORT'] == '2026-06-21', "Expected IMPORT date to be synced back to Excel"
    assert df_excel.iloc[0]['EXPORT'] == '2026-06-21', "Expected EXPORT date to be synced back to Excel"
    print("SUCCESS: Painting dates were successfully synced back to Excel.")

def run_bug3_test():
    print("\n--- Running Test for Bug 3: Duplicate headers on rename ---")
    proj = "BUG3_PROJ"
    # Create Excel project with both REMARK and CÔNG ĐOẠN
    excel_path = create_test_excel(proj, 
        ["PROJECT", "ITEM", "QUANTITY", "REMARK", "CÔNG ĐOẠN"], 
        [[proj, "ITEM1", 1, "RemarkVal", "ProcessVal"]]
    )
    
    # Sync Excel -> DB
    df = ingest.read_project_cached(proj)
    db.sync_project_to_db(proj, df, module_name="production")
    
    # Run DB to Excel sync which renames REMARK to công đoạn
    print("Running DB to Excel sync (production module)...")
    main.midnight_sync_job()
    
    # Read headers
    sheet, hdr = ingest.detect_sheet_and_header(excel_path)
    wb = openpyxl.load_workbook(excel_path)
    ws = wb[sheet]
    headers = [ws.cell(row=hdr + 1, column=c).value for c in range(1, ws.max_column + 1)]
    wb.close()
    print(f"Excel headers after sync: {headers}")
    
    # Count occurrences of 'công đoạn'
    count = sum(1 for h in headers if h and str(h).strip().lower() == "công đoạn")
    print(f"Occurrences of 'công đoạn': {count}")
    
    # Assert that there is only 1 'công đoạn' column (no duplicate renaming)
    assert count == 1, f"Expected exactly 1 'công đoạn' column, got {count}"
    
    print("Reading project back via ingest...")
    ingest.invalidate_cache(proj)
    df_read = ingest.read_project_cached(proj)
    print(f"Columns after ingest reading: {list(df_read.columns)}")
    
    # Assert that REMARK data is not lost
    assert "REMARK" in df_read.columns, "Expected REMARK column to exist"
    remark_val = df_read.iloc[0]["REMARK"]
    print(f"REMARK value: {remark_val}")
    assert remark_val == "RemarkVal", f"Expected REMARK value to be 'RemarkVal', got {remark_val}"
    print("SUCCESS: No duplicate headers created and no remark data lost.")

if __name__ == "__main__":
    temp_dir = setup_temp_workspace()
    try:
        run_bug1_test()
        run_bug2_test()
        run_bug3_test()
    finally:
        # Clean up
        if os.path.exists(temp_dir):
            shutil.rmtree(temp_dir)
        print("\nAll stress tests finished.")
