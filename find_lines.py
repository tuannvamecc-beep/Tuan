# find_lines.py
with open("templates/dashboard.html", "r", encoding="utf-8") as f:
    lines = f.readlines()

search_terms = ["MODULE_CFG", "openEditModal", "bulkEdit", "getColumnLabel", "drawStage", ".st-", "Nhận hàng", "Nhận Hàng"]

for term in search_terms:
    print(f"=== Matches for '{term}' ===")
    for idx, line in enumerate(lines):
        if term in line:
            print(f"{idx+1}: {line.strip()[:100]}")
