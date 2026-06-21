import os

def search_text(query, folder="."):
    results = []
    for root, dirs, files in os.walk(folder):
        if ".agents" in root or ".git" in root or "__pycache__" in root or ".pytest_cache" in root:
            continue
        for file in files:
            if file.endswith((".py", ".html", ".js")):
                path = os.path.join(root, file)
                try:
                    with open(path, "r", encoding="utf-8") as f:
                        for idx, line in enumerate(f):
                            if query.lower() in line.lower():
                                results.append(f"{path}:{idx+1}: {line.strip()}")
                except Exception as e:
                    pass
    return results

queries = ["handover_item_rows", "update_item_status_db", "create_handover", "qc_status", "KNOWN_COLS"]
with open("search_results.txt", "w", encoding="utf-8") as out:
    for q in queries:
        out.write(f"=== SEARCH FOR: {q} ===\n")
        res = search_text(q)
        for r in res:
            out.write(r + "\n")
        out.write("\n")
print("Done")
