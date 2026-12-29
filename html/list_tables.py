import sqlite3

for db in ["smart_campus.db", "campus.db"]:
    print("==", db)
    conn = sqlite3.connect(db)
    for (name,) in conn.execute("SELECT name FROM sqlite_master WHERE type='table'"):
        cols = [c[1] for c in conn.execute(f"PRAGMA table_info({name})")]
        print(name, cols)
    conn.close()