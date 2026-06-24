import sqlite3

conn = sqlite3.connect("location_agent.db")
updates = [
    (0.50, "MFC", "pop_density"),
    (0.35, "MFC", "worker_ratio"),
    (0.15, "MFC", "elderly_ratio"),
]
for weight, industry, field in updates:
    conn.execute(
        "UPDATE filter_rules SET weight=? WHERE industry=? AND field=?",
        (weight, industry, field),
    )
conn.commit()
rows = conn.execute(
    "SELECT field, weight FROM filter_rules WHERE industry='MFC' AND filter_type='soft'"
).fetchall()
for r in rows:
    print(r)
conn.close()
print("weights updated")
