#!/usr/bin/env python3
"""
Normalise weeks 7-8 wrong-answer format from 4-column (full answer key)
to 5-column (mistakes-only) by inserting a placeholder for "his answer".

Weeks 1-6 and w8-mon, w8-tue, w8-wkd already use 5-column format.
Weeks 7 and w8-wed, w8-thu, w8-fri use 4-column format.
"""
import json

with open("data/records.json", "r", encoding="utf-8") as f:
    records = json.load(f)

# Track which records need fixing
fixed = 0
for rec in records:
    wr = rec.get("wr", [])
    if not wr:
        continue

    # Check if it's 4-column format (first entry has length 4)
    if len(wr[0]) == 4:
        # Convert to 5-column by inserting empty string at index 2 (his answer)
        new_wr = []
        for row in wr:
            # row = [number, question, correct, skill]
            # Convert to [number, question, answered, correct, skill]
            new_row = [row[0], row[1], "", row[2], row[3]]
            new_wr.append(new_row)
        rec["wr"] = new_wr
        rec["format_note"] = "Converted from 4-column full-key to 5-column; his-answer placeholder empty"
        fixed += 1
        print(f"Fixed {rec['id']}: {len(wr)} rows converted")

print(f"\nTotal records fixed: {fixed}")

with open("data/records.json", "w", encoding="utf-8") as f:
    json.dump(records, f, indent=1, ensure_ascii=False)

print("Done.")