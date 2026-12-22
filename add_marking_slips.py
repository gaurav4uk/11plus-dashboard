#!/usr/bin/env python3
"""
Add marking slip flag to records.json for rows marked with
"(value right; marked wrong, please check)" or "(answer is correct; marked wrong, please check)"
- these are parent marking errors, not the son's mistakes.
"""
import json

with open("data/records.json", "r", encoding="utf-8") as f:
    records = json.load(f)

# Track which records have marking slips
marked_slips = 0
for rec in records:
    wr = rec.get("wr", [])
    if not wr:
        continue

    new_wr = []
    for row in wr:
        if len(row) >= 4:
            # Check if the "correct" field (index 3) contains marking slip note
            correct = row[3]
            if isinstance(correct, str) and ("marked wrong, please check" in correct):
                # Clean up the correct field
                clean_correct = correct.replace("(value right; marked wrong, please check)", "").replace("(answer is correct; marked wrong, please check)", "").strip()
                # Convert to 6-column format: [number, question, answered, correct, skill, marking_slip]
                new_row = [row[0], row[1], row[2], clean_correct, row[4], True]
                marked_slips += 1
                print(f"Marked slip in {rec['id']} Q{row[0]}: {clean_correct[:60]}...")
            else:
                # Normal 5-column format, add False flag
                new_row = row + [False]
        else:
            # Shouldn't happen, but preserve
            new_row = row
        new_wr.append(new_row)

    rec["wr"] = new_wr

print(f"\nTotal marking slips flagged: {marked_slips}")

with open("data/records.json", "w", encoding="utf-8") as f:
    json.dump(records, f, indent=1, ensure_ascii=False)

print("Done.")