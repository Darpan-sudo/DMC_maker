import json
from collections import defaultdict

# ==================================================
# INPUT & OUTPUT FILES
input_file = "gsv.json"
output_file = "gsv_c.json"
# ==================================================

# STEP 1: Load the existing JSON
with open(input_file, "r", encoding="utf-8") as f:
    data = json.load(f)

# STEP 2: Group by first letter of the "code"
grouped = defaultdict(list)
for item in data:
    main_letter = item["code"][0]
    grouped[main_letter].append(item)

# STEP 3: Convert to regular dict (for export or pretty print)
grouped = dict(grouped)

# STEP 4: Print grouped results
for letter, systems in grouped.items():
    print(f"\nGroup {letter}:")
    for system in systems:
        print(f"  {system['code']} - {system['title']}")

# STEP 5 (optional): Save to file
with open(output_file, "w", encoding="utf-8") as f:
    json.dump(grouped, f, indent=2)
