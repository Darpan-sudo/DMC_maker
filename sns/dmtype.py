import json
import re

# ==================================================
# INPUT & OUTPUT
input_file = "dmtypes.txt"    # <-- Name of your text file
output_file = "info_codes.json"  # <-- Output JSON filename
# ==================================================

data = []
pattern = re.compile(r"^(\d{3})\s+(\w+)\s+(.*)$")  # e.g. 000  descript  Some title...

with open(input_file, "r", encoding="utf-8") as file:
    for line in file:
        line = line.strip()
        if line:
            match = pattern.match(line)
            if match:
                code = match.group(1)
                typ = match.group(2)
                title = match.group(3).strip()
                data.append({
                    "code": code,
                    "type": typ,
                    "title": title
                })

# Export to JSON
with open(output_file, "w", encoding="utf-8") as json_file:
    json.dump(data, json_file, indent=2)

print(f"✅ Done! Exported {len(data)} entries to {output_file}.")
