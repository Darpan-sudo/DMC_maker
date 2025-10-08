import re

# Paste your TOC text
text = """
2.2.1 System A - Propulsion
2.2.2 System B - Structure
2.2.3 System C - Armaments
2.2.4 System D - Electrical system
2.2.5 System E - Communications system
2.2.6 System F - Navigation system
2.2.7 System G - Surveillance system
2.2.8 System H - Steering system
2.2.9 System J - Ventilation/heating/cooling system
2.2.10 System K - Hydraulic system
2.2.11 System L - Electronic system
2.2.12 System M - Auxiliary system
2.2.13 System N - Survivability system
2.2.14 System P - Special equipment/system
2.2.15 System Q - Outfit, Furnishings and stowage system
2.2.16 System R - Training system
2.2.17 System S - Repair test and support system
2.2.18 System T - Management system
2.2.19 System U - Meteorological and oceanography system
"""

# Regex to remove the numbering at the beginning
results = []
for line in text.split('\n'):
    line = line.strip()
    if line:
        clean_line = re.sub(r'^[0-9.\s]+', '', line)
        results.append(clean_line)

# Print results
for result in results:
    print(result)

# Optionally save to a file
with open("systems.txt", "w", encoding="utf-8") as f:
    f.write("\n".join(results))
