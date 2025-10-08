import xml.etree.ElementTree as ET
import json

# Parse the XML
tree = ET.parse('Users/ad/Downloads/Darpan/Darpan/sns/general_surface_vehicles.xml')
root = tree.getroot()

sns_descr = root.find('./content/brex/snsRules/snsDescr')
data = []
if sns_descr is not None:
    for system in sns_descr.findall('./snsSystem'):
        parent_code = system.find('./snsCode').text
        subsystems = []
        for ss in system.findall('./snsSubSystem'):
            ss_code = ss.find('./snsCode').text
            ss_title = ss.find('./snsTitle').text

            # ✅ KEEP ss_code AS IS
            new_code = ss_code

            subsystems.append({
                "code": new_code,
                "title": ss_title
            })

        data.append({
            "code": parent_code,
            "title": system.find('./snsTitle').text,
            "subSystems": subsystems
        })

# Export to JSON
with open('gsv.json', 'w', encoding='utf-8') as json_file:
    json.dump(data, json_file, indent=2)

print(f"✅ Done! Exported {len(data)} snsSystems to sns.json.")
