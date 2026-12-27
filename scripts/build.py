#!/usr/bin/env python3
"""Every bird species in the world, from the IOC World Bird List, version 15.2 (its last edition).

pip install openpyxl==3.1.5
python3 scripts/build.py     rebuild data/ from archive/
"""
import csv, re
from collections import Counter
from pathlib import Path
import openpyxl
ROOT = Path(__file__).resolve().parent.parent
REGIONS = {"SA": "South America", "AF": "Africa", "OR": "South and Southeast Asia", "AU": "Australasia", "MA": "Middle America", "PAL": "Europe and northern Asia", "NA": "North America and the Caribbean",
           "PO": "Pacific Ocean", "IO": "Indian Ocean", "AO": "Atlantic Ocean", "SO": "Southern Ocean", "TrO": "Tropical oceans", "AN": "Antarctica", "Worldwide": "Worldwide"}
EXTINCT = {"†": "specimen", "††": "subfossil"}
sheet = openpyxl.load_workbook(ROOT / "archive" / "master_ioc_list_v15.2.xlsx", read_only=True)["Master"]
rows = [tuple(re.sub(r"\s+", " ", str(v)).strip() if v is not None else "" for v in r) for r in sheet.iter_rows(values_only=True)]
assert rows[3][:14] == ("Infraclass", "Parvclass", "Order", "Family (Scientific)", "Family (English)", "Genus", "Species (Scientific)", "Subspecies", "Ext.", "Authority", "Species (English)", "Breeding Range", "Breeding Range-Subregion(s)", "Nonbreeding Range"), rows[3]
species, order, family, family_en, genus = [], "", "", "", ""
for r in rows[4:]:
    if r[2]: order = r[2].capitalize()
    if r[3]: family, family_en = r[3], r[4]
    if r[5]: genus = r[5]
    if r[7]: species[-1]["subspecies"] += 1
    if not r[6]: continue
    year = re.search(r"\b(1[789]\d\d|20\d\d)\)?$", r[9]); assert year and r[8] in ("", *EXTINCT) and r[10] and order and family and genus, r
    codes = [c.strip() for c in r[11].replace("Worldwide but disjunctly", "Worldwide").split(",")]; assert codes and set(codes) <= set(REGIONS), r
    species.append({"scientific_name": f"{genus} {r[6]}", "english_name": r[10], "order": order, "family": family, "family_english": family_en, "year_described": int(year[1]), "described_by": r[9],
                    "breeding_regions": "|".join(REGIONS[c] for c in codes), "breeding_range": r[12], "nonbreeding_range": r[13], "subspecies": 0, "extinct": "true" if r[8] else "false", "extinct_known_from": EXTINCT.get(r[8], "")})
assert len(species) == 11227 and sum(s["subspecies"] for s in species) == 19797, "differs from the totals the list itself gives"
assert len({s["scientific_name"] for s in species}) == len({s["english_name"] for s in species}) == len(species), "repeated name"

def write(name, rows):
    with open(ROOT / "data" / name, "w", newline="", encoding="utf-8") as h: w = csv.DictWriter(h, list(rows[0]), lineterminator="\n"); w.writeheader(); w.writerows(rows)
    print(name, len(rows))
write("species.csv", species)
living = [s for s in species if s["extinct"] == "false"]
fams = {}
for s in species: fams.setdefault((s["order"], s["family"], s["family_english"]), []).append(s)
write("families.csv", [{"order": o, "family": f, "family_english": e, "species": len(v), "extinct_species": sum(s["extinct"] == "true" for s in v), "described_since_2000": sum(s["year_described"] >= 2000 for s in v)} for (o, f, e), v in fams.items()])
here, only, gone = Counter(), Counter(), Counter(c for s in species if s["extinct"] == "true" for c in s["breeding_regions"].split("|"))
for s in living:
    rs = s["breeding_regions"].split("|"); here.update(rs); only.update(rs if len(rs) == 1 else [])
write("regions.csv", [{"region": n, "living_species": here[n], "only_here": only[n], "extinct_species": gone[n]} for n in sorted(REGIONS.values(), key=lambda n: -here[n]) if n != "Worldwide"])
dec, total, out = Counter(s["year_described"] // 10 * 10 for s in species), 0, []
for d in range(1750, 2030, 10): total += dec[d]; out.append({"decade": d, "species_described": dec[d], "running_total": total})
assert total == len(species); write("described-by-decade.csv", out)
