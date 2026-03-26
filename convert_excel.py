"""
Convert Excel dataset (Global Industrial Training Market) to value.json and segmentation_analysis.json.
Reads from the Master Sheet which has flat rows: Region, Segment, Sub-segment, Sub-segment 1, years 2021-2033.
"""
import json
import os
import openpyxl

EXCEL_FILE = 'Dataset-Global Industrial Training Market.xlsx'
OUTPUT_VALUE = os.path.join('public', 'data', 'value.json')
OUTPUT_SEGMENTATION = os.path.join('public', 'data', 'segmentation_analysis.json')

YEARS = list(range(2021, 2034))  # 2021-2033

REGIONS = {
    "North America": ["U.S.", "Canada"],
    "Europe": ["U.K.", "Germany", "Italy", "France", "Spain", "Russia", "Rest of Europe"],
    "Asia Pacific": ["India", "China", "Japan", "ASEAN", "South Korea", "Australia", "Rest of Asia Pacific"],
    "Latin America": ["Brazil", "Mexico", "Argentina", "Rest of Latin America"],
    "Middle East & Africa": ["GCC", "South Africa", "Rest of Middle East & Africa"]
}

REGION_NAMES = list(REGIONS.keys())


def fix_encoding(s):
    """Fix Windows-1252 en-dash and other encoding issues."""
    if s is None:
        return s
    s = str(s).replace('\x96', '\u2013')  # en-dash
    s = s.strip()
    return s


def read_master_sheet(wb):
    """Read the Master Sheet and return list of (region, segment_type, sub_segment, sub_segment_1, {year: value})."""
    ws = wb['Master Sheet']
    rows = []
    for row in ws.iter_rows(min_row=7, max_row=ws.max_row, min_col=1, max_col=17, values_only=True):
        region = fix_encoding(row[0])
        segment_type = fix_encoding(row[1])
        sub_segment = fix_encoding(row[2])
        sub_segment_1 = fix_encoding(row[3])

        if region is None or segment_type is None:
            continue

        year_data = {}
        for i, year in enumerate(YEARS):
            val = row[4 + i]
            if val is not None:
                year_data[str(year)] = round(float(val), 2)

        if year_data:
            rows.append((region, segment_type, sub_segment, sub_segment_1, year_data))

    return rows


def build_value_json(rows):
    """Build the nested value.json structure from Master Sheet rows."""
    result = {}

    for region, segment_type, sub_segment, sub_segment_1, year_data in rows:
        if region not in result:
            result[region] = {}

        if segment_type not in result[region]:
            result[region][segment_type] = {}

        if segment_type == "By Training Type":
            # Hierarchical: parent (sub_segment) > child (sub_segment_1)
            if sub_segment not in result[region][segment_type]:
                result[region][segment_type][sub_segment] = {}
            result[region][segment_type][sub_segment][sub_segment_1] = year_data

        elif segment_type in ("By Delivery Mode", "By Industry"):
            # Flat: sub_segment is the segment name (sub_segment == sub_segment_1)
            result[region][segment_type][sub_segment] = year_data

    # Add parent-level aggregated totals for "By Training Type" (sum of children)
    # This allows the json-processor to create records at both parent and child levels
    for geo in result:
        if "By Training Type" in result[geo]:
            tt = result[geo]["By Training Type"]
            for parent_name, children in tt.items():
                # children is a dict of {child_name: {year: value}}
                # Compute parent total by summing all children
                parent_total = {}
                for child_data in children.values():
                    if isinstance(child_data, dict):
                        for year, val in child_data.items():
                            parent_total[year] = round(parent_total.get(year, 0) + val, 2)
                # Add year data at parent level alongside children
                for year, val in parent_total.items():
                    tt[parent_name][year] = val

    # Add "By Region" under Global with region totals
    if "Global" in result:
        by_region = {}
        for region_name in REGION_NAMES:
            if region_name in result:
                # Compute region total by summing "By Industry" segments
                seg_type = "By Industry"
                if seg_type in result[region_name]:
                    total_by_year = {}
                    for seg_data in result[region_name][seg_type].values():
                        for year, val in seg_data.items():
                            total_by_year[year] = round(total_by_year.get(year, 0) + val, 2)
                    by_region[region_name] = total_by_year
        if by_region:
            result["Global"]["By Region"] = by_region

    # Add "By Country" under each region
    for region_name, countries in REGIONS.items():
        if region_name in result:
            by_country = {}
            for country in countries:
                if country in result:
                    seg_type = "By Industry"
                    if seg_type in result[country]:
                        total_by_year = {}
                        for seg_data in result[country][seg_type].values():
                            for year, val in seg_data.items():
                                total_by_year[year] = round(total_by_year.get(year, 0) + val, 2)
                        by_country[country] = total_by_year
            if by_country:
                result[region_name]["By Country"] = by_country

    return result


def build_segmentation_json():
    """Build the segmentation_analysis.json structure."""
    return {
        "Global": {
            "By Training Type": {
                "Maintenance Strategy & Frameworks": {
                    "RCM (Reliability Centered Maintenance)": {},
                    "Preventive Maintenance Planning": {},
                    "Asset Performance Management (APM)": {},
                    "Maintenance Planning & Scheduling": {}
                },
                "Predictive Maintenance & Condition Monitoring": {
                    "Vibration Analysis": {},
                    "Thermography": {},
                    "Ultrasound Testing": {},
                    "Motor Current Analysis": {},
                    "Oil Analysis & Fluid Diagnostics": {}
                },
                "Equipment-Specific Technical Training": {
                    "Bearings": {},
                    "Pumps & Motors": {},
                    "Gearboxes": {},
                    "Precision Alignment & Balancing": {}
                },
                "Lubrication Management Training": {
                    "Lubrication Fundamentals": {},
                    "Contamination Control": {},
                    "Advanced Lubrication Techniques": {},
                    "Lubrication Program Management": {}
                }
            },
            "By Delivery Mode": {
                "ILT \u2013 Instructor-Led Training": {},
                "Blended Learning (ILT + Digital)": {},
                "VILT \u2013 Virtual Instructor-Led Training": {},
                "E-learning \u2013 Electronic / Async": {}
            },
            "By Industry": {
                "Oil & Gas": {},
                "Energy & Power": {},
                "Mining": {},
                "Food & Beverage": {},
                "Cement & Metals": {},
                "Automotive & Transportation": {},
                "Pulp & Paper": {},
                "Others (Aerospace & Defense, Chemicals & Petrochemicals, etc.)": {}
            },
            "By Region": {
                "North America": {
                    "U.S.": {},
                    "Canada": {}
                },
                "Europe": {
                    "U.K.": {},
                    "Germany": {},
                    "Italy": {},
                    "France": {},
                    "Spain": {},
                    "Russia": {},
                    "Rest of Europe": {}
                },
                "Asia Pacific": {
                    "India": {},
                    "China": {},
                    "Japan": {},
                    "ASEAN": {},
                    "South Korea": {},
                    "Australia": {},
                    "Rest of Asia Pacific": {}
                },
                "Latin America": {
                    "Brazil": {},
                    "Mexico": {},
                    "Argentina": {},
                    "Rest of Latin America": {}
                },
                "Middle East & Africa": {
                    "GCC": {},
                    "South Africa": {},
                    "Rest of Middle East & Africa": {}
                }
            }
        }
    }


def main():
    print(f"Reading {EXCEL_FILE}...")
    wb = openpyxl.load_workbook(EXCEL_FILE, data_only=True)

    print("Parsing Master Sheet...")
    rows = read_master_sheet(wb)
    print(f"  Found {len(rows)} data rows")

    geos = sorted(set(r[0] for r in rows))
    print(f"  Geographies: {geos}")

    seg_types = sorted(set(r[1] for r in rows))
    print(f"  Segment types: {seg_types}")

    print("\nBuilding value.json...")
    value_data = build_value_json(rows)

    for geo in value_data:
        seg_types_in_geo = list(value_data[geo].keys())
        print(f"  {geo}: {seg_types_in_geo}")

    print(f"\nWriting {OUTPUT_VALUE}...")
    os.makedirs(os.path.dirname(OUTPUT_VALUE), exist_ok=True)
    with open(OUTPUT_VALUE, 'w', encoding='utf-8') as f:
        json.dump(value_data, f, indent=2, ensure_ascii=False)

    print(f"\nWriting {OUTPUT_SEGMENTATION}...")
    seg_data = build_segmentation_json()
    with open(OUTPUT_SEGMENTATION, 'w', encoding='utf-8') as f:
        json.dump(seg_data, f, indent=2, ensure_ascii=False)

    # Write empty volume.json
    volume_path = os.path.join('public', 'data', 'volume.json')
    print(f"Writing empty {volume_path}...")
    with open(volume_path, 'w', encoding='utf-8') as f:
        json.dump({}, f)

    # Verification
    print("\n=== Verification ===")
    global_tt = value_data.get('Global', {}).get('By Training Type', {})
    msf = global_tt.get('Maintenance Strategy & Frameworks', {})
    print(f"  Global > By Training Type > Maintenance Strategy & Frameworks:")
    print(f"    Children: {list(msf.keys())}")
    rcm_2021 = msf.get('RCM (Reliability Centered Maintenance)', {}).get('2021', 'MISSING')
    print(f"    RCM 2021: {rcm_2021}")

    global_dm = value_data.get('Global', {}).get('By Delivery Mode', {})
    print(f"\n  Global > By Delivery Mode: {list(global_dm.keys())}")

    global_ind = value_data.get('Global', {}).get('By Industry', {})
    print(f"  Global > By Industry: {list(global_ind.keys())}")

    global_region = value_data.get('Global', {}).get('By Region', {})
    print(f"  Global > By Region: {list(global_region.keys())}")

    print("\nDone!")


if __name__ == '__main__':
    main()
