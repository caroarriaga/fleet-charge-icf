"""
Parse client fleet data into CHARGE model input format.

Usage:
    python scripts/parse_client_data.py --config config/san_leandro.yaml

Reads client-provided fleet data, classifies vehicles, resolves EV replacements
via the EV Library, and outputs a CHARGE-ready Excel file.
"""

import argparse
import re
import sys
from pathlib import Path

import pandas as pd
import yaml
from openpyxl import load_workbook
from openpyxl.styles import PatternFill

# Yellow = needs manual review (missing data, unresolved matches)
YELLOW_FILL = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
# Orange = assumption filled by the pipeline (fallback values, defaults)
ORANGE_FILL = PatternFill(start_color="FFC000", end_color="FFC000", fill_type="solid")

# Flag prefixes used in Notes to distinguish colors
REVIEW_PREFIX = "[review]"
ASSUMPTION_PREFIX = "[assumption]"


def load_config(config_path, base_dir):
    """Load city config and shared defaults, resolve file paths."""
    with open(config_path) as f:
        city_cfg = yaml.safe_load(f)
    defaults_path = base_dir / "config" / "charge_defaults.yaml"
    with open(defaults_path) as f:
        defaults_cfg = yaml.safe_load(f)
    return city_cfg, defaults_cfg


def load_ev_library(defaults_cfg, base_dir):
    """Load EV Library and build a lookup dict: normalized name → row dict."""
    ev_cfg = defaults_cfg["ev_library"]
    ev_path = base_dir / ev_cfg["file"]
    ev_df = pd.read_excel(ev_path, sheet_name=ev_cfg["sheet"])

    mfr_col = ev_cfg["manufacturer_col"]
    model_col = ev_cfg["model_col"]
    sub_type_col = ev_cfg["sub_type_col"]

    lookup = {}
    for _, row in ev_df.iterrows():
        mfr = str(row[mfr_col]).strip() if pd.notna(row[mfr_col]) else ""
        model = str(row[model_col]).strip() if pd.notna(row[model_col]) else ""
        sub_type = row[sub_type_col] if pd.notna(row.get(sub_type_col)) else None
        if mfr and model:
            name = f"{mfr} - {model}"
            lookup[name] = {"sub_type": sub_type, "row": row}
    return lookup


def load_client_data(city_cfg, base_dir):
    """Load and filter client data to EV replacement rows."""
    input_cfg = city_cfg["input"]
    file_path = base_dir / input_cfg["file"]
    df = pd.read_excel(file_path, sheet_name=input_cfg["sheet"])

    filter_cfg = city_cfg["filter"]
    col = filter_cfg["column"]
    include = filter_cfg["include_values"]
    filtered = df[df[col].isin(include)].copy()

    return df, filtered


def parse_equipment_type(equip_type_str):
    """Parse 'YYYY-MAKE-MODEL-SUFFIX' into (year, make, model).

    Only considers a string valid if it starts with a 4-digit year.
    Returns (None, None, None) for non-standard formats like 'Transit EV'.

    Examples:
        '2017-FORD-F250-SRW' → (2017, 'Ford', 'F250-SRW')
        '2019-INTERNATIONAL-7400' → (2019, 'International', '7400')
        'Transit EV' → (None, None, None)  # no year prefix = invalid
    """
    if pd.isna(equip_type_str) or not str(equip_type_str).strip():
        return None, None, None

    s = str(equip_type_str).strip()
    parts = s.split("-")

    # Must start with a 4-digit year to be a valid Equipment Type parse
    if not (len(parts) >= 1 and re.match(r"^\d{4}$", parts[0])):
        return None, None, None

    year = int(parts[0])
    parts = parts[1:]

    if len(parts) == 0:
        return year, None, None

    make = standardize_make(parts[0].strip().title())

    if len(parts) > 1:
        model = "-".join(parts[1:]).strip()
    else:
        model = None

    return year, make, model


# Common abbreviations/variants → canonical make name
MAKE_ALIASES = {
    "Int": "International",
    "Intl": "International",
    "Chev": "Chevrolet",
    "Chevy": "Chevrolet",
    "Frtlnr": "Freightliner",
    "Ptrblt": "Peterbilt",
    "Peterbuilt": "Peterbilt",
}


def standardize_make(make_str):
    """Standardize manufacturer name using known aliases."""
    if not make_str:
        return make_str
    return MAKE_ALIASES.get(make_str, make_str)


def parse_eq_description(eq_desc_str):
    """Parse EQ Description as fallback for Make/Model extraction.

    Extracts model info from descriptions like:
        'F550-STANDARDCAB-TEREX LT40 AERIAL' → ('Ford', 'F550')
        'TRANSIT-CARGO VAN' → ('Ford', 'Transit')
        'FORKLIFT-CLASS 1-ELECTRIC-5K LBS CAP' → (None, None)
    """
    if pd.isna(eq_desc_str) or not str(eq_desc_str).strip():
        return None, None

    s = str(eq_desc_str).strip().upper()

    # Extract the first token (usually the model identifier)
    first_token = re.split(r"[\s\-]+", s)[0]
    make, model = apply_make_heuristics(first_token)
    return make, model


def apply_make_heuristics(model_str):
    """Apply heuristics to infer Make from a model string.

    Ford F-series: F150, F250, F350, F450, F550, F650, F750 → Make=Ford
    Ford Transit: TRANSIT → Make=Ford

    Returns (make, model) with proper casing.
    """
    if not model_str:
        return None, None

    upper = model_str.upper().strip()

    # Ford F-series pattern
    if re.match(r"^F\d{3}$", upper):
        return "Ford", upper

    # Ford Transit
    if upper == "TRANSIT":
        return "Ford", "Transit"

    return None, model_str.title() if model_str else None


def classify_vehicle(row, classification_rules, col_map):
    """Classify a vehicle into a CHARGE Vehicle Type using config rules.

    Returns (vehicle_type, sub_type_or_none, needs_review).
    """
    eq_desc = str(row.get(col_map["eq_description"], "")).upper()
    equip_type = str(row.get(col_map["equipment_type"], "")).upper()

    field_values = {
        "eq_description": eq_desc,
        "equipment_type": equip_type,
    }

    for rule in classification_rules:
        pattern = rule["pattern"]
        fields = rule.get("fields", ["eq_description"])
        for field in fields:
            text = field_values.get(field, "")
            if re.search(pattern, text, re.IGNORECASE):
                vtype = rule["vehicle_type"]
                sub = rule.get("sub_type")
                return vtype, sub, False

    return None, None, True  # No match → needs review


def resolve_ev_replacement(client_name, ev_aliases, ev_library_lookup):
    """Resolve a client EV name to an exact EV Library entry.

    Returns (resolved_name, sub_type) or (None, None) if no match.
    """
    if pd.isna(client_name) or not str(client_name).strip():
        return None, None

    name = str(client_name).strip()

    # Check aliases
    for alias, target in ev_aliases.items():
        if alias.lower() in name.lower() or name.lower() in alias.lower():
            entry = ev_library_lookup.get(target)
            if entry:
                return target, entry["sub_type"]
            return target, None

    # Check direct match in EV Library
    for lib_name, entry in ev_library_lookup.items():
        if name.lower() == lib_name.lower():
            return lib_name, entry["sub_type"]

    return None, None


def normalize_yes_no(value, normalization_map):
    """Normalize a Y/N/NaN value using the normalization map."""
    if pd.isna(value):
        return normalization_map.get("null", normalization_map.get(None, ""))
    return normalization_map.get(str(value).strip(), str(value).strip())


def build_charge_row(client_row, city_cfg, defaults_cfg, ev_library_lookup):
    """Transform a single client row into a CHARGE Data Intake row.

    Returns (charge_dict, flags_dict) where flags_dict maps column names to
    a reason string explaining why the cell is flagged yellow.
    """
    col_map = city_cfg["column_mapping"]
    ev_aliases = city_cfg.get("ev_aliases", {})
    classification_rules = city_cfg.get("vehicle_classification", [])
    yn_norms = defaults_cfg["yes_no_normalization"]
    defaults = defaults_cfg["defaults"]

    flags = {}  # col_name → reason string

    # --- ID ---
    charge = {"ID": client_row[col_map["id"]]}

    # --- Parse ICE Vehicle Info ---
    # Primary: parse Equipment Type (YYYY-MAKE-MODEL format)
    year, make, model = parse_equipment_type(client_row.get(col_map["equipment_type"]))

    # Fallback: if Equipment Type didn't parse (NaN or non-standard like "Transit EV"),
    # extract Make/Model from EQ Description instead
    used_eq_desc_fallback = False
    if make is None or model is None:
        desc_make, desc_model = parse_eq_description(
            client_row.get(col_map["eq_description"])
        )
        if make is None:
            make = desc_make
            used_eq_desc_fallback = True
        if model is None:
            model = desc_model
            used_eq_desc_fallback = True

    # Apply Ford heuristics to model even when parsed from Equipment Type
    if model and make:
        h_make, _ = apply_make_heuristics(model.split("-")[0])
        if h_make and make.lower() != h_make.lower():
            # Heuristic disagrees with parsed make — keep parsed (it's explicit)
            pass

    if year is None:
        year = client_row.get(col_map["purchase_year"])
        flags["Model Year"] = f"{ASSUMPTION_PREFIX} No year in Equipment Type; used Purchase Year ({year})"

    charge["Make "] = make if make else ""
    charge["Model "] = model if model else ""
    charge["Model Year"] = year

    if not make:
        flags["Make "] = f"{REVIEW_PREFIX} Could not determine Make from Equipment Type or EQ Description"
    if not model:
        flags["Model "] = f"{REVIEW_PREFIX} Could not determine Model from Equipment Type or EQ Description"

    # --- Daily Mileage ---
    units = client_row.get(col_map["mileage_units"])
    if str(units).strip().upper() == "MILES":
        charge["Daily Mileage"] = client_row.get(col_map["daily_mileage"])
    else:
        charge["Daily Mileage"] = None
        unit_val = str(units).strip() if pd.notna(units) else "blank"
        flags["Daily Mileage"] = f"{REVIEW_PREFIX} Units='{unit_val}' (not MILES); mileage left blank"

    # --- Retirement Year ---
    charge["Recommended Retirement Year"] = client_row.get(col_map["retirement_year"])

    # --- EV Replacement ---
    client_ev_name = client_row.get(col_map["replacement_ev"])
    resolved_name, ev_sub_type = resolve_ev_replacement(
        client_ev_name, ev_aliases, ev_library_lookup
    )
    charge["Replacement Make/Model"] = resolved_name if resolved_name else ""
    if not resolved_name and pd.notna(client_ev_name) and str(client_ev_name).strip():
        flags["Replacement Make/Model"] = (
            f"{REVIEW_PREFIX} Client specified '{client_ev_name}' but no match found in EV Library"
        )

    # --- Vehicle Type (from EV Library or classification rules) ---
    if ev_sub_type:
        charge[" Vehicle Type"] = ev_sub_type
    else:
        vtype, sub, needs_review = classify_vehicle(
            client_row, classification_rules, col_map
        )
        if sub:
            charge[" Vehicle Type"] = f"{vtype}"
        elif vtype:
            charge[" Vehicle Type"] = vtype
        else:
            charge[" Vehicle Type"] = ""
            flags[" Vehicle Type"] = f"{REVIEW_PREFIX} No classification rule matched; needs manual review"

    # --- Yes/No fields ---
    for charge_col, client_col_key in [
        ("Power Takeoff (PTO)? Yes/No", "pto"),
        ("Take Home Vehicle (Y/N)", "take_home"),
        ("Towing (Y/N)", "towing"),
        ("High Amount of Idiling (Y/N)", "idling"),
        ("High Power Demand?", "high_power"),
    ]:
        raw_val = client_row.get(col_map[client_col_key])
        norm_map = yn_norms.get(charge_col, {})
        charge[charge_col] = normalize_yes_no(raw_val, norm_map)

    # --- PTO Hours ---
    pto_hours = client_row.get(col_map["pto_hours"])
    charge["Daily PTO Hours"] = (
        pto_hours if pd.notna(pto_hours) else defaults.get("Daily PTO Hours", 0)
    )

    # --- Dwelling ---
    charge["Dwelling Location (Address)"] = client_row.get(col_map["address"], "")
    charge["Dwelling Location name"] = client_row.get(col_map["location_name"], "")
    dwell = client_row.get(col_map["dwelling_time"])
    charge["Dwelling Time (hr)"] = (
        dwell if pd.notna(dwell) else defaults.get("Dwelling Time (hr)", 12)
    )

    # --- Department ---
    charge["Owning Department"] = client_row.get(col_map["department"], "")

    # --- Notes (aggregated from all flags) ---
    if flags:
        notes = "; ".join(f"[{col}] {reason}" for col, reason in flags.items())
    else:
        notes = ""
    charge["Notes"] = notes

    return charge, flags


def main():
    parser = argparse.ArgumentParser(description="Parse client data for CHARGE model.")
    parser.add_argument(
        "--config", required=True, help="Path to city-specific YAML config"
    )
    args = parser.parse_args()

    # Determine base directory (modeling/)
    base_dir = Path(__file__).resolve().parent.parent
    config_path = base_dir / args.config

    print(f"Loading config: {config_path}")
    city_cfg, defaults_cfg = load_config(config_path, base_dir)

    print("Loading EV Library...")
    ev_library_lookup = load_ev_library(defaults_cfg, base_dir)
    print(f"  {len(ev_library_lookup)} EV models loaded")

    print("Loading client data...")
    raw_df, filtered_df = load_client_data(city_cfg, base_dir)
    print(f"  {len(raw_df)} total rows, {len(filtered_df)} EV replacement rows")

    # Build CHARGE rows
    output_cols = defaults_cfg["output_columns"]
    charge_rows = []
    all_flags = []

    for idx, (_, row) in enumerate(filtered_df.iterrows()):
        charge_dict, flags = build_charge_row(row, city_cfg, defaults_cfg, ev_library_lookup)
        charge_rows.append(charge_dict)
        all_flags.append(flags)

    charge_df = pd.DataFrame(charge_rows, columns=output_cols)

    # Replace NaN with empty string for text columns, keep numeric NaN as blank
    text_cols = [
        " Vehicle Type", "Make ", "Model ", "Replacement Make/Model",
        "Power Takeoff (PTO)? Yes/No", "Take Home Vehicle (Y/N)",
        "Towing (Y/N)", "High Amount of Idiling (Y/N)", "High Power Demand?",
        "Dwelling Location (Address)", "Dwelling Location name", "Owning Department",
        "Notes",
    ]
    for col in text_cols:
        if col in charge_df.columns:
            charge_df[col] = charge_df[col].fillna("")

    # Write output Excel
    output_path = base_dir / city_cfg["output"]["file"]
    output_path.parent.mkdir(parents=True, exist_ok=True)

    print(f"Writing output to: {output_path}")
    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        charge_df.to_excel(writer, sheet_name="Data Intake", index=False)
        raw_df.to_excel(writer, sheet_name="Raw Data", index=False)

    # Apply cell highlighting: yellow = review, orange = assumption
    wb = load_workbook(output_path)
    ws = wb["Data Intake"]

    # Build column index lookup (1-based)
    header_map = {}
    for col_idx in range(1, ws.max_column + 1):
        header_map[ws.cell(row=1, column=col_idx).value] = col_idx

    review_count = 0
    assumption_count = 0
    for row_idx, flags in enumerate(all_flags):
        excel_row = row_idx + 2  # +1 for header, +1 for 1-based
        for col_name, reason in flags.items():
            if col_name in header_map:
                if str(reason).startswith(ASSUMPTION_PREFIX):
                    ws.cell(row=excel_row, column=header_map[col_name]).fill = ORANGE_FILL
                    assumption_count += 1
                else:
                    ws.cell(row=excel_row, column=header_map[col_name]).fill = YELLOW_FILL
                    review_count += 1

    wb.save(output_path)

    # Summary
    print(f"\nDone! Output: {output_path}")
    print(f"  Data Intake: {len(charge_df)} rows")
    print(f"  Raw Data: {len(raw_df)} rows")
    print(f"  Yellow cells (needs review): {review_count}")
    print(f"  Orange cells (assumptions): {assumption_count}")

    # Show classification summary
    if " Vehicle Type" in charge_df.columns:
        print("\nVehicle Type distribution:")
        for vtype, count in charge_df[" Vehicle Type"].value_counts().items():
            print(f"  {vtype}: {count}")
        blanks = charge_df[" Vehicle Type"].eq("").sum()
        if blanks:
            print(f"  (unclassified): {blanks}")

    # Show EV replacement summary
    if "Replacement Make/Model" in charge_df.columns:
        matched = charge_df["Replacement Make/Model"].ne("").sum()
        print(f"\nEV replacements resolved: {matched}/{len(charge_df)}")


if __name__ == "__main__":
    main()
