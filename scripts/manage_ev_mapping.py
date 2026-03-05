"""
Phase 2: Generate and apply EV replacement mappings.

Usage:
    # Generate/update the EV mapping summary (analyst fills EV Replacement column)
    python scripts/manage_ev_mapping.py generate --config config/san_leandro.yaml

    # Apply filled mapping back to CHARGE input (fills blank Replacement Make/Model)
    python scripts/manage_ev_mapping.py apply --config config/san_leandro.yaml

The mapping file groups vehicles by Vehicle Type + Make + Model, showing counts
and an EV Replacement column. When applying, only blank Replacement Make/Model
cells in the CHARGE input are updated.
"""

import argparse
from pathlib import Path

import pandas as pd
import yaml
from openpyxl import load_workbook
from openpyxl.styles import PatternFill

YELLOW_FILL = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
ORANGE_FILL = PatternFill(start_color="FFC000", end_color="FFC000", fill_type="solid")

# Flag prefixes (must match parse_client_data.py)
REVIEW_PREFIX = "[review]"
ASSUMPTION_PREFIX = "[assumption]"

MAPPING_COLS = ["Vehicle Type", "Make", "Model", "Count", "EV Replacement"]


def load_config(config_path, base_dir):
    with open(config_path) as f:
        city_cfg = yaml.safe_load(f)
    with open(base_dir / "config" / "charge_defaults.yaml") as f:
        defaults_cfg = yaml.safe_load(f)
    return city_cfg, defaults_cfg


def get_mapping_path(city_cfg, base_dir):
    """Derive the mapping file path from the CHARGE output path."""
    output_path = Path(city_cfg["output"]["file"])
    mapping_name = output_path.stem.replace("CHARGE_input_", "ev_mapping_") + ".xlsx"
    return base_dir / output_path.parent / mapping_name


def load_charge_output(city_cfg, base_dir):
    """Load the Data Intake sheet from the CHARGE output file."""
    output_path = base_dir / city_cfg["output"]["file"]
    return pd.read_excel(output_path, sheet_name="Data Intake")


def generate_mapping(city_cfg, base_dir):
    """Generate or update the EV mapping summary file."""
    charge_df = load_charge_output(city_cfg, base_dir)
    mapping_path = get_mapping_path(city_cfg, base_dir)

    # Build current summary from CHARGE output
    # Group by Vehicle Type, Make, Model
    current = (
        charge_df.groupby([" Vehicle Type", "Make ", "Model "])
        .agg(Count=("ID", "count"))
        .reset_index()
    )
    current.columns = ["Vehicle Type", "Make", "Model", "Count"]

    # Also capture any existing EV replacements from CHARGE output
    # (these came from Phase 1 aliases)
    existing_evs = (
        charge_df[charge_df["Replacement Make/Model"].notna()
                  & (charge_df["Replacement Make/Model"] != "")]
        .groupby([" Vehicle Type", "Make ", "Model "])["Replacement Make/Model"]
        .first()
        .reset_index()
    )
    existing_evs.columns = ["Vehicle Type", "Make", "Model", "EV Replacement"]

    # Merge existing EVs into the summary
    current = current.merge(existing_evs, on=["Vehicle Type", "Make", "Model"], how="left")
    current["EV Replacement"] = current["EV Replacement"].fillna("")

    if mapping_path.exists():
        print(f"Existing mapping found: {mapping_path}")
        previous = pd.read_excel(mapping_path, sheet_name="EV Mapping")

        # Preserve previously filled EV Replacements
        prev_filled = previous[previous["EV Replacement"].notna()
                               & (previous["EV Replacement"] != "")]
        prev_map = {
            (r["Vehicle Type"], r["Make"], r["Model"]): r["EV Replacement"]
            for _, r in prev_filled.iterrows()
        }

        # Update current with preserved values (don't overwrite analyst work)
        for idx, row in current.iterrows():
            key = (row["Vehicle Type"], row["Make"], row["Model"])
            if key in prev_map and not current.at[idx, "EV Replacement"]:
                current.at[idx, "EV Replacement"] = prev_map[key]

        # Report changes
        prev_keys = set(
            (r["Vehicle Type"], r["Make"], r["Model"])
            for _, r in previous.iterrows()
        )
        curr_keys = set(
            (r["Vehicle Type"], r["Make"], r["Model"])
            for _, r in current.iterrows()
        )
        new_keys = curr_keys - prev_keys
        removed_keys = prev_keys - curr_keys

        if new_keys:
            print(f"  New vehicle groups added: {len(new_keys)}")
            for k in sorted(new_keys):
                print(f"    + {k[0]} | {k[1]} | {k[2]}")
        if removed_keys:
            print(f"  Vehicle groups no longer present: {len(removed_keys)}")
            for k in sorted(removed_keys):
                print(f"    - {k[0]} | {k[1]} | {k[2]}")
        if not new_keys and not removed_keys:
            print("  No changes in vehicle groups (counts may have updated)")
    else:
        print("No existing mapping found, creating new file.")

    # Sort for readability
    current = current.sort_values(["Vehicle Type", "Make", "Model"]).reset_index(drop=True)

    # Write
    with pd.ExcelWriter(mapping_path, engine="openpyxl") as writer:
        current.to_excel(writer, sheet_name="EV Mapping", index=False)

    # Highlight empty EV Replacement cells yellow
    wb = load_workbook(mapping_path)
    ws = wb["EV Mapping"]
    ev_col = None
    for col in range(1, ws.max_column + 1):
        if ws.cell(row=1, column=col).value == "EV Replacement":
            ev_col = col
            break

    if ev_col:
        for row in range(2, ws.max_row + 1):
            if not ws.cell(row=row, column=ev_col).value:
                ws.cell(row=row, column=ev_col).fill = YELLOW_FILL

    wb.save(mapping_path)

    # Summary
    filled = (current["EV Replacement"] != "").sum()
    total = len(current)
    print(f"\nMapping file: {mapping_path}")
    print(f"  {total} vehicle groups, {filled} with EV replacement, {total - filled} to fill")


def apply_mapping(city_cfg, defaults_cfg, base_dir):
    """Apply the EV mapping to fill blank Replacement Make/Model in CHARGE output."""
    mapping_path = get_mapping_path(city_cfg, base_dir)
    output_path = base_dir / city_cfg["output"]["file"]

    if not mapping_path.exists():
        print(f"Error: Mapping file not found: {mapping_path}")
        print("Run 'generate' first, then fill in EV replacements.")
        return

    # Load mapping
    mapping_df = pd.read_excel(mapping_path, sheet_name="EV Mapping")
    ev_map = {}
    for _, row in mapping_df.iterrows():
        ev = row.get("EV Replacement", "")
        if pd.notna(ev) and str(ev).strip():
            key = (str(row["Vehicle Type"]), str(row["Make"]), str(row["Model"]))
            ev_map[key] = str(ev).strip()

    if not ev_map:
        print("No EV replacements found in mapping file. Nothing to apply.")
        return

    # Load CHARGE output
    charge_df = pd.read_excel(output_path, sheet_name="Data Intake")
    raw_df = pd.read_excel(output_path, sheet_name="Raw Data")

    # Apply: only fill blank Replacement Make/Model cells
    filled_count = 0
    filled_rows = set()  # track which rows got filled (for orange highlighting)
    for idx, row in charge_df.iterrows():
        current_ev = row.get("Replacement Make/Model", "")
        if pd.notna(current_ev) and str(current_ev).strip():
            continue  # Already has a replacement, skip

        key = (
            str(row.get(" Vehicle Type", "")),
            str(row.get("Make ", "")),
            str(row.get("Model ", "")),
        )
        if key in ev_map:
            charge_df.at[idx, "Replacement Make/Model"] = ev_map[key]
            filled_count += 1
            filled_rows.add(idx)

            # Append assumption note
            existing_notes = str(charge_df.at[idx, "Notes"]) if pd.notna(charge_df.at[idx, "Notes"]) else ""
            assumption_note = f"[Replacement Make/Model] {ASSUMPTION_PREFIX} EV assigned from mapping: {ev_map[key]}"
            if existing_notes:
                charge_df.at[idx, "Notes"] = f"{existing_notes}; {assumption_note}"
            else:
                charge_df.at[idx, "Notes"] = assumption_note

    # Write updated output
    # Preserve text columns as empty string not NaN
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

    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        charge_df.to_excel(writer, sheet_name="Data Intake", index=False)
        raw_df.to_excel(writer, sheet_name="Raw Data", index=False)

    # Re-apply highlighting from Notes column
    # Yellow = [review], Orange = [assumption]
    wb = load_workbook(output_path)
    ws = wb["Data Intake"]

    header_map = {}
    for col_idx in range(1, ws.max_column + 1):
        header_map[ws.cell(row=1, column=col_idx).value] = col_idx

    notes_col = header_map.get("Notes")
    if notes_col:
        for row_idx in range(2, ws.max_row + 1):
            notes_val = ws.cell(row=row_idx, column=notes_col).value
            if notes_val:
                import re
                # Parse each flag entry: [ColumnName] [review|assumption] reason
                entries = re.findall(r"\[([^\]]+)\]\s*(\[(?:review|assumption)\])", notes_val)
                for col_name, flag_type in entries:
                    if col_name in header_map:
                        if flag_type == ASSUMPTION_PREFIX:
                            ws.cell(row=row_idx, column=header_map[col_name]).fill = ORANGE_FILL
                        else:
                            ws.cell(row=row_idx, column=header_map[col_name]).fill = YELLOW_FILL

    wb.save(output_path)

    # Summary
    total_blank = (charge_df["Replacement Make/Model"] == "").sum()
    print(f"Applied EV mapping to CHARGE output: {output_path}")
    print(f"  Filled {filled_count} blank Replacement Make/Model cells")
    print(f"  Remaining blank: {total_blank}")


def main():
    parser = argparse.ArgumentParser(
        description="Generate or apply EV replacement mappings."
    )
    parser.add_argument(
        "action",
        choices=["generate", "apply"],
        help="'generate' to create/update mapping file, 'apply' to fill CHARGE output",
    )
    parser.add_argument(
        "--config", required=True, help="Path to city-specific YAML config"
    )
    args = parser.parse_args()

    base_dir = Path(__file__).resolve().parent.parent
    config_path = base_dir / args.config
    city_cfg, defaults_cfg = load_config(config_path, base_dir)

    if args.action == "generate":
        generate_mapping(city_cfg, base_dir)
    elif args.action == "apply":
        apply_mapping(city_cfg, defaults_cfg, base_dir)


if __name__ == "__main__":
    main()
