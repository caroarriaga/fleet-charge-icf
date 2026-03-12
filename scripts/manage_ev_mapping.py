"""
Stage 4: Apply EV mapping to CHARGE input.

Reads ev_mapping_*.xlsx (produced by recommend_ev_replacements.py and filled
by the analyst) and writes Replacement Make/Model into CHARGE_input_*.xlsx.

Priority rules per vehicle group (Vehicle Type + Make + Model):
  1. EV Replacement (analyst override)  → always applied, overrides any existing value
  2. Recommended EV (script)            → only applied when cell is currently blank
  3. No entry                           → cell left unchanged

Colour coding applied to CHARGE_input_*.xlsx after writing:
  Yellow  = [review]     flag set by parse_client_data.py
  Orange  = [assumption] flag (script recommendation or analyst override)

Usage:
    python scripts/manage_ev_mapping.py apply --config config/san_leandro.yaml
"""

import argparse
import re
from pathlib import Path

import pandas as pd
import yaml
from openpyxl import load_workbook
from openpyxl.styles import PatternFill

YELLOW_FILL = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
ORANGE_FILL = PatternFill(start_color="FFC000", end_color="FFC000", fill_type="solid")

REVIEW_PREFIX = "[review]"
ASSUMPTION_PREFIX = "[assumption]"

TEXT_COLS = [
    " Vehicle Type", "Make ", "Model ", "Replacement Make/Model",
    "Power Takeoff (PTO)? Yes/No", "Take Home Vehicle (Y/N)",
    "Towing (Y/N)", "High Amount of Idiling (Y/N)", "High Power Demand?",
    "Dwelling Location (Address)", "Dwelling Location name", "Owning Department",
    "Notes",
]


# ── Config / path helpers ─────────────────────────────────────────────────────

def load_config(config_path, base_dir):
    with open(config_path) as f:
        city_cfg = yaml.safe_load(f)
    with open(base_dir / "config" / "charge_defaults.yaml") as f:
        defaults_cfg = yaml.safe_load(f)
    return city_cfg, defaults_cfg


def get_mapping_path(city_cfg, base_dir):
    output_path = Path(city_cfg["output"]["file"])
    mapping_name = output_path.stem.replace("CHARGE_input_", "ev_mapping_") + ".xlsx"
    return base_dir / output_path.parent / mapping_name


# ── Highlighting ──────────────────────────────────────────────────────────────

def reapply_highlights(ws, header_map):
    """Parse Notes column and re-apply yellow/orange fills to flagged cells."""
    notes_col = header_map.get("Notes")
    if not notes_col:
        return
    for row_idx in range(2, ws.max_row + 1):
        notes_val = ws.cell(row=row_idx, column=notes_col).value
        if not notes_val:
            continue
        entries = re.findall(
            r"\[([^\]]+)\]\s*(\[(?:review|assumption)\])", str(notes_val)
        )
        for col_name, flag_type in entries:
            if col_name in header_map:
                fill = ASSUMPTION_PREFIX if flag_type == ASSUMPTION_PREFIX else REVIEW_PREFIX
                ws.cell(row=row_idx, column=header_map[col_name]).fill = (
                    ORANGE_FILL if fill == ASSUMPTION_PREFIX else YELLOW_FILL
                )


def append_note(existing_notes, col_name, source_label, ev_name):
    note = f"[{col_name}] {ASSUMPTION_PREFIX} EV assigned from {source_label}: {ev_name}"
    if existing_notes:
        return f"{existing_notes}; {note}"
    return note


# ── Apply ─────────────────────────────────────────────────────────────────────

def apply_mapping(city_cfg, base_dir):
    mapping_path = get_mapping_path(city_cfg, base_dir)
    output_path = base_dir / city_cfg["output"]["file"]

    if not mapping_path.exists():
        print(f"Error: mapping file not found: {mapping_path}")
        print("Run recommend_ev_replacements.py first.")
        return

    mapping_df = pd.read_excel(mapping_path, sheet_name="EV Mapping")

    # Build priority maps
    override_map = {}   # analyst override  → always apply
    script_map = {}     # script recommendation → fill blanks only

    for _, row in mapping_df.iterrows():
        key = (
            str(row.get("Vehicle Type", "")),
            str(row.get("Make", "")),
            str(row.get("Model", "")),
        )

        # Analyst override column (new format)
        ov = row.get("EV Replacement (analyst override)", "")
        if pd.notna(ov) and str(ov).strip():
            override_map[key] = str(ov).strip()

        # Script recommendation column (new format)
        # Also handle legacy single-column format for backward compatibility
        if "Recommended EV (script)" in mapping_df.columns:
            sv = row.get("Recommended EV (script)", "")
        elif "EV Replacement" in mapping_df.columns:
            sv = row.get("EV Replacement", "")
        else:
            sv = ""
        if pd.notna(sv) and str(sv).strip():
            script_map[key] = str(sv).strip()

    if not override_map and not script_map:
        print("No EV replacements found in mapping file. Nothing to apply.")
        return

    # Load CHARGE output
    charge_df = pd.read_excel(output_path, sheet_name="Data Intake")
    raw_df = pd.read_excel(output_path, sheet_name="Raw Data")

    n_override_applied = 0
    n_script_applied = 0

    for idx, row in charge_df.iterrows():
        key = (
            str(row.get(" Vehicle Type", "")),
            str(row.get("Make ", "")),
            str(row.get("Model ", "")),
        )
        raw_ev = row.get("Replacement Make/Model")
        current_ev = "" if pd.isna(raw_ev) else str(raw_ev).strip()
        notes = str(charge_df.at[idx, "Notes"]) if pd.notna(charge_df.at[idx, "Notes"]) else ""

        if key in override_map:
            # Analyst override: always write (even if cell already has a value)
            ev_name = override_map[key]
            charge_df.at[idx, "Replacement Make/Model"] = ev_name
            charge_df.at[idx, "Notes"] = append_note(notes, "Replacement Make/Model", "analyst override", ev_name)
            n_override_applied += 1

        elif not current_ev and key in script_map:
            # Script recommendation: only fill blank cells
            ev_name = script_map[key]
            charge_df.at[idx, "Replacement Make/Model"] = ev_name
            charge_df.at[idx, "Notes"] = append_note(notes, "Replacement Make/Model", "script recommendation", ev_name)
            n_script_applied += 1

    # Clean up text columns
    for col in TEXT_COLS:
        if col in charge_df.columns:
            charge_df[col] = charge_df[col].fillna("")

    # Write
    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        charge_df.to_excel(writer, sheet_name="Data Intake", index=False)
        raw_df.to_excel(writer, sheet_name="Raw Data", index=False)

    # Re-apply colour coding from Notes
    wb = load_workbook(output_path)
    ws = wb["Data Intake"]
    header_map = {
        ws.cell(row=1, column=c).value: c for c in range(1, ws.max_column + 1)
    }
    reapply_highlights(ws, header_map)
    wb.save(output_path)

    # Summary
    remaining_blank = (
        charge_df["Replacement Make/Model"].fillna("").str.strip() == ""
    ).sum()

    print(f"Applied EV mapping → {output_path}")
    print(f"  {n_override_applied:>3} cells updated via analyst override")
    print(f"  {n_script_applied:>3} cells filled from script recommendation")
    print(f"  {remaining_blank:>3} cells still blank")


# ── CLI ───────────────────────────────────────────────────────────────────────

def main():
    parser = argparse.ArgumentParser(
        description="Apply EV mapping to CHARGE input."
    )
    parser.add_argument(
        "action",
        choices=["apply"],
        help="'apply' to write EV replacements into CHARGE input",
    )
    parser.add_argument(
        "--config", required=True, help="Path to city-specific YAML config"
    )
    args = parser.parse_args()

    base_dir = Path(__file__).resolve().parent.parent
    config_path = base_dir / args.config
    city_cfg, _ = load_config(config_path, base_dir)

    apply_mapping(city_cfg, base_dir)


if __name__ == "__main__":
    main()
