"""
Stage 2: Auto-recommend EV replacements from the EV Library.

Reads CHARGE_input_*.xlsx, matches each vehicle group (Vehicle Type + Make + Model)
to the best available EV from the EV Library based on:
  - Vehicle type / sub-type match  (Sub Type column in EV Library)
  - Range >= daily mileage + buffer (max of flat miles or percentage)
  - Towing capability:
      - If towing required AND candidates have tow capacity data → filter to those with capacity > 0
      - If towing required BUT no candidate has any tow data → recommend best match anyway,
        flag as "towing data unavailable" (yellow in ev_mapping)
  - Status = In Production
  - Manufacturer include/exclude filters (from city config)
  - Lowest cost (missing cost imputed with Nth percentile of matched candidates)

Writes results to ev_mapping_*.xlsx ONLY. Never modifies CHARGE_input_*.xlsx.
Run manage_ev_mapping.py apply to push results into the CHARGE input.

Usage:
    python scripts/recommend_ev_replacements.py --config config/san_leandro.yaml
"""

import argparse
import re
from pathlib import Path

import numpy as np
import pandas as pd
import yaml
from openpyxl import load_workbook
from openpyxl.styles import PatternFill

# Federal truck weight class boundaries (GVWR, lbs)
_GVWR_CLASS_BREAKS = [(6000, 1), (10000, 2), (14000, 3), (16000, 4),
                      (19500, 5), (26000, 6), (33000, 7)]


def _derive_class(model_str, gvwr):
    """Return vehicle class (int) or None.

    Priority:
      1. Parse 'Class N' or 'Class-N' from the Detailed Model string.
      2. Look up GVWR in federal weight-class table.
      3. Return None if both sources are unavailable.

    When the EV Library adds a dedicated Vehicle Class column, this function
    can be retired — set ev_library.class_col in charge_defaults.yaml instead.
    """
    m = re.search(r'[Cc]lass[\s\-]?(\d)', str(model_str))
    if m:
        return int(m.group(1))
    if pd.notna(gvwr):
        for limit, cls in _GVWR_CLASS_BREAKS:
            if gvwr <= limit:
                return cls
        return 8  # > 33,000 lbs → Class 8
    return None

YELLOW_FILL = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
ORANGE_FILL = PatternFill(start_color="FFC000", end_color="FFC000", fill_type="solid")

MAPPING_COLS = [
    "Vehicle Type",
    "Make",
    "Model",
    "Count",
    "Match Notes",
    "Recommended EV (script)",
    "EV Replacement (analyst override)",
]


# ── Config loading ────────────────────────────────────────────────────────────

def load_configs(config_path, base_dir):
    with open(config_path) as f:
        city_cfg = yaml.safe_load(f)
    with open(base_dir / "config" / "charge_defaults.yaml") as f:
        defaults_cfg = yaml.safe_load(f)
    return city_cfg, defaults_cfg


def merged_matching_cfg(city_cfg, defaults_cfg):
    """Merge global ev_matching defaults with city-level overrides."""
    base = dict(defaults_cfg.get("ev_matching", {}))
    city = city_cfg.get("ev_matching", {})
    base.update(city)
    return base


# ── Data loading ──────────────────────────────────────────────────────────────

def load_ev_library(defaults_cfg, base_dir):
    lib_cfg = defaults_cfg["ev_library"]
    path = base_dir / lib_cfg["file"]
    df = pd.read_excel(path, sheet_name=lib_cfg["sheet"])
    df["_make_model"] = (
        df["Manufacturer"].fillna("") + " - " + df["Detailed Model"].fillna("")
    )

    # Derive vehicle class at runtime.
    # If the EV Library later adds a dedicated column, point ev_library.class_col
    # to it in charge_defaults.yaml and we read that directly instead.
    class_col = lib_cfg.get("class_col")
    if class_col and class_col in df.columns:
        df["_vehicle_class"] = pd.to_numeric(df[class_col], errors="coerce")
    else:
        df["_vehicle_class"] = [
            _derive_class(row["Detailed Model"], row["GVWR (lbs)"])
            for _, row in df.iterrows()
        ]

    return df


def load_charge_output(city_cfg, base_dir):
    output_path = base_dir / city_cfg["output"]["file"]
    return pd.read_excel(output_path, sheet_name="Data Intake")


def get_mapping_path(city_cfg, base_dir):
    output_path = Path(city_cfg["output"]["file"])
    mapping_name = output_path.stem.replace("CHARGE_input_", "ev_mapping_") + ".xlsx"
    return base_dir / output_path.parent / mapping_name


# ── Matching logic ────────────────────────────────────────────────────────────

def required_range(daily_mileage, matching_cfg):
    """Minimum EV range = daily_mileage + max(flat_miles, daily_mileage * pct)."""
    if pd.isna(daily_mileage) or daily_mileage <= 0:
        return None
    flat = matching_cfg.get("range_buffer_flat_miles", 20)
    pct = matching_cfg.get("range_buffer_pct", 0.20)
    return daily_mileage + max(flat, daily_mileage * pct)


def _apply_base_filters(candidates, min_range, matching_cfg):
    """Apply status, US availability, range, and manufacturer filters."""
    if candidates.empty:
        return candidates

    status_filter = matching_cfg.get("status_filter", ["In Production"])
    candidates = candidates[candidates["Status"].isin(status_filter)]

    candidates = candidates[
        candidates["Available in US (Y/N)"].fillna("N").str.upper() == "Y"
    ]

    if min_range is not None:
        candidates = candidates[
            candidates["All-Electric Range (miles)"].fillna(0) >= min_range
        ]

    include = [
        m.strip() for m in matching_cfg.get("include_manufacturers", []) if str(m).strip()
    ]
    exclude = [
        m.strip() for m in matching_cfg.get("exclude_manufacturers", []) if str(m).strip()
    ]
    if include:
        candidates = candidates[candidates["Manufacturer"].isin(include)]
    if exclude:
        candidates = candidates[~candidates["Manufacturer"].isin(exclude)]

    return candidates.copy()


def _apply_towing(candidates, needs_towing, matching_cfg):
    """Apply towing filter with graceful fallback for missing data.

    Returns (filtered_df, towing_flag: str | None).

    Cases:
      - Towing not required               → return as-is, no flag
      - Towing required, data exists      → filter to Tow Capacity > 0
      - Towing required, NO data at all   → return full set, flag = "towing data
                                            unavailable in EV Library — verify manually"
      - Towing required, data exists but  → return empty (genuine no-match)
        all zero/insufficient
    """
    if not needs_towing or candidates.empty:
        return candidates, None

    has_any_tow_data = candidates["Tow Capacity (lbs)"].notna().any()

    if not has_any_tow_data:
        # Data gap in EV Library — relax filter, flag for review
        return candidates, "towing data unavailable in EV Library — verify manually"

    # Tow data exists: apply the filter
    if matching_cfg.get("towing_blank_is_no", True):
        filtered = candidates[candidates["Tow Capacity (lbs)"].fillna(0) > 0]
    else:
        filtered = candidates[
            candidates["Tow Capacity (lbs)"].isna()
            | (candidates["Tow Capacity (lbs)"] > 0)
        ]
    return filtered, None


def _filter_by_class(candidates, max_class):
    """Return rows where _vehicle_class <= max_class, or all rows if none have class data."""
    has_class = candidates["_vehicle_class"].notna()
    if not has_class.any():
        return candidates, True   # no class data → can't filter, treat as pass-through
    filtered = candidates[has_class & (candidates["_vehicle_class"] <= max_class)]
    return filtered, False


def find_candidates(ev_df, vehicle_type, min_range, needs_towing, matching_cfg):
    """Match EV Library candidates for a vehicle group.

    Matching order:
      1. Exact Sub Type match
      2. Proxy Sub Type (vehicle_type_proxy_map), with optional max_class filter;
         if class filter leaves nothing, relaxes to full proxy pool and flags it.

    Returns (candidates_df, match_notes_str).
    """
    proxy_map = matching_cfg.get("vehicle_type_proxy_map", {})

    def _try_pool(sub_type, note_prefix):
        pool = ev_df[ev_df["Sub Type"] == sub_type].copy()
        base = _apply_base_filters(pool, min_range, matching_cfg)
        if base.empty:
            return None
        final, tow_flag = _apply_towing(base, needs_towing, matching_cfg)
        if final.empty:
            return None
        notes = note_prefix
        if tow_flag:
            notes += f"; {tow_flag}"
        return final, notes

    # ── Level 1: exact Sub Type ───────────────────────────────────────────────
    result = _try_pool(vehicle_type, "exact Sub Type match")
    if result:
        return result

    # ── Level 2: proxy Sub Type with optional class filter ────────────────────
    proxy_cfg = proxy_map.get(vehicle_type)
    if proxy_cfg:
        proxy_type = proxy_cfg["proxy_type"]
        max_class = proxy_cfg.get("max_class")

        pool = ev_df[ev_df["Sub Type"] == proxy_type].copy()
        base = _apply_base_filters(pool, min_range, matching_cfg)

        if not base.empty and max_class is not None:
            class_filtered, no_class_data = _filter_by_class(base, max_class)

            if not class_filtered.empty:
                final, tow_flag = _apply_towing(class_filtered, needs_towing, matching_cfg)
                if not final.empty:
                    notes = (
                        f"proxy match: '{proxy_type}' (Class ≤ {max_class})"
                        + (f"; {tow_flag}" if tow_flag else "")
                    )
                    return final, notes

            # Class filter left nothing — relax to full proxy pool
            note_suffix = (
                " (no Class data in EV Library — class filter skipped)"
                if no_class_data
                else f" (no Class ≤ {max_class} options — class cap relaxed)"
            )
            result = _try_pool(proxy_type, f"proxy match: '{proxy_type}'" + note_suffix)
            if result:
                return result
        else:
            result = _try_pool(proxy_type, f"proxy match: '{proxy_type}'")
            if result:
                return result

    return pd.DataFrame(), "no match — Sub Type not found in EV Library"


def select_best(candidates, percentile):
    """Pick the candidate with the lowest effective cost.

    Missing Vehicle Price is imputed with the Nth percentile of available prices
    within the matched candidate set.
    """
    if candidates.empty:
        return None

    prices = candidates["Vehicle Price"].dropna()
    imputed = float(np.percentile(prices, percentile)) if not prices.empty else 0.0

    candidates = candidates.copy()
    candidates["_effective_cost"] = candidates["Vehicle Price"].fillna(imputed)
    best = candidates.nsmallest(1, "_effective_cost").iloc[0]
    return f"{best['Manufacturer']} - {best['Detailed Model']}"


# ── Vehicle group building ────────────────────────────────────────────────────

def build_vehicle_groups(charge_df):
    """Summarize CHARGE input by Vehicle Type + Make + Model."""
    groups = []
    for (vtype, make, model), grp in charge_df.groupby(
        [" Vehicle Type", "Make ", "Model "], dropna=False
    ):
        avg_mileage = grp["Daily Mileage"].mean()
        needs_towing = (grp["Towing (Y/N)"].fillna("N").str.upper() == "Y").any()
        has_blank = (
            grp["Replacement Make/Model"].isna()
            | (grp["Replacement Make/Model"].fillna("").astype(str).str.strip() == "")
            | (grp["Replacement Make/Model"].fillna("").astype(str).str.strip() == "nan")
        ).any()
        groups.append({
            "Vehicle Type": str(vtype),
            "Make": str(make),
            "Model": str(model),
            "Count": len(grp),
            "avg_mileage": avg_mileage,
            "needs_towing": needs_towing,
            "has_blank": has_blank,
        })
    return groups


# ── Preservation of existing mapping entries ─────────────────────────────────

def load_existing_mapping(mapping_path):
    """Return (script_map, override_map) dicts keyed by (VType, Make, Model)."""
    script_map = {}
    override_map = {}

    if not mapping_path.exists():
        return script_map, override_map

    prev_df = pd.read_excel(mapping_path, sheet_name="EV Mapping")

    for _, row in prev_df.iterrows():
        key = (
            str(row.get("Vehicle Type", "")),
            str(row.get("Make", "")),
            str(row.get("Model", "")),
        )
        # Handle old single-column format gracefully
        if "Recommended EV (script)" in prev_df.columns:
            sv = row.get("Recommended EV (script)", "")
        elif "EV Replacement" in prev_df.columns:
            sv = row.get("EV Replacement", "")
        else:
            sv = ""

        ov = row.get("EV Replacement (analyst override)", "")

        if pd.notna(sv) and str(sv).strip():
            script_map[key] = str(sv).strip()
        if pd.notna(ov) and str(ov).strip():
            override_map[key] = str(ov).strip()

    return script_map, override_map


# ── Main recommendation pipeline ─────────────────────────────────────────────

def generate_recommendations(city_cfg, defaults_cfg, base_dir):
    charge_df = load_charge_output(city_cfg, base_dir)
    ev_df = load_ev_library(defaults_cfg, base_dir)
    mapping_path = get_mapping_path(city_cfg, base_dir)
    matching_cfg = merged_matching_cfg(city_cfg, defaults_cfg)
    percentile = matching_cfg.get("cost_fallback_percentile", 75)

    vehicle_groups = build_vehicle_groups(charge_df)
    prev_script_map, prev_override_map = load_existing_mapping(mapping_path)
    is_update = mapping_path.exists()

    results = []
    no_match_groups = []

    for grp in vehicle_groups:
        key = (grp["Vehicle Type"], grp["Make"], grp["Model"])
        override = prev_override_map.get(key, "")

        if grp["has_blank"]:
            min_range = required_range(grp["avg_mileage"], matching_cfg)
            candidates, match_notes = find_candidates(
                ev_df,
                grp["Vehicle Type"],
                min_range,
                grp["needs_towing"],
                matching_cfg,
            )
            rec = select_best(candidates, percentile) or ""

            if not rec:
                no_match_groups.append(grp)
                match_notes = match_notes or "no match"
                # Carry forward previous script rec if new run found nothing
                if key in prev_script_map:
                    rec = prev_script_map[key]
                    match_notes = "carried from previous run"
        else:
            rec = prev_script_map.get(key, "")
            match_notes = "already filled — no recommendation needed"

        results.append({
            "Vehicle Type": grp["Vehicle Type"],
            "Make": grp["Make"],
            "Model": grp["Model"],
            "Count": grp["Count"],
            "Match Notes": match_notes,
            "Recommended EV (script)": rec,
            "EV Replacement (analyst override)": override,
        })

    result_df = pd.DataFrame(results, columns=MAPPING_COLS)
    result_df = result_df.sort_values(["Vehicle Type", "Make", "Model"]).reset_index(drop=True)

    with pd.ExcelWriter(mapping_path, engine="openpyxl") as writer:
        result_df.to_excel(writer, sheet_name="EV Mapping", index=False)

    # ── Colour coding ─────────────────────────────────────────────────────────
    wb = load_workbook(mapping_path)
    ws = wb["EV Mapping"]
    col_map = {ws.cell(row=1, column=c).value: c for c in range(1, ws.max_column + 1)}
    rec_col = col_map.get("Recommended EV (script)")
    override_col = col_map.get("EV Replacement (analyst override)")
    notes_col = col_map.get("Match Notes")

    for row in range(2, ws.max_row + 1):
        rec_val = ws.cell(row=row, column=rec_col).value if rec_col else None
        ov_val = ws.cell(row=row, column=override_col).value if override_col else None
        notes_val = str(ws.cell(row=row, column=notes_col).value or "") if notes_col else ""

        tow_flag = "towing data unavailable" in notes_val
        no_match = "no match" in notes_val

        # Recommended EV column:
        #   yellow  = no recommendation found (genuine no-match)
        #   yellow  = recommendation made but towing unverified (needs review)
        #   no fill = recommendation is clean
        if rec_col:
            if not rec_val or no_match:
                ws.cell(row=row, column=rec_col).fill = YELLOW_FILL
            elif tow_flag:
                ws.cell(row=row, column=rec_col).fill = YELLOW_FILL
            else:
                ws.cell(row=row, column=rec_col).fill = PatternFill()

        # Analyst override column:
        #   orange = filled by analyst
        #   yellow = waiting for analyst input
        if override_col:
            ws.cell(row=row, column=override_col).fill = (
                ORANGE_FILL if ov_val else YELLOW_FILL
            )

    wb.save(mapping_path)

    # ── Summary ───────────────────────────────────────────────────────────────
    n_clean = sum(
        1 for r in results
        if r["Recommended EV (script)"] and "towing data unavailable" not in r["Match Notes"]
        and "no match" not in r["Match Notes"]
    )
    n_tow_flag = sum(1 for r in results if "towing data unavailable" in r["Match Notes"])
    n_no_match = len(no_match_groups)
    n_override = sum(1 for r in results if r["EV Replacement (analyst override)"])
    total = len(results)

    action = "Updated" if is_update else "Created"
    print(f"{action} mapping: {mapping_path}")
    print(f"\nRecommendation summary ({total} vehicle groups):")
    print(f"  {n_clean:>3} clean recommendations")
    print(f"  {n_tow_flag:>3} recommended but flagged: towing data unavailable")
    print(f"  {n_no_match:>3} no match found (yellow)")
    print(f"  {n_override:>3} with analyst override already filled")

    if n_tow_flag:
        print("\nTowing-flagged groups (verify towing capability manually):")
        for r in results:
            if "towing data unavailable" in r["Match Notes"]:
                print(f"  - {r['Vehicle Type']} | {r['Make']} | {r['Model']}  → {r['Recommended EV (script)']}")

    if no_match_groups:
        print("\nNo-match vehicle groups:")
        for g in no_match_groups:
            mi = f"{g['avg_mileage']:.1f} mi/day" if not pd.isna(g["avg_mileage"]) else "no mileage"
            tow = "towing required" if g["needs_towing"] else "no tow"
            print(f"  - {g['Vehicle Type']} | {g['Make']} | {g['Model']}  ({mi}, {tow})")


# ── CLI ───────────────────────────────────────────────────────────────────────

def main():
    parser = argparse.ArgumentParser(
        description="Auto-recommend EV replacements from the EV Library."
    )
    parser.add_argument("--config", required=True, help="Path to city-specific YAML config")
    args = parser.parse_args()

    base_dir = Path(__file__).resolve().parent.parent
    config_path = base_dir / args.config
    city_cfg, defaults_cfg = load_configs(config_path, base_dir)
    generate_recommendations(city_cfg, defaults_cfg, base_dir)


if __name__ == "__main__":
    main()
