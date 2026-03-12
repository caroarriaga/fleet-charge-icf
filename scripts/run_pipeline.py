"""
Pipeline orchestrator — run all automated stages for a given city.

Stages
------
  Stage 1  parse_client_data.py          Parse client data → CHARGE_input_*.xlsx
  Stage 2  recommend_ev_replacements.py  Match EV Library  → ev_mapping_*.xlsx
  Stage 3  (manual)                      Analyst fills EV Replacement (analyst override)
  Stage 4  manage_ev_mapping.py apply    Push mapping      → CHARGE_input_*.xlsx

Usage
-----
  # Run Stage 1 + 2 only (prep; leaves ev_mapping for analyst review)
  python scripts/run_pipeline.py --config config/san_leandro.yaml

  # Run Stage 1 + 2 + 4 (full automated run, then apply mapping)
  python scripts/run_pipeline.py --config config/san_leandro.yaml --apply

  # Re-run Stage 2 + 4 only (skip parse, re-recommend and apply)
  python scripts/run_pipeline.py --config config/san_leandro.yaml --skip-parse --apply

  # Re-run Stage 4 only (analyst has updated ev_mapping, push changes)
  python scripts/run_pipeline.py --config config/san_leandro.yaml --skip-parse --skip-recommend --apply
"""

import argparse
import sys
import time
from pathlib import Path

# Ensure scripts/ is importable regardless of working directory
_SCRIPTS_DIR = Path(__file__).resolve().parent
_BASE_DIR = _SCRIPTS_DIR.parent
if str(_SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(_SCRIPTS_DIR))

import yaml

from parse_client_data import load_config as parse_load_config, run as parse_run
from recommend_ev_replacements import load_configs as rec_load_configs, generate_recommendations
from manage_ev_mapping import load_config as apply_load_config, apply_mapping


DIVIDER = "─" * 60


def banner(stage_num, title):
    print(f"\n{DIVIDER}")
    print(f"  Stage {stage_num}: {title}")
    print(DIVIDER)


def run_stage1(config_path):
    """Parse client data → CHARGE_input_*.xlsx"""
    banner(1, "Parse client data")
    city_cfg, defaults_cfg = parse_load_config(config_path, _BASE_DIR)
    parse_run(city_cfg, defaults_cfg, _BASE_DIR)


def run_stage2(config_path):
    """Match EV Library → ev_mapping_*.xlsx"""
    banner(2, "Recommend EV replacements")
    city_cfg, defaults_cfg = rec_load_configs(config_path, _BASE_DIR)
    generate_recommendations(city_cfg, defaults_cfg, _BASE_DIR)


def run_stage4(config_path):
    """Apply ev_mapping → CHARGE_input_*.xlsx"""
    banner(4, "Apply EV mapping to CHARGE input")
    city_cfg, _ = apply_load_config(config_path, _BASE_DIR)
    apply_mapping(city_cfg, _BASE_DIR)


def main():
    parser = argparse.ArgumentParser(
        description="Run the CHARGE data pipeline for a given city config.",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog=__doc__,
    )
    parser.add_argument(
        "--config", required=True, help="Path to city-specific YAML config (e.g. config/san_leandro.yaml)"
    )
    parser.add_argument(
        "--apply", action="store_true",
        help="Also run Stage 4 (apply ev_mapping → CHARGE input)"
    )
    parser.add_argument(
        "--skip-parse", action="store_true",
        help="Skip Stage 1 (useful when re-running recommend/apply without re-parsing)"
    )
    parser.add_argument(
        "--skip-recommend", action="store_true",
        help="Skip Stage 2 (useful when only pushing analyst edits via Stage 4)"
    )
    args = parser.parse_args()

    config_path = _BASE_DIR / args.config

    if not config_path.exists():
        print(f"Error: config file not found: {config_path}")
        sys.exit(1)

    with open(config_path) as f:
        city_cfg = yaml.safe_load(f)
    city_name = city_cfg.get("city_name", config_path.stem)

    print(f"\n{'═' * 60}")
    print(f"  CHARGE Pipeline — {city_name}")
    print(f"{'═' * 60}")

    t0 = time.time()

    if not args.skip_parse:
        run_stage1(config_path)

    if not args.skip_recommend:
        run_stage2(config_path)

    if args.apply:
        run_stage4(config_path)
    else:
        print(f"\n{DIVIDER}")
        print("  Stage 3: Manual review")
        print(DIVIDER)
        output_path = Path(city_cfg["output"]["file"])
        mapping_name = output_path.stem.replace("CHARGE_input_", "ev_mapping_") + ".xlsx"
        mapping_path = _BASE_DIR / output_path.parent / mapping_name
        print(f"  Review and fill:  {mapping_path}")
        print(f"  Then run with --apply to push changes into CHARGE input.")

    elapsed = time.time() - t0
    print(f"\n{'═' * 60}")
    print(f"  Done in {elapsed:.1f}s")
    print(f"{'═' * 60}\n")


if __name__ == "__main__":
    main()
