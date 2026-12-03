"""Generate a realistic synthetic Metric Bar Bending Schedule (BBS) CSV.

Standard 12,000 mm stock bars (Australia AS/NZS 4671, UK BS 8666, Singapore SS 560).
100% synthetic structural data (zero proprietary client information).
"""

from __future__ import annotations

import argparse
import csv
from pathlib import Path


SAMPLE_ROWS = [
    # Member, BarMark, BarCode, Diameter_mm, CutLength_mm, Qty, ShapeCode, Notes
    ("Pad Footings PF1-PF8", "F-01", "N16", 16, 2650, 96, "21", "Bottom Mat X-Dir"),
    ("Pad Footings PF1-PF8", "F-02", "N16", 16, 2350, 96, "21", "Bottom Mat Y-Dir"),
    ("Ground Beams GB1-GB4", "GB-01", "N20", 20, 5450, 44, "00", "Main Top Bars"),
    ("Ground Beams GB1-GB4", "GB-02", "N20", 20, 4150, 48, "11", "Main Bottom Bars"),
    ("Ground Beams GB1-GB4", "GB-03", "N20", 20, 2350, 40, "11", "Support Top Extra"),
    ("Ground Beams GB1-GB4", "GB-04", "N12", 12, 1820, 220, "51", "Closed Stirrups"),
    ("Columns C1-C20 (L01)", "C-01", "N25", 25, 4350, 80, "00", "Main Vertical Bars"),
    ("Columns C1-C20 (L01)", "C-02", "N25", 25, 3250, 64, "11", "Starter Dowels"),
    ("Columns C1-C20 (L01)", "C-03", "N25", 25, 2200, 48, "00", "Splice Zone Bars"),
    ("Columns C1-C20 (L01)", "C-04", "N12", 12, 1650, 260, "51", "Column Ties"),
    ("Transfer Beams TB1-TB6", "TB-01", "N25", 25, 6750, 36, "00", "Midspan Tension"),
    ("Transfer Beams TB1-TB6", "TB-02", "N25", 25, 5150, 42, "11", "Support Hogging"),
    ("Transfer Beams TB1-TB6", "TB-03", "N20", 20, 6400, 32, "00", "Secondary Longitudinal"),
    ("Transfer Beams TB1-TB6", "TB-04", "N20", 20, 3150, 48, "11", "Cantilever Top Bars"),
    ("Transfer Beams TB1-TB6", "TB-05", "N16", 16, 3850, 64, "00", "Side Face Bars"),
    ("Transfer Beams TB1-TB6", "TB-06", "N12", 12, 2450, 180, "51", "Deep Beam Links"),
    ("Level 01 Slab Zone A", "S-01", "N16", 16, 5600, 75, "00", "Bottom Main X"),
    ("Level 01 Slab Zone A", "S-02", "N16", 16, 4850, 80, "00", "Bottom Main Y"),
    ("Level 01 Slab Zone A", "S-03", "N16", 16, 3100, 72, "11", "Top Continuity Strip"),
    ("Level 01 Slab Zone A", "S-04", "N12", 12, 4750, 110, "00", "Distribution Steel"),
    ("Level 01 Slab Zone A", "S-05", "N12", 12, 3420, 120, "00", "Trimming Bars"),
    ("Level 01 Slab Zone A", "S-06", "N12", 12, 2950, 100, "11", "Edge U-Bars"),
    ("Core Shear Wall SW1", "W-01", "N20", 20, 4650, 56, "00", "Vertical Wall Bars"),
    ("Core Shear Wall SW1", "W-02", "N20", 20, 2750, 60, "11", "Boundary Element"),
    ("Core Shear Wall SW1", "W-03", "N16", 16, 1520, 90, "21", "Wall U-Links"),
]


def build_sample_csv(out_path: Path) -> Path:
    out_path.parent.mkdir(parents=True, exist_ok=True)
    with out_path.open("w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(["Member", "BarMark", "BarCode", "Diameter_mm", "CutLength_mm", "Qty", "ShapeCode", "Notes"])
        w.writerows(SAMPLE_ROWS)
    return out_path


def main() -> None:
    parser = argparse.ArgumentParser(description="Generate synthetic Metric 12m Bar Bending Schedule CSV.")
    parser.add_argument(
        "--output",
        type=Path,
        default=Path(__file__).resolve().parent / "sample_output" / "sample_bar_schedule_input.csv",
        help="Output CSV path.",
    )
    args = parser.parse_args()
    out = build_sample_csv(args.output)
    print(f"[OK] Generated synthetic Metric BBS CSV ({len(SAMPLE_ROWS)} items): {out}")


if __name__ == "__main__":
    main()
