import argparse
import csv
import json
import re
import sys
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path

REQUIRED = {
    "sku", "model_code", "qty", "qty_unit", "unit_price", "line_total",
    "net_weight_kg", "gross_weight_kg", "weight_unit", "hs_code", "country_of_origin",
}
HS_RE = re.compile(r"^\d{6,10}$")
NUM_RE = re.compile(r"^\d+(?:\.\d+)?$")

def parse_dec(raw: str) -> Decimal | None:
    text = raw.strip()
    if not NUM_RE.fullmatch(text):
        return None
    try:
        return Decimal(text)
    except InvalidOperation:
        return None

def audit_packing_list(src: Path) -> dict:
    header: list[str] | None = None
    issues: list[dict] = []
    qty_units: set[str] = set()
    weight_units: set[str] = set()
    checked = 0
    with src.open("r", encoding="utf-8-sig", newline="") as f:
        for row_num, raw_row in enumerate(csv.reader(f), start=1):
            if not any(c.strip() for c in raw_row):
                continue
            if header is None:
                header = [c.strip().lower() for c in raw_row]
                if len(set(header)) != len(header):
                    raise ValueError("Duplicate column headers found.")
                missing = sorted(REQUIRED - set(header))
                if missing:
                    raise ValueError(f"Missing columns: {', '.join(missing)}")
                continue
            checked += 1
            if len(raw_row) != len(header):
                issues.append({"row": row_num, "code": "ragged_row", "cols": len(raw_row), "expected": len(header)})
                continue
            row = {k: v.strip() for k, v in zip(header, raw_row)}
            for field in ("sku", "model_code", "country_of_origin", "qty_unit", "weight_unit"):
                if not row[field]:
                    issues.append({"row": row_num, "code": f"missing_{field}"})
            if not HS_RE.fullmatch(row["hs_code"]):
                issues.append({"row": row_num, "code": "invalid_hs_code", "value": row["hs_code"]})
            if row["qty_unit"]:
                qty_units.add(row["qty_unit"].lower())
            if row["weight_unit"]:
                weight_units.add(row["weight_unit"].lower())
            nums = {k: parse_dec(row[k]) for k in ("qty", "unit_price", "line_total", "net_weight_kg", "gross_weight_kg")}
            bad_fields = [k for k, v in nums.items() if v is None]
            if bad_fields:
                issues.append({"row": row_num, "code": "invalid_number", "fields": bad_fields})
                continue
            expected = (nums["qty"] * nums["unit_price"]).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
            if expected != nums["line_total"]:
                issues.append({"row": row_num, "code": "total_mismatch", "expected": str(expected), "got": row["line_total"]})
            if nums["net_weight_kg"] > nums["gross_weight_kg"]:
                issues.append({"row": row_num, "code": "weight_inversion", "net": row["net_weight_kg"], "gross": row["gross_weight_kg"]})
    if header is None:
        raise ValueError("CSV file is empty.")
    if len(qty_units) > 1:
        issues.append({"row": None, "code": "mixed_qty_units", "units": sorted(qty_units)})
    if len(weight_units) > 1:
        issues.append({"row": None, "code": "mixed_weight_units", "units": sorted(weight_units)})
    return {"file": src.name, "rows_checked": checked, "issue_count": len(issues), "issues": issues}

def main() -> int:
    parser = argparse.ArgumentParser(description="Pre-check supplier packing list CSVs.")
    parser.add_argument("src", type=Path)
    try:
        report = audit_packing_list(parser.parse_args().src)
    except (OSError, ValueError, csv.Error) as err:
        print(json.dumps({"error": str(err)}), file=sys.stderr)
        return 1
    print(json.dumps(report, indent=2))
    return 3 if report["issue_count"] else 0

if __name__ == "__main__":
    raise SystemExit(main())
