#!/usr/bin/env python3
"""Audit a messy Chinese factory .xlsx/.csv quote against an optional PDF report."""
from __future__ import annotations
import argparse
import csv
import re
import subprocess
import unicodedata
from decimal import Decimal, InvalidOperation
from pathlib import Path
import openpyxl

UNIT_MAP = {
    "pc": "pcs", "pcs": "pcs", "piece": "pcs", "pieces": "pcs", "ea": "pcs",
    "个": "pcs", "只": "pcs", "件": "pcs", "台": "pcs",
    "set": "set", "sets": "set", "套": "set", "组": "set",
    "ctn": "ctn", "carton": "ctn", "cartons": "ctn", "box": "ctn", "箱": "ctn",
}

HEADER_ALIASES = {
    "sku": [
        "model", "model no", "model no.", "sku", "item", "item no", "item no.",
        "item code", "part no", "part no.", "part number", "product code",
        "型号", "货号", "料号", "产品编号", "型号规格", "规格型号", "产品型号",
    ],
    "qty": ["qty", "qty.", "quantity", "order qty", "moq", "数量", "订购数量", "起订量"],
    "unit": ["unit", "uom", "单位"],
    "price": [
        "unit price", "unit price (usd)", "unit price (rmb)", "price", "fob",
        "fob price", "fob unit price", "单价", "单价(usd)", "单价(rmb)",
        "单价 (usd)", "单价 (rmb)", "单价(美元)", "含税单价", "未税单价",
    ],
    "total": ["subtotal", "amount", "line total", "total", "total price", "小计", "金额", "总价"],
}

FOOTER_RE = re.compile(
    r"^(?:total|subtotal|grand\s+total|remarks?|notes?|bank(?:\s+info|\s+account)?|payment|fob\s+terms|合计|总计|备注|开户行)(?:\s*[:：]|\s|$)",
    re.I,
)

CURR_TOKENS = {
    "美元": "USD", "欧元": "EUR", "人民币": "CNY",
    "RMB": "CNY", "CNY": "CNY", "¥": "CNY", "￥": "CNY", "元": "CNY",
    "USD": "USD", "US$": "USD", "$": "USD", "EUR": "EUR", "€": "EUR",
}
CURR_PATTERN = r"(?:美元|欧元|人民币|RMB|CNY|USD|EUR|US\$|\$|¥|￥|€|元)"
CURR_RE = re.compile(CURR_PATTERN, re.I)
NUM_PATTERN = r"-?\d{1,3}(?:,\d{3})+(?:\.\d+)?|-?\d+(?:\.\d+)?(?:[eE][+-]?\d+)?"
NUM_RE = re.compile(NUM_PATTERN)
CURR_NUM_RE = re.compile(
    rf"(?:{CURR_PATTERN}\s*({NUM_PATTERN})|({NUM_PATTERN})\s*{CURR_PATTERN})",
    re.I,
)
PCT_RE = re.compile(r"\d+(?:\.\d+)?\s*%")
QTY_RANGE_RE = re.compile(r"(?:>=|<=|>|<|≥|≤|\d\s*[-~～]\s*\d)")

EN_UNITS = r"pcs|pc|pieces?|ea|sets?|cartons?|ctns?|box"
ZH_UNITS = r"个|只|件|台|套|组|箱"
EMBEDDED_UNIT_RE = re.compile(
    rf"(?:(?<=\d)\s*|\s|/)(?:({EN_UNITS})\.?(?![A-Za-z])|({ZH_UNITS}))",
    re.I,
)
UNIT_TRIM_RE = re.compile(r"^[\s.,。、/()]+|[\s.,。、/()]+$")
FMT_LOCALE_RE = re.compile(r"\[\$([^-\]]*)-[^\]]*\]")


def clean_header(val) -> str:
    if val is None:
        return ""
    return re.sub(r"\s+", " ", unicodedata.normalize("NFKC", str(val))).strip().casefold()


def norm_code(val) -> str:
    if val is None:
        return ""
    s = unicodedata.normalize("NFKC", str(val)).strip().upper()
    s = re.sub(r"[\u2010-\u2015\u2212\uFE63\uFF0D]", "-", s)
    return re.sub(r"[\s-]+", "", s)


def detect_currency(val) -> str | None:
    if val is None:
        return None
    s = unicodedata.normalize("NFKC", str(val))
    m = CURR_RE.search(s)
    return CURR_TOKENS.get(m.group(0).upper()) if m else None


def detect_format_currency(num_fmt: str | None) -> str | None:
    if not num_fmt or num_fmt == "General":
        return None
    # Excel encodes currency symbols either literally ("¥"#,##0.00) or in locale tags ([$$-409], [$¥-804], [$€-407])
    for sym in FMT_LOCALE_RE.findall(num_fmt):
        found = detect_currency(sym)
        if found:
            return found
    stripped = FMT_LOCALE_RE.sub("", num_fmt)
    return detect_currency(stripped)


RANGE_NUM = r"\d(?:[\d,]*\d)?(?:\.\d+)?(?:[eE][+-]?\d+)?"
NUMERIC_RANGE_RE = re.compile(
    rf"{RANGE_NUM}\s*(?:{CURR_PATTERN}|pcs|pc|sets?|cartons?|ctns?|个|只|件|台|套|组|箱)?"
    rf"\s*[-‐‑‒–—―−~至]\s*(?:{CURR_PATTERN}\s*)?{RANGE_NUM}",
    re.I,
)


def has_numeric_range(val) -> bool:
    if val is None or isinstance(val, (int, float, Decimal)):
        return False
    s = unicodedata.normalize("NFKC", str(val))
    return NUMERIC_RANGE_RE.search(PCT_RE.sub(" ", s)) is not None


def has_multi_price_slash(val) -> bool:
    if val is None or isinstance(val, (int, float, Decimal)):
        return False
    s = unicodedata.normalize("NFKC", str(val))
    if "/" not in s:
        return False
    cleaned = PCT_RE.sub(" ", s)
    parts = [p for p in cleaned.split("/") if NUM_RE.search(p)]
    return len(parts) >= 2


def parse_money(val):
    if val is None:
        return None, None
    s = unicodedata.normalize("NFKC", str(val)).strip()
    if not s or s.upper() in {"-", "N/A", "TBD", "***"}:
        return None, None
    curr = detect_currency(s)
    if has_numeric_range(s) or has_multi_price_slash(s):
        return None, curr
    cleaned = PCT_RE.sub(" ", s)
    num_str = None
    if curr:
        cm = CURR_NUM_RE.search(cleaned)
        if cm:
            num_str = cm.group(1) or cm.group(2)
    if num_str is None:
        nm = NUM_RE.search(cleaned)
        if nm:
            num_str = nm.group(0)
    if not num_str:
        return None, curr
    try:
        return Decimal(num_str.replace(",", "")), curr
    except InvalidOperation:
        return None, curr


def clean_unit_token(val) -> str:
    if val is None:
        return ""
    s = unicodedata.normalize("NFKC", str(val)).strip().lower()
    return UNIT_TRIM_RE.sub("", s)


def extract_embedded_unit(val) -> str:
    if val is None:
        return ""
    s = unicodedata.normalize("NFKC", str(val)).strip()
    m = EMBEDDED_UNIT_RE.search(s)
    if not m:
        return ""
    token = m.group(1) or m.group(2) or ""
    return clean_unit_token(token)


def match_alias(headers: list[str], key: str) -> int | None:
    norm_headers = [clean_header(h) for h in headers]
    stripped = [re.sub(r"\s*\([^)]*\)\s*", "", h).strip() for h in norm_headers]
    for alias in HEADER_ALIASES[key]:
        if alias in norm_headers:
            return norm_headers.index(alias)
        if alias in stripped:
            return stripped.index(alias)
    return None


def resolve_col(headers: list[str], explicit: str | None, key: str, required: bool = True) -> int | None:
    norm_headers = [clean_header(h) for h in headers]
    stripped = [re.sub(r"\s*\([^)]*\)\s*", "", h).strip() for h in norm_headers]
    if explicit:
        target = clean_header(explicit)
        if target in norm_headers:
            return norm_headers.index(target)
        if target in stripped:
            return stripped.index(target)
        raise SystemExit(f"Column {explicit!r} not found. Available: {headers}")
    found = match_alias(headers, key)
    if found is not None:
        return found
    if not required:
        return None
    raise SystemExit(f"Could not auto-detect {key!r} column. Pass --{key}-col. Available: {headers}")


def auto_detect_header_row(raw_rows: list[list]) -> int:
    best_row, best_score = 1, 0
    for i, row in enumerate(raw_rows[:15], start=1):
        hdrs = [re.sub(r"\s+", " ", str(c)).strip() if c is not None else "" for c in row]
        score = sum(1 for k in HEADER_ALIASES if match_alias(hdrs, k) is not None)
        if score > best_score:
            best_row, best_score = i, score
    return best_row


def read_raw_table(path: Path, sheet_name: str | None):
    if path.suffix.lower() == ".xls":
        raise SystemExit(
            "Legacy .xls files aren't supported by openpyxl; re-save as .xlsx/.csv in Excel/WPS "
            "or convert with LibreOffice (soffice --headless --convert-to xlsx file.xls)."
        )
    if path.suffix.lower() == ".csv":
        raw = path.read_bytes()
        for enc in ("utf-8-sig", "gb18030"):
            try:
                text = raw.decode(enc)
                break
            except UnicodeDecodeError:
                continue
        else:
            raise ValueError(f"Could not decode {path} as UTF-8 or GB18030")
        return list(csv.reader(text.splitlines())), None, None

    wb = openpyxl.load_workbook(path, data_only=True)
    if sheet_name:
        if sheet_name not in wb.sheetnames:
            raise SystemExit(f"Sheet {sheet_name!r} not found. Available: {wb.sheetnames}")
        ws = wb[sheet_name]
    else:
        ws = wb.active
        if len(wb.sheetnames) > 1:
            print(f"Note: workbook has {len(wb.sheetnames)} sheets {wb.sheetnames}; auditing active sheet {ws.title!r} (pass --sheet to override).")
    raw_rows = [list(r) for r in ws.iter_rows(values_only=True)]
    return raw_rows, wb, ws


def load_rows(path: Path, sheet_name: str | None, header_row: int | None, sku_explicit: str | None, list_only: bool = False):
    raw_rows, _wb, ws = read_raw_table(path, sheet_name)
    if not raw_rows:
        raise SystemExit(f"{path} is empty.")

    chosen_row = header_row if header_row is not None else auto_detect_header_row(raw_rows)
    raw_hdr = raw_rows[chosen_row - 1]
    headers = [re.sub(r"\s+", " ", str(c)).strip() if c is not None else "" for c in raw_hdr]
    if list_only:
        return chosen_row, headers, []

    if header_row is None:
        print(f"Auto-detected header row: {chosen_row}")
    if ws is None:
        return chosen_row, headers, [
            (chosen_row + i + 1, r, [None] * len(r), False)
            for i, r in enumerate(raw_rows[chosen_row:])
        ]

    sku_col_1 = resolve_col(headers, sku_explicit, "sku", required=True) + 1
    filled_rows = set()
    for rng in list(ws.merged_cells.ranges):
        if rng.min_col == rng.max_col == sku_col_1 and rng.min_row > chosen_row:
            top_val = ws.cell(rng.min_row, rng.min_col).value
            ws.unmerge_cells(str(rng))
            for r in range(rng.min_row, rng.max_row + 1):
                ws.cell(r, rng.min_col).value = top_val
                if r > rng.min_row:
                    filled_rows.add(r)

    rows_out = []
    for i, cell_row in enumerate(ws.iter_rows(min_row=chosen_row + 1)):
        row_num = chosen_row + i + 1
        vals = [c.value for c in cell_row]
        fmts = [c.number_format for c in cell_row]
        rows_out.append((row_num, vals, fmts, row_num in filled_rows))
    return chosen_row, headers, rows_out


def run_pdftotext(pdf_path: Path) -> str:
    try:
        res = subprocess.run(
            ["pdftotext", "-layout", str(pdf_path), "-"],
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            check=True,
        )
        return res.stdout
    except FileNotFoundError:
        raise SystemExit("Install pypdf (pip install pypdf) or poppler (pdftotext) for PDF checks.")


def extract_pdf_text(pdf_path: Path, backend: str = "auto") -> str:
    raw = ""
    if backend == "pdftotext":
        raw = run_pdftotext(pdf_path)
    else:
        try:
            from pypdf import PdfReader
            raw = "\n".join(page.extract_text() or "" for page in PdfReader(str(pdf_path)).pages)
        except Exception:
            if backend == "pypdf":
                raise
            raw = ""
        if backend == "auto" and len(raw.strip()) < 20:
            try:
                raw = run_pdftotext(pdf_path)
            except SystemExit:
                pass
    text = unicodedata.normalize("NFKC", raw)
    if len(text.strip()) < 20:
        raise RuntimeError(f"{pdf_path.name} has no selectable text layer (likely scanned; run OCR first).")
    return re.sub(r"[\u2010-\u2015\u2212\uFE63\uFF0D]", "-", text).upper()


def sku_in_pdf(sku: str, pdf_blob: str) -> bool:
    if not sku:
        return False
    flexible = r"[\s-]*".join(re.escape(ch) for ch in sku)
    return re.search(rf"(?<![A-Z0-9-]){flexible}(?![A-Z0-9-])", pdf_blob) is not None


def build_minimal_pdf(text_line: str) -> bytes:
    stream = f"BT /F1 12 Tf 72 720 Td ({text_line}) Tj ET".encode("latin-1")
    objs = [
        b"1 0 obj << /Type /Catalog /Pages 2 0 R >> endobj\n",
        b"2 0 obj << /Type /Pages /Kids [3 0 R] /Count 1 >> endobj\n",
        b"3 0 obj << /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> >> endobj\n",
        f"4 0 obj << /Length {len(stream)} >> stream\n".encode("latin-1") + stream + b"\nendstream endobj\n",
        b"5 0 obj << /Type /Font /Subtype /Type1 /BaseFont /Helvetica >> endobj\n",
    ]
    out = bytearray(b"%PDF-1.4\n")
    offsets = [0]
    for obj in objs:
        offsets.append(len(out))
        out.extend(obj)
    xref_pos = len(out)
    out.extend(f"xref\n0 {len(offsets)}\n0000000000 65535 f \n".encode("latin-1"))
    for off in offsets[1:]:
        out.extend(f"{off:010d} 00000 n \n".encode("latin-1"))
    out.extend(f"trailer << /Size {len(offsets)} /Root 1 0 R >>\nstartxref\n{xref_pos}\n%%EOF\n".encode("latin-1"))
    return bytes(out)


def make_demo():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Quote"
    ws.append(["Synthetic Factory Quotation (Demo Fixture)"])
    ws.append(["型号", "数量", "单位", "单价\n(USD)", "小计"])
    ws.append(["KX 200", "500pcs", "pcs.", 4.20, 2100.00])
    ws.append([None, 100, "set", 12.60, 1260.00])
    ws.merge_cells("A3:A4")
    ws.append(["KX\uff0d200", 200, "pcs", "(含13%专票) USD4.20", 900.00])
    ws.append(["TOTAL-200", 50, "pcs", 4.20, 210.00])
    ws.append(["KX-200B", "300箱起订", None, "35 RMB", 10500.00])
    ws.append(["KX-200", 100, "pcs", 4.20, 420.00])
    ws["D8"].number_format = "[$$-409]#,##0.00"
    ws["E8"].number_format = '"¥"#,##0.00'
    ws.append(["Total:", None, None, None, 15390.00])
    wb.save("demo_quote.xlsx")
    Path("demo_report.pdf").write_bytes(build_minimal_pdf("Test Report Models: KX-200, TOTAL-200, and KX-200A"))
    print("Created demo_quote.xlsx and demo_report.pdf")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("quote", type=Path, nargs="?", help="Factory .xlsx or .csv quotation")
    ap.add_argument("--make-demo", action="store_true", help="Create demo_quote.xlsx and demo_report.pdf")
    ap.add_argument("--sheet", default=None)
    ap.add_argument("--header-row", type=int, default=None, help="1-based header row (auto-detected if omitted)")
    ap.add_argument("--max-row", type=int, default=None, help="Last 1-based Excel row number to audit")
    ap.add_argument("--sku-col", default=None)
    ap.add_argument("--qty-col", default=None)
    ap.add_argument("--unit-col", default=None)
    ap.add_argument("--price-col", default=None)
    ap.add_argument("--total-col", default=None)
    ap.add_argument("--pdf", type=Path, default=None)
    ap.add_argument("--pdf-backend", choices=["auto", "pypdf", "pdftotext"], default="auto")
    ap.add_argument("--out", type=Path, default=Path("audit_report.xlsx"))
    ap.add_argument("--list-headers", action="store_true")
    args = ap.parse_args()

    if args.make_demo:
        make_demo()
        return
    if not args.quote:
        ap.error("Pass a quote file or --make-demo")

    chosen_row, headers, data_rows = load_rows(
        args.quote, args.sheet, args.header_row, args.sku_col, list_only=args.list_headers
    )
    if args.list_headers:
        print(f"Row {chosen_row} headers:", headers)
        return

    idx = {
        "sku": resolve_col(headers, args.sku_col, "sku", required=True),
        "qty": resolve_col(headers, args.qty_col, "qty", required=True),
        "unit": resolve_col(headers, args.unit_col, "unit", required=False),
        "price": resolve_col(headers, args.price_col, "price", required=True),
        "total": resolve_col(headers, args.total_col, "total", required=False),
    }

    price_header_curr = detect_currency(headers[idx["price"]])
    total_header_curr = detect_currency(headers[idx["total"]]) if idx["total"] is not None else None
    header_curr = price_header_curr or total_header_curr
    if price_header_curr and total_header_curr and price_header_curr != total_header_curr:
        print(f"Warning: price header currency ({price_header_curr}) != total header currency ({total_header_curr}).")

    pdf_blob = extract_pdf_text(args.pdf, args.pdf_backend) if args.pdf else None
    out_wb = openpyxl.Workbook()
    out_ws = out_wb.active
    out_ws.title = "Audit"
    out_ws.append([
        "SourceRow", "RawSKU", "NormSKU", "Qty", "Unit", "Currency",
        "UnitPrice", "StatedTotal", "CalcTotal", "Delta", "Flags",
    ])

    seen_units, base_curr, seen_bare_price, flagged = {}, header_curr, False, 0
    for row_num, row, fmts, was_merged in data_rows:
        if args.max_row and row_num > args.max_row:
            break

        def get(k):
            col = idx[k]
            return row[col] if (col is not None and col < len(row)) else None

        def get_fmt(k):
            col = idx[k]
            return fmts[col] if (col is not None and col < len(fmts)) else None

        raw_sku = get("sku")
        if raw_sku is None or str(raw_sku).strip() == "":
            continue
        raw_sku_str = str(raw_sku).strip()

        qty_raw, price_raw = get("qty"), get("price")
        qty, _ = parse_money(qty_raw)
        price, curr = parse_money(price_raw)
        if curr is None:
            curr = detect_format_currency(get_fmt("price"))
        if qty is None and price is None and FOOTER_RE.match(raw_sku_str):
            print(f"Stopped at row {row_num} (footer: {raw_sku_str!r})")
            break

        sku = norm_code(raw_sku_str)
        stated, stated_curr = parse_money(get("total")) if idx["total"] is not None else (None, None)
        if idx["total"] is not None and stated_curr is None:
            stated_curr = detect_format_currency(get_fmt("total"))
        row_curr = curr or stated_curr or header_curr

        raw_unit = clean_unit_token(get("unit")) if idx["unit"] is not None else ""
        if not raw_unit:
            raw_unit = extract_embedded_unit(qty_raw) or extract_embedded_unit(price_raw)
        unit = UNIT_MAP.get(raw_unit, raw_unit) if raw_unit else ""

        flags = ["MERGED_SKU"] if was_merged else []
        if qty_raw is not None and QTY_RANGE_RE.search(str(qty_raw)):
            flags.append("QTY_RANGE")
        range_fields = [
            k for k in ("price", "qty", "total")
            if idx[k] is not None and has_numeric_range(get(k))
        ]
        if range_fields:
            flags.append(f"RANGE_PRICE({','.join(range_fields)})")
        slash_price = has_multi_price_slash(price_raw)
        if slash_price:
            flags.append("MULTI_PRICE_SLASH")

        if unit:
            if unit not in UNIT_MAP.values():
                flags.append(f"UNKNOWN_UNIT({raw_unit})")
            elif seen_units.setdefault(sku, unit) != unit:
                flags.append(f"UNIT_DRIFT({seen_units[sku]}->{unit})")
        elif idx["unit"] is not None:
            flags.append("MISSING_UNIT")

        row_curr_mismatch = bool(curr and stated_curr and curr != stated_curr)
        if row_curr_mismatch:
            flags.append(f"ROW_CURRENCY_MISMATCH(price={curr},total={stated_curr})")

        if row_curr:
            if base_curr is None:
                if seen_bare_price:
                    flags.append(f"MIXED_IMPLICIT_CURRENCY(bare->{row_curr})")
                base_curr = row_curr
            elif row_curr != base_curr:
                flags.append(f"CURRENCY_DRIFT({base_curr}->{row_curr})")
        elif price is not None:
            seen_bare_price = True

        calc = qty * price if (qty is not None and price is not None) else None
        # Never subtract across conflicting currencies (would emit a misleading Delta=0)
        delta = (stated - calc) if (not range_fields and not slash_price and not row_curr_mismatch and stated is not None and calc is not None) else None
        missing_unranged = (
            (qty is None and "qty" not in range_fields)
            or (price is None and "price" not in range_fields and not slash_price)
            or (idx["total"] is not None and stated is None and "total" not in range_fields)
        )
        if missing_unranged:
            flags.append("MISSING_NUMERIC")
        elif delta is not None and abs(delta) > Decimal("0.02"):
            flags.append(f"MATH_MISMATCH({delta:+.2f})")

        if pdf_blob is not None:
            if not sku_in_pdf(sku, pdf_blob):
                flags.append("SKU_NOT_IN_PDF")
            elif len(sku) <= 3:
                flags.append("SHORT_SKU_VERIFY_PDF")

        if any(f != "MERGED_SKU" for f in flags):
            flagged += 1
        out_ws.append([
            row_num, raw_sku_str, sku, qty, unit, row_curr or "",
            price, stated, calc, delta, "; ".join(flags) if flags else "OK",
        ])

    out_wb.save(args.out)
    print(f"Wrote {args.out} ({out_ws.max_row - 1} rows audited, {flagged} flagged).")


if __name__ == "__main__":
    main()
