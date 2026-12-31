import argparse
import csv
import io
import sys
from pathlib import Path

REMOVE_CHARS = ("\ufeff", "\u200b")


def decode_supplier_bytes(raw: bytes) -> tuple[str, str]:
    # Try utf-8-sig first so valid UTF-8 isn't misread by gb18030.
    # Use gb18030 over gbk: it is a superset covering rare CJK chars.
    # Rare short non-Chinese text can be valid in both utf-8-sig and gb18030; utf-8-sig wins silently.
    for enc in ("utf-8-sig", "gb18030"):
        try:
            return raw.decode(enc), enc
        except UnicodeDecodeError:
            continue
    raise ValueError("Could not decode file as utf-8-sig or gb18030.")


def clean_cell(value: str) -> str:
    for ch in REMOVE_CHARS:
        value = value.replace(ch, "")
    return value.replace("\u3000", " ").strip()


def clean_csv(src: Path, dst: Path, delimiter: str = ",") -> tuple[str, int, list[tuple[int, int, int]]]:
    text, enc = decode_supplier_bytes(src.read_bytes())
    rows = [r for r in csv.reader(io.StringIO(text, newline=""), delimiter=delimiter) if r]
    if not rows:
        raise ValueError("CSV file is empty.")

    cleaned = [[clean_cell(c) for c in row] for row in rows]
    expected = len(cleaned[0])
    ragged = [
        (idx, len(row), expected)
        for idx, row in enumerate(cleaned[1:], start=2)
        if len(row) != expected
    ]

    with dst.open("w", encoding="utf-8-sig", newline="") as f:
        csv.writer(f).writerows(cleaned)
    return enc, len(cleaned), ragged


def main() -> int:
    parser = argparse.ArgumentParser(description="Clean Chinese supplier CSVs for Excel.")
    parser.add_argument("src", type=Path, help="Input CSV path")
    parser.add_argument("dst", type=Path, help="Output utf-8-sig CSV path")
    parser.add_argument("--delimiter", default=",", help="Input delimiter (default: comma)")
    args = parser.parse_args()

    try:
        enc, count, ragged = clean_csv(args.src, args.dst, delimiter=args.delimiter)
    except ValueError as err:
        print(f"ERROR: {err}", file=sys.stderr)
        return 1

    print(f"Decoded as {enc}; wrote {count} rows to {args.dst}")
    for row_num, actual, expected in ragged:
        print(f"RAGGED ROW {row_num}: found {actual} cols, expected {expected}", file=sys.stderr)
    return 2 if ragged else 0


if __name__ == "__main__":
    raise SystemExit(main())
