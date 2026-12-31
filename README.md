# Factory Quote Auditor (`audit_factory_quote.py`)

A single-file Python 3.10+ CLI utility for auditing Chinese supplier `.xlsx` / `.csv` quotations (WPS / Kingdee exports) and checking model codes against a PDF test report before wiring a deposit.

## What it catches

- **Merged SKU cells**: forward-fills single-column vertical merges only; leaves horizontal banners and footer rows intact.
- **Header, cell-text, and `number_format` currency drift**: parses `单价(USD)` / `单价(美元)` headers first, reads Excel `cell.number_format` currency symbols (`[$$-409]`, `"¥"`, `[$€-407]`), catches `USD` vs `RMB` on individual lines, flags `ROW_CURRENCY_MISMATCH` (leaving `Delta` blank instead of subtracting across currencies), and flags `MIXED_IMPLICIT_CURRENCY` when bare floats precede an explicit currency.
- **Tax-prefix and embedded unit strings**: handles `(含13%专票) USD4.20`, `300箱起订`, `500个装`, `pcs.`, and `ctn.`.
- **Math mismatches**: flags `qty * unit_price` vs stated subtotal beyond `0.02`.
- **Model code normalization against PDF reports**: normalizes full-width Chinese hyphens (`\uff0d`) and spaces, checks alphanumeric boundaries so `KX-200` will not match `KX-200A`, and calls `pdftotext` with `encoding="utf-8", errors="replace"` for Windows safety.
- **GB18030 and UTF-8 BOM CSVs**: automatic fallback.

## Quick start

```bash
python3 -m venv .venv && source .venv/bin/activate
pip install openpyxl pypdf

# Run regression tests and built-in synthetic demo fixture
python3 -m unittest test_audit_factory_quote.py -v
python3 audit_factory_quote.py --make-demo
python3 audit_factory_quote.py demo_quote.xlsx --pdf demo_report.pdf --out demo_audit.xlsx

# Inspect headers on an unfamiliar supplier file
python3 audit_factory_quote.py supplier.xlsx --header-row 3 --list-headers
python3 audit_factory_quote.py supplier.xlsx --sheet "Quotation" --header-row 3 --sku-col "产品代码X" --price-col "出厂价"
```

If `pypdf` drops characters on Chinese CID-font PDFs, install Poppler (`apt install poppler-utils` / `brew install poppler` / Windows Poppler release) and pass `--pdf-backend pdftotext`.

## Known limits

- Scanned image PDFs need OCR first.
- Legacy `.xls` files must be re-saved as `.xlsx` or `.csv` first.
- Series/family lab reports (`KX-200` covering `KX-200A/B`), multi-SKU cells (`KX-200/201`), two-row headers, horizontal MOQ price columns, and merged price cells need manual handling.
- Finding a model code string inside a PDF does not verify lab CNAS scope or Chinese USCC entity matching. For a redacted EU GPSR discrepancy log and Mandarin factory follow-up example, see [zqdesk.trade/samples/eu-gpsr-discrepancy-log](https://zqdesk.trade/samples/eu-gpsr-discrepancy-log/).

## License

MIT
