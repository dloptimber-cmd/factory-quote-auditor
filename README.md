# Factory Quote Auditor (`audit_factory_quote.py`)

It's a single-file Python 3.10+ CLI utility for auditing Chinese supplier `.xlsx` and `.csv` quotations from WPS or Kingdee. It also checks quoted model codes against a PDF test report before you wire a deposit.

## What it catches

- **Merged SKU cells**: forward-fills single-column vertical merges only. It doesn't touch horizontal banners or footer rows.
- **Currency drift across headers, text, and display formats**: parses `单价(USD)` and `单价(美元)` headers first. It also reads Excel `number_format` symbols like `[$$-409]`, `"¥"`, and `[$€-407]`.
- **Cross-currency rows**: flags `ROW_CURRENCY_MISMATCH` when unit price and subtotal use different currencies, leaving `Delta` blank. It also flags `MIXED_IMPLICIT_CURRENCY` when bare numbers precede an explicit currency.
- **Tax prefixes, ranges, and slash dual prices**: handles `(含13%专票) USD4.20`, `300箱起订`, `500个装`, `pcs.`, and `ctn.`. Cells with ranges (`4.20-4.50`) or slash-separated dual prices (`不含税4.2/含税4.75`) get flagged `RANGE_PRICE` or `MULTI_PRICE_SLASH` with `Delta` left blank.
- **Math mismatches**: flags `qty * unit_price` versus stated subtotal when the gap exceeds `0.02`.
- **PDF model code checks**: normalizes full-width Chinese hyphens (`\uff0d`) and spaces, then checks alphanumeric boundaries so `KX-200` won't match `KX-200A`. It calls `pdftotext` with `encoding="utf-8", errors="replace"` so English Windows won't crash on Chinese text.
- **GB18030 and UTF-8 BOM CSVs**: tries UTF-8 BOM first, then falls back to GB18030.

## Quick start

```bash
python3 -m venv .venv && source .venv/bin/activate
pip install openpyxl pypdf

# Run all 9 unit tests and the built-in synthetic demo fixture
python3 -m unittest test_audit_factory_quote.py -v
python3 audit_factory_quote.py --make-demo
python3 audit_factory_quote.py demo_quote.xlsx --pdf demo_report.pdf --out demo_audit.xlsx

# Inspect headers on an unfamiliar supplier file
python3 audit_factory_quote.py supplier.xlsx --header-row 3 --list-headers
python3 audit_factory_quote.py supplier.xlsx --sheet "Quotation" --header-row 3 --sku-col "产品代码X" --price-col "出厂价"
```

If `pypdf` drops characters on Chinese CID-font PDFs, install Poppler and pass `--pdf-backend pdftotext`. You don't need Poppler if you omit `--pdf`.

## Known limits

- Scanned image PDFs need OCR first.
- Legacy `.xls` files must be re-saved as `.xlsx` or `.csv` first.
- This tool only fits flat quotation tables. Series lab reports (`KX-200` covering `KX-200A/B`), multi-SKU cells (`KX-200/201`), carton-rate formulas, two-row headers, horizontal MOQ columns, and merged price cells need manual work.
- Finding a model code in a PDF doesn't verify lab CNAS scope or Chinese USCC entity matching. For a synthetic example-data EU GPSR discrepancy log and Mandarin factory follow-up template, see [zqdesk.trade/samples/eu-gpsr-discrepancy-log](https://zqdesk.trade/samples/eu-gpsr-discrepancy-log/).

## License

MIT
