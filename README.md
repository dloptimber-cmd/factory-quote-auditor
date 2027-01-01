# Factory Quote Auditor (`audit_factory_quote.py`)

It's a single-file Python 3.10+ CLI utility for auditing Chinese supplier `.xlsx` and `.csv` quotations from WPS or Kingdee. It also checks quoted model codes against a PDF test report before you wire a deposit.

Don't want to install Python? Use the free [browser version](https://zqdesk.trade/tools/factory-quote-auditor/). Paste a table from CSV or Excel for a quick check. Everything runs locally in your browser, and no files are uploaded.

## What it catches

- **Merged SKU cells**: forward-fills single-column vertical merges only. It doesn't touch horizontal banners or footer rows.
- **Currency drift across headers, text, and display formats**: parses `单价(USD)` and `单价(美元)` headers first. It also reads Excel `number_format` symbols like `[$$-409]`, `"¥"`, and `[$€-407]`.
- **Cross-currency rows**: flags `ROW_CURRENCY_MISMATCH` when unit price and subtotal use different currencies, leaving `Delta` blank. It also flags `MIXED_IMPLICIT_CURRENCY` when bare numbers precede an explicit currency.
- **Tax prefixes, ranges, and slash dual prices**: handles `(含13%专票) USD4.20`, `300箱起订`, `500个装`, `pcs.`, and `ctn.`. Cells with ranges (`4.20-4.50`) or slash-separated dual prices (`不含税4.2/含税4.75`) get flagged `RANGE_PRICE` or `MULTI_PRICE_SLASH` with `Delta` left blank.
- **Math mismatches**: flags `qty * unit_price` versus stated subtotal when the gap exceeds `0.02`.
- **PDF model code checks**: normalizes full-width Chinese hyphens (`\uff0d`) and spaces, then checks alphanumeric boundaries so `KX-200` won't match `KX-200A`. It calls `pdftotext` with `encoding="utf-8", errors="replace"` so English Windows won't crash on Chinese text.
- **GB18030 and UTF-8 BOM CSVs**: tries UTF-8 BOM first, then falls back to GB18030.

## Standalone utilities added in v1.1.0 (stdlib only)

Two zero-dependency Python 3.10+ scripts ship alongside `audit_factory_quote.py` for common pre-shipment CSV headaches:

- **`clean_gb18030_csv.py`**: decodes Kingdee, Yonyou, or local ERP exports strictly as `utf-8-sig` first, then `gb18030`, strips `\ufeff` and `\u200b`, normalizes full-width spaces (`\u3000`), supports `--delimiter`, writes a `utf-8-sig` file that Windows and macOS Excel open cleanly on double-click, and returns exit code `2` on ragged rows.
- **`check_amazon_bom.py`**: pre-checks Amazon.de or EU supplier packing-list and BOM CSVs for 10 issue codes (`missing_model_code`, `missing_country_of_origin`, `missing_weight_unit`, `invalid_hs_code`, `invalid_number`, `total_mismatch`, `weight_inversion`, `mixed_qty_units`, `mixed_weight_units`, and `ragged_row`), outputs JSON, and returns exit code `3` when issues exist.

## Quick start

To use just the quote auditor script, download the single file:

```bash
curl -O https://raw.githubusercontent.com/dloptimber-cmd/factory-quote-auditor/main/audit_factory_quote.py
```

If you've already cloned the whole repository, skip that download. The unit tests below need the test files from the repository.

```bash
python3 -m venv .venv && source .venv/bin/activate
pip install openpyxl pypdf

# Run all unit tests (quote auditor + v1.1.0 stdlib utilities)
python3 -m unittest discover -s . -p "test_*.py" -v

# Run the built-in synthetic demo fixture
python3 audit_factory_quote.py --make-demo
python3 audit_factory_quote.py demo_quote.xlsx --pdf demo_report.pdf --out demo_audit.xlsx

# Inspect headers on an unfamiliar supplier file
python3 audit_factory_quote.py supplier.xlsx --header-row 3 --list-headers
python3 audit_factory_quote.py supplier.xlsx --sheet "Quotation" --header-row 3 --sku-col "产品代码X" --price-col "出厂价"

# Standalone v1.1.0 stdlib tools (no pip install needed)
python3 clean_gb18030_csv.py kingdee_export.csv clean_excel.csv
python3 check_amazon_bom.py packing_list.csv
```

If `pypdf` drops characters on Chinese CID-font PDFs, install Poppler and pass `--pdf-backend pdftotext`. You don't need Poppler if you omit `--pdf`.

If Windows can't find `pdftotext`, run `winget install oschwartz10612.Poppler` and restart your terminal, or add Poppler's `Library\bin` folder to PATH.

## Known limits

- Scanned image PDFs need OCR first.
- Legacy `.xls` files must be re-saved as `.xlsx` or `.csv` first.
- `audit_factory_quote.py` only fits flat quotation tables. Series lab reports (`KX-200` covering `KX-200A/B`), multi-SKU cells (`KX-200/201`), carton-rate formulas, two-row headers, horizontal MOQ columns, and merged price cells need manual work.
- `clean_gb18030_csv.py` is built for Chinese supplier exports, not universal encoding detection. Keep European Latin-1 or Windows-1252 CSVs separate.
- Finding a model code in a PDF doesn't verify lab CNAS scope or Chinese USCC entity matching. For a synthetic example-data EU GPSR discrepancy log and Mandarin factory follow-up template, see [zqdesk.trade/samples/eu-gpsr-discrepancy-log](https://zqdesk.trade/samples/eu-gpsr-discrepancy-log/).

## Need a manual bilingual check?

If you'd rather not maintain scripts, ZQDesk offers two optional paid checks for Chinese/English supplier documents. The CLI and browser tools remain free to use.

- **[$79 48h 1-SKU Pre-Audit](https://zqdesk.trade/tools/factory-quote-auditor/#deep-audit)**: a single-SKU check with a written discrepancy log delivered within 48 hours.
- **[$599 10-SKU Pre-Check on Contra](https://contra.com/s/YAUXveUl-10-sku-china-supplier-quote-and-key-page-pdf-pre-check)**: for up to 10 SKUs and 300 rows total across all SKUs. It covers quotes, packing lists or BOMs, and key pages of PDF test reports, delivered within 7 business days.

These services cover document and data cross-checking only. They aren't legal or customs advice.

## License

MIT
