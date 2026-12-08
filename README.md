# E-Commerce Product Catalogue & Farmer Extract Reconciliation Engine

Production-grade, config-driven Python automation pipeline that reconciles incoming farmer delivery sheets (`Farmer Extract XL.xls`) against an existing e-commerce product catalogue (`Product Details XL.xls`), updates pricing and inventory in-place with strict cell-level preservation, and produces a styled multi-tab Excel reconciliation & data quality report.

---

## Executive Summary & Key Findings

### Input File Inspection Findings
1. **Binary Format vs. File Extension Mismatch**: Both `Product Details XL.xls` and `Farmer Extract XL.xls` carry `.xls` extensions, but magic-byte inspection (`50 4B 03 04` / `PK\x03\x04`) reveals they are actually **OOXML (`.xlsx`) ZIP archives**. Standard `openpyxl.load_workbook(path)` rejects `.xls` extensions by default; `src/io_handler.py` detects format via magic bytes and loads OOXML streams via `io.BytesIO`, with automatic `xlrd` fallback for true legacy BIFF `.xls` files.
2. **Catalogue Structure (`Product Details XL.xls`)**:
   - Sheet `Products` (`818 × 14`): **814 non-blank data rows** + **3 trailing blank rows** (rows 816–818).
   - **374 inactive SKUs** under `Category = "Not Used"` (e.g., `Baby Spinach (Tue-Fri)`), leaving **440 active SKUs**.
   - **Mixed `product_id` formats**: base64 strings (`'MQ=='`), integers (`5`, `15`, `111`), and hex-like strings (`'0x4r'`).
   - **Multilingual / Devanagari pack labels**: e.g., `ढाई सौ ग्राम`, `आधा किलो`, `एक किलो`, `एक`, `950 - 1050 gm`.
   - **Non-standard unit strings**: row 795 uses `quantity=250, unit='250gm'`; 84 rows have `NULL` `child_product_name`.
3. **Farmer Extract Formulas (`Farmer Extract XL.xls`)**:
   - Sheet `Product Orders` (9 data rows) uses Excel formulas (`=D2/G2` .. `=D10/G10`) in `Count of Pack`. The reader checks cached values and falls back to computing `Delivered Qnty / Pack Size` if cached results are absent.

---

## Design Decision: Stock Update Mode (`--stock-mode`)

- **Default (`--stock-mode pack_count`)**: Adds `Count of Pack` (`Delivered Qnty / Pack Size`) to existing `stock`.
  - **Why**: Catalogue SKUs represent individual sellable packs priced per pack. For example, `Yellow Capsicum` in `Farmer Extract XL.xls` has `Delivered Qnty = 2 kg`, `Pack Size = 0.25 kg` (`250 gm`), `Count of Pack = 8`, and `Sale Price = 55`. The matching SKU (`pid='0x4r'`, Row 517) is a `250 gm` pack previously priced at `69` with `stock = 0`. Adding `Count of Pack` (`+8`) sets stock to `8` packs, matching the per-pack pricing unit.
- **Alternative (`--stock-mode delivered_qty`)**: Exposed as a CLI flag for workflows where inventory is tracked in bulk weight/units rather than sellable packs.

---

## Reconciliation Results (Latest Run)

| Status | Count | Details |
| --- | ---: | --- |
| **Matched & Updated** | **4** | `Palak` → Row 89 (`pid=5`), `Yellow Capsicum` → Row 517 (`pid='0x4r'`), `Raw Banana` → Row 527 (`pid=15`), `Papaya` → Row 522 (`pid=111`) |
| **Ambiguous (Flagged, No Overwrite)** | **1** | `Rose Apple` (`250 gm`): matched `Rose Apple/Panneer - Natural` (`500 gm` Row 68, `1 kg` Row 69), but no active `250 gm` SKU exists |
| **Unmatched (Onboarding Queue)** | **4** | `Cauliflower, 1 pc`, `Lettuce Green`, `Mint Leaves`, `Beetroot Ooty` (safely blocked from matching `Kanji Traditional Drink (Beetroot)`) |
| **Integrity Verification** | **PASS** | **11,452 cells checked** (`818 × 14`); **12 authorized edits** (`4 rows × 3 cols`); **0 unauthorized mutations** |

---

## Architecture

```text
.
├── main.py                      # CLI entrypoint (argparse + structured logging)
├── config/
│   └── domain_rules.json        # Externalized synonyms, noise phrases, modifiers, Hindi units, category map, thresholds
├── src/
│   ├── __init__.py
│   ├── io_handler.py            # Magic-byte Excel reader/writer, formula fallback, in-place updater
│   ├── normalizer.py            # Text cleaning, alias splitting, Hindi/English unit & weight-range parser
│   ├── matcher.py               # Multi-stage scoring, modifier guardrails, pack disambiguation
│   ├── auditor.py               # Data quality checks & cell-by-cell integrity verifier
│   └── reporter.py              # Styled 5-tab Excel reconciliation report generator
├── tests/
│   └── test_pipeline.py         # Automated pytest suite (unit, edge cases, E2E integrity)
├── output/
│   ├── Updated_Product_Details.xlsx
│   └── Reconciliation_Report.xlsx
├── requirements.txt
└── README.md
```

### Multi-Stage Matching Pipeline (Zero Hardcoding)
1. **Active & Category Filtering**: Excludes `Not Used` / inactive SKUs and enforces category compatibility from `config/domain_rules.json` (e.g., preventing `Vegetables` from matching `Ready to Eat / Drinks`).
2. **Text Normalization & Alias Splitting**: Splits `/` aliases, strips inline pack suffixes (`, 1 pc`) and non-discriminating noise (`Natural`, `Organic`, `(For Curry)`, `Weekly`, `Tue-Fri`), and canonicalizes multilingual produce synonyms (`palak`/`spinach`, `pudina`/`mint`, `gobhi`/`cauliflower`, `chukandar`/`beetroot`).
3. **Modifier-Conflict Guardrails**: Rejects conflicting colors (`Yellow` vs `Red`), varieties (`Malbar` vs `Palak`, `Rose` vs `Water`), plant parts (`Flower`, `Stem`, `Seed`), and processed forms (`Drink`, `Kanji`, `Pickle`, `Powder`, `Soap`).
4. **Word-Order & Spelling Robustness**: Combines token Jaccard, sorted-token `SequenceMatcher` ratio, and fuzzy token matching.
5. **Pack-Size & Weight-Range Reconciliation**: Normalizes `kg`/`gm`, `ltr`/`ml`, `Piece`/`Bundle`, non-standard units (`250gm`), Hindi pack names, and embedded weight ranges (`950 - 1050 gm` ≈ `1 kg`). Flags missing-variant or tied matches as `AMBIGUOUS` without overwriting.

---

## Setup & Usage

```bash
pip install -r requirements.txt
```

### Run Reconciliation (Default `pack_count` mode)
```bash
python main.py
```

### CLI Options
```bash
python main.py \
  --product-file "Product Details XL.xls" \
  --farmer-file "Farmer Extract XL.xls" \
  --output-product "output/Updated_Product_Details.xlsx" \
  --output-report "output/Reconciliation_Report.xlsx" \
  --config "config/domain_rules.json" \
  --stock-mode pack_count \
  --verbose
```

Available flags:
- `--stock-mode {pack_count,delivered_qty}`: Inventory increment strategy (default: `pack_count`).
- `--dry-run`: Run matching, audit, and report generation without writing `Updated_Product_Details.xlsx`.
- `-v, --verbose`: Enable debug-level logging.

### Run Automated Tests
```bash
python -m pytest -v
```
