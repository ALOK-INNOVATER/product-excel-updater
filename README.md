# Automated Product Catalogue Excel Updater

An automated, reusable Python CLI tool that updates a master **Product Details** Excel catalogue using pricing and delivery data from a **Farmer Extract** Excel workbook—with intelligent bilingual/fuzzy product matching, pack-size variant disambiguation, ambiguity flagging, unmatched product reporting, and strict preservation of all unrelated fields.

---

## 1. Deliverables & Project Structure

```
product-excel-updater/
├── main.py                              # Reusable CLI entry point
├── vercel.json                          # Vercel Python serverless deployment config
├── requirements.txt                     # Python dependencies (openpyxl, jellyfish, flask)
├── README.md                            # Approach, architecture, and execution guide
├── api/
│   └── index.py                         # Flask web app & Vercel serverless WSGI handler
├── templates/
│   └── index.html                       # Browser upload, reconciliation & download UI
├── input/
│   ├── Product Details XL.xls           # Source catalogue (818 rows, 814 valid products)
│   └── Farmer Extract XL.xls            # Source farmer deliveries (9 items)
├── output/
│   ├── Updated_Product_Details.xlsx     # Updated catalogue (only price, mrp_price, stock modified)
│   ├── Reconciliation_Report.xlsx       # 5-sheet audit & manual review workbook
│   └── reconciliation_audit.json        # Machine-readable JSON audit log
├── src/
│   ├── config.py                        # Column mappings, thresholds, synonyms, Hindi pack terms
│   ├── io_utils.py                      # Resilient Excel loading, formula fallback, data validation
│   ├── normalizer.py                    # Text cleaning, Devanagari stripping, alias & unit parsing
│   ├── matcher.py                       # Hybrid fuzzy/token/category/variant matching engine
│   └── updater.py                       # Update orchestrator & Excel/JSON report generator
└── tests/
    ├── test_normalizer.py
    ├── test_matcher.py
    ├── test_updater_e2e.py
    └── test_web_app.py
```

---

## 2. Approach & Intelligent Matching Logic

### A. Text & Alias Normalization (`src/normalizer.py`)
Product names across the two workbooks differ in noise descriptors, bilingual labels, spelling, word order, and embedded units:
1. **Devanagari & Noise Removal**: Strips Devanagari script (`[\u0900-\u097F]+`), refund/delivery notes (e.g., `(For Curry)`, `(Tue-Fri)`), pack suffixes (e.g., `, 1 pc`), and catalog tags (`Natural`, `Organic`, `DISCOUNTED`, `Naturally Grown`).
2. **Alias Splitting**: Splits slash-separated bilingual names (e.g., `Palak / Spinach - Natural` -> `['palak spinach', 'palak', 'spinach']`; `Rose Apple/Panneer - Natural` -> `['rose apple', 'panneer']`).
3. **Synonym Expansion**: Maps common English/Hindi/regional equivalents and known spelling variants (e.g., `palak <-> spinach`, `malbar <-> malabar`, `lauki <-> bottle gourd`, `chikoo <-> sapota`, `gobhi <-> cauliflower`).

### B. Hybrid Fuzzy & Word-Order-Invariant Scoring (`src/matcher.py`)
1. **Bipartite Token Matching**: Splits query and candidate phrases into core tokens (dropping non-identifying stopwords like `fresh`, `desi`, `leaves`) and computes optimal 1-to-1 token pairing using `SequenceMatcher` + Damerau-Levenshtein (`jellyfish`) + length-gated Jaro-Winkler. This handles reversed word order (`Capsicum Yellow` vs `Yellow Capsicum`) and typos (`Malbar` vs `Malabar`).
2. **Symmetric Coverage & Anti-False-Positive Guard**: Requires balanced coverage of both query and candidate tokens and penalizes missing core query tokens (e.g., prevents `Lettuce Green` from matching `Green Grapes`).
3. **Category Compatibility**: Treats fresh-produce subcategories (`Vegetables`, `Leafy Vegetables`, `Salads`, `Fruits`) as mutually compatible, strongly penalizes non-produce categories (`Drinks`, `Groceries`, `Personal Care`, `Pickles`) so `Beetroot Ooty` never falsely matches `Kanji Traditional Drink (Beetroot)`, and protects `Not Used` catalog entries from unintended auto-updates.

### C. Pack-Size & Variant Disambiguation (`src/normalizer.py`, `src/matcher.py`)
Many catalog products have multiple pack-size rows under one `parent_product_name`:
- **Unit Normalization**: Converts `kg <-> gm`, `ltr <-> ml`, combined unit strings (`250gm`), and Hindi pack labels (`ढाई सौ ग्राम` -> `250 gm`, `आधा किलो` -> `500 gm`, `एक किलो` -> `1000 gm`).
- **Range & Piece Matching**: Recognizes approximate weight ranges in `child_product_name` (e.g., `Papaya` with `1 Piece` and `950 - 1050 gm` matches `1 kg` / `Pack Size = 1`).
- **Variant Selection vs. Ambiguity Flagging**:
  - `Yellow Capsicum` (`Pack Size = 0.25 kg = 250 gm`) uniquely selects Row 517 (`250 gm`) rather than Row 518 (`500 gm`).
  - `Rose Apple` (`Pack Size = 0.25 kg = 250 gm`, `Sale Price = 45`, `MRP = 50`) matches `Rose Apple/Panneer - Natural`, which only has `500 gm` (₹145/₹150) and `1 kg` (₹279/₹300). Updating either variant with a 250 gm price would corrupt pricing, so it is **flagged for manual review** without modifying the catalogue.

### D. Stock Update & Data Inconsistencies Handled (`src/io_utils.py`, `src/updater.py`)
- **Stock Calculation (`--stock-mode pack` default)**: Catalogue `stock` tracks integer retail packs. When `Delivered Qnty = 2 kg` and `Pack Size = 0.25 kg`, `Count of Pack = 8` packs are added (`=D/G`). For `Pack Size = 1`, `Count of Pack == Delivered Qnty`. Pass `--stock-mode delivered` if raw `Delivered Qnty` is ever desired.
- **Misnamed `.xls` Files**: Detects OOXML ZIP headers (`PK\x03\x04`) and loads them cleanly even when saved with a `.xls` extension.
- **Uncached Formulas & Formatting**: Automatically computes `Delivered Qnty / Pack Size` if `Count of Pack` formula cells (`=D2/G2`) lack cached values, coerces currency strings (`"₹55"`), skips blank rows (rows 816–818), logs duplicate `product_id`s, and accumulates stock if the same product appears multiple times in a Farmer Extract.
- **Strict Field Preservation**: Modifies **only** `price`, `mrp_price`, and `stock` cells on matched rows in `Updated_Product_Details.xlsx`; all other 11 columns, headers, rows, and cell formats remain untouched.

---

## 3. Results on Provided Dataset

| Farmer Product | Category | Outcome | Catalog Match / Details | Price | MRP | Stock Change |
| :--- | :--- | :--- | :--- | :--- | :--- | :--- |
| **Palak** | Leafy Vegetables | **Updated** | Row 89: `Palak / Spinach - Natural` (`1 Bundle`) | `29 -> 29` | `30 -> 30` | `990 + 45 = 1035` |
| **Yellow Capsicum** | Vegetables | **Updated** | Row 517: `Yellow Capsicum - Natural` (`250 gm`) | `69 -> 55` | `70 -> 55` | `0 + 8 = 8` *(8 packs of 0.25 kg)* |
| **Raw Banana** | Vegetables | **Updated** | Row 527: `Raw Banana (For Curry) - Natural` (`1 Piece`) | `25 -> 21` | `25 -> 25` | `1 + 4 = 5` |
| **Papaya** | Fruits | **Updated** | Row 522: `Papaya` (`1 Piece`, `950 - 1050 gm`) | `55 -> 55` | `55 -> 55` | `3 + 5 = 8` |
| **Rose Apple** | Fruits | **Manual Review** | `Rose Apple/Panneer - Natural` has `500 gm` & `1 kg` only; farmer `Pack Size = 0.25 kg` | — | — | Untouched |
| **Cauliflower, 1 pc** | Vegetables | **Unmatched** | Additional product not in catalogue | — | — | — |
| **Lettuce Green** | Salads | **Unmatched** | Additional product not in catalogue | — | — | — |
| **Mint Leaves** | Leafy Vegetables | **Unmatched** | Additional product not in catalogue | — | — | — |
| **Beetroot Ooty** | Vegetables | **Unmatched** | Additional product not in catalogue *(Drink rejected)* | — | — | — |

---

## 4. Tools Used

- **Python 3.12**
- **`openpyxl`** — reading/writing Excel workbooks while preserving original formatting, formulas, and non-target columns.
- **`jellyfish`** — Damerau-Levenshtein and Jaro-Winkler string similarity metrics.
- **`unittest`** — automated unit and end-to-end verification suite.

---

## 5. Execution Steps

1. **Install dependencies** (if not already present):
   ```bash
   pip install -r requirements.txt
   ```
2. **Run with default input/output paths**:
   ```bash
   python main.py
   ```
3. **Run with custom files or options**:
   ```bash
   python main.py \
     --product-file "path/to/Product Details.xlsx" \
     --farmer-file "path/to/Farmer Extract.xlsx" \
     --output-product "output/Updated_Product_Details.xlsx" \
     --output-report "output/Reconciliation_Report.xlsx" \
     --stock-mode pack
   ```
   Useful flags:
   - `--dry-run`: Preview matches and generate reconciliation reports without saving `Updated_Product_Details.xlsx`.
   - `--auto-threshold 0.86` / `--review-threshold 0.62`: Tune match strictness.
   - `--allow-not-used`: Allow auto-updating rows categorized as `Not Used`.
4. **Run the web app locally**:
   ```bash
   python api/index.py
   # Open http://127.0.0.1:5000 in your browser
   ```
5. **Deploy to Vercel**:
   ```bash
   vercel login
   vercel --prod
   ```
6. **Run the automated test suite**:
   ```bash
   python -m unittest discover -s tests -v
   ```
