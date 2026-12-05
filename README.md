# Farmer Extract → Product Catalogue sync

## What it does
Reads the Farmer Extract and updates the Product catalogue:

| Field | Rule |
|---|---|
| Sale Price (`price`) | overwritten |
| MRP (`mrp_price`) | overwritten |
| Stock (`stock`) | existing stock **+** delivered stock |

Every other cell, style, filter and column width of the catalogue is left untouched
(the script edits only those three cells on matched rows). Rows it is not sure about are
never written; they go to a report for a human.

## Run (PowerShell)
```powershell
python -m pip install -r requirements.txt
python farmer_sync.py --product "Product Details XL.xls" --farmer "Farmer Extract XL.xls" --out-dir output -v
```

## Input files (not included in this repo)

The Excel files are excluded via `.gitignore` because they contain business pricing and stock data.
Supply your own two files:

| File | Expected content |
|---|---|
| Product catalogue | One row per pack variant. Needs columns for parent product name, price, MRP and stock (default names: `parent_product_name`, `child_product_name`, `price`, `mrp_price`, `stock`, `quantity`, `unit`). |
| Farmer extract | One row per product. Needs product name, delivered quantity, unit, pack size, sale price and MRP (default headers: `Product name`, `Delivered Qnty`, `Unit`, `Pack Size`, `Count of Pack`, `Sale Price`, `MRP`). |

Both can be `.xlsx` or `.xls`. Column names are matched flexibly, and the accepted aliases can be
edited in `config.json` if your headers differ.

Always pass the **original** product file as input, never a previously generated `_Updated.xlsx`,
or the same delivery will be added to stock twice.

Outputs in `output/`:
* `<product>_Updated.xlsx` – the updated catalogue (same layout as the input)
* `Match_Report.xlsx` – sheets: **Summary, Updated** (old → new for every change), **Manual Review**, **Unmatched**, **Warnings**

Options: `--stock-mode packs|delivered`, `--config my_config.json`, `--force`.
Next delivery = run the same command with the new files. No code change needed.

## Approach
1. **Load** – file type is detected from content, not extension (both inputs are `.xlsx` saved as `.xls`;
   genuine legacy `.xls` is auto-converted via LibreOffice). Header row and columns are found by
   alias + fuzzy header matching (`config.json`), so renamed/re-ordered columns still work.
2. **Product matching (two stages)**
   * *Stage 1 – which product?* Names are normalised (case, punctuation, plurals, stop-words such as
     "Natural/Fresh", brackets down-weighted) and canonicalised through a synonym list
     (palak = spinach, gobi = cauliflower …). Score = 60 % coverage of the farmer name (typo-tolerant,
     word-order independent) + 25 % precision (penalises extra words, so *Palak* prefers
     "Palak / Spinach" over "Malbar Spinach" or "Baby Spinach") + 15 % sequence similarity.
     A category check stops produce matching non-produce (a *Beetroot* vegetable is not a *Beetroot Kanji drink*).
   * *Stage 2 – which pack variant?* The catalogue lists one row per pack (250 g / 500 g / 1 kg).
     Farmer `Pack Size × Unit` is converted to grams/ml/count and compared with each variant's
     quantity and with ranges in its name (e.g. "950 - 1050 gm").
3. **Decision**
   * score ≥ 0.85, clear margin over runner-up, exactly one variant fits → **update**
   * 0.55 – 0.85, top-two too close, or variant not found / several fit → **Manual Review** (top candidates listed)
   * < 0.55 → **Unmatched** (additional product; closest catalogue products shown for reference)
4. **Data-quality handling** – blank/text prices (`₹55`, `NA`), missing delivered qty (stock unchanged),
   negative values, sale price > MRP, Count-of-Pack ≠ Delivered/Pack Size, duplicate farmer rows hitting the
   same product (stock summed, warning raised), non-numeric catalogue stock, blank rows, per-row exception
   isolation. All are listed on the *Warnings* sheet.
5. **Safety** – a hash-based guard refuses to apply the same extract to a file that is already its own
   output (prevents double-adding stock); `--force` overrides.

## Important decision: stock quantity
Catalogue stock is counted **per pack**, while *Delivered Qnty* is in the farmer's unit.
e.g. Yellow Capsicum: 2 kg delivered = 8 packs of 250 g. The default `stock_mode: "packs"` therefore adds
*Count of Pack* (= Delivered ÷ Pack Size). For items sold per piece/bundle the two numbers are identical.
To add the raw *Delivered Qnty* instead: `--stock-mode delivered` (or set it in `config.json`).

## Tuning
`config.json`: thresholds, synonyms, stop-words, column aliases, produce categories, stock mode.
Add a synonym line when a new local name appears in the Unmatched sheet.

## Limitations
Matching is lexical + rules (no ML/LLM), so a farmer name with no shared word and no synonym
(e.g. a new regional name) lands in *Unmatched* rather than being guessed — by design.
