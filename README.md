# Isometric BOM Extractor

Batch-extracts the **Bill of Materials** from piping isometric drawings (PDF) and,
optionally, validates every item code against a project **code master**, producing one
combined Excel/CSV ready for material take-off (MTO) work.

Built for EPC piping isometrics (e.g. Tecnimont-style A3 drawings) where the BOM is
rendered as **vector graphics with no text layer**, so normal PDF text extraction
returns nothing and OCR is required.

---

## What it pulls per BOM line

`FILE | SECTION | PT_NO | ITEM_CODE | DESCRIPTION | COMPONENT | DIMENSION | CLASS | QTY | MATCH | FLAG | SIZE_OCR`

- **SHOP / FIELD** section is read from the real table headers.
- Handles multi-line descriptions, fractional sizes (`1.1/2`, `3/4`, `8X6`), numeric and
  letter-prefixed codes (`I132804`, `HTA101`), and text "codes" like `SPRAY NOZZLE`.
- With a code master supplied, `ITEM_CODE / DESCRIPTION / DIMENSION / CLASS` come from the
  catalogue (authoritative); `QTY` and `SIZE_OCR` come from the drawing.

## How accuracy is maximised (fully offline)

1. **OCR** each drawing's BOM region (Tesseract), column by column.
2. **Code master validation** (optional but recommended):
   - exact match → returns the clean catalogue code (fixes OCR's leading `I`→`1`),
   - single-character fuzzy match → fixes digit slips,
   - **reverse lookup by description** when the code can't be matched — searches the master
     descriptions (filtered by component type) to recover the right code,
   - when a code maps to several rows, the **description** picks the correct one and its
     dimension/class come with it.
3. **Completeness check** — flags drawings where the highest PT number exceeds the row count
   (possible missing lines).
4. Everything uncertain is **flagged, not guessed** (see `MATCH` / `FLAG`).

### Review buckets (`MATCH` column)
| value | meaning |
|-------|---------|
| `exact` | code matched the master directly — trust it |
| `fuzzy` | single-digit OCR slip auto-corrected — quick confirm |
| `by-description` | code recovered from the description — confirm |
| `none` | no confident match — your worklist |

`FLAG` mirrors this (`verify-code`, `verify-fuzzy`, `verify-desc`, `check` = qty unreadable).

---

## Install

```bash
pip install -r requirements.txt
```

Plus the **Tesseract OCR engine** (the pip package is only a wrapper):

- Windows: https://github.com/UB-Mannheim/tesseract/wiki  (or `conda install -c conda-forge tesseract`)
- macOS:   `brew install tesseract`
- Linux:   `sudo apt install tesseract-ocr`

If Tesseract can't find its language data, set `BOM_TESSDATA` to the folder containing
`eng.traineddata`.

## Usage

Configure via the constants at the top of `batch_extract_bom.py`, or via environment
variables / argument:

```bash
# simplest: pass the drawings folder
python batch_extract_bom.py "path/to/drawings"

# or with environment variables
BOM_FOLDER="path/to/drawings" \
BOM_MASTER="path/to/code_master.xlsx" \
BOM_OUTPUT="output" \
python batch_extract_bom.py
```

| variable | meaning |
|----------|---------|
| `BOM_FOLDER` | folder of isometric PDFs |
| `BOM_OUTPUT` | output folder (default `output/`) |
| `BOM_MASTER` | code-master `.xlsx`/`.csv` (columns: `ItemCode, Component, Description, Dimension1, Class`) — optional |
| `BOM_TESSERACT` | full path to `tesseract.exe` if not on PATH |
| `BOM_TESSDATA` | folder containing `eng.traineddata` if needed |

Output: `output/BOM_combined.xlsx` and `output/BOM_combined.csv`.

---

## Known limits

OCR on rasterised CAD output is never perfect. The script surfaces rather than hides these:
- Codes sitting **under revision clouds** may be missed (OCR can't read clouded text).
- A pipe-length quantity can occasionally ghost a leading digit on heavily-bordered drawings.
- `PT_NO` is best-effort (tiny digits); rely on `ITEM_CODE + QTY + SECTION`.

The catalogue checks correct most code errors regardless, and the `FLAG` column turns the
rest into a short, targeted review list.

## ⚠️ Data confidentiality

Project drawings, the code master, and extracted outputs are typically **confidential**.
The included `.gitignore` excludes `*.pdf`, `*.xlsx`, `*.csv`, and the `output/` folder by
default — **do not commit project data**. The tool runs entirely offline; nothing is sent
anywhere.

## License

MIT — see [LICENSE](LICENSE).
