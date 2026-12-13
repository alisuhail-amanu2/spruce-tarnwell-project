# Heat pump catalogue builder

Turns a manufacturer's files into the Spruce heat pump data template. Built for Tarnwell, reusable for the next brand by copying one config file.

## Folder layout

```
input/                         manufacturer's pack, untouched
  <brand>_product_specs.csv
  mcs_certificate_export.csv
  <brand>_documents/*.pdf
  Spruce_heat_pump_data_template.xlsx
extracted/                     one JSON per PDF (the only AI step), checked + signed off
tool/
  config/<brand>.yaml          column names, paths, source priority
  check_extraction.py          verifies extractions against the PDF text (no AI)
  build_catalogue.py           builds the template (no AI)
  tests/test_build.py          rule tests on synthetic fixtures
output/                        filled template, run_report.md, provenance.csv
```

## Weekly use

1. **Extract** (AI allowed): for each PDF, have an AI fill an `extracted/<pdf name>.json` in the same shape as `TW-DS-FELL-0810-UK_0325.json`: per unit, each value with its `page` and the exact `evidence` text. Capacity tables go in as full grids, as printed (`layout: flow_rows` or `outdoor_rows`), with `includes_defrost` and the sentence that says so. Values in other units keep their unit (`"unit": "m3/h"`), and the builder converts them. Values read from a drawing or scan get `"from_image": true`. Superseded revisions can be extracted too: the builder uses only the highest `revision` per `doc_code`. Never extract SCOPs.
2. **Check** (no AI):
   `python check_extraction.py ../extracted/*.json ../input/<brand>_documents --report ../output/extraction_check.csv`
   Each value comes back VERIFIED (in the PDF's text), OCR-VERIFIED (a scanned page, confirmed by Tesseract OCR), CONFIRM (reworded: glance at it), NEEDS HUMAN (read from a drawing or a scan that OCR can't confirm: look at the page, then add `"confirmed_by_eye": "..."` to the field) or NOT FOUND (an extraction error until proven otherwise; the script exits 1). When the file is clean, put your name in `checked_by`.
3. **Build** (no AI):
   `python build_catalogue.py config/<brand>.yaml --out ../output`
4. **Read `output/run_report.md`.** It lists the entries written, the ones held back and why, every disagreement between sources, and warnings. `provenance.csv` gives the source of every value written.

Requirements: Python 3.10+, `openpyxl`, `pyyaml`; the checker also needs `pdftotext`/`pdftoppm` (poppler), `tesseract` and Pillow; `pytest` for the tests.

## How the rules are enforced

| Rule | Where |
|---|---|
| 1 SCOPs only from MCS, exactly | Read as text from the MCS export and written with the same decimals. Any extraction containing a SCOP is rejected. After saving, the output is re-opened and every SCOP is compared with MCS. |
| 2 No MCS, no entry | MCS model strings are split on `+`, `/`, `with`, `&`, `,` and matched on a normalised model number (case, spaces and hyphens ignored). Rows with name and model swapped are matched and flagged. A missing SCOP, or one failing `scop_pattern`/`scop_range` (e.g. `34`), holds the product back. It is never corrected. |
| 3 20 capacity rows + defrost | Only exact table points are used, with no interpolation. If a point or the defrost statement is missing, the product is held back. |
| 4 Split pairings | MCS model numbers like `ODU + IDU` become one entry per pairing, with both models in the cell. Physical data comes from the outdoor unit. |
| 5 Names | `brand range capacity` (e.g. `Tarnwell Fell 8kW`). A suffix is added only on a clash (the indoor model for splits), and the report flags it. Names are checked across all three tabs. |
| 6 Don't guess | Unknown units, unparseable values and missing data are left blank and reported. |

Fields are merged per model across all current documents, newest issue first; disagreements between documents are reported. Duplicate specs rows that disagree leave that field blank. When the specs CSV and a PDF disagree, `source_priority` in the config decides which wins (default: latest PDF revision). Every disagreement still goes into the report. For superseded document revisions, only the newest is used.

## New manufacturer

Copy `config/tarnwell.yaml`, change `brand`, `mcs_manufacturer_contains`, the paths and the `specs_columns` names. Run the tests with `python -m pytest -q tests`.
