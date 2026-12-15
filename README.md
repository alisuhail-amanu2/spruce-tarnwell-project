# Spruce heat pump catalogue builder

Turns a heat pump manufacturer's files into the filled-in Spruce heat pump data template. Built for Tarnwell, and set up so the next manufacturer only needs its settings changed.

Running it for Tarnwell produces 13 catalogue entries and 260 capacity rows in `output/Tarnwell_heat_pump_data.xlsx`.

## Layout

```
.
├── input/                 task files: specs CSV, MCS export, manufacturer PDFs, blank template
├── output/
│   ├── pdf_specs.csv      values read from the PDFs, one row per value
│   ├── pdf_capacity.csv   capacity tables read from the PDFs, one row per point
│   └── Tarnwell_heat_pump_data.xlsx   the filled-in template (created by the script)
├── script.py              marimo notebook that builds the template (the source to edit)
├── build_catalogue.py     the same code exported as a plain Python script
├── requirements.txt       Python dependencies
└── README.md
```

## Setup

Needs Python 3.10 or newer. From a terminal in the project folder:

1. Create a virtual environment:

   ```bash
   python3 -m venv .venv
   ```

2. Activate it:

   ```bash
   source .venv/bin/activate        # macOS / Linux
   .venv\Scripts\activate           # Windows
   ```

3. Install the dependencies:

   ```bash
   pip install -r requirements.txt
   ```

## Running it

```bash
python script.py
```

The filled-in template is written to `output/Tarnwell_heat_pump_data.xlsx`. The script prints the entries it held back and why, and how many entries and capacity rows it wrote.

To step through each stage and see the data at that point, open it as a notebook instead:

```bash
marimo edit script.py
```

Then choose **Run all**.

`build_catalogue.py` runs the same steps as a plain top-to-bottom script and gives the same output:

```bash
python build_catalogue.py
```

## Regenerating `build_catalogue.py`

`script.py` is the source: make changes there, then regenerate the plain script so the two stay in step. With the virtual environment active:

```bash
marimo export script script.py -o build_catalogue.py
```

This writes the notebook's cells into one file, in the order they depend on each other. The exported file still imports marimo (for the section headings), so it needs the same `requirements.txt`.

## How it works

The PDFs are the only part that used AI, and that happened before the script runs. The values were extracted with Claude into `pdf_specs.csv` and `pdf_capacity.csv`, where each row records its source file, page and the text it came from, and they were checked against the PDFs. The script itself uses no AI:

1. **Clean the specs CSV:** model numbers, units (W to kW, cm to mm) and missing values; one row per indoor unit for split systems.
2. **Clean the MCS export:** keep the brand's certificates and split pairings such as `TWS-O08-R32/TWS-I-WM` into outdoor and indoor models.
3. **Load the PDF values**, keeping only the latest revision of each document.
4. **Match certificates to products** on model number, with a second pass for rows whose model number and product name are swapped in the export.
5. **Add the PDF values:** for sound power and weight the PDF comes first and the specs CSV fills gaps; the PDFs also add fields the CSV doesn't have, such as refrigerant charge.
6. **Build the names:** brand + range + capacity, e.g. `Tarnwell Fell 8kW`.
7. **Apply the rules:** a full set of MCS SCOPs (rule 2), 20 capacity rows per entry (rule 3), unique names that are the same on all three tabs (rule 5).
8. **Write the three tabs** into a copy of the template, keeping its tables and formatting.

The decisions on unclear cases (Fell 12 T, Fell 14, the two Fell 8/10 data sheets, naming split systems) are explained in the write-up.

## Using it for another manufacturer

1. Put the new manufacturer's specs CSV, MCS export and template in `input/`, and its extracted `pdf_specs.csv` and `pdf_capacity.csv` in `output/`.
2. In `script.py`, change the values at the top of the **Settings** cell: `BRAND_NAME` and, if needed, the folder paths.
3. Check that the specs CSV's column names match the ones the script reads (`Product Name`, `Model No.`, `Nominal Capacity (A7/W35)` and so on). They're used in step 1.
4. Run `python script.py`, then regenerate `build_catalogue.py` if you changed `script.py`.