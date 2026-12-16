import marimo

__generated_with = "0.26.1"
app = marimo.App(width="medium")


@app.cell
def _():
    import shutil
    from copy import copy
    from pathlib import Path

    import marimo as mo
    import polars as pl
    from openpyxl import load_workbook
    from openpyxl.utils import get_column_letter, range_boundaries

    return (
        Path,
        copy,
        get_column_letter,
        load_workbook,
        mo,
        pl,
        range_boundaries,
        shutil,
    )


@app.cell(hide_code=True)
def _(mo):
    mo.md(r"""
    # Spruce heat pump catalogue builder

    Turns a manufacturer's files into the Spruce heat pump data template:

    1. Clean the manufacturer's specs CSV and the MCS certificate export.
    2. Match certificates to products: one entry per certified heat pump, and one per
       outdoor + indoor pairing for split systems.
    3. Add the values read from the PDFs (refrigerant charge, capacity tables, gaps in the specs).
    4. Build the entry names, apply the brief's rules and write the three template tabs.

    **Run:** `python script.py` (or open it with `marimo edit script.py` to step through it).
    No AI is used in this script; the PDF values come from two CSVs prepared and checked beforehand.
    """)


@app.cell(hide_code=True)
def _(mo):
    mo.md(r"""
    ## Settings
    """)


@app.cell
def _():
    # ---- Change these for another manufacturer -------------------------------------------
    BRAND_NAME = "Tarnwell"
    INPUT_DATA = "input"            # specs CSV, MCS export, template
    PDF_DATA = "output"             # pdf_specs.csv and pdf_capacity.csv (values read from the PDFs)
    OUTPUT_DATA = "output"
    # ---------------------------------------------------------------------------------------

    SPECS_FILE = f"{INPUT_DATA}/{BRAND_NAME.lower()}_product_specs.csv"
    MCS_FILE = f"{INPUT_DATA}/mcs_certificate_export.csv"
    TEMPLATE = f"{INPUT_DATA}/Spruce_heat_pump_data_template.xlsx"
    OUTPUT = f"{OUTPUT_DATA}/{BRAND_NAME}_heat_pump_data.xlsx"

    # MCS gives SCOPs for every flow temperature from 35 to 55 °C
    SCOP_TEMPS = range(35, 56)
    SCOP_COLS = [f"SCOP {t}C" for t in SCOP_TEMPS]      # MCS column names
    SCOP_TEMP_COLS = [str(t) for t in SCOP_TEMPS]       # template column names: '35' ... '55'

    # Rule 3: capacity at these flow / outdoor temperatures, 20 rows per heat pump
    FLOW_TEMPS = [35, 40, 45, 50, 55]
    OUTDOOR_TEMPS = [-5, -3, 0, 2]
    REQUIRED_CAPACITY_ROWS = len(FLOW_TEMPS) * len(OUTDOOR_TEMPS)

    # Separators between the outdoor and indoor model of a split pairing in MCS: '/', '+', 'with'
    PAIR_SEP = r"\s*(?:\+|/|\bwith\b)\s*"
    # Values in the specs CSV that mean "not given"
    MISSING = ["", "-", "N/A", "n/a", "NA"]
    return (
        BRAND_NAME,
        FLOW_TEMPS,
        MCS_FILE,
        MISSING,
        OUTDOOR_TEMPS,
        OUTPUT,
        PAIR_SEP,
        PDF_DATA,
        REQUIRED_CAPACITY_ROWS,
        SCOP_COLS,
        SCOP_TEMP_COLS,
        SPECS_FILE,
        TEMPLATE,
    )


@app.cell(hide_code=True)
def _(mo):
    mo.md(r"""
    ## Helper functions
    """)


@app.cell
def _(MISSING, copy, get_column_letter, pl, range_boundaries):
    def clean_code(expr: pl.Expr) -> pl.Expr:
        """Matching key: ' twm-06-r290' -> 'TWM06R290' (upper case, no whitespace, '/' or '-')."""
        return expr.str.to_uppercase().str.replace_all(r"[\s/\-]", "")


    def tidy_model(col: str) -> pl.Expr:
        """Display form: ' twm-06-r290' -> 'TWM-06-R290', 'TWM-08 R290' -> 'TWM-08-R290'."""
        return pl.col(col).str.strip_chars().str.to_uppercase().str.replace_all(r"\s+", "-")


    def null_if_missing(col: str) -> pl.Expr:
        """The column with 'N/A', '-' and blanks turned into nulls."""
        c = pl.col(col).str.strip_chars()
        return pl.when(c.is_in(MISSING) | c.is_null()).then(None).otherwise(c)


    def first_number(expr: pl.Expr) -> pl.Expr:
        """First number in a text value: '95kg' -> 95.0, '8000 W' -> 8000.0."""
        return expr.str.extract(r"(\d+(?:\.\d+)?)").cast(pl.Float64)


    def latest_documents(df: pl.DataFrame) -> pl.DataFrame:
        """Keep only the newest revision of each PDF, when the CSV records revisions."""
        if not {"doc_code", "revision"} <= set(df.columns):
            return df
        return (
            df.with_columns(pl.col("revision").cast(pl.Int64, strict=False))
            .filter(pl.col("revision") == pl.col("revision").max().over("doc_code"))
        )


    def write_table(ws, df: pl.DataFrame, number_formats: dict | None = None):
        """Replace the rows of the sheet's Excel table with df, matching columns by header name."""
        table = next(iter(ws.tables.values()))
        first_col, header_row, last_col, last_row = range_boundaries(table.ref)
        headers = {str(ws.cell(header_row, c).value).strip(): c for c in range(first_col, last_col + 1)}

        missing = [c for c in df.columns if c not in headers]
        if missing:
            raise KeyError(f"{ws.title}: no template column called {missing}")

        # formatting of the first data row, copied onto any rows added below the table
        styles = {c: ws.cell(header_row + 1, c)._style for c in range(first_col, last_col + 1)}
        end_row = max(last_row, header_row + df.height)

        for r in range(header_row + 1, end_row + 1):          # clear the 'E.g.' example rows
            for c in range(first_col, last_col + 1):
                ws.cell(r, c).value = None

        for i, row in enumerate(df.iter_rows(named=True)):
            r = header_row + 1 + i
            if r > last_row:
                for c, style in styles.items():
                    ws.cell(r, c)._style = copy(style)
            for col_name, value in row.items():
                cell = ws.cell(r, headers[col_name])
                cell.value = value
                if number_formats and col_name in number_formats:
                    cell.number_format = number_formats[col_name]

        table.ref = f"{get_column_letter(first_col)}{header_row}:{get_column_letter(last_col)}{end_row}"
        if table.autoFilter:
            table.autoFilter.ref = table.ref

    return (
        clean_code,
        first_number,
        latest_documents,
        null_if_missing,
        tidy_model,
        write_table,
    )


@app.cell(hide_code=True)
def _(mo):
    mo.md(r"""
    ## 1. Clean the manufacturer's specs CSV

    Units are standardised (W -> kW, cm -> mm, '95kg' -> 95), 'N/A' and '-' become nulls, and split
    outdoor units get one row per compatible indoor unit, so each can meet its own MCS certificate.
    """)


@app.cell
def _(SPECS_FILE, clean_code, first_number, null_if_missing, pl):
    specs_raw = pl.read_csv(SPECS_FILE, infer_schema_length=0)

    _dims = null_if_missing("Dimensions W x H x D")
    _dim_factor = pl.when(_dims.str.contains(r"\bcm\b")).then(10).otherwise(1)     # cm -> mm
    _dim_parts = _dims.str.extract_all(r"\d+(?:\.\d+)?")                           # [W, H, D]

    _capacity = null_if_missing("Nominal Capacity (A7/W35)")
    _capacity_kw = (
        pl.when(_capacity.str.contains(r"(?i)kw"))
        .then(first_number(_capacity))
        .when(_capacity.str.contains(r"(?i)\d\s*w\b"))
        .then(first_number(_capacity) / 1000)                                     # 8000 W -> 8 kW
    )

    specs = (
        specs_raw
        .with_columns(
            clean_code(pl.col("Product Name")).alias("Product Name Cleaned"),
            clean_code(pl.col("Model No.")).alias("Model No. Cleaned"),
            pl.col("Type").str.to_lowercase(),
            pl.col("Phase").cast(pl.Int64),
            _capacity_kw.alias("Nominal Capacity kW (A7/W35)"),
            first_number(null_if_missing("Sound Power dB(A)")).cast(pl.Int64).alias("Sound Power dB(A)"),
            (_dim_parts.list.get(0).cast(pl.Float64) * _dim_factor).cast(pl.Int64).alias("Width mm"),
            (_dim_parts.list.get(1).cast(pl.Float64) * _dim_factor).cast(pl.Int64).alias("Height mm"),
            (_dim_parts.list.get(2).cast(pl.Float64) * _dim_factor).cast(pl.Int64).alias("Depth mm"),
            first_number(null_if_missing("Weight")).cast(pl.Int64).alias("Weight"),
            first_number(null_if_missing("Max Flow Temp (C)")).cast(pl.Int64).alias("Max Flow Temp (C)"),
            # keep the ';' delimiter, drop spaces, '/' and '-'
            null_if_missing("Compatible Indoor Units").str.to_uppercase().str.replace_all(r"[\s/\-]", "")
            .alias("Compatible Indoor Units"),
        )
        .drop("Nominal Capacity (A7/W35)", "Dimensions W x H x D")
        # one row per compatible indoor unit (split outdoor units only)
        .with_columns(pl.col("Compatible Indoor Units").str.split(";").alias("Indoor Unit Cleaned"))
        .explode("Indoor Unit Cleaned")
    )

    specs
    return (specs,)


@app.cell(hide_code=True)
def _(mo):
    mo.md(r"""
    ## 2. Clean the MCS certificate export

    Keep the brand's certificates, standardise the manufacturer name, and split pairings such as
    `TWS-O08-R32/TWS-I-WM` into an outdoor and an indoor model.
    """)


@app.cell
def _(BRAND_NAME, MCS_FILE, PAIR_SEP, SCOP_COLS, clean_code, pl):
    mcs_raw = pl.read_csv(MCS_FILE, infer_schema_length=0)

    mcs = (
        mcs_raw
        .filter(pl.col("Manufacturer").str.to_lowercase().str.contains(BRAND_NAME.lower()))
        .with_columns(
            pl.lit(BRAND_NAME).alias("Manufacturer"),               # 'TARNWELL', 'Tarnwell Ltd' -> 'Tarnwell'
            pl.col("Technology").str.to_lowercase(),
            pl.col(SCOP_COLS).cast(pl.Float64, strict=False),       # unreadable -> null, excluded below
            pl.col("Certified From").str.to_date("%d/%m/%Y"),
            clean_code(pl.col("Product Name")).alias("Product Name Cleaned"),
            # split pairings into outdoor (first) and indoor (second) model, then clean each
            pl.col("Model Number").str.replace_all(PAIR_SEP, "|").str.split("|").alias("_models"),
        )
        .with_columns(
            clean_code(pl.col("_models").list.get(0)).alias("Model No. Cleaned"),
            clean_code(pl.col("_models").list.get(1, null_on_oob=True)).alias("Indoor Unit Cleaned"),
        )
        .drop("_models")
        .rename({"Product Name": "MCS Product Name", "Model Number": "MCS Model Number"})
    )

    mcs
    return (mcs,)


@app.cell(hide_code=True)
def _(mo):
    mo.md(r"""
    ## 3. Load the values read from the PDFs

    `pdf_specs.csv` (one row per value) and `pdf_capacity.csv` (one row per capacity point) were
    produced by Claude AI from the manufacturer's PDFs, then checked against the PDFs by eye. Each row
    gives its source file and page. If the CSVs record document revisions, superseded revisions
    are dropped here.
    """)


@app.cell
def _(FLOW_TEMPS, OUTDOOR_TEMPS, PDF_DATA, clean_code, latest_documents, pl):
    pdf_specs = (
        pl.read_csv(f"{PDF_DATA}/pdf_specs.csv", infer_schema_length=0)
        .pipe(latest_documents)
        .with_columns(clean_code(pl.col("model_no")).alias("Model No. Cleaned"))
        # long -> one row per model; breaker/phase appear in two documents with identical values
        .pivot(on="field", index="Model No. Cleaned", values="value", aggregate_function="first")
    )

    pdf_capacity = (
        pl.read_csv(f"{PDF_DATA}/pdf_capacity.csv", infer_schema_length=0)
        .pipe(latest_documents)
        .with_columns(
            clean_code(pl.col("model_no")).alias("Model No. Cleaned"),
            pl.col("flow_temp", "outdoor_temp").cast(pl.Int64),
            pl.col("capacity_kw").cast(pl.Float64),
        )
        .filter(pl.col("flow_temp").is_in(FLOW_TEMPS) & pl.col("outdoor_temp").is_in(OUTDOOR_TEMPS))
    )

    pdf_specs
    return pdf_capacity, pdf_specs


@app.cell(hide_code=True)
def _(mo):
    mo.md(r"""
    ## 4. Match MCS certificates to products

    Pass 1 matches on model number (plus indoor unit for split pairings). Pass 2 catches certificates
    whose model number and product name were swapped in the export. Certificates without a full set
    of SCOPs are dropped (rule 2); implausible SCOPs are flagged, never changed (rules 1 and 6).
    """)


@app.cell
def _(SCOP_COLS, mcs, pl, specs):
    # Pass 1: model number (+ indoor unit for pairings). Empty string so monoblocs match on null indoor.
    _key = ["Model No. Cleaned", "Indoor Unit Cleaned"]
    _specs_k = specs.with_columns(pl.col("Indoor Unit Cleaned").fill_null(""))
    _mcs_k = mcs.with_columns(pl.col("Indoor Unit Cleaned").fill_null(""))

    _by_model = (
        _specs_k.join(_mcs_k.drop("Product Name Cleaned"), on=_key, how="inner")
        .with_columns(pl.lit("Model Number").alias("Matched on"))
    )

    # Pass 2: certificates pass 1 missed. Compare MCS model / product name with specs model / product
    # name in every combination, so rows with the two MCS columns swapped still match.
    _unmatched = _mcs_k.join(_by_model.select("Certificate Number").unique(), on="Certificate Number", how="anti")
    _specs_names = _specs_k.select(
        pl.col("Model No. Cleaned").alias("_spec_model"),
        pl.col("Product Name Cleaned").alias("_spec_name"),
    )
    _candidates = (
        _unmatched
        .join(_specs_names, how="cross")
        .filter(
            pl.any_horizontal(
                pl.col("Model No. Cleaned") == pl.col("_spec_model"),
                pl.col("Model No. Cleaned") == pl.col("_spec_name"),
                pl.col("Product Name Cleaned") == pl.col("_spec_model"),
                pl.col("Product Name Cleaned") == pl.col("_spec_name"),
            )
        )
        .select("Certificate Number", "_spec_model")
        .unique()
    )
    _by_name = (
        _candidates
        .join(_mcs_k.drop("Model No. Cleaned", "Indoor Unit Cleaned", "Product Name Cleaned"),
              on="Certificate Number")
        .join(_specs_k, left_on="_spec_model", right_on="Model No. Cleaned")
        .rename({"_spec_model": "Model No. Cleaned"})
        .with_columns(pl.lit("Product Name").alias("Matched on"))
    )

    _matched = pl.concat([_by_model, _by_name.select(_by_model.columns)])

    merged_product_and_mcs_data = (
        _matched
        .filter(pl.all_horizontal(pl.col(SCOP_COLS).is_not_null()))
        .with_columns(
            pl.any_horizontal((pl.col(SCOP_COLS) < 1) | (pl.col(SCOP_COLS) > 8)).alias("SCOP needs review"),
            pl.col("Indoor Unit Cleaned").replace("", None),
        )
        .sort("Product Name", "Certificate Number")
    )

    merged_product_and_mcs_data
    return (merged_product_and_mcs_data,)


@app.cell(hide_code=True)
def _(mo):
    mo.md(r"""
    ## 5. Add the PDF values

    The specs CSV comes first; a PDF value is used only where the CSV has none.
    """)


@app.cell
def _(merged_product_and_mcs_data, pdf_capacity, pdf_specs, pl):
    merged_meta_and_scop_data = (
        merged_product_and_mcs_data
        .join(pdf_specs, on="Model No. Cleaned", how="left")
        .with_columns(
            pl.coalesce(pl.col("erp sound power level dB A").cast(pl.Int64), "Sound Power dB(A)").alias("Sound Power dB(A)"),
            pl.coalesce(pl.col("weight kg").cast(pl.Int64), "Weight").alias("Weight"),
        )
        # the PDF copies of these two have been used; drop them so there's one column per value
        .drop("erp sound power level dB A", "weight kg")
    )

    capacity_data = (
        merged_meta_and_scop_data
        .select("Certificate Number", "Model No. Cleaned")
        .join(pdf_capacity, on="Model No. Cleaned")
    )
    return capacity_data, merged_meta_and_scop_data


@app.cell(hide_code=True)
def _(mo):
    mo.md(r"""
    ## 6. Build the entry names (rule 5)

    Brand + range + capacity, e.g. `Tarnwell Fell 8kW`. A variant letter is kept (`Tarnwell Fell 12kW T`),
    and split pairings get the indoor model so each name is unique (`Tarnwell Fell Split 6kW / TWS-I-WM`).
    """)


@app.cell
def _(BRAND_NAME, merged_meta_and_scop_data, pl, specs):
    # Indoor units' display model numbers, looked up by their cleaned code
    _indoor_models = (
        specs
        .filter(pl.col("Type").str.contains("indoor"))
        .select(
            pl.col("Model No. Cleaned").alias("Indoor Unit Cleaned"),
            pl.col("Model No.").str.strip_chars().str.to_uppercase().alias("Indoor Model No."),
        )
    )

    # 'Fell Split 6 outdoor' -> 'Fell Split 6'; then range = text before the number, variant = text after
    _name_base = pl.col("Product Name").str.replace(r"(?i)\s*\boutdoor\b", "").str.strip_chars()
    _capacity_label = pl.col("Nominal Capacity kW (A7/W35)").cast(pl.String).str.replace(r"\.0$", "")  # 8.0 -> '8'

    meta_and_scop_data = (
        merged_meta_and_scop_data
        .join(_indoor_models, on="Indoor Unit Cleaned", how="left")
        .with_columns(
            _name_base.str.extract(r"^(.*?)\s+\d").alias("Range"),                                   # 'Fell Classic'
            _name_base.str.extract(r"\d+(?:\.\d+)?\s*(.*)$").str.strip_chars().alias("Variant"),    # 'T' for Fell 12 T
        )
        .with_columns(
            pl.concat_str(
                pl.lit(BRAND_NAME), pl.lit(" "), pl.col("Range"), pl.lit(" "), _capacity_label, pl.lit("kW"),
                pl.when(pl.col("Variant") != "").then(pl.lit(" ") + pl.col("Variant")).otherwise(pl.lit("")),
                pl.when(pl.col("Indoor Model No.").is_not_null())
                  .then(pl.lit(" / ") + pl.col("Indoor Model No.")).otherwise(pl.lit("")),
            ).alias("Name")
        )
    )

    return (meta_and_scop_data,)


@app.cell(hide_code=True)
def _(mo):
    mo.md(r"""
    ## 7. Select the template columns

    Renamed to the template's own header names. Size, weight, sound and refrigerant are the
    outdoor unit's for split systems (rule 4).
    """)


@app.cell
def _(BRAND_NAME, SCOP_COLS, meta_and_scop_data, pl, tidy_model):
    template_data = meta_and_scop_data.select(
    
        # --- meta data tab: required (peach) columns
        pl.lit(BRAND_NAME).alias("brand"),
        pl.col("Range").alias("range"),
        pl.col("Nominal Capacity kW (A7/W35)").alias("rated capacity kW"),
        pl.col("Name").alias("name"),
        pl.when(pl.col("Indoor Model No.").is_not_null())
          .then(tidy_model("Model No.") + " / " + pl.col("Indoor Model No."))
          .otherwise(tidy_model("Model No."))
          .alias("model number"),
        pl.col("Height mm").alias("height mm"),
        pl.col("Width mm").alias("width mm"),
        pl.col("Depth mm").alias("depth mm"),
        pl.col("Weight").alias("weight kg"),
        pl.col("Sound Power dB(A)").alias("erp sound power level dB A"),
        pl.col("Refrigerant").alias("refrigerant type"),
        pl.col("refrigerant quantity kg").cast(pl.Float64),
        pl.col("Certificate Number").alias("mcs certificate numbers"),
    
        # --- meta data tab: optional columns the PDFs support
        pl.col("minimum water content litres").cast(pl.Float64),
        pl.col("nominal flow rate l per min").cast(pl.Float64),
        pl.col("connection size"),
        pl.col("typical primary pipework size mm").cast(pl.Float64),
        pl.col("integral expansion vessel capacity"),
        pl.col("breaker needed"),
        pl.col("min isolator rating"),
        (pl.col("Phase").cast(pl.String) + " PH").alias("Phase"),
        pl.col("acceptable antifreeze"),
        pl.col("warranty"),
        pl.col("coastal location restriction"),
    
        # --- SCOPs tab: 'SCOP 35C' -> '35' ... 'SCOP 55C' -> '55'
        *[pl.col(c).alias(c.removeprefix("SCOP ").removesuffix("C")) for c in SCOP_COLS],
    )
    return (template_data,)


@app.cell(hide_code=True)
def _(mo):
    mo.md(r"""
    ## 8. Apply rule 3: 20 capacity rows per heat pump

    Entries without their full set of capacity rows are held back and listed.
    """)


@app.cell
def _(REQUIRED_CAPACITY_ROWS, capacity_data, pl, template_data):
    _capacity_counts = (
        capacity_data
        .group_by("Certificate Number")
        .agg(pl.len().alias("capacity rows"))
    )

    _checked = (
        template_data
        .join(_capacity_counts, left_on="mcs certificate numbers", right_on="Certificate Number", how="left")
        .with_columns(pl.col("capacity rows").fill_null(0))
    )

    excluded = _checked.filter(pl.col("capacity rows") != REQUIRED_CAPACITY_ROWS)
    print("Excluded (rule 3 - capacity data incomplete):\n",
          excluded.select("name", "model number", "mcs certificate numbers", "capacity rows"))

    final_template_data = _checked.filter(pl.col("capacity rows") == REQUIRED_CAPACITY_ROWS).drop("capacity rows")

    # Keep the Capacity tab in step with the entries that remain
    final_capacity_data = capacity_data.join(
        final_template_data.select(pl.col("mcs certificate numbers").alias("Certificate Number")),
        on="Certificate Number",
        how="semi",
    )

    # Rule 5: names must be unique
    assert final_template_data["name"].is_unique().all(), "Duplicate names remain"
    print(f"{final_template_data.height} entries remain")

    final_capacity_data
    return final_capacity_data, final_template_data


@app.cell(hide_code=True)
def _(mo):
    mo.md(r"""
    ## 9. Write the template

    One DataFrame per tab, checked against rules 3 and 5, then written into a copy of the template.
    """)


@app.cell
def _(SCOP_TEMP_COLS, final_capacity_data, final_template_data, pl):
    meta_tab = final_template_data.drop(SCOP_TEMP_COLS)

    scop_tab = final_template_data.select(pl.col("name").alias("name combined"), *SCOP_TEMP_COLS)

    capacity_tab = (
        final_capacity_data
        .join(
            final_template_data.with_row_index("entry_order").select(
                "entry_order",
                pl.col("mcs certificate numbers").alias("Certificate Number"),
                pl.col("name").alias("name combined"),
            ),
            on="Certificate Number",
        )
        .sort("entry_order", "flow_temp", "outdoor_temp")      # same order as the meta data tab
        .select(
            pl.col("flow_temp").alias("Flow temp"),
            pl.col("outdoor_temp").alias("Exterior temp"),
            "name combined",
            pl.col("capacity_kw").alias("capacity kW"),
            pl.col("includes_defrost").alias("Includes defrost?"),
        )
    )
    return capacity_tab, meta_tab, scop_tab


@app.cell
def _(
    OUTPUT,
    Path,
    REQUIRED_CAPACITY_ROWS,
    SCOP_TEMP_COLS,
    TEMPLATE,
    capacity_tab,
    load_workbook,
    meta_tab,
    scop_tab,
    shutil,
    write_table,
):
    # Final checks before writing
    # Rule 5: the same names, and only those, on all three tabs
    assert set(meta_tab["name"]) == set(scop_tab["name combined"]) == set(capacity_tab["name combined"]), \
        "Names differ between tabs"
    # Rule 3: 20 capacity rows for every entry
    assert capacity_tab.height == meta_tab.height * REQUIRED_CAPACITY_ROWS, \
        f"Expected {meta_tab.height * REQUIRED_CAPACITY_ROWS} capacity rows, got {capacity_tab.height}"

    # Write into a copy of the template
    Path(OUTPUT).parent.mkdir(parents=True, exist_ok=True)
    shutil.copyfile(TEMPLATE, OUTPUT)
    _wb = load_workbook(OUTPUT)
    write_table(_wb["meta data"], meta_tab)
    write_table(_wb["SCOPs"], scop_tab, number_formats={t: "0.00" for t in SCOP_TEMP_COLS})   # 3.70 shows as 3.70
    write_table(_wb["Capacity"], capacity_tab)
    _wb.save(OUTPUT)

    print(f"Wrote {meta_tab.height} entries and {capacity_tab.height} capacity rows to {OUTPUT}")


if __name__ == "__main__":
    app.run()
