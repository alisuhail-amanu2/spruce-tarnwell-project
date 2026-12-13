import marimo

__generated_with = "0.26.1"
app = marimo.App(width="medium")


@app.cell(hide_code=True)
def _(mo):
    mo.md(r"""
    # Setup & Importing data
    """)


@app.cell(hide_code=True)
def _(mo):
    mo.md(r"""
    Clean the manufacturer specs CSV and the MCS export, then match them into final_df:
    one row per certified heat pump (one per outdoor+indoor pairing for split systems).

    Run:  Just run the file once :)
    """)


@app.cell
def _():
    # Libraries
    import marimo as md
    import polars as pl
    import shutil
    from copy import copy
    from openpyxl import load_workbook
    from openpyxl.utils import get_column_letter, range_boundaries

    return copy, get_column_letter, load_workbook, pl, range_boundaries, shutil


@app.cell(hide_code=True)
def _(mo):
    mo.md(r"""
    ## Input Variables
    """)


@app.cell
def _():
    INPUT_DATA = "input"
    OUTPUT_DATA = "output"
    SCOP_TEMPS = range(35, 56)
    SCOP_COLS = [f"SCOP {t}C" for t in SCOP_TEMPS]

    # Separators between the two models of a split pairing in MCS: '/', '+', 'with'
    PAIR_SEP = r"\s*(?:\+|/|\bwith\b)\s*"
    MISSING = ["", "-", "N/A", "n/a", "NA"]
    return INPUT_DATA, MISSING, OUTPUT_DATA, PAIR_SEP, SCOP_COLS, SCOP_TEMPS


@app.cell
def _(INPUT_DATA, OUTPUT_DATA):
    ######################################################################

    BRAND_NAME = "Tarnwell"                                         # Change name for any other manufactorer
    TEMPLATE = f"{INPUT_DATA}/Spruce_heat_pump_data_template.xlsx"  # Template to use
    OUTPUT = f"{OUTPUT_DATA}/{BRAND_NAME}_heat_pump_data.xlsx"      # Output filename and destination path

    ######################################################################
    return BRAND_NAME, OUTPUT, TEMPLATE


@app.cell(hide_code=True)
def _(mo):
    mo.md(r"""
    ## Functions
    """)


@app.cell
def _(MISSING, pl):
    def clean_code(expr: pl.Expr) -> pl.Expr:
        """' twm-06-r290' -> 'TWM06R290': upper case, no whitespace, '/' or '-'."""
        return expr.str.to_uppercase().str.replace_all(r"[\s/\-]", "")
 
 
    def null_if_missing(col: str) -> pl.Expr:
        c = pl.col(col).str.strip_chars()
        return pl.when(c.is_in(MISSING) | c.is_null()).then(None).otherwise(c)
 
 
    def first_number(expr: pl.Expr) -> pl.Expr:
        return expr.str.extract(r"(\d+(?:\.\d+)?)").cast(pl.Float64)


    def tidy_model(col):
        # ' twm-06-r290' -> 'TWM-06-R290', 'TWM-08 R290' -> 'TWM-08-R290'  (for display)
        return pl.col(col).str.strip_chars().str.to_uppercase().str.replace_all(r"\s+", "-")


    return clean_code, first_number, null_if_missing, tidy_model


@app.cell(hide_code=True)
def _(mo):
    mo.md(r"""
    # Process Data
    """)


@app.cell(hide_code=True)
def _(mo):
    mo.md(r"""
    ## Transform Product Specs Data
    """)


@app.cell
def _(INPUT_DATA, first_number, null_if_missing, pl):
    specs_raw = pl.read_csv(f"{INPUT_DATA}/tarnwell_product_specs.csv", infer_schema_length=0)
 
    dims = null_if_missing("Dimensions W x H x D")
    dim_factor = pl.when(dims.str.contains(r"\bcm\b")).then(10).otherwise(1)   # cm -> mm
    dim_parts = dims.str.extract_all(r"\d+(?:\.\d+)?")                         # [W, H, D]
 
    capacity = null_if_missing("Nominal Capacity (A7/W35)")
    capacity_kw = (
        pl.when(capacity.str.contains(r"(?i)kw"))
        .then(first_number(capacity))
        .when(capacity.str.contains(r"(?i)\d\s*w\b"))
        .then(first_number(capacity) / 1000)                                   # 8000 W -> 8 kW
    )
    return capacity_kw, dim_factor, dim_parts, specs_raw


@app.cell
def _(
    capacity_kw,
    clean_code,
    dim_factor,
    dim_parts,
    first_number,
    null_if_missing,
    pl,
    specs_raw,
):
    specs = (
        specs_raw
        .with_columns(
            clean_code(pl.col("Product Name")).alias("Product Name Cleaned"),
            clean_code(pl.col("Model No.")).alias("Model No. Cleaned"),
            pl.col("Type").str.to_lowercase(),
            pl.col("Phase").cast(pl.Int64),
            capacity_kw.alias("Nominal Capacity kW (A7/W35)"),
            first_number(null_if_missing("Sound Power dB(A)")).cast(pl.Int64).alias("Sound Power dB(A)"),
            (dim_parts.list.get(0).cast(pl.Float64) * dim_factor).cast(pl.Int64).alias("Width mm"),
            (dim_parts.list.get(1).cast(pl.Float64) * dim_factor).cast(pl.Int64).alias("Height mm"),
            (dim_parts.list.get(2).cast(pl.Float64) * dim_factor).cast(pl.Int64).alias("Depth mm"),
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
    ## Transform MCS Data
    """)


@app.cell
def _(BRAND_NAME, INPUT_DATA, PAIR_SEP, SCOP_COLS, clean_code, pl):
    mcs_raw = pl.read_csv(f"{INPUT_DATA}/mcs_certificate_export.csv", infer_schema_length=0)
 
    mcs = (
        mcs_raw
        .filter(pl.col("Manufacturer").str.to_lowercase().str.contains(BRAND_NAME.lower()))
        .with_columns(
            pl.lit(BRAND_NAME).alias("Manufacturer"),             # 'TARNWELL', 'Tarnwell Ltd' -> 'Tarnwell'
            pl.col("Technology").str.to_lowercase(),
            pl.col(SCOP_COLS).cast(pl.Float64, strict=False),       # unreadable -> null, caught below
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
    ## Import PDF Data

    These contain 2 CSV files fetched from the PDF document, this was done using Claude and then verfied by eye. This is one source where it can be further automated or have our own LLM developed that can use NLP tools to read this data and move to appropiate data format
    """)


@app.cell
def _(OUTPUT_DATA, clean_code, pl):
    pdf_specs = (
        pl.read_csv(f"{OUTPUT_DATA}/pdf_specs.csv", infer_schema_length=0)
        .with_columns(clean_code(pl.col("model_no")).alias("Model No. Cleaned"))
        # long -> one row per model; breaker/phase appear twice with identical values, so take the first
        .pivot(on="field", index="Model No. Cleaned", values="value", aggregate_function="first")
    )

    pdf_capacity = (
        pl.read_csv(f"{OUTPUT_DATA}/pdf_capacity.csv", infer_schema_length=0)
        .with_columns(
            clean_code(pl.col("model_no")).alias("Model No. Cleaned"),
            pl.col("flow_temp", "outdoor_temp").cast(pl.Int64),
            pl.col("capacity_kw").cast(pl.Float64),
        )
        .filter(pl.col("flow_temp").is_in([35, 40, 45, 50, 55]) & pl.col("outdoor_temp").is_in([-5, -3, 0, 2]))
    )
    return pdf_capacity, pdf_specs


@app.cell(hide_code=True)
def _(mo):
    mo.md(r"""
    # Merge Data
    """)


@app.cell(hide_code=True)
def _(mo):
    mo.md(r"""
    ## Merge Product & MCS Data
    """)


@app.cell
def _(SCOP_COLS, mcs, pl, specs):
    # Pass 1: model number (+ indoor unit for pairings). Empty string so monoblocs match on null indoor.
    key = ["Model No. Cleaned", "Indoor Unit Cleaned"]
    specs_k = specs.with_columns(pl.col("Indoor Unit Cleaned").fill_null(""))
    mcs_k = mcs.with_columns(pl.col("Indoor Unit Cleaned").fill_null(""))
 
    by_model = (
        specs_k.join(mcs_k.drop("Product Name Cleaned"), on=key, how="inner")
        .with_columns(pl.lit("Model Number").alias("Matched on"))
    )
 
    # Pass 2: certificates pass 1 missed. Compare MCS model / product name with specs model / product
    # name in every combination, so rows with the two MCS columns swapped still match.
    unmatched = mcs_k.join(by_model.select("Certificate Number").unique(), on="Certificate Number", how="anti")
    specs_names = specs_k.select(
        pl.col("Model No. Cleaned").alias("_spec_model"),
        pl.col("Product Name Cleaned").alias("_spec_name"),
    )
    candidates = (
        unmatched
        .join(specs_names, how="cross")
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
    by_name = (
        candidates
        .join(mcs_k.drop("Model No. Cleaned", "Indoor Unit Cleaned", "Product Name Cleaned"),
              on="Certificate Number")
        .join(specs_k, left_on="_spec_model", right_on="Model No. Cleaned")
        .rename({"_spec_model": "Model No. Cleaned"})
        .with_columns(pl.lit("Product Name").alias("Matched on"))
    )
 
    matched = pl.concat([by_model, by_name.select(by_model.columns)])
 
    # Exclude anything without a full set of SCOPs; flag (don't drop or change) implausible ones
    merged_product_and_mcs_data = (
        matched
        .filter(pl.all_horizontal(pl.col(SCOP_COLS).is_not_null()))
        .with_columns(
            pl.any_horizontal((pl.col(SCOP_COLS) < 1) | (pl.col(SCOP_COLS) > 8)).alias("SCOP needs review"),
            pl.col("Indoor Unit Cleaned").replace("", None),
        )
        .sort("Product Name", "Certificate Number")
    )
    return (merged_product_and_mcs_data,)


@app.cell(hide_code=True)
def _(mo):
    mo.md(r"""
    ## Merge PDF Data
    """)


@app.cell
def _(merged_product_and_mcs_data, pdf_capacity, pdf_specs, pl):
    merged_meta_and_scop_data_1 = (
        merged_product_and_mcs_data
        .join(pdf_specs, on="Model No. Cleaned", how="left")
        .with_columns(
            # specs CSV first; PDF value only where the CSV is null
            pl.coalesce("Sound Power dB(A)", pl.col("erp sound power level dB A").cast(pl.Int64)).alias("Sound Power dB(A)"),
            pl.coalesce("Weight", pl.col("weight kg").cast(pl.Int64)).alias("Weight"),
        )
        # the PDF copies of these two have been used; drop them so there's one column per value
        .drop("erp sound power level dB A", "weight kg")
    )

    capacity_data = (
        merged_meta_and_scop_data_1
        .select("Certificate Number", "Model No. Cleaned")
        .join(pdf_capacity, on="Model No. Cleaned")
    )
    return capacity_data, merged_meta_and_scop_data_1


@app.cell(hide_code=True)
def _(mo):
    mo.md(r"""
    ## Define Model Name
    """)


@app.cell
def _(BRAND_NAME, merged_meta_and_scop_data_1, pl, specs):
    # Indoor units' model numbers, so split pairings can be told apart: '... + TWS-I-WM'
    indoor_models = (
        specs
        .filter(pl.col("Type").str.contains("indoor"))
        .select(
            pl.col("Model No. Cleaned").alias("Indoor Unit Cleaned"),
            pl.col("Model No.").str.strip_chars().str.to_uppercase().alias("Indoor Model No."),
        )
    )

    # 'Fell Split 6 outdoor' -> 'Fell Split 6'; then range = text before the number, variant = text after
    name_base = pl.col("Product Name").str.replace(r"(?i)\s*\boutdoor\b", "").str.strip_chars()
    capacity_label = pl.col("Nominal Capacity kW (A7/W35)").cast(pl.String).str.replace(r"\.0$", "")  # 8.0 -> '8'

    meta_and_scop_data = (
        merged_meta_and_scop_data_1
        .join(indoor_models, on="Indoor Unit Cleaned", how="left")
        .with_columns(
            name_base.str.extract(r"^(.*?)\s+\d").alias("Range"),                                   # 'Fell Classic'
            name_base.str.extract(r"\d+(?:\.\d+)?\s*(.*)$").str.strip_chars().alias("Variant"),    # 'T' for Fell 12 T
        )
        .with_columns(
            pl.concat_str(
                pl.lit(BRAND_NAME), pl.lit(" "), pl.col("Range"), pl.lit(" "), capacity_label, pl.lit("kW"),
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
    # Final Output
    """)


@app.cell
def _(BRAND_NAME, SCOP_COLS, meta_and_scop_data, pl, tidy_model):
    template_data = meta_and_scop_data.select(
        # --- meta data tab (template header names)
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
        # optional (non-peach) columns the PDFs support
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


@app.cell
def _(capacity_data, pl, template_data):
    # Rule 3: every entry needs all 20 capacity rows (5 flow temps x 4 outdoor temps)
    REQUIRED_CAPACITY_ROWS = 20

    capacity_counts = (
        capacity_data
        .group_by("Certificate Number")
        .agg(pl.len().alias("capacity rows"))
    )

    checked = (
        template_data
        .join(capacity_counts, left_on="mcs certificate numbers", right_on="Certificate Number", how="left")
        .with_columns(pl.col("capacity rows").fill_null(0))
    )

    excluded = checked.filter(pl.col("capacity rows") != REQUIRED_CAPACITY_ROWS)
    print("Excluded (rule 3 - capacity data incomplete):\n",
          excluded.select("name", "model number", "mcs certificate numbers", "capacity rows"))

    final_template_data = checked.filter(pl.col("capacity rows") == REQUIRED_CAPACITY_ROWS).drop("capacity rows")

    # Keep the Capacity tab in step with the entries that remain
    final_capacity_data = capacity_data.join(
        final_template_data.select(pl.col("mcs certificate numbers").alias("Certificate Number")),
        on="Certificate Number",
        how="semi",
    )

    # Rule 5 check: names must now be unique
    assert final_template_data["name"].is_unique().all(), "Duplicate names remain"
    print(f"{final_template_data.height} entries remain")
    return REQUIRED_CAPACITY_ROWS, final_capacity_data, final_template_data


@app.cell
def _(final_template_data):
    final_template_data


@app.cell
def _(final_capacity_data):
    final_capacity_data


@app.cell(hide_code=True)
def _(mo):
    mo.md(r"""
    # Write to Template
    """)


@app.cell
def _(SCOP_TEMPS, copy, get_column_letter, pl, range_boundaries):
    SCOP_TEMP_COLS = [str(t) for t in SCOP_TEMPS]   # '35' ... '55', the template's SCOP column names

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

    return SCOP_TEMP_COLS, write_table


@app.cell
def _(SCOP_TEMP_COLS, final_capacity_data, final_template_data, pl):
    # One DataFrame per tab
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
def _(REQUIRED_CAPACITY_ROWS, capacity_tab, meta_tab, scop_tab):
    # Final checks before writing

    # Rule 5: the same names, and only those, on all three tabs
    assert set(meta_tab["name"]) == set(scop_tab["name combined"]) == set(capacity_tab["name combined"]), \
        "Names differ between tabs"

    # Rule 3: 20 capacity rows for every entry
    assert capacity_tab.height == meta_tab.height * REQUIRED_CAPACITY_ROWS, \
        f"Expected {meta_tab.height * REQUIRED_CAPACITY_ROWS} capacity rows, got {capacity_tab.height}"


@app.cell
def _(
    OUTPUT,
    SCOP_TEMP_COLS,
    TEMPLATE,
    capacity_tab,
    load_workbook,
    meta_tab,
    scop_tab,
    shutil,
    write_table,
):
    # Write into a copy of the template
    shutil.copyfile(TEMPLATE, OUTPUT)                          # never edit the template itself
    wb = load_workbook(OUTPUT)
    write_table(wb["meta data"], meta_tab)
    write_table(wb["SCOPs"], scop_tab, number_formats={t: "0.00" for t in SCOP_TEMP_COLS})   # 3.70 shows as 3.70
    write_table(wb["Capacity"], capacity_tab)
    wb.save(OUTPUT)

    print(f"Wrote {meta_tab.height} entries and {capacity_tab.height} capacity rows to {OUTPUT}")


@app.cell
def _():
    import marimo as mo

    return (mo,)


if __name__ == "__main__":
    app.run()
