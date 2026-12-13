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
    import marimo as md
    import polars as pl

    return (pl,)


@app.cell
def _():
    DATA = "Spruce_Data_Analyst_take_home_task"
    BRAND_NAME = "Tarnwell" # Change name for any other manufactorer
 
    SCOP_TEMPS = range(35, 56)
    SCOP_COLS = [f"SCOP {t}C" for t in SCOP_TEMPS]
 
    # Separators between the two models of a split pairing in MCS: '/', '+', 'with'
    PAIR_SEP = r"\s*(?:\+|/|\bwith\b)\s*"
    MISSING = ["", "-", "N/A", "n/a", "NA"]
    return BRAND_NAME, DATA, MISSING, PAIR_SEP, SCOP_COLS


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

    return clean_code, first_number, null_if_missing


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
def _(DATA, first_number, null_if_missing, pl):
    specs_raw = pl.read_csv(f"{DATA}/tarnwell_product_specs.csv", infer_schema_length=0)
 
    dims = null_if_missing("Dimensions W x H x D")
    dim_factor = pl.when(dims.str.contains(r"\bcm\b")).then(10).otherwise(1)   # cm -> mm
    dim_parts = dims.str.extract_all(r"\d+(?:\.\d+)?")                          # [W, H, D]
 
    capacity = null_if_missing("Nominal Capacity (A7/W35)")
    capacity_kw = (
        pl.when(capacity.str.contains(r"(?i)kw"))
        .then(first_number(capacity))
        .when(capacity.str.contains(r"(?i)\d\s*w\b"))
        .then(first_number(capacity) / 1000)                                    # 8000 W -> 8 kW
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
def _(BRAND_NAME, DATA, PAIR_SEP, SCOP_COLS, clean_code, pl):
    mcs_raw = pl.read_csv(f"{DATA}/mcs_certificate_export.csv", infer_schema_length=0)
 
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
    # Merge Product Specs & MCS Data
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
    final_df = (
        matched
        .filter(pl.all_horizontal(pl.col(SCOP_COLS).is_not_null()))
        .with_columns(
            pl.any_horizontal((pl.col(SCOP_COLS) < 1) | (pl.col(SCOP_COLS) > 8)).alias("SCOP needs review"),
            pl.col("Indoor Unit Cleaned").replace("", None),
        )
        .sort("Product Name", "Certificate Number")
    )

    final_df.select(pl.exclude("Model No.", "Compatible Indoor Units", "Product Name Cleaned",
                               "MCS Product Name", "MCS Model Number", "Matched on", "SCOP needs review"))


@app.cell
def _():
    # no_cert = specs.join(final_df.select("Model No. Cleaned").unique(), on="Model No. Cleaned", how="anti")
    # cert_no_product = mcs.join(final_df.select("Certificate Number").unique(), on="Certificate Number", how="anti")
 
    # if __name__ == "__main__":
    #     pl.Config.set_tbl_rows(40)
    #     pl.Config.set_tbl_cols(12)
    #     pl.Config.set_tbl_width_chars(220)
    #     print(final_df.select("Product Name", "Model No.", "Indoor Unit Cleaned", "Certificate Number",
    #                           "Matched on", "Weight", "Height mm", "Width mm", "Depth mm",
    #                           "Nominal Capacity kW (A7/W35)", "SCOP 55C", "SCOP needs review"))
    #     print("\nSpecs rows with no certificate:\n", no_cert.select("Product Name", "Model No.", "Type"))
    #     print("\nCertificates with no product:\n", cert_no_product.select("Certificate Number", "MCS Product Name", "MCS Model Number"))
    return


@app.cell
def _():
    return


@app.cell
def _():
    import marimo as mo

    return (mo,)


if __name__ == "__main__":
    app.run()
