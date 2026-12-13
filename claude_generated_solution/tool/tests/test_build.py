"""
Tests for build_catalogue.py.

Most tests run the tool on the real Tarnwell pack, because it already contains the hard cases
(swapped MCS columns, split pairings written three ways, an invalid SCOP, a superseded
data sheet, duplicate spec rows). A few tests use small SYNTHETIC edits in a temp copy;
those never touch the real inputs.

Run:  python -m pytest -q tests
"""
import csv, json, shutil, subprocess, sys
from pathlib import Path

import openpyxl
import pytest
import yaml

TOOL = Path(__file__).resolve().parents[1]
ROOT = TOOL.parent
sys.path.insert(0, str(TOOL))
import build_catalogue as bc  # noqa: E402


def run_tool(cfg_path, out):
    return subprocess.run([sys.executable, str(TOOL / "build_catalogue.py"), str(cfg_path), "--out", str(out)],
                          capture_output=True, text=True)


def table(ws):
    _, hdr, end, c0, c1, headers = bc.table_layout(ws)
    names = {v: k for k, v in headers.items()}
    return [{names[c]: ws.cell(r, c).value for c in range(c0, c1 + 1)} for r in range(hdr + 1, end + 1)
            if any(ws.cell(r, c).value is not None for c in range(c0, c1 + 1))]


@pytest.fixture(scope="module")
def real(tmp_path_factory):
    out = tmp_path_factory.mktemp("real")
    r = run_tool(TOOL / "config/tarnwell.yaml", out)
    assert r.returncode == 0, r.stderr
    wb = openpyxl.load_workbook(out / "Tarnwell_heat_pump_data.xlsx")
    return {"meta": table(wb["meta data"]), "scop": table(wb["SCOPs"]), "cap": table(wb["Capacity"]),
            "report": (out / "run_report.md").read_text()}


def test_entries_and_names(real):
    names = [m["name"] for m in real["meta"]]
    assert names == ["Tarnwell Fell 4kW", "Tarnwell Fell 6kW", "Tarnwell Fell 8kW", "Tarnwell Fell 10kW",
                     "Tarnwell Fell 12kW", "Tarnwell Fell Classic 5kW", "Tarnwell Fell Classic 7kW",
                     "Tarnwell Fell Classic 9kW",
                     "Tarnwell Fell Split 6kW + TWS-I-CY", "Tarnwell Fell Split 6kW + TWS-I-WM",
                     "Tarnwell Fell Split 8kW + TWS-I-CY", "Tarnwell Fell Split 8kW + TWS-I-WM"]
    assert [s["name combined"] for s in real["scop"]] == names                     # rule 5: same on all tabs
    assert sorted({c["name combined"] for c in real["cap"]}) == sorted(names)


def test_scops_identical_to_raw_mcs(real):
    mcs = {r["Certificate Number"]: r for r in csv.DictReader(open(ROOT / "input/mcs_certificate_export.csv", encoding="utf-8-sig"))}
    for m, s in zip(real["meta"], real["scop"]):
        r = mcs[m["mcs certificate numbers"]]
        assert all(float(r[f"SCOP {t}C"]) == s[str(t)] for t in range(35, 56))   # rule 1


def test_held_back_with_reasons(real):
    rep = real["report"]
    assert "Fell Classic 11 (TWC-11-R32)**: No MCS certificate" in rep              # rule 2
    assert "Fell 14 (TWM-14-R290)**: MCS SCOPs missing or not valid (HP9031/06: 55°C='34')" in rep
    assert "Fell 12 T (TWM-12T-R290)**: No capacity table" in rep                   # rule 3
    assert "HP9031/07 ('Fell 16'" in rep                                            # cert with no product data
    assert not any(n in str(real["meta"]) for n in ("Fell 14", "Fell 12 T", "Classic 11", "Fell 16"))


def test_capacity_rows_and_defrost(real):
    for m in real["meta"]:
        rows = [c for c in real["cap"] if c["name combined"] == m["name"]]
        assert {(r["flow temp"], r["exterior temp"]) for r in rows} == {(f, o) for f in (35, 40, 45, 50, 55) for o in (-5, -3, 0, 2)}
        assert {r["includes defrost?"] for r in rows} == ({"No"} if "Classic" in m["name"] else {"Yes"})
    get = lambda n, f, o: next(c["capacity kw"] for c in real["cap"] if c["name combined"] == n and c["flow temp"] == f and c["exterior temp"] == o)
    assert get("Tarnwell Fell 8kW", 35, -5) == 7.9           # rev 3 value; superseded rev 2 says 7.7
    assert get("Tarnwell Fell Split 8kW + TWS-I-WM", 50, -3) == 7.2   # transposed table read correctly
    assert get("Tarnwell Fell Classic 9kW", 55, 2) == 8.6


def test_split_pairings(real):
    split = {m["name"]: m for m in real["meta"] if "Split" in m["name"]}
    assert split["Tarnwell Fell Split 8kW + TWS-I-WM"]["model number"] == "TWS-O08-R32 + TWS-I-WM"   # rule 4
    assert split["Tarnwell Fell Split 8kW + TWS-I-WM"]["mcs certificate numbers"] == "HP9031/17"     # 'TWS-O08-R32/TWS-I-WM'
    assert split["Tarnwell Fell Split 8kW + TWS-I-CY"]["mcs certificate numbers"] == "HP9031/18"     # '... with ...'
    for m in split.values():   # outdoor unit's physical data, never the indoor unit's
        assert (m["height mm"], m["width mm"], m["depth mm"], m["refrigerant type"]) == (680, 900, 360, "R32")
    assert split["Tarnwell Fell Split 8kW + TWS-I-CY"]["weight kg"] == 55          # specs said N/A, PDF says 55


def test_conflicts_and_mcs_quirks_reported(real):
    rep = real["report"]
    assert "Fell 10 (TWM-10-R290) / sound_power_db: specs CSV: 60" in rep and "used pdf: 62" in rep
    assert "duplicate specs rows disagree" in rep
    assert "HP9031/11): model number 'Fell Classic 5' and product name 'TWC05R32' look swapped" in rep
    assert "TW-DS-FELL-0810-UK_0523.pdf (rev 2) ignored" in rep


def test_parsers():
    products = {bc.model_key(m): 1 for m in ("TWS-O08-R32", "TWM-10-R290")}
    known = set(products) | {bc.model_key("TWS-I-WM"), bc.model_key("TWS-I-CY")}
    for raw in ("TWS-O08-R32/TWS-I-WM", "TWS-O08-R32 with TWS-I-WM", "TWSO08R32 + TWSIWM", "TWS-O08-R32 / TWS-I-WM"):
        assert bc.parse_mcs_models(raw, products, known) == [bc.model_key("TWS-O08-R32"), bc.model_key("TWS-I-WM")]
    assert bc.parse_mcs_models("TWM 10 R290", products, known) == [bc.model_key("TWM-10-R290")]
    assert bc.parse_mcs_models("Fell Classic 5", products, known) is None
    assert bc.parse_dims_mm("105 x 75 x 42 cm", ["width", "height", "depth"]) == {"width": 1050, "height": 750, "depth": 420}
    assert bc.parse_power_kw("8000 W") == 8 and bc.parse_power_kw("6 kW") == 6 and bc.parse_power_kw("8") is None
    assert bc.parse_mass_kg("95kg") == 95 and bc.is_missing("N/A") and bc.is_missing(" - ")
    assert bc.range_and_variant("Fell Split 6 outdoor", ["outdoor"]) == ("Fell Split", "")
    assert bc.range_and_variant("Fell 12 T", []) == ("Fell", "T")


# ---------------------------------------------------------------- synthetic edits in a temp copy
@pytest.fixture
def copy_pack(tmp_path):
    for d in ("input", "extracted"):
        shutil.copytree(ROOT / d, tmp_path / d)
    cfg = yaml.safe_load((TOOL / "config/tarnwell.yaml").read_text())
    cfg["inputs"] = {k: str(tmp_path / Path(v).relative_to("../..")) for k, v in cfg["inputs"].items()}
    p = tmp_path / "cfg.yaml"
    p.write_text(yaml.safe_dump(cfg))
    return tmp_path, p


def test_scop_in_extraction_rejected(copy_pack):
    tmp, cfg = copy_pack
    f = tmp / "extracted/TW-DS-FELL-0810-UK_0325.json"
    d = json.loads(f.read_text())
    d["units"][0]["fields"]["scop_35"] = {"value": 4.95, "page": 2, "evidence": "x"}
    f.write_text(json.dumps(d))
    r = run_tool(cfg, tmp / "out")
    assert r.returncode != 0 and "rule 1" in r.stderr


def test_missing_defrost_statement_holds_back(copy_pack):
    tmp, cfg = copy_pack
    f = tmp / "extracted/TW-DS-FELL-0406-UK_0325.json"
    d = json.loads(f.read_text())
    d["units"][0]["capacity"]["includes_defrost"] = None      # SYNTHETIC: source silent on defrost
    f.write_text(json.dumps(d))
    assert run_tool(cfg, tmp / "out").returncode == 0
    rep = (tmp / "out/run_report.md").read_text()
    assert "Fell 4 (TWM-04-R290)**: Capacity table doesn't say whether defrost is included" in rep
