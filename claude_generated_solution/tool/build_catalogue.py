#!/usr/bin/env python3
"""
Build the Spruce heat pump data template for one manufacturer. No AI is used here.

Inputs (paths in the manufacturer's config YAML):
  - the manufacturer's specs CSV
  - the MCS certificate export CSV
  - extraction JSONs made from the manufacturer's PDFs (checked by check_extraction.py)
  - the blank Spruce template

Outputs (in --out):
  - <Brand>_heat_pump_data.xlsx   the filled-in template
  - run_report.md                 what went in, what was held back and why, every conflict
  - provenance.csv                where every value written came from

Rules (numbers as in the brief):
  1  SCOPs only from the MCS export, written exactly as given; never from PDFs.
  2  No complete, valid MCS SCOPs -> no entry.
  3  20 capacity rows (5 flow x 4 outdoor) + defrost flag, else the entry is held back.
  4  Split systems: one entry per certified outdoor+indoor pairing; both model numbers;
     size/weight/sound/refrigerant from the outdoor unit.
  5  Name = brand + range + capacity, unique, identical on all three tabs.
  6  Nothing guessed: no interpolation, no defaults, no "fixing" bad source values.

Usage:
  python build_catalogue.py config/tarnwell.yaml --out ../output
"""
import argparse, csv, json, re, shutil
from copy import copy
from datetime import date, datetime
from pathlib import Path

import openpyxl
import yaml

MISSING = {"", "-", "n/a", "na", "none", "tbc", "?"}


# ----------------------------------------------------------------- helpers
def model_key(s) -> str:
    """' twm-06-r290' == 'TWM-06 R290' == 'TWM06R290'."""
    return re.sub(r"[^A-Z0-9]", "", str(s).upper())


def model_display(s) -> str:
    s = re.sub(r"\s+", " ", str(s).strip().upper())
    return re.sub(r"(?<=[A-Z0-9]) (?=[A-Z0-9])", "-", s)


def is_missing(s) -> bool:
    return str(s if s is not None else "").strip().lower() in MISSING


def to_float(s):
    m = re.search(r"-?\d+(?:[.,]\d+)?", str(s))
    return float(m.group(0).replace(",", ".")) if m else None


def parse_power_kw(s):
    v, u = to_float(s), str(s).strip().lower()
    if v is None:
        return None
    if re.search(r"kw\b", u):
        return v
    if re.search(r"(\d|\s)w\b", u):
        return v / 1000
    return None                     # unit unknown: don't guess


def parse_mass_kg(s):
    v, u = to_float(s), str(s).lower()
    return v if v is not None and "kg" in u else None


def parse_dims_mm(s, order):
    nums = [float(x.replace(",", ".")) for x in re.findall(r"\d+(?:[.,]\d+)?", str(s))]
    u = str(s).lower()
    factor = 10 if re.search(r"\bcm\b", u) else 1 if "mm" in u else 1000 if re.search(r"\bm\b", u) else None
    if len(nums) != 3 or factor is None:
        return None
    return {k: clean_num(round(v * factor, 1)) for k, v in zip(order, nums)}


def phase_text(s):
    v = to_float(s)
    return f"{int(v)} PH" if v in (1.0, 3.0) else None


def clean_num(v):
    if isinstance(v, float) and v.is_integer():
        return int(v)
    return v


def same(a, b) -> bool:
    if isinstance(a, (int, float)) and isinstance(b, (int, float)):
        return abs(float(a) - float(b)) < 1e-9
    return str(a).strip().lower() == str(b).strip().lower()


UNIT_CONVERSIONS = {  # (field, unit given) -> function to the template's unit
    ("nominal_flow_rate_lpm", "m3/h"): lambda v: round(v * 1000 / 60, 2),
}


class Run:
    def __init__(self):
        self.entries, self.held_back, self.conflicts, self.warnings, self.info, self.provenance = [], [], [], [], [], []

    def warn(self, m):
        if m not in self.warnings:
            self.warnings.append(m)

    def conflict(self, c):
        if c not in self.conflicts:
            self.conflicts.append(c)


# ----------------------------------------------------------------- specs CSV
def load_specs(path: Path, cols: dict, run: Run):
    products, indoor = {}, {}
    order = cols.get("dimensions_order", ["width", "height", "depth"])
    with path.open(newline="", encoding="utf-8-sig") as f:
        for i, row in enumerate(csv.DictReader(f), start=2):
            g = lambda k: (row.get(cols[k]) or "").strip() if cols.get(k) else ""
            if not any((v or "").strip() for v in row.values()):
                continue
            if is_missing(g("model_number")):
                run.warn(f"specs CSV line {i}: no model number, skipped")
                continue
            src = f"{path.name} line {i}"
            model = model_display(g("model_number"))
            if model != g("model_number"):
                run.info.append(f"{src}: model number '{g('model_number')}' tidied to '{model}'")
            typ = g("type").lower()
            if "indoor" in typ:
                indoor[model_key(model)] = {"model": model, "product_name": g("product_name"), "src": src}
                continue

            fields = {}

            def put(key, raw, parser):
                if is_missing(raw):
                    return
                v = parser(raw)
                if v is None:
                    run.warn(f"{src}: could not read {key} from '{raw}' (left blank)")
                else:
                    fields[key] = (v, src)

            put("refrigerant_type", g("refrigerant"), lambda s: s.upper())
            put("phase", g("phase"), phase_text)
            put("rated_capacity_kw", g("rated_capacity"), lambda s: clean_num(parse_power_kw(s)) if parse_power_kw(s) is not None else None)
            put("sound_power_db", g("sound_power"), lambda s: clean_num(to_float(s)) if to_float(s) is not None else None)
            put("weight_kg", g("weight"), lambda s: clean_num(parse_mass_kg(s)) if parse_mass_kg(s) is not None else None)
            if not is_missing(g("dimensions")):
                d = parse_dims_mm(g("dimensions"), order)
                if d is None:
                    run.warn(f"{src}: could not read dimensions '{g('dimensions')}' (left blank)")
                else:
                    fields.update({f"{k}_mm": (v, src) for k, v in d.items()})

            p = {"product_name": g("product_name"), "model": model, "type": g("type"), "fields": fields, "src": src,
                 "indoor_units": [model_display(x) for x in re.split(r"[;,+]", g("indoor_units")) if not is_missing(x)],
                 "is_split": "split" in typ}
            k = model_key(model)
            if k in products:   # duplicate row for the same model: keep agreeing values, drop disagreeing ones
                old = products[k]
                run.warn(f"{src}: {model} appears again in the specs CSV (first at {old['src']})")
                for fk, (v, s) in fields.items():
                    if fk in old["fields"] and not same(old["fields"][fk][0], v):
                        run.conflict({"entry": f"{p['product_name']} ({model})", "field": fk,
                                      "a": f"{old['fields'][fk][0]} ({old['fields'][fk][1]})", "b": f"{v} ({s})",
                                      "used": "neither - duplicate specs rows disagree"})
                        old["fields"][fk] = (None, "disputed")
                    elif fk not in old["fields"]:
                        old["fields"][fk] = (v, s)
                continue
            products[k] = p
    for p in products.values():
        p["fields"] = {k: v for k, v in p["fields"].items() if v[0] is not None}
    return products, indoor


# ----------------------------------------------------------------- extractions
def load_extractions(folder: Path, run: Run):
    """Newest revision of each document only; then merge each model's fields across
    documents, newest issue first. Disagreements between current documents are reported."""
    docs = {}
    for fp in sorted(folder.glob("*.json")):
        d = json.loads(fp.read_text())
        for u in d.get("units", []):
            bad = [k for k in u.get("fields", {}) if "scop" in k.lower()]
            if bad:
                raise SystemExit(f"{fp.name}: contains SCOP fields {bad}. SCOPs may only come from MCS (rule 1).")
        code = d.get("doc_code") or fp.stem
        prev = docs.get(code)
        if prev is None or (d.get("revision") or 0) > (prev.get("revision") or 0):
            if prev:
                run.info.append(f"{prev['source_file']} (rev {prev.get('revision')}) ignored: superseded by {d['source_file']} (rev {d.get('revision')})")
            docs[code] = d
        else:
            run.info.append(f"{d['source_file']} (rev {d.get('revision')}) ignored: superseded by {prev['source_file']} (rev {prev.get('revision')})")
    unsigned = [d["source_file"] for d in docs.values() if not d.get("checked_by") and d.get("units")]
    if unsigned:
        run.warn(f"{len(unsigned)} extraction file(s) not yet signed off by a person (checked_by empty): {', '.join(unsigned)}")

    units = {}
    for d in sorted(docs.values(), key=lambda x: str(x.get("issue_date") or ""), reverse=True):  # newest first
        for u in d.get("units", []):
            k = model_key(u["model_number"])
            rec = units.setdefault(k, {"model": model_display(u["model_number"]), "role": u.get("unit_role"),
                                       "product_name": u.get("product_name", ""), "fields": {}, "capacity": None})
            for fk, it in u.get("fields", {}).items():
                v = clean_num(it["value"])
                src = f"{d['source_file']} p{it['page']}"
                conv = UNIT_CONVERSIONS.get((fk, it.get("unit")))
                if it.get("unit") and not conv:
                    run.warn(f"{src}: {fk} given in '{it['unit']}', no conversion known (left blank)")
                    continue
                if conv:
                    src += f" ({it['value']} {it['unit']} converted)"
                    v = conv(it["value"])
                if fk in rec["fields"]:
                    if not same(rec["fields"][fk][0], v):
                        run.conflict({"entry": f"{rec['product_name']} ({rec['model']})", "field": fk,
                                      "a": f"{rec['fields'][fk][0]} ({rec['fields'][fk][1]})", "b": f"{v} ({src})",
                                      "used": f"{rec['fields'][fk][0]} (newer document)"})
                    continue
                rec["fields"][fk] = (v, src)
            if u.get("capacity") and rec["capacity"] is None:
                rec["capacity"] = (u["capacity"], d["source_file"])
    return units


# ----------------------------------------------------------------- MCS
def parse_mcs_models(raw: str, products: dict, known: set):
    """Return the list of model keys named in an MCS model string, or None."""
    k = model_key(raw)
    if k in products:
        return [k]
    parts = [p for p in re.split(r"\s*\+\s*|\s+with\s+|\s+and\s+|\s*&\s*|\s*;\s*|\s*,\s*|\s*/\s*", raw.strip(), flags=re.I) if p.strip()]
    keys = [model_key(p) for p in parts]
    if len(keys) > 1 and all(x in known for x in keys) and sum(x in products for x in keys) == 1:
        return keys
    return None


def load_mcs(path: Path, cols: dict, brand_contains: str, products: dict, known: set, cfg: dict, run: Run):
    rows = []
    pat = re.compile(cfg.get("scop_pattern", r"^\d+\.\d+$"))
    lo, hi = cfg.get("scop_range", [1.0, 8.0])
    with path.open(newline="", encoding="utf-8-sig") as f:
        reader = csv.DictReader(f)
        scop_cols = {}
        for h in reader.fieldnames:
            m = re.fullmatch(re.escape(cols["scop_prefix"]) + r"(\d+)" + re.escape(cols["scop_suffix"]), h.strip())
            if m:
                scop_cols[int(m.group(1))] = h
        for i, r in enumerate(reader, start=2):
            if brand_contains.lower() not in (r.get(cols["manufacturer"]) or "").lower():
                continue
            raw_model, raw_name = r[cols["model_number"]].strip(), r.get(cols["product_name"], "").strip()
            keys = parse_mcs_models(raw_model, products, known)
            if keys is None:
                keys = parse_mcs_models(raw_name, products, known)
                if keys is not None:
                    run.warn(f"MCS line {i} ({r[cols['certificate']]}): model number '{raw_model}' and product name "
                             f"'{raw_name}' look swapped in the export; matched on the product name column")
            scops = {t: (r.get(h) or "").strip() for t, h in scop_cols.items()}
            bad = [f"{t}°C='{v}'" for t, v in scops.items() if 35 <= t <= 55 and not (pat.match(v) and lo <= float(v) <= hi)]
            rows.append({"line": i, "cert": r[cols["certificate"]].strip(), "product_name": raw_name, "model_raw": raw_model,
                         "keys": keys, "scops_raw": scops, "bad_scops": bad,
                         "certified_from": (r.get(cols.get("certified_from", ""), "") or "").strip()})
    run.info.append(f"MCS export: {len(rows)} row(s) with manufacturer containing '{brand_contains}'")
    return rows


# ----------------------------------------------------------------- build
META_FIELDS = ["height_mm", "width_mm", "depth_mm", "weight_kg", "sound_power_db", "refrigerant_type",
               "refrigerant_quantity_kg", "rated_capacity_kw", "minimum_water_content_l", "nominal_flow_rate_lpm",
               "connection_size", "typical_primary_pipework_mm", "integral_expansion_vessel", "breaker_needed",
               "min_isolator_rating", "phase", "acceptable_antifreeze", "warranty", "coastal_location_restriction"]


def resolve_fields(product, unit, priority, run, label, indoor_unit=None, indoor_fields=()):
    out = {}
    for k in META_FIELDS:
        cands = {}
        if k in product["fields"]:
            cands["specs"] = product["fields"][k]
        if unit and k in unit["fields"]:
            cands["pdf"] = unit["fields"][k]
        if not cands and indoor_unit and k in indoor_fields and k in indoor_unit["fields"]:
            cands["pdf"] = (indoor_unit["fields"][k][0], indoor_unit["fields"][k][1] + " (indoor unit)")
        if not cands:
            continue
        chosen = next((s for s in priority if s in cands), next(iter(cands)))
        out[k] = cands[chosen]
        if len(cands) > 1 and not same(cands["specs"][0], cands["pdf"][0]):
            run.conflict({"entry": label, "field": k, "a": f"specs CSV: {cands['specs'][0]} ({cands['specs'][1]})",
                          "b": f"PDF: {cands['pdf'][0]} ({cands['pdf'][1]})", "used": f"{chosen}: {cands[chosen][0]}"})
    return out


def range_and_variant(name: str, drop_words):
    for w in drop_words:
        name = re.sub(rf"\b{re.escape(w)}\b", "", name, flags=re.I)
    name = re.sub(r"\s+", " ", name).strip()
    m = re.match(r"^(.*?)\s+\d+(?:[.,]\d+)?\s*(?:kW)?\b\s*(.*)$", name, re.I)
    return (m.group(1).strip(), m.group(2).strip()) if m else (name, "")


def capacity_lookup(cap):
    """(flow, outdoor) -> kW for either table orientation."""
    out = {}
    if cap.get("layout", "flow_rows") == "flow_rows":
        for fl, vals in cap["rows"].items():
            for ot, v in zip(cap["outdoor_temps"], vals):
                out[(int(fl), int(ot))] = v
    else:
        for ot, vals in cap["rows"].items():
            for fl, v in zip(cap["flow_temps"], vals):
                out[(int(fl), int(ot))] = v
    return out


def build(cfg: dict, base: Path, run: Run):
    inp = {k: (base / v).resolve() for k, v in cfg["inputs"].items()}
    brand = cfg["brand"]
    flows, outs = cfg["capacity"]["flow_temps"], cfg["capacity"]["outdoor_temps"]
    products, indoor = load_specs(inp["specs_csv"], cfg["specs_columns"], run)
    units = load_extractions(inp["extracted_dir"], run)

    for k, u in units.items():   # units known only from PDFs
        if u["role"] == "indoor":
            indoor.setdefault(k, {"model": u["model"], "product_name": u["product_name"], "src": "PDF"})
        elif k not in products:
            products[k] = {"product_name": u["product_name"], "model": u["model"], "type": u["role"], "fields": {},
                           "src": "PDF only", "indoor_units": [], "is_split": u["role"] == "outdoor"}
            run.warn(f"{u['model']} ({u['product_name']}) is in the PDFs but not in the specs CSV")
    for p in products.values():
        for m in p["indoor_units"]:
            indoor.setdefault(model_key(m), {"model": m, "product_name": m, "src": p["src"]})
    known = set(products) | set(indoor)

    mcs = load_mcs(inp["mcs_csv"], cfg["mcs_columns"], cfg["mcs_manufacturer_contains"], products, known, cfg, run)
    for r in mcs:
        if r["keys"] is None:
            run.warn(f"MCS certificate {r['cert']} ('{r['product_name']}', '{r['model_raw']}', line {r['line']}) "
                     f"matches no product in the specs CSV or PDFs, so it can't be entered")

    drop = cfg.get("name_drop_words", [])
    candidates = []
    for k, p in sorted(products.items(), key=lambda kv: kv[1]["model"]):
        label = f"{p['product_name']} ({p['model']})"
        unit = units.get(k)
        base_fields = resolve_fields(p, unit, cfg["source_priority"], run, label)
        hits = [r for r in mcs if r["keys"] and k in r["keys"]]
        if not hits:
            run.held_back.append((label, "No MCS certificate in the export (rule 2)"))
            continue

        pairings = {}
        for r in hits:
            pairings.setdefault(tuple(x for x in r["keys"] if x != k), []).append(r)

        for ind, rows in sorted(pairings.items()):
            ind_models = [indoor[x]["model"] for x in ind]
            plabel = label + "".join(f" + {m}" for m in ind_models)
            certs = ", ".join(r["cert"] for r in rows)
            if p["is_split"] and not ind:
                run.held_back.append((plabel, f"Split outdoor unit, but MCS {certs} names no indoor unit (rule 4)"))
                continue
            if ind and p["indoor_units"] and any(m not in p["indoor_units"] for m in ind_models):
                run.warn(f"{plabel}: indoor unit not in the specs' compatible list {p['indoor_units']}")

            bad = [f"{r['cert']}: {', '.join(r['bad_scops'])}" for r in rows if r["bad_scops"]]
            if bad:
                run.held_back.append((plabel, f"MCS SCOPs missing or not valid ({'; '.join(bad)}). Not corrected: "
                                              f"MCS must fix the certificate (rules 1, 2, 6)"))
                continue
            if len({tuple(sorted(r["scops_raw"].items())) for r in rows}) > 1:
                run.held_back.append((plabel, f"MCS rows {certs} give different SCOPs; needs a person"))
                continue
            scops = rows[0]["scops_raw"]
            seq = [float(scops[t]) for t in range(35, 56)]
            if any(b > a for a, b in zip(seq, seq[1:])):
                run.warn(f"{plabel}: MCS SCOPs rise with flow temperature somewhere between 35 and 55 °C - check certificate {certs}")
            for r in rows:
                try:
                    if datetime.strptime(r["certified_from"], "%d/%m/%Y").date() > date.today():
                        run.warn(f"{plabel}: certificate {r['cert']} only valid from {r['certified_from']}")
                except ValueError:
                    pass

            iu = units.get(ind[0]) if ind else None
            fields = (resolve_fields(p, unit, cfg["source_priority"], run, plabel, iu, cfg.get("indoor_unit_fields", []))
                      if ind else base_fields)

            if "rated_capacity_kw" not in fields:
                run.held_back.append((plabel, "No rated capacity in any file, so the name can't be built (rule 5)"))
                continue

            cap_rec = unit["capacity"] if unit else None
            why, cap_rows = None, []
            if not cap_rec:
                why = "No capacity table in the pack (rule 3)"
            else:
                cap, src = cap_rec
                grid = capacity_lookup(cap)
                d = cap.get("includes_defrost")
                if d is None:
                    why = "Capacity table doesn't say whether defrost is included (rule 3)"
                miss = [f"{fl}/{ot}" for fl in flows for ot in outs if (fl, ot) not in grid]
                if miss:
                    why = why or f"Capacity table lacks flow/outdoor points {miss} (rule 3; no interpolation)"
                cap_rows = [(fl, ot, grid[(fl, ot)], "Yes" if d else "No", f"{src} p{cap['page']}")
                            for fl in flows for ot in outs if (fl, ot) in grid]
            if why and cfg["capacity"].get("hold_back_if_incomplete", True):
                run.held_back.append((plabel, why))
                continue

            rng, variant = range_and_variant(p["product_name"] or (unit or {}).get("product_name", ""), drop)
            candidates.append({"product": p, "indoor": ind_models, "mcs": rows, "scops": scops, "fields": fields,
                               "capacity": cap_rows, "range": rng, "variant": variant, "label": plabel})

    # rule 5
    for c in candidates:
        c["name"] = f"{brand} {c['range']} {c['fields']['rated_capacity_kw'][0]:g}kW" + (f" {c['variant']}" if c["variant"] else "")
    groups = {}
    for c in candidates:
        groups.setdefault(c["name"], []).append(c)
    for name, g in groups.items():
        if len(g) > 1:
            by_indoor = len({tuple(c["indoor"]) for c in g}) == len(g) and all(c["indoor"] for c in g)
            for c in g:
                c["name"] = f"{name} + {' + '.join(c['indoor'])}" if by_indoor else f"{name} ({c['product']['model']})"
            run.info.append(f"'{name}' fits {len(g)} entries; made unique as {[c['name'] for c in g]}")
    assert len({c["name"] for c in candidates}) == len(candidates), "names not unique"
    candidates.sort(key=lambda c: (c["range"].lower(), c["fields"]["rated_capacity_kw"][0], c["name"]))
    run.entries = candidates
    return inp


# ----------------------------------------------------------------- writing
def norm_header(h):
    return re.sub(r"\s+", " ", str(h or "")).strip().lower()


def table_layout(ws):
    t = next(iter(ws.tables.values()))
    c0, r0, c1, r1 = openpyxl.utils.cell.range_boundaries(t.ref)
    return t, r0, r1, c0, c1, {norm_header(ws.cell(r0, c).value): c for c in range(c0, c1 + 1)}


def write_rows(ws, rows, fmt=None):
    t, hdr, end, c0, c1, headers = table_layout(ws)
    styles = {c: ws.cell(hdr + 1, c) for c in range(c0, c1 + 1)}
    for r in range(hdr + 1, max(end, hdr + len(rows)) + 1):
        for c in range(c0, c1 + 1):
            ws.cell(r, c).value = None
    for i, row in enumerate(rows):
        r = hdr + 1 + i
        if r > end:
            for c in range(c0, c1 + 1):
                if styles[c].has_style:
                    ws.cell(r, c)._style = copy(styles[c]._style)
        for h, v in row.items():
            cell = ws.cell(r, headers[norm_header(h)])
            cell.value = v
            if fmt and h in fmt:
                cell.number_format = fmt[h]
    L = openpyxl.utils.get_column_letter
    t.ref = f"{L(c0)}{hdr}:{L(c1)}{max(end, hdr + len(rows))}"
    if t.autoFilter:
        t.autoFilter.ref = t.ref


def decimals_format(raw):
    d = len(raw.split(".")[1]) if "." in raw else 0
    return "0" if d == 0 else "0." + "0" * d


META_COLS = {"height_mm": "height mm", "width_mm": "width mm", "depth_mm": "depth mm", "weight_kg": "weight kg",
             "sound_power_db": "erp sound power level dB A", "refrigerant_type": "refrigerant type",
             "refrigerant_quantity_kg": "refrigerant quantity kg", "rated_capacity_kw": "rated capacity kW",
             "minimum_water_content_l": "minimum water content litres", "nominal_flow_rate_lpm": "nominal flow rate l per min",
             "connection_size": "connection size", "typical_primary_pipework_mm": "typical primary pipework size mm",
             "integral_expansion_vessel": "integral expansion vessel capacity", "breaker_needed": "breaker needed",
             "min_isolator_rating": "min isolator rating", "phase": "Phase", "acceptable_antifreeze": "acceptable antifreeze",
             "warranty": "warranty", "coastal_location_restriction": "coastal location restriction"}


def write_outputs(cfg, inp, run, out: Path):
    out.mkdir(parents=True, exist_ok=True)
    xlsx = out / f"{cfg['brand']}_heat_pump_data.xlsx"
    shutil.copyfile(inp["template"], xlsx)
    wb = openpyxl.load_workbook(xlsx)
    P = run.provenance
    meta, scop_rows, scop_fmt, cap = [], [], {}, []
    for e in run.entries:
        n = e["name"]
        model = " + ".join([e["product"]["model"]] + e["indoor"])
        certs = ", ".join(r["cert"] for r in e["mcs"])
        m0 = e["mcs"][0]
        row = {"brand": cfg["brand"], "range": e["range"], "name": n, "model number": model, "mcs certificate numbers": certs}
        P += [(n, "meta data", "brand", cfg["brand"], "config"),
              (n, "meta data", "range", e["range"], f"product name '{e['product']['product_name']}' ({e['product']['src']})"),
              (n, "meta data", "name", n, "built: brand + range + rated capacity"),
              (n, "meta data", "model number", model, f"specs/PDF model numbers; MCS line {m0['line']} reads '{m0['model_raw']}'"),
              (n, "meta data", "mcs certificate numbers", certs, f"MCS export line {m0['line']}")]
        for k, col in META_COLS.items():
            if k in e["fields"]:
                v, src = e["fields"][k]
                row[col] = v
                P.append((n, "meta data", col, v, src))
        meta.append(row)
        srow = {"name combined": n}
        for t in range(35, 56):
            raw = e["scops"][t]
            srow[str(t)] = float(raw)
            scop_fmt[str(t)] = decimals_format(raw)
            P.append((n, "SCOPs", str(t), raw, f"MCS {m0['cert']} line {m0['line']}"))
        scop_rows.append(srow)
        for fl, ot, kw, defrost, src in e["capacity"]:
            cap.append({"Flow temp": fl, "Exterior temp": ot, "name combined": n, "capacity kW": kw, "Includes defrost?": defrost})
            P.append((n, "Capacity", f"flow {fl} / outdoor {ot}", kw, src))
            P.append((n, "Capacity", f"flow {fl} / outdoor {ot} includes defrost", defrost, src))
    write_rows(wb["meta data"], meta)
    write_rows(wb["SCOPs"], scop_rows, scop_fmt)
    write_rows(wb["Capacity"], cap)
    wb.save(xlsx)
    verify(xlsx, run, cfg)
    with (out / "provenance.csv").open("w", newline="") as f:
        w = csv.writer(f)
        w.writerow(["name", "tab", "field", "value", "source"])
        w.writerows(P)
    write_report(out / "run_report.md", cfg, run, xlsx)
    return xlsx


def verify(xlsx, run, cfg):
    """Re-open the saved workbook and check the rules against what is really in it."""
    wb = openpyxl.load_workbook(xlsx)
    names = {}
    for tab, col in (("meta data", "name"), ("SCOPs", "name combined"), ("Capacity", "name combined")):
        ws = wb[tab]
        _, hdr, end, _, _, h = table_layout(ws)
        names[tab] = [ws.cell(r, h[col]).value for r in range(hdr + 1, end + 1) if ws.cell(r, h[col]).value]
    want = len(cfg["capacity"]["flow_temps"]) * len(cfg["capacity"]["outdoor_temps"])
    probs = []
    if len(set(names["meta data"])) != len(names["meta data"]):
        probs.append("duplicate names on meta data")
    if not (set(names["meta data"]) == set(names["SCOPs"]) == set(names["Capacity"])) or len(names["SCOPs"]) != len(names["meta data"]):
        probs.append("names differ between tabs")
    for n in names["meta data"]:
        if names["Capacity"].count(n) != want:
            probs.append(f"{n}: {names['Capacity'].count(n)} capacity rows, expected {want}")
    ws = wb["SCOPs"]
    _, hdr, end, _, _, h = table_layout(ws)
    by = {e["name"]: e for e in run.entries}
    for r in range(hdr + 1, end + 1):
        n = ws.cell(r, h["name combined"]).value
        if n:
            for t in range(35, 56):
                if float(by[n]["scops"][t]) != ws.cell(r, h[str(t)]).value:
                    probs.append(f"{n}: SCOP {t} differs from MCS")
    if probs:
        raise SystemExit("Output failed its own checks:\n  " + "\n  ".join(probs))
    run.info.append(f"Output re-opened and checked: {len(names['meta data'])} entries; names identical on all tabs; "
                    f"{want} capacity rows each; every SCOP equals the MCS export")


def write_report(path, cfg, run, xlsx):
    n = len(run.entries)
    L = [f"# {cfg['brand']} catalogue run - {date.today().isoformat()}", "", f"Output: `{xlsx.name}`", "",
         f"**{n} entr{'y' if n == 1 else 'ies'} written, {len(run.held_back)} held back, "
         f"{len(run.conflicts)} source conflict(s), {len(run.warnings)} warning(s).**", "", "## Written", ""]
    L += [f"- {e['name']} - {' + '.join([e['product']['model']] + e['indoor'])} - MCS {', '.join(r['cert'] for r in e['mcs'])}"
          f" - capacity {'incl.' if e['capacity'][0][3] == 'Yes' else 'excl.'} defrost" for e in run.entries] or ["- none"]
    L += ["", "## Held back (not in the template)", ""] + ([f"- **{l}**: {w}" for l, w in run.held_back] or ["- none"])
    L += ["", "## Conflicts between sources", ""]
    L += [f"- {c['entry']} / {c['field']}: {c['a']} vs {c['b']} -> used {c['used']}" for c in run.conflicts] or ["- none"]
    L += ["", "## Warnings - need a person", ""] + ([f"- {w}" for w in run.warnings] or ["- none"])
    L += ["", "## Notes", ""] + [f"- {i}" for i in run.info] + [""]
    path.write_text("\n".join(L))


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("config", type=Path)
    ap.add_argument("--out", type=Path, default=Path("output"))
    a = ap.parse_args()
    cfg = yaml.safe_load(a.config.read_text())
    run = Run()
    inp = build(cfg, a.config.parent, run)
    xlsx = write_outputs(cfg, inp, run, a.out)
    print((a.out / "run_report.md").read_text())
    print(f"Wrote {xlsx}")


if __name__ == "__main__":
    main()
