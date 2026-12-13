#!/usr/bin/env python3
"""
Check AI extraction files against the PDFs they came from. No AI involved.

For every extracted value it confirms that the quoted evidence is really on the cited
page, and that the value itself appears in that evidence. Statuses:

  VERIFIED      evidence found in the PDF's text layer, value inside it
  OCR-VERIFIED  page is a scan: evidence and value found in Tesseract OCR of the page
  CONFIRM       evidence found, but the value is reworded ("20A Type C MCB" from
                "Circuit breaker, type C MCB A 20") - glance at it
  NEEDS HUMAN   value was read from an image (drawing label, scan the OCR can't read):
                a person must look at the page, then add "confirmed_by_eye" to the field
  EYE-CHECKED   a person recorded "confirmed_by_eye" for that value
  NOT FOUND     the page has a text layer and the evidence isn't on it: an extraction
                error until proven otherwise

Capacity tables are checked row by row (all numbers in order). Any SCOP in an
extraction is rejected (rule 1).

Usage:
  python check_extraction.py <extraction.json>... <pdf_folder> [--report out.csv]
Exit code 1 if anything is NOT FOUND or a SCOP is present.
"""
import argparse, csv, json, re, subprocess, sys, tempfile
from pathlib import Path


def norm(s: str) -> str:
    s = str(s).replace("−", "-").replace("–", "-").replace(" ", " ")
    return re.sub(r"\s+", " ", s).strip()


def loose(s: str) -> str:
    """For OCR text: lower case, unify x/×, keep letters, digits, . / % and spaces."""
    s = norm(s).lower().replace("×", "x").replace("«", "x")
    s = re.sub(r"[^a-z0-9.%/ ]", " ", s)
    return re.sub(r"\s+", " ", s).strip()


def text_pages(pdf: Path) -> list[str]:
    raw = subprocess.run(["pdftotext", "-layout", str(pdf), "-"], capture_output=True, text=True, check=True).stdout
    return [norm(p) for p in raw.split("\f")]


def ocr_page(pdf: Path, n: int) -> str:
    """OCR one page; tries 0/90/270 degrees and keeps the reading with most dictionary-like words."""
    try:
        from PIL import Image
    except ImportError:
        return ""
    with tempfile.TemporaryDirectory() as td:
        subprocess.run(["pdftoppm", "-r", "300", "-png", "-f", str(n), "-l", str(n), str(pdf), f"{td}/p"], check=True)
        img = next(Path(td).glob("p*.png"))
        best = ""
        for rot in (0, -90, 90):
            f = Path(td) / f"r{rot}.png"
            Image.open(img).rotate(rot, expand=True).save(f)
            t = subprocess.run(["tesseract", str(f), "-", "--psm", "6"], capture_output=True, text=True).stdout
            if len(re.findall(r"\b[a-zA-Z]{4,}\b", t)) > len(re.findall(r"\b[a-zA-Z]{4,}\b", best)):
                best = t
        return best


def value_forms(v) -> set[str]:
    if isinstance(v, bool):
        return {str(v)}
    if isinstance(v, (int, float)):
        f = float(v)
        return {f"{f:g}", f"{f:.1f}", f"{f:.2f}", str(v)}
    return {norm(str(v))}


def number_in(forms, text) -> bool:
    return any(re.search(rf"(?<![\d.]){re.escape(f)}(?![\d])", text) for f in forms)


def check(extraction: Path, pdf_dir: Path):
    doc = json.loads(extraction.read_text())
    pdf = pdf_dir / doc["source_file"]
    pages = text_pages(pdf)
    ocr = {}
    rows, scop_hits = [], []

    def scanned(n):
        return len(pages[n - 1]) < 40 if 1 <= n <= len(pages) else False

    def ocr_text(n):
        if n not in ocr:
            ocr[n] = loose(ocr_page(pdf, n))
        return ocr[n]

    def status_for(evidence, value, page, item):
        if item.get("confirmed_by_eye"):
            return "EYE-CHECKED"
        ev = norm(evidence)
        if scanned(page):
            lev = loose(ev)
            if lev and lev in ocr_text(page) and (value is None or number_in(value_forms(value), lev)
                                                   or loose(str(value)) in lev):
                return "OCR-VERIFIED"
            return "NEEDS HUMAN"
        if ev in pages[page - 1]:
            if item.get("from_image"):
                # evidence for drawn labels is just the number: present somewhere is not proof
                return "NEEDS HUMAN"
            if value is None or number_in(value_forms(value), ev) or norm(str(value)) in ev:
                return "VERIFIED"
            return "CONFIRM"
        return "NEEDS HUMAN" if item.get("from_image") else "NOT FOUND"

    for unit in doc["units"]:
        model = unit["model_number"]
        for key, item in unit.get("fields", {}).items():
            if "scop" in key.lower():
                scop_hits.append(f"{model}.{key}")
                continue
            st = status_for(item["evidence"], item["value"], item["page"], item)
            rows.append([doc["source_file"], model, key, item["value"], item["page"], st, item.get("note", "")])

        cap = unit.get("capacity")
        if cap:
            p = cap["page"]
            st = status_for(cap.get("defrost_evidence", ""), None, p, cap)
            rows.append([doc["source_file"], model, "capacity includes_defrost", cap.get("includes_defrost"), p, st, ""])
            label = cap.get("row_label", "{t} °C")
            width = len(cap["flow_temps"] if cap.get("layout") == "outdoor_rows" else cap["outdoor_temps"])
            for key, vals in cap["rows"].items():
                if len(vals) != width:
                    rows.append([doc["source_file"], model, f"capacity row {key}", vals, p, "NOT FOUND", "row length != header"])
                    continue
                line = label.format(t=key) + " " + " ".join(f"{v:.1f}" for v in vals)
                st = status_for(line, None, p, cap)
                rows.append([doc["source_file"], model, f"capacity row {key}", " ".join(map(str, vals)), p, st, ""])

    if "revision_note" in doc:
        r = doc["revision_note"]
        rows.append([doc["source_file"], "-", "revision_note", r["evidence"][:60], r["page"],
                     status_for(r["evidence"], None, r["page"], r), ""])
    return doc, rows, scop_hits


STATUSES = ("VERIFIED", "OCR-VERIFIED", "CONFIRM", "EYE-CHECKED", "NEEDS HUMAN", "NOT FOUND")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("paths", nargs="+", type=Path, help="extraction JSONs, then the PDF folder")
    ap.add_argument("--report", type=Path)
    ap.add_argument("--quiet", action="store_true", help="only print the per-file summary")
    a = ap.parse_args()
    *extractions, pdf_dir = a.paths

    all_rows, bad = [], False
    for ex in extractions:
        doc, rows, scop = check(ex, pdf_dir)
        all_rows += rows
        counts = {s: n for s in STATUSES if (n := sum(r[5] == s for r in rows))}
        print(f"{ex.name}: {counts or 'no values'}  signed off by: {doc.get('checked_by') or 'NOBODY YET'}")
        if not a.quiet:
            for r in rows:
                if r[5] not in ("VERIFIED", "OCR-VERIFIED"):
                    print(f"   {r[5]:11} {r[1]} {r[2]} = {r[3]} (p{r[4]}) {r[6]}")
        if scop:
            print(f"   REJECTED: SCOP values in extraction (rule 1): {scop}")
            bad = True
        bad |= counts.get("NOT FOUND", 0) > 0
    if a.report:
        with a.report.open("w", newline="") as f:
            w = csv.writer(f)
            w.writerow(["file", "model", "field", "value", "page", "status", "note"])
            w.writerows(all_rows)
    sys.exit(1 if bad else 0)


if __name__ == "__main__":
    main()
