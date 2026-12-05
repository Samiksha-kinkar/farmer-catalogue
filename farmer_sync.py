#!/usr/bin/env python3
"""
farmer_sync.py - update a Product catalogue from a Farmer Extract.

For every farmer row that can be matched to a catalogue product it
  * overwrites Sale Price (catalogue column `price`)
  * overwrites MRP        (catalogue column `mrp_price`)
  * adds delivered stock to the existing stock
and leaves every other cell of the catalogue untouched.

Rows that are not matched confidently are NOT written to the catalogue; they are
reported (Unmatched / Manual Review sheets) so a person can decide.

Usage:
    python farmer_sync.py --product Product_Details_XL.xls --farmer Farmer_Extract_XL.xls --out-dir output

Only dependencies: pandas, openpyxl (LibreOffice is used only if a genuine
legacy binary .xls has to be converted).
"""
from __future__ import annotations

import argparse
import hashlib
import json
import logging
import re
import shutil
import subprocess
import sys
import tempfile
import unicodedata
import zipfile
from dataclasses import dataclass, field
from difflib import SequenceMatcher
from pathlib import Path
from typing import Any, Optional

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

log = logging.getLogger("farmer_sync")
DEFAULT_CONFIG = Path(__file__).with_name("config.json")


# --------------------------------------------------------------------------- #
# Generic helpers
# --------------------------------------------------------------------------- #
def load_config(path: Optional[Path]) -> dict:
    with open(path or DEFAULT_CONFIG, encoding="utf-8") as fh:
        return json.load(fh)


def sha256(path: Path) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as fh:
        for chunk in iter(lambda: fh.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def ensure_xlsx(path: Path, workdir: Path) -> Path:
    """Return a path openpyxl can open. The extension is not trusted: files named
    .xls are frequently .xlsx inside (as in this assignment). A real legacy
    binary .xls is converted with LibreOffice."""
    if not path.exists():
        raise FileNotFoundError(f"File not found: {path}")
    if zipfile.is_zipfile(path):
        out = workdir / (path.stem + ".xlsx")
        shutil.copyfile(path, out)
        return out
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice:
        raise RuntimeError(f"{path.name} is a legacy binary .xls and LibreOffice is not installed to convert it. "
                           "Please save it as .xlsx and retry.")
    subprocess.run([soffice, "--headless", "--convert-to", "xlsx", "--outdir", str(workdir), str(path)],
                   check=True, capture_output=True, timeout=180)
    out = workdir / (path.stem + ".xlsx")
    if not out.exists():
        raise RuntimeError(f"Conversion of {path.name} failed")
    return out


def norm_header(s: Any) -> str:
    return re.sub(r"[^a-z0-9]+", " ", str(s or "").lower()).strip()


def find_columns(header: list, aliases: dict[str, list[str]], required: list[str], what: str) -> dict[str, int]:
    """Map logical field -> 0-based column index using exact, then fuzzy, header match."""
    norm = [norm_header(h) for h in header]
    found: dict[str, int] = {}
    for field_name, names in aliases.items():
        names_n = [norm_header(n) for n in names]
        idx = next((i for i, h in enumerate(norm) if h in names_n and i not in found.values()), None)
        if idx is None:  # fuzzy fallback for typos / renamed headers
            best, best_i = 0.0, None
            for i, h in enumerate(norm):
                if not h or i in found.values():
                    continue
                r = max(SequenceMatcher(None, h, n).ratio() for n in names_n)
                if r > best:
                    best, best_i = r, i
            if best >= 0.85:
                idx = best_i
        if idx is not None:
            found[field_name] = idx
    missing = [f for f in required if f not in found]
    if missing:
        raise ValueError(f"{what}: could not find required column(s) {missing}. Headers seen: {header}")
    return found


def find_header_row(ws, aliases: dict[str, list[str]], scan: int = 15) -> int:
    """1-based index of the row that looks most like a header."""
    all_names = {norm_header(n) for v in aliases.values() for n in v}
    best, best_row = -1, 1
    for r, row in enumerate(ws.iter_rows(min_row=1, max_row=scan, values_only=True), start=1):
        hits = sum(1 for c in row if norm_header(c) in all_names)
        if hits > best:
            best, best_row = hits, r
    return best_row


def to_number(v: Any) -> Optional[float]:
    """Tolerant numeric parser: handles '₹1,250', ' 45 ', '45 kg', '', None, 'NA'. Returns None if unusable."""
    if v is None:
        return None
    if isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return None if v != v else float(v)
    s = str(v).strip().replace(",", "")
    if s.lower() in {"", "na", "n/a", "nan", "null", "none", "-", "--"}:
        return None
    m = re.search(r"-?\d+(?:\.\d+)?", s)
    return float(m.group()) if m else None


def clean_number(x: float):
    """Write whole numbers as int so the sheet keeps its original look."""
    return int(x) if float(x).is_integer() else round(float(x), 4)


# --------------------------------------------------------------------------- #
# Text normalisation & product-name scoring
# --------------------------------------------------------------------------- #
class Normalizer:
    def __init__(self, cfg: dict):
        self.stop = set(cfg["stopwords"])
        self.weak = cfg.get("weak_tokens", {})
        self.fuzzy = cfg["thresholds"]["fuzzy_token"]
        self.canon: dict[str, str] = {}
        self.phrases: list[tuple[re.Pattern, str]] = []
        for canonical, alts in cfg.get("synonyms", {}).items():
            for alt in alts:
                alt_n = alt.lower().strip()
                if " " in alt_n:
                    self.phrases.append((re.compile(r"\b" + re.escape(alt_n) + r"\b"), canonical))
                else:
                    self.canon[self._stem(alt_n)] = canonical
            self.canon[self._stem(canonical)] = canonical

    @staticmethod
    def _stem(t: str) -> str:
        if len(t) > 4 and t.endswith("ies"):
            return t[:-3] + "y"
        if len(t) > 4 and t.endswith("ves"):
            return t[:-3] + "f"          # leaves -> leaf
        if len(t) > 4 and t.endswith("oes"):
            return t[:-2]                # tomatoes -> tomato
        if len(t) > 3 and t.endswith("s") and not t.endswith("ss"):
            return t[:-1]
        return t

    def _tokens(self, text: str) -> list[str]:
        text = unicodedata.normalize("NFKC", text or "").lower()
        for pat, canonical in self.phrases:
            text = pat.sub(canonical, text)
        out = []
        for raw in re.findall(r"[a-z\u0900-\u097f]+", text):   # drops digits / punctuation
            if raw in self.stop:
                continue
            t = self.canon.get(self._stem(raw), self._stem(raw))
            if t not in self.stop:
                out.append(t)
        return out

    def weighted(self, name: str, paren_weight: float = 1.0) -> dict[str, float]:
        """token -> weight. Text inside brackets counts for less when `paren_weight` < 1
        (it is usually a qualifier, e.g. '(For Curry)')."""
        name = unicodedata.normalize("NFKC", name or "")
        inside = " ".join(re.findall(r"\(([^)]*)\)", name))
        outside = re.sub(r"\([^)]*\)", " ", name)
        res: dict[str, float] = {}
        for t in self._tokens(outside):
            res[t] = max(res.get(t, 0), self.weak.get(t, 1.0))
        for t in self._tokens(inside):
            if t not in res:
                res[t] = self.weak.get(t, 1.0) * paren_weight
        return res

    def token_sim(self, a: str, b: str) -> float:
        if a == b:
            return 1.0
        if min(len(a), len(b)) < 4:
            return 0.0
        r = SequenceMatcher(None, a, b).ratio()
        return r if r >= self.fuzzy else 0.0

    def score(self, f: dict[str, float], c: dict[str, float]) -> float:
        """0..1 similarity. Order-independent. Combines
        coverage  - how much of the farmer name is found in the catalogue name (typo tolerant)
        precision - how much of the catalogue name is explained by the farmer name (punishes extras)
        sequence  - character-level similarity of the sorted token strings."""
        if not f or not c:
            return 0.0
        cov_num, matched_c = 0.0, {}
        for ft, fw in f.items():
            best, best_ct = 0.0, None
            for ct in c:
                s = self.token_sim(ft, ct)
                if s > best:
                    best, best_ct = s, ct
            cov_num += fw * best
            if best_ct is not None:
                matched_c[best_ct] = max(matched_c.get(best_ct, 0), best)
        coverage = cov_num / sum(f.values())
        precision = sum(c[t] * s for t, s in matched_c.items()) / sum(c.values())
        seq = SequenceMatcher(None, " ".join(sorted(f)), " ".join(sorted(c))).ratio()
        return 0.60 * coverage + 0.25 * precision + 0.15 * seq


# --------------------------------------------------------------------------- #
# Pack-size / variant resolution
# --------------------------------------------------------------------------- #
UNIT_MAP = {
    "g": ("mass", 1), "gm": ("mass", 1), "gms": ("mass", 1), "gram": ("mass", 1), "grams": ("mass", 1),
    "kg": ("mass", 1000), "kgs": ("mass", 1000), "kilo": ("mass", 1000),
    "ml": ("volume", 1), "l": ("volume", 1000), "ltr": ("volume", 1000), "litre": ("volume", 1000), "liter": ("volume", 1000),
    "piece": ("count", 1), "pieces": ("count", 1), "pc": ("count", 1), "pcs": ("count", 1),
    "bundle": ("count", 1), "bunch": ("count", 1), "punnet": ("count", 1), "pack": ("count", 1), "dozen": ("count", 12),
}


def unit_info(unit: Any) -> Optional[tuple[str, float]]:
    u = re.sub(r"[^a-z]", "", str(unit or "").lower())
    if u in UNIT_MAP:
        return UNIT_MAP[u]
    m = re.fullmatch(r"\d+(gm|g|kg|ml|ltr|l)", str(unit or "").lower().replace(" ", ""))  # e.g. '250gm'
    return UNIT_MAP.get(m.group(1)) if m else None


@dataclass
class Measure:
    kind: str                # mass / volume / count
    lo: float                # base units (g, ml, count)
    hi: float

    def matches(self, other: "Measure", tol: float) -> bool:
        if self.kind != other.kind:
            return False
        # intervals overlap after widening this one by the tolerance
        return self.lo * (1 - tol) <= other.hi and other.lo <= self.hi * (1 + tol)


RANGE_RE = re.compile(r"(\d+(?:\.\d+)?)\s*-\s*(\d+(?:\.\d+)?)\s*(kg|gm|gms|g|ml|ltr|l)\b", re.I)
QTY_UNIT_RE = re.compile(r"(\d+(?:\.\d+)?)\s*(kg|gm|gms|g|ml|ltr|l)\b", re.I)


def farmer_measure(pack_size: Optional[float], unit: Any) -> Optional[Measure]:
    ui = unit_info(unit)
    if not ui or not pack_size or pack_size <= 0:
        return None
    return Measure(ui[0], pack_size * ui[1], pack_size * ui[1])


def child_measures(quantity: Any, unit: Any, child_name: str) -> list[Measure]:
    """All pack measures we can read for a catalogue child row: from quantity+unit and from
    any weight/volume written in the child name ('450-550 gm', '250 gm')."""
    out: list[Measure] = []
    q, ui = to_number(quantity), unit_info(unit)
    if q is not None and ui:
        out.append(Measure(ui[0], q * ui[1], q * ui[1]))
    name = str(child_name or "")
    m = RANGE_RE.search(name)
    if m:
        k, f = UNIT_MAP[m.group(3).lower()]
        out.append(Measure(k, float(m.group(1)) * f, float(m.group(2)) * f))
    else:
        m = QTY_UNIT_RE.search(name)
        if m:
            k, f = UNIT_MAP[m.group(2).lower()]
            out.append(Measure(k, float(m.group(1)) * f, float(m.group(1)) * f))
    return out


# --------------------------------------------------------------------------- #
# Data containers
# --------------------------------------------------------------------------- #
@dataclass
class ProductRow:
    row: int                       # Excel row number
    parent: str
    child: str
    item_code: str
    price: Any
    mrp: Any
    stock: Any
    quantity: Any
    unit: Any
    category: str
    subcategory: str
    status: str


@dataclass
class FarmerRow:
    row: int
    name: str
    category: str
    delivered: Optional[float]
    unit: str
    pack_size: Optional[float]
    pack_count: Optional[float]
    sale_price: Optional[float]
    mrp: Optional[float]
    raw: dict = field(default_factory=dict)


@dataclass
class Group:
    """A catalogue 'parent' product with its pack variants."""
    parent: str
    rows: list[ProductRow]
    main_tokens: dict[str, float] = field(default_factory=dict)


# --------------------------------------------------------------------------- #
# Reading
# --------------------------------------------------------------------------- #
def read_products(ws, cfg) -> tuple[list[ProductRow], int, dict[str, int]]:
    hdr = find_header_row(ws, cfg["product_columns"])
    header = [c.value for c in ws[hdr]]
    cols = find_columns(header, cfg["product_columns"], ["parent", "price", "mrp", "stock"], "Product file")
    rows = []
    for r in range(hdr + 1, ws.max_row + 1):
        def val(k):
            i = cols.get(k)
            return ws.cell(row=r, column=i + 1).value if i is not None else None
        parent = val("parent")
        if parent is None or str(parent).strip() == "":
            continue
        rows.append(ProductRow(
            row=r, parent=str(parent).strip(), child=str(val("child") or "").strip(),
            item_code=str(val("item_code") or ""), price=val("price"), mrp=val("mrp"), stock=val("stock"),
            quantity=val("quantity"), unit=val("unit"), category=str(val("category") or "").strip(),
            subcategory=str(val("subcategory") or "").strip(), status=str(val("status") or "").strip()))
    return rows, hdr, cols


def read_farmer(path: Path, cfg, warnings: list) -> list[FarmerRow]:
    wb_f = openpyxl.load_workbook(path, data_only=False)
    wb_v = openpyxl.load_workbook(path, data_only=True)     # cached values of formulas such as Count of Pack
    ws_f, ws_v = wb_f.active, wb_v.active
    hdr = find_header_row(ws_f, cfg["farmer_columns"])
    header = [c.value for c in ws_f[hdr]]
    cols = find_columns(header, cfg["farmer_columns"], ["name"], "Farmer file")
    for needed in ("delivered", "sale_price", "mrp"):
        if needed not in cols:
            warnings.append(("Farmer file", "-", f"Column '{needed}' not found - that field will not be updated."))
    out = []
    for r in range(hdr + 1, ws_f.max_row + 1):
        def val(k):
            i = cols.get(k)
            if i is None:
                return None
            v = ws_v.cell(row=r, column=i + 1).value
            return v if v is not None else ws_f.cell(row=r, column=i + 1).value
        name = val("name")
        if name is None or str(name).strip() == "":
            if any(c.value not in (None, "") for c in ws_f[r]):
                warnings.append(("Farmer file", r, "Row has data but no product name - skipped."))
            continue
        out.append(FarmerRow(
            row=r, name=str(name).strip(), category=str(val("category") or "").strip(),
            delivered=to_number(val("delivered")), unit=str(val("unit") or "").strip(),
            pack_size=to_number(val("pack_size")), pack_count=to_number(val("pack_count")),
            sale_price=to_number(val("sale_price")), mrp=to_number(val("mrp")),
            raw={header[i]: ws_v.cell(row=r, column=i + 1).value for i in range(len(header)) if header[i]}))
    return out


# --------------------------------------------------------------------------- #
# Matching
# --------------------------------------------------------------------------- #
@dataclass
class Result:
    farmer: FarmerRow
    status: str                       # MATCHED / REVIEW / UNMATCHED
    reason: str = ""
    product: Optional[ProductRow] = None
    score: float = 0.0
    candidates: list[tuple[str, float]] = field(default_factory=list)
    stock_add: Optional[float] = None
    notes: list[str] = field(default_factory=list)


class Matcher:
    def __init__(self, cfg: dict, products: list[ProductRow]):
        self.cfg = cfg
        self.th = cfg["thresholds"]
        self.norm = Normalizer(cfg)
        self.produce_cats = {c.lower() for c in cfg["produce_categories"]}
        self.neutral_cats = {c.lower() for c in cfg["neutral_categories"]}
        self.farmer_produce = {c.lower() for c in cfg["farmer_produce_categories"]}
        groups: dict[str, Group] = {}
        for p in products:
            groups.setdefault(p.parent, Group(p.parent, [])).rows.append(p)
        self.groups = list(groups.values())
        for g in self.groups:
            g.main_tokens = self.norm.weighted(g.parent, paren_weight=0.5)

    def _category_adjust(self, farmer_cat: str, g: Group) -> float:
        cats = {r.category.lower() for r in g.rows}
        if farmer_cat.lower() in self.farmer_produce:
            if cats & self.produce_cats:
                return +0.03
            if not (cats <= self.neutral_cats):
                return -self.cfg["non_produce_penalty"]    # e.g. a beetroot *drink* is not beetroot
        return 0.0

    def rank_groups(self, fr: FarmerRow) -> list[tuple[Group, float]]:
        f = self.norm.weighted(fr.name)
        scored = []
        for g in self.groups:
            s = self.norm.score(f, g.main_tokens)
            if s > 0:
                s = min(1.0, max(0.0, s + self._category_adjust(fr.category, g)))
            scored.append((g, s))
        scored.sort(key=lambda x: (-x[1], not any(r.status.lower() == "enabled" for r in x[0].rows)))
        return scored

    def resolve_variant(self, fr: FarmerRow, g: Group) -> tuple[Optional[ProductRow], str, str]:
        """returns (row, outcome, explanation); outcome in ok / review"""
        if len(g.rows) == 1:
            row = g.rows[0]
            fm = farmer_measure(fr.pack_size, fr.unit)
            cms = child_measures(row.quantity, row.unit, row.child)
            comparable = [c for c in cms if fm and c.kind == fm.kind]
            if comparable and not any(fm.matches(c, self.th["pack_tolerance"]) for c in comparable):
                return None, "review", (f"Product matched but pack size differs: farmer {fm.lo:g} {fm.kind} "
                                        f"vs catalogue {comparable[0].lo:g}-{comparable[0].hi:g}.")
            return row, "ok", "" if (comparable or not fm) else "Single variant; pack size not comparable (accepted)."
        fm = farmer_measure(fr.pack_size, fr.unit)
        if not fm:
            return None, "review", "Product has several pack variants and farmer pack size/unit is missing."
        hits = [r for r in g.rows
                if any(fm.matches(c, self.th["pack_tolerance"]) for c in child_measures(r.quantity, r.unit, r.child))]
        if len(hits) == 1:
            return hits[0], "ok", ""
        variants = ", ".join(f"{r.quantity} {r.unit} ({r.item_code})" for r in g.rows)
        if not hits:
            return None, "review", (f"Product matched but no variant has pack size {fm.lo:g} {fm.kind}. "
                                    f"Existing variants: {variants}.")
        return None, "review", f"Several variants fit pack size {fm.lo:g} {fm.kind}: {variants}."

    def stock_increment(self, fr: FarmerRow) -> tuple[Optional[float], str]:
        mode = self.cfg.get("stock_mode", "packs")
        if fr.delivered is None:
            return None, "Delivered quantity missing - stock not changed."
        if fr.delivered < 0:
            return None, "Delivered quantity is negative - stock not changed."
        if mode == "delivered":
            return fr.delivered, ""
        if fr.pack_count is not None and fr.pack_count >= 0:
            return fr.pack_count, ""
        if fr.pack_size and fr.pack_size > 0:
            return fr.delivered / fr.pack_size, ""
        return fr.delivered, "No pack count/size - raw delivered quantity used."

    def match(self, fr: FarmerRow) -> Result:
        ranked = self.rank_groups(fr)
        cands = [(g.parent, round(s, 3)) for g, s in ranked[:3]]
        top, top_s = ranked[0]
        second_s = ranked[1][1] if len(ranked) > 1 else 0.0
        if top_s < self.th["review"]:
            return Result(fr, "UNMATCHED", "No catalogue product is similar enough.", score=top_s, candidates=cands)
        if top_s < self.th["accept"]:
            return Result(fr, "REVIEW", f"Weak name similarity ({top_s:.2f}).", score=top_s, candidates=cands)
        if top_s - second_s < self.th["min_margin"]:
            return Result(fr, "REVIEW", f"Ambiguous: top two candidates score {top_s:.2f} vs {second_s:.2f}.",
                          score=top_s, candidates=cands)
        row, outcome, why = self.resolve_variant(fr, top)
        if outcome != "ok":
            return Result(fr, "REVIEW", why, score=top_s, candidates=cands)
        inc, note = self.stock_increment(fr)
        res = Result(fr, "MATCHED", score=top_s, product=row, candidates=cands, stock_add=inc)
        res.notes += [n for n in (why, note) if n]
        return res


# --------------------------------------------------------------------------- #
# Applying updates & reporting
# --------------------------------------------------------------------------- #
def validate_farmer(fr: FarmerRow, notes: list[str]) -> None:
    if fr.sale_price is None:
        notes.append("Sale price missing - existing price kept.")
    elif fr.sale_price < 0:
        notes.append("Sale price negative - ignored."); fr.sale_price = None
    if fr.mrp is None:
        notes.append("MRP missing - existing MRP kept.")
    elif fr.mrp < 0:
        notes.append("MRP negative - ignored."); fr.mrp = None
    if fr.sale_price is not None and fr.mrp is not None and fr.sale_price > fr.mrp:
        notes.append(f"Sale price {fr.sale_price:g} is higher than MRP {fr.mrp:g} - check source data.")
    if fr.delivered is not None and fr.pack_size and fr.pack_count is not None:
        expect = fr.delivered / fr.pack_size
        if abs(expect - fr.pack_count) > 1e-6:
            notes.append(f"Count of Pack ({fr.pack_count:g}) != Delivered/Pack Size ({expect:g}).")


def apply_updates(ws, cols: dict[str, int], results: list[Result], warnings: list) -> list[dict]:
    """Write into the workbook. Only price / mrp / stock cells of matched rows are touched."""
    by_row: dict[int, list[Result]] = {}
    for r in results:
        if r.status == "MATCHED":
            by_row.setdefault(r.product.row, []).append(r)
    changes = []
    for row, rs in by_row.items():
        if len(rs) > 1:
            warnings.append(("Duplicate", row, "Several farmer rows hit the same product: "
                             + ", ".join(x.farmer.name for x in rs) + " - stock summed, last price/MRP used."))
        def cell(k): return ws.cell(row=row, column=cols[k] + 1)
        old = {k: cell(k).value for k in ("price", "mrp", "stock")}
        new = dict(old)
        for r in rs:
            if r.farmer.sale_price is not None:
                new["price"] = r.farmer.sale_price
            if r.farmer.mrp is not None:
                new["mrp"] = r.farmer.mrp
        add = sum(r.stock_add for r in rs if r.stock_add is not None)
        if any(r.stock_add is not None for r in rs):
            cur = to_number(old["stock"])
            if cur is None and old["stock"] not in (None, ""):
                warnings.append(("Stock", row, f"Existing stock '{old['stock']}' is not numeric - stock not updated."))
            else:
                new["stock"] = (cur or 0) + add
        for k in ("price", "mrp", "stock"):
            if new[k] is not old[k] and new[k] != old[k]:
                cell(k).value = clean_number(new[k]) if isinstance(new[k], (int, float)) else new[k]
        changes.append({"row": row, "results": rs, "old": old, "new": {k: cell(k).value for k in old}})
    return changes


HEAD_FILL = PatternFill("solid", fgColor="184634")
HEAD_FONT = Font(name="Arial", bold=True, color="FFFFFF")
BODY_FONT = Font(name="Arial")


def write_sheet(wb, title, headers, rows, widths=None):
    ws = wb.create_sheet(title)
    ws.append(headers)
    for r in rows:
        ws.append(r)
    for c in ws[1]:
        c.font, c.fill = HEAD_FONT, HEAD_FILL
        c.alignment = Alignment(vertical="center", wrap_text=True)
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.font = BODY_FONT
            c.alignment = Alignment(vertical="top", wrap_text=True)
    for i, h in enumerate(headers, start=1):
        ws.column_dimensions[get_column_letter(i)].width = (widths or {}).get(i, max(14, min(48, len(h) + 4)))
    ws.freeze_panes = "A2"
    return ws


def write_report(path: Path, products: list[ProductRow], changes, results: list[Result], warnings, meta: dict):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    n = {s: sum(1 for r in results if r.status == s) for s in ("MATCHED", "REVIEW", "UNMATCHED")}
    summary = [
        ["Product file", meta["product"]], ["Farmer file", meta["farmer"]], ["Updated file", meta["output"]],
        ["Stock mode", meta["stock_mode"]], ["Farmer rows read", len(results)],
        ["Matched & updated", n["MATCHED"]], ["Needs manual review (NOT updated)", n["REVIEW"]],
        ["Unmatched / additional products (NOT updated)", n["UNMATCHED"]],
        ["Catalogue rows changed", len(changes)], ["Data warnings", len(warnings)],
    ]
    ws = write_sheet(wb, "Summary", ["Item", "Value"], summary, {1: 48, 2: 60})
    for r in ws.iter_rows(min_row=2, max_col=1):
        r[0].font = Font(name="Arial", bold=True)

    upd = []
    for ch in changes:
        p = next(x for x in products if x.row == ch["row"])
        for r in ch["results"]:
            upd.append([r.farmer.row, r.farmer.name, ch["row"], p.item_code, p.parent, p.child, round(r.score, 3),
                        ch["old"]["price"], ch["new"]["price"], ch["old"]["mrp"], ch["new"]["mrp"],
                        ch["old"]["stock"], ch["new"]["stock"],
                        r.stock_add if r.stock_add is None else clean_number(r.stock_add), r.farmer.delivered,
                        "; ".join(r.notes)])
    write_sheet(wb, "Updated", ["Farmer row", "Farmer product", "Catalogue row", "Item code", "Catalogue product",
                                "Variant", "Match score", "Old price", "New price", "Old MRP", "New MRP",
                                "Old stock", "New stock", "Stock added", "Delivered qty (source)", "Notes"],
                upd, {2: 24, 5: 36, 6: 18, 16: 50})

    def cand_txt(r): return " | ".join(f"{n} ({s})" for n, s in r.candidates)
    write_sheet(wb, "Manual Review",
                ["Farmer row", "Farmer product", "Category", "Pack size", "Unit", "Delivered", "Sale price", "MRP",
                 "Why flagged", "Top candidates (score)"],
                [[r.farmer.row, r.farmer.name, r.farmer.category, r.farmer.pack_size, r.farmer.unit,
                  r.farmer.delivered, r.farmer.sale_price, r.farmer.mrp, r.reason, cand_txt(r)]
                 for r in results if r.status == "REVIEW"], {2: 24, 9: 60, 10: 60})
    write_sheet(wb, "Unmatched",
                ["Farmer row", "Farmer product", "Category", "Pack size", "Unit", "Delivered", "Sale price", "MRP",
                 "Reason", "Closest catalogue products (score)"],
                [[r.farmer.row, r.farmer.name, r.farmer.category, r.farmer.pack_size, r.farmer.unit,
                  r.farmer.delivered, r.farmer.sale_price, r.farmer.mrp, r.reason, cand_txt(r)]
                 for r in results if r.status == "UNMATCHED"], {2: 24, 9: 40, 10: 60})
    write_sheet(wb, "Warnings", ["Source", "Row", "Message"],
                [list(w) for w in warnings] +
                [["Farmer file", r.farmer.row, f"{r.farmer.name}: {n}"] for r in results for n in r.notes
                 if "missing" in n or "higher than MRP" in n or "!=" in n or "negative" in n],
                {3: 100})
    wb.save(path)


# --------------------------------------------------------------------------- #
# Idempotency guard (stops the same delivery being added twice)
# --------------------------------------------------------------------------- #
def check_history(hist_path: Path, product_hash: str, farmer_hash: str, force: bool) -> None:
    if not hist_path.exists():
        return
    try:
        hist = json.loads(hist_path.read_text())
    except Exception:
        return
    for h in hist:
        if h.get("farmer") == farmer_hash and h.get("output") == product_hash and not force:
            raise SystemExit("This farmer extract was already applied to this product file "
                             "(the product file is a previous output). Re-running would double-add stock. "
                             "Use --force to override.")


def record_history(hist_path: Path, farmer_hash: str, input_hash: str, output_hash: str) -> None:
    hist = []
    if hist_path.exists():
        try:
            hist = json.loads(hist_path.read_text())
        except Exception:
            pass
    hist.append({"farmer": farmer_hash, "input": input_hash, "output": output_hash})
    hist_path.write_text(json.dumps(hist, indent=2))


# --------------------------------------------------------------------------- #
# Orchestration
# --------------------------------------------------------------------------- #
def run(product_path: Path, farmer_path: Path, out_dir: Path, cfg: dict, force: bool = False) -> dict:
    out_dir.mkdir(parents=True, exist_ok=True)
    warnings: list = []
    with tempfile.TemporaryDirectory() as tmp:
        tmp = Path(tmp)
        (tmp / "farmer").mkdir()
        prod_x = ensure_xlsx(product_path, tmp)
        farm_x = ensure_xlsx(farmer_path, tmp / "farmer")
        hist_path = out_dir / ".farmer_sync_history.json"
        check_history(hist_path, sha256(product_path), sha256(farmer_path), force)

        wb = openpyxl.load_workbook(prod_x)           # formulas/styles preserved
        ws = wb.active
        products, hdr, cols = read_products(ws, cfg)
        farmers = read_farmer(farm_x, cfg, warnings)
        log.info("Catalogue rows: %d | Farmer rows: %d", len(products), len(farmers))

        matcher = Matcher(cfg, products)
        results = []
        for fr in farmers:
            try:
                res = matcher.match(fr)
                if res.status == "MATCHED":
                    validate_farmer(fr, res.notes)
                results.append(res)
            except Exception as exc:                  # one bad row must never stop the batch
                log.exception("Row %s failed", fr.row)
                results.append(Result(fr, "UNMATCHED", f"Processing error: {exc}"))
            log.info("%-22s -> %-9s %s", fr.name, results[-1].status,
                     (results[-1].product.parent + " / " + results[-1].product.child) if results[-1].product
                     else results[-1].reason)

        changes = apply_updates(ws, cols, results, warnings)
        out_xlsx = out_dir / f"{product_path.stem}_Updated.xlsx"
        wb.save(out_xlsx)
        report = out_dir / "Match_Report.xlsx"
        write_report(report, products, changes, results, warnings,
                     {"product": product_path.name, "farmer": farmer_path.name, "output": out_xlsx.name,
                      "stock_mode": cfg.get("stock_mode")})
        record_history(hist_path, sha256(farmer_path), sha256(product_path), sha256(out_xlsx))
    return {"updated": out_xlsx, "report": report, "results": results, "changes": changes}


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--product", required=True, type=Path, help="Product catalogue (.xlsx/.xls)")
    ap.add_argument("--farmer", required=True, type=Path, help="Farmer extract (.xlsx/.xls)")
    ap.add_argument("--out-dir", default=Path("output"), type=Path)
    ap.add_argument("--config", type=Path, help="Custom config.json")
    ap.add_argument("--stock-mode", choices=["packs", "delivered"], help="Override config stock_mode")
    ap.add_argument("--force", action="store_true", help="Skip the double-application guard")
    ap.add_argument("-v", "--verbose", action="store_true")
    a = ap.parse_args(argv)
    logging.basicConfig(level=logging.INFO if a.verbose else logging.WARNING, format="%(message)s")
    cfg = load_config(a.config)
    if a.stock_mode:
        cfg["stock_mode"] = a.stock_mode
    try:
        out = run(a.product, a.farmer, a.out_dir, cfg, a.force)
    except (FileNotFoundError, ValueError, RuntimeError) as e:
        print(f"ERROR: {e}", file=sys.stderr)
        return 2
    res = out["results"]
    cnt = lambda s: sum(r.status == s for r in res)
    print(f"Matched {cnt('MATCHED')} | Review {cnt('REVIEW')} | Unmatched {cnt('UNMATCHED')}")
    print(f"Updated catalogue : {out['updated']}\nReport            : {out['report']}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
