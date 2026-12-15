"""
toc_ingest.py — PZA un priekšgrāmatu ielasīšana + Fail-Safe validācija (v30.0)
Excel =SUM/=SUBTOTAL formulu detektors | Latvijas 1xxx-5xxx bilances filtrs | Kontu kodu hierarhija | Few-shot prompts | Fail-Safe (GREEN/YELLOW/RED)
"""
from __future__ import annotations

import csv
import io
import itertools
import re
from dataclasses import dataclass, field

import numpy as np
import pandas as pd

GENERIC_TOTAL = re.compile(r"^\W*(kopā|kopsumma|kopējais|kopējās|total|subtotal|summa)\W*:?\W*$", re.I)
ACCOUNT_CODE = re.compile(r"^\s*(\d{2,6}(?:\.\d{1,3})?)\b")
HAS_LETTER = re.compile(r"[A-Za-zĀ-žА-я]")

SUMMARY_OR_PROFIT_LINE = re.compile(
    r"^\s*("
    r"kopā:?|kopsumma:?|total:?|subtotal:?|"
    r"bruto\s+peļņa.*|peļņa\s+vai\s+zaudējumi.*|pārskata\s+gada\s+peļņa.*|"
    r"pārskata\s+perioda\s+peļņa.*|neto\s+peļņa.*|ebitda.*|ebit\b.*|"
    r"pza\s+posteņu\s+atšifrējumi.*|postenis"
    r")\s*$",
    re.I,
)

# Formulas, kas gandrīz vienmēr apzīmē starpsummu (nevis atsevišķu pamatkontu)
SUBTOTAL_FORMULA_RE = re.compile(r"^\s*=\s*(?:SUM|SUBTOTAL|AGGREGATE)\s*\(", re.I)
MULTI_CELL_ADD_RE = re.compile(r"^\s*=\s*[+-]?\s*[A-Z]{1,3}\d+\s*(?:[+-]\s*[A-Z]{1,3}\d+\s*){1,}$", re.I)


def decode_bytes(data: bytes) -> str:
    for enc in ("utf-8-sig", "cp1257", "cp1252", "latin-1"):
        try:
            return data.decode(enc)
        except UnicodeDecodeError:
            continue
    return data.decode("utf-8", errors="replace")


def load_grids(name: str, data: bytes) -> dict[str, pd.DataFrame]:
    low = name.lower()
    if low.endswith((".xlsx", ".xlsm", ".xls")):
        xl = pd.ExcelFile(io.BytesIO(data))
        return {s: xl.parse(s, header=None, dtype=object) for s in xl.sheet_names}

    text = decode_bytes(data)
    best_rows, best_score = None, -1
    for delim in (",", ";", "\t", "|"):
        rows = list(csv.reader(io.StringIO(text), delimiter=delim))
        if not rows:
            continue
        lens = [len(r) for r in rows if any(c.strip() for c in r)]
        if not lens:
            continue
        mode = max(set(lens), key=lens.count)
        score = mode * lens.count(mode)
        if mode >= 2 and score > best_score:
            best_rows, best_score = rows, score
    if best_rows is None:
        best_rows = list(csv.reader(io.StringIO(text)))
    width = max(len(r) for r in best_rows)
    grid = [[(c.strip() if c.strip() != "" else None) for c in r] + [None] * (width - len(r)) for r in best_rows]
    return {"CSV": pd.DataFrame(grid, dtype=object)}


def load_excel_formula_rows(name: str, data: bytes) -> dict[str, set[int]]:
    """
    Nolasa `.xlsx`/`.xlsm` darblapu formulas (`data_only=False`) un atgriež 0-bāzētos rindu indeksus,
    kuros vairums skaitlisko šūnu ir `=SUM(...)`, `=SUBTOTAL(...)` vai vairāku šūnu saskaitīšana
    (bez atsauces uz citu darblapu `!`).
    """
    out: dict[str, set[int]] = {}
    if not name.lower().endswith((".xlsx", ".xlsm")):
        return out
    try:
        import openpyxl  # type: ignore

        wb = openpyxl.load_workbook(io.BytesIO(data), data_only=False, read_only=True)
        for s_name in wb.sheetnames:
            ws = wb[s_name]
            sub_rows: set[int] = set()
            for r_idx, row in enumerate(ws.iter_rows(values_only=True)):
                f_hits = 0
                for cell in row:
                    if isinstance(cell, str) and cell.startswith("=") and "!" not in cell:
                        if SUBTOTAL_FORMULA_RE.match(cell) or MULTI_CELL_ADD_RE.match(cell):
                            f_hits += 1
                if f_hits >= 1:
                    sub_rows.add(r_idx)
            out[s_name] = sub_rows
        wb.close()
    except Exception:
        return {}
    return out


def detect_decimal_comma(grid: pd.DataFrame) -> bool:
    for v in grid.to_numpy().ravel():
        if isinstance(v, str):
            s = v.strip().replace(" ", "")
            if re.search(r"\d,\d{1,2}$", s) or re.search(r"\d\.\d{3},\d", s):
                return True
    return False


def parse_number(x, decimal_comma: bool = False) -> float | None:
    if x is None or isinstance(x, bool):
        return None
    if isinstance(x, (int, float, np.number)):
        return None if (isinstance(x, float) and np.isnan(x)) else float(x)
    s = str(x).strip().replace("\u00a0", "").replace("\u2212", "-").replace(" ", "")
    s = s.replace("€", "").replace("EUR", "")
    if s in ("-", "–", "—"):
        return 0.0
    if s == "" or s.endswith("%"):
        return None
    neg = False
    if s.startswith("(") and s.endswith(")"):
        neg, s = True, s[1:-1]
    s = s.replace(".", "").replace(",", ".") if decimal_comma else s.replace(",", "")
    try:
        v = float(s)
    except ValueError:
        return None
    return -v if neg else v


PERIOD_KINDS = ("month", "ytd", "year", "other")


@dataclass
class Structure:
    sheet: str
    period_cols: list[dict]
    first_row: int
    last_row: int
    result_row: int | None = None
    sign_convention: str = "mixed"
    totals_position: str = "auto"
    pl_layout: str = "unclear"
    unit: str = ""
    company: str = ""
    notes: str = ""
    tolerance: float | None = None

    @classmethod
    def from_dict(cls, d: dict) -> "Structure":
        keys = cls.__dataclass_fields__.keys()
        return cls(**{k: v for k, v in d.items() if k in keys})


STRUCTURE_TOOL = {
    "name": "report_structure",
    "description": (
        "Report WHERE the profit-and-loss (PZA) or operating trial-balance data sits in the sheet. "
        "Return 0-based indices only. Do not copy or calculate any amounts."
    ),
    "input_schema": {
        "type": "object",
        "properties": {
            "sheet": {"type": "string", "description": "Name of the sheet that holds the P&L."},
            "period_cols": {
                "type": "array",
                "description": "Columns with ACTUAL monthly/period amounts only. Exclude budget, prior-year, variance, %, opening/closing balance columns.",
                "items": {
                    "type": "object",
                    "properties": {
                        "col": {"type": "integer"},
                        "label": {"type": "string", "description": "'MM.YYYY.' for a month, 'YTD', or 'YYYY' for a full year."},
                        "kind": {"enum": list(PERIOD_KINDS)},
                    },
                    "required": ["col", "label", "kind"],
                },
            },
            "first_row": {"type": "integer", "description": "First row of the P&L body (first revenue / 6xxx line)."},
            "last_row": {"type": "integer", "description": "Last row of the P&L body. Exclude KPI blocks, notes, footers below it."},
            "result_row": {
                "type": ["integer", "null"],
                "description": "The final bottom-line profit/loss row of the whole P&L (null if trial balance has no profit row).",
            },
            "sign_convention": {
                "enum": ["costs_negative", "costs_positive", "mixed"],
                "description": "How costs are signed in the detail lines. 'mixed' if summary lines and breakdown lines differ.",
            },
            "totals_position": {
                "enum": ["after", "before", "auto"],
                "description": "Is a total printed AFTER its component lines, or BEFORE them? 'auto' if unsure.",
            },
            "pl_layout": {
                "enum": ["by_nature", "by_function", "unclear"],
                "description": "by_nature = costs by type (materials, wages, rent...). by_function = only COGS/selling/admin totals with no breakdown.",
            },
            "unit": {"type": "string", "description": "EUR, tūkst. EUR, ..."},
            "company": {"type": ["string", "null"]},
            "notes": {"type": "string", "description": "Anything unusual a human should know (max 2 sentences)."},
        },
        "required": ["sheet", "period_cols", "first_row", "last_row", "sign_convention", "totals_position", "pl_layout"],
    },
}

CHOOSE_SHEET_TOOL = {
    "name": "choose_sheet",
    "description": "Pick the sheet that contains the profit and loss statement (PZA / P&L / income statement / operāciju konti 6-8).",
    "input_schema": {"type": "object", "properties": {"sheet": {"type": "string"}}, "required": ["sheet"]},
}

STRUCTURE_SYSTEM = """You inspect Latvian and English accounting exports (Horizon, Jumis, 1C, Tildes Jumis, custom Excel PZA or Trial Balance / Apgrozījuma pārskats) and report WHERE the P&L data is.
You receive a cell-by-cell preview: `r<row> | c<col>:<value> ...` (0-based indices). Rows marked `[SUM]` contain Excel SUM/SUBTOTAL formulas.

CRITICAL RULES:
1. Report indices only. Never output or compute amounts.
2. period_cols: ACTUAL amounts only. Skip budget ('BU'/'Plāns'), prior-year ('PY'), variances ('Δ'/'%'), % of sales columns, and empty future months.
   - Normalize monthly labels to `'MM.YYYY.'` (e.g. 'Jan 2026' or '2026-01' -> `'01.2026.'`).
   - Include a YTD/Total column ONLY with `kind='ytd'` if it exists alongside months; if only a single full-year column exists, use `kind='year'`.
3. Trial Balance / Priekšgrāmata (Apgrozījuma pārskats) with Latvian account codes:
   - Accounts starting with `1xxx`–`5xxx` are Balance Sheet accounts (Aktīvi/Pasīvi) — DO NOT include them! Start `first_row` at the `6xxx` revenue section and end `last_row` at the end of `7xxx`/`8xxx` cost/tax accounts.
4. PZA with Summary + Detailed Breakdown ("PZA posteņu atšifrējumi"):
   - `first_row` is the start of the P&L, `last_row` must reach the END of the detailed breakdown section so leaf accounts are captured (duplicate summary lines are automatically filtered later).
5. `result_row`: the final bottom-line net profit/loss row (e.g. 'Pārskata gada peļņa vai zaudējumi', 'Net Result'), or `null` if none exists.

FEW-SHOT PATTERNS:
- Pattern A (Standard Monthly PZA): r3 has month headers `01.2026..12.2026` in c2..c13 and `Kopā` in c14 (`kind='ytd'`). r5='Neto apgrozījums' -> `first_row=5`, r48='Pārskata gada peļņa' -> `last_row=48, result_row=48`, `totals_position='after'`.
- Pattern B (Horizon/Jumis Tree PZA): Group rows printed ABOVE their child accounts (e.g. r6='6110 Ieņēmumi [SUM]', r7='6110.1 Preces', r8='6110.2 Pakalpojumi') -> `totals_position='before'`.
- Pattern C (Summary + Breakdown): r4..r18 is short official PZA ending with Net Profit at r18; r21..r95 is detailed account breakdown -> `first_row=4, last_row=95, result_row=18`."""


def grid_preview(
    df: pd.DataFrame,
    max_rows: int = 260,
    max_cols: int = 26,
    cell_chars: int = 52,
    formula_rows: set[int] | None = None,
) -> str:
    n = len(df)
    f_set = formula_rows or set()
    rows = list(range(n)) if n <= max_rows else list(range(0, max_rows - 60)) + list(range(n - 60, n))
    out = []
    for r in rows:
        cells = []
        for c in range(min(df.shape[1], max_cols)):
            v = df.iat[r, c]
            if v is None or (isinstance(v, float) and np.isnan(v)):
                continue
            s = str(v).strip()
            if s == "":
                continue
            cells.append(f"c{c}:{s[:cell_chars]}")
        if cells:
            tag = " [SUM]" if r in f_set else ""
            out.append(f"r{r}{tag} | " + " | ".join(cells))
    head = f"[{n} rows x {df.shape[1]} cols]"
    return head + "\n" + "\n".join(out)


def validate_structure(grid: pd.DataFrame, st: Structure) -> list[str]:
    errs: list[str] = []
    n, m = grid.shape
    if not st.period_cols:
        errs.append("period_cols is empty.")
    for p in st.period_cols:
        if not (0 <= p["col"] < m):
            errs.append(f"period col {p['col']} is outside the sheet (0..{m - 1}).")
        if p.get("kind") not in PERIOD_KINDS:
            errs.append(f"period col {p['col']}: invalid kind.")
    if not (0 <= st.first_row <= st.last_row < n):
        errs.append(f"row range {st.first_row}..{st.last_row} is invalid for {n} rows.")
    if st.result_row is not None and not (st.first_row <= st.result_row <= st.last_row):
        errs.append("result_row is outside first_row..last_row.")
    if errs:
        return errs
    dec = detect_decimal_comma(grid)
    counts = []
    for p in st.period_cols:
        col = grid.iloc[st.first_row : st.last_row + 1, p["col"]]
        counts.append(sum(parse_number(v, dec) is not None for v in col))
    if max(counts) < 2:
        errs.append("None of the period columns contains numbers in the given row range - wrong columns or rows.")
    return errs


@dataclass
class Line:
    pos: int
    row: int
    label: str
    code: str
    vals: np.ndarray
    has_values: bool
    is_ratio: bool = False
    id: str = ""
    path: str = ""

    def __post_init__(self):
        if not self.id:
            self.id = f"r{self.row}"


@dataclass
class Extracted:
    lines: list[Line]
    period_cols: list[dict]
    dropped_cols: list[dict]
    decimal_comma: bool
    tol: float


def extract_lines(grid: pd.DataFrame, st: Structure) -> Extracted:
    dec = detect_decimal_comma(grid)
    first_pc = min(p["col"] for p in st.period_cols)
    label_cols = list(range(0, first_pc)) or [0]

    raw = []
    for r in range(st.first_row, st.last_row + 1):
        label, code = "", ""
        for c in label_cols:
            v = grid.iat[r, c]
            if v is None or (isinstance(v, float) and np.isnan(v)):
                continue
            sv = str(v).strip()
            if not sv:
                continue
            if not code:
                mc = ACCOUNT_CODE.match(sv)
                if mc and (len(sv) <= 8 or not HAS_LETTER.search(sv)):
                    code = mc.group(1)
            if not label and HAS_LETTER.search(sv):
                label = sv
        if label and not code:
            m = ACCOUNT_CODE.match(label)
            if m:
                code = m.group(1)
        if not label and code:
            label = code
        nums = [parse_number(grid.iat[r, p["col"]], dec) for p in st.period_cols]
        raw.append((r, label, code, nums))

    keep = []
    for j, p in enumerate(st.period_cols):
        nonzero_cnt = sum(1 for x in raw if (x[3][j] or 0) != 0)
        if nonzero_cnt >= 2 or (len(st.period_cols) == 1 and nonzero_cnt >= 1):
            keep.append(j)
    if not keep:
        keep = [j for j in range(len(st.period_cols)) if any((x[3][j] or 0) != 0 for x in raw)]

    dropped = [st.period_cols[j] for j in range(len(st.period_cols)) if j not in keep]
    kept_cols = [st.period_cols[j] for j in keep]

    allv = np.array([abs(x[3][j]) for x in raw for j in keep if x[3][j] is not None] or [0.0])
    integer_like = bool(np.all(np.abs(allv - np.round(allv)) < 1e-9))
    tol = st.tolerance if st.tolerance else (2.0 if integer_like else 0.05)

    lines: list[Line] = []
    for r, label, code, nums in raw:
        sel = [nums[j] for j in keep]
        has_any_cell = any(v is not None for v in sel)
        has_nonzero = any(v is not None and abs(v) > 1e-9 for v in sel)
        if not label and not has_any_cell:
            continue
        vec = np.array([v or 0.0 for v in sel], dtype=float)
        is_ratio = "%" in label or label.lower().startswith("(as ")
        lines.append(Line(len(lines), r, label or f"(rinda {r})", code, vec, has_nonzero, is_ratio, id=f"r{r}"))
    return Extracted(lines, kept_cols, dropped, dec, tol)


def _stack_totals(order: list[int], V: np.ndarray, tol: float) -> dict[int, list[int]]:
    stack: list[int] = []
    totals: dict[int, list[int]] = {}
    for i in order:
        v = V[i]
        if np.any(np.abs(v) > tol):
            acc = np.zeros_like(v)
            best = 0
            for k in range(1, len(stack) + 1):
                acc = acc + V[stack[-k]]
                if np.all(np.abs(acc - v) <= tol) and k >= 2:
                    best = k
            if best:
                totals[i] = stack[-best:]
                del stack[-best:]
        stack.append(i)
    return totals


@dataclass
class Leaf:
    id: str
    row: int
    label: str
    path: str
    code: str
    vals: np.ndarray
    mult: int | None


@dataclass
class Analysis:
    ex: Extracted
    direction: str
    totals: dict[int, list[int]]
    leaves: list[Leaf]
    mirrors: dict[int, tuple[int, int]]
    derived: set[int]
    zero_rows: list[int]
    notes: list[str] = field(default_factory=list)
    subtotals: list[int] = field(default_factory=list)
    empty_rows: list[int] = field(default_factory=list)

    def roles(self) -> dict[int, str]:
        r = {}
        for ln in self.ex.lines:
            r[ln.pos] = "ratio" if ln.is_ratio else ("header" if not ln.has_values else "leaf")
        for t in self.totals:
            r[t] = "total"
        for l in self.mirrors:
            r[l] = "mirror"
        for d in self.derived:
            r[d] = "derived"
        for z in self.zero_rows:
            r[z] = "zero"
        return r


_COMBO_CACHE: dict[int, np.ndarray] = {}


def _combos(m: int) -> np.ndarray:
    if m not in _COMBO_CACHE:
        _COMBO_CACHE[m] = np.array(list(itertools.product((-1, 0, 1), repeat=m)), dtype=float)
    return _COMBO_CACHE[m]


def _norm_label(s: str) -> str:
    return re.sub(r"\s+", " ", str(s or "").strip().lower()).rstrip(":")


def _detect_code_hierarchy_parents(lines: list[Line], V: np.ndarray, tol: float) -> set[int]:
    """
    Latvijas grāmatvedības kontu plāna hierarhijas pārbaude (piem., `71` vai `711` ir vecāks `7110, 7120...`,
    vai `6110` ir vecāks `6110.01, 6110.02`). Ja vecāka summa sakrīt ar bērnu summu, vecāks ir starpsumma.
    """
    parents: set[int] = set()
    coded = [(ln.pos, ln.code) for ln in lines if ln.has_values and ln.code]
    if len(coded) < 3:
        return parents
    for pos_p, code_p in coded:
        kids = [
            pos_c
            for pos_c, code_c in coded
            if pos_c != pos_p and len(code_c) > len(code_p) and code_c.startswith(code_p)
        ]
        if len(kids) >= 2:
            # Ņemam tiešos bērnus (īsākā garuma apakškodus), lai neskaitītu dubultā
            min_len = min(len(lines[k].code) for k in kids)
            direct_kids = [k for k in kids if len(lines[k].code) == min_len]
            if len(direct_kids) >= 2:
                kid_sum = V[direct_kids].sum(axis=0)
                if np.all(np.abs(kid_sum - V[pos_p]) <= max(tol * 2, 2.0)) or np.all(np.abs(kid_sum + V[pos_p]) <= max(tol * 2, 2.0)):
                    parents.add(pos_p)
    return parents


def _detect_balance_sheet_positions(lines: list[Line]) -> set[int]:
    """Ja failā ir gan 1xxx-5xxx (Bilance), gan 6xxx-8xxx (Operācijas) konti, izslēdzam 1xxx-5xxx."""
    has_op = any(ln.code and ln.code[0] in ("6", "7", "8") for ln in lines if ln.has_values)
    if not has_op:
        return set()
    bs_pos = {
        ln.pos
        for ln in lines
        if ln.code and len(ln.code) >= 4 and ln.code[0] in ("1", "2", "3", "4", "5")
    }
    return bs_pos


def analyze(ex: Extracted, st: Structure, formula_rows: set[int] | None = None) -> Analysis:
    lines = ex.lines
    tol = ex.tol
    f_rows = formula_rows or set()
    V = np.array([ln.vals for ln in lines]) if lines else np.zeros((0, 1))
    bs_positions = _detect_balance_sheet_positions(lines)
    active = [ln.pos for ln in lines if ln.has_values and not ln.is_ratio and ln.pos not in bs_positions]

    after = _stack_totals(active, V, tol)
    before = _stack_totals(active[::-1], V, tol)
    pos_hint = st.totals_position
    if pos_hint == "after":
        direction, totals = "after", after
    elif pos_hint == "before":
        direction, totals = "before", before
    else:
        direction, totals = ("after", after) if len(after) >= len(before) else ("before", before)
    notes = [f"Kopsummu virziens: {direction} (atrasts: after={len(after)}, before={len(before)})."]
    if bs_positions:
        notes.append(f"Izlaisti {len(bs_positions)} bilances konti (1xxx–5xxx).")

    code_parents = _detect_code_hierarchy_parents(lines, V, tol)
    if code_parents:
        notes.append(f"Atpazītas {len(code_parents)} kontu kodu virsgrupu starpsummas.")

    parent: dict[int, int] = {}
    for t, ch in totals.items():
        for c in ch:
            parent[c] = t

    def ancestors(i: int) -> list[int]:
        out, visited = [], set()
        while i in parent and i not in visited:
            visited.add(i)
            i = parent[i]
            out.append(i)
        return out

    def descendants_leaves(t: int) -> list[int]:
        out, st_, visited = [], [t], set()
        while st_:
            x = st_.pop()
            if x in visited:
                continue
            visited.add(x)
            if x in totals:
                st_.extend(totals[x])
            else:
                out.append(x)
        return out

    header_pos = {ln.pos for ln in lines if not ln.has_values and ln.label and not ln.label.startswith("(rinda")}

    def section_name(t: int) -> str:
        lab = lines[t].label
        if not GENERIC_TOTAL.match(lab):
            return lab
        kids = sorted(totals[t])
        p = kids[0] - 1
        run = []
        while p >= 0 and (p in header_pos):
            run.append(p)
            p -= 1
        return lines[run[-1]].label.strip() if run else lab

    mirrors: dict[int, tuple[int, int]] = {}
    leaf_cand = [i for i in active if i not in totals]
    for L in leaf_cand:
        if not np.any(np.abs(V[L]) > tol):
            continue
        anc = set(ancestors(L))
        best = None
        L_norm = _norm_label(lines[L].label)
        for T in totals:
            if T in anc or T == L:
                continue
            T_sec_norm = _norm_label(section_name(T))
            for f in (1, -1):
                diffs = np.abs(V[L] - f * V[T])
                exact_match = bool(np.all(diffs <= tol))
                name_and_most_match = bool(
                    L_norm
                    and L_norm == T_sec_norm
                    and len(diffs) >= 3
                    and np.sum(diffs <= max(tol * 2, 5.0)) >= len(diffs) - 1
                )
                if exact_match or name_and_most_match:
                    size = len(descendants_leaves(T))
                    if best is None or size > best[2]:
                        best = (T, f, size)
        if best and best[2] >= 2:
            mirrors[L] = (best[0], best[1])

    header_norms = {_norm_label(lines[h].label): h for h in header_pos if _norm_label(lines[h].label)}
    for L in leaf_cand:
        if L in mirrors:
            continue
        ln_norm = _norm_label(lines[L].label)
        if ln_norm in header_norms and header_norms[ln_norm] > L:
            h_idx = header_norms[ln_norm]
            for T in totals:
                if T > h_idx and _norm_label(section_name(T)) == ln_norm:
                    mirrors[L] = (T, -1)
                    break

    roots = [i for i in active if i not in parent and i not in mirrors]
    derived: set[int] = set(code_parents) | set(bs_positions)

    # Excel =SUM / =SUBTOTAL formulu rindas, kas nav atsevišķi 4+ ciparu pamatkonti, izslēdzam kā starpsummas
    formula_derived = 0
    for ln in lines:
        if ln.row in f_rows and ln.pos in active and ln.pos not in totals:
            # Ja rindā ir formula =SUM/=SUBTOTAL un tai nav garš unikāls subkonta kods (vai nosaukums satur kopā/summa/peļņa/izmaksas),
            # droši izlaižam tikai tad, ja tas neatstāj mūs bez bērniem
            if (not ln.code or len(ln.code) <= 3) and (ln.pos in roots or SUMMARY_OR_PROFIT_LINE.match(ln.label.strip()) or GENERIC_TOTAL.match(ln.label.strip())):
                derived.add(ln.pos)
                formula_derived += 1
    if formula_derived:
        notes.append(f"Atpazītas {formula_derived} Excel SUM/SUBTOTAL formulu starpsummas.")

    nonzero_roots: list[int] = []
    for R in roots:
        if not np.any(np.abs(V[R]) > tol):
            continue
        if SUMMARY_OR_PROFIT_LINE.match(lines[R].label.strip()) or GENERIC_TOTAL.match(lines[R].label.strip()):
            derived.add(R)
            nonzero_roots.append(R)
            continue
        if R in totals and not lines[R].code:
            win = [w for w in nonzero_roots if w in totals][-8:]
            if len(win) >= 2:
                C = _combos(len(win))
                M = V[win]
                res = np.abs(C @ M - V[R]).max(axis=1) <= tol
                res &= (np.abs(C).sum(axis=1) >= 2)
                if res.any():
                    derived.add(R)
        nonzero_roots.append(R)

    if st.result_row is not None:
        for ln in lines:
            if ln.row == st.result_row:
                derived.add(ln.pos)

    zero_rows = [ln.pos for ln in lines if not ln.has_values and ln.pos not in mirrors]

    chain_cache: dict[int, bool] = {}

    def is_chain(t: int) -> bool:
        if t not in chain_cache:
            chain_cache[t] = any((c in mirrors) or (c in totals and is_chain(c)) for c in totals[t])
        return chain_cache[t]

    mult_of: dict[int, int] = {}
    for L, (T, f) in mirrors.items():
        for d in descendants_leaves(T):
            mult_of.setdefault(d, f)

    skip = set(mirrors) | derived | set(zero_rows) | set(totals)
    leaves: list[Leaf] = []

    def _build_leaf(i: int) -> Leaf:
        ln = lines[i]
        anc = [a for a in ancestors(i)]
        names = []
        for a in anc:
            if is_chain(a):
                continue
            nm = section_name(a)
            if nm and nm not in names:
                names.append(nm)
            if len(names) == 2:
                break
        if not names:
            p_idx = i - 1
            while p_idx >= 0:
                if p_idx in header_pos and not SUMMARY_OR_PROFIT_LINE.match(lines[p_idx].label.strip()):
                    names.append(lines[p_idx].label.strip())
                    break
                p_idx -= 1

        path = " › ".join(reversed(names)) if names else ""
        ln.path = path
        if i in mult_of:
            mult: int | None = mult_of[i]
        elif st.sign_convention in ("costs_positive", "mixed"):
            mult = None
        else:
            mult = 1
        return Leaf(f"r{ln.row}", ln.row, ln.label, path, ln.code, V[i].copy(), mult)

    for i in leaf_cand:
        if i in skip:
            continue
        ln = lines[i]
        if GENERIC_TOTAL.match(ln.label.strip()) or SUMMARY_OR_PROFIT_LINE.match(ln.label.strip()):
            derived.add(i)
            continue
        leaves.append(_build_leaf(i))

    if not leaves and active:
        for i in active:
            ln = lines[i]
            if st.result_row is not None and ln.row == st.result_row:
                continue
            if GENERIC_TOTAL.match(ln.label.strip()) or SUMMARY_OR_PROFIT_LINE.match(ln.label.strip()):
                continue
            leaves.append(_build_leaf(i))

    if mirrors:
        notes.append(f"{len(mirrors)} kopsavilkuma rindas ir atpazītas kā dublikāti un netiek skaitītas.")
    if derived:
        notes.append(f"{len(derived)} rindas atpazītas kā atvasinātas/starpsummas un netiek skaitītas.")

    leaf_pos_set = {ln.pos for ln in lines if any(lf.row == ln.row for lf in leaves)}
    subtotal_rows = sorted(
        {lines[p].row for p in (set(totals.keys()) | set(mirrors.keys()) | derived) if 0 <= p < len(lines) and p not in leaf_pos_set}
    )
    empty_rows = sorted({lines[p].row for p in zero_rows if 0 <= p < len(lines) and p not in leaf_pos_set})

    return Analysis(
        ex=ex, direction=direction, totals=totals, leaves=leaves, mirrors=mirrors,
        derived=derived, zero_rows=zero_rows, notes=notes, subtotals=subtotal_rows, empty_rows=empty_rows,
    )


def evaluate_failsafe(
    an: Analysis,
    mapping: dict[str, dict],
    expected_months: int,
    expected_revenue: float,
    expected_expenses: float,
    ambiguous_count: int = 0,
) -> dict:
    """
    Salīdzina aģenta nolasīto PZA ar klienta manuāli ievadītajiem kontrolskaitļiem.
    Atgriež:
      status: 'GREEN' (viss sakrīt), 'YELLOW' (skaitļi sakrīt, ir daži precizējami konti),
              'RED' (struktūra vai summas nesakrīt — jālabo vai jāsūta ekspertam).
    """
    month_idx = [j for j, p in enumerate(an.ex.period_cols) if p.get("kind") == "month"]
    if not month_idx:
        month_idx = list(range(len(an.ex.period_cols)))
    parsed_months = len(month_idx)

    parsed_s = 0.0
    parsed_tvc_oe = 0.0
    parsed_excl_inv = 0.0

    for lf in an.leaves:
        g = str(mapping.get(lf.id, {}).get("group", "OE_OTHER"))
        m_sum = float(sum(lf.vals[j] for j in month_idx if j < len(lf.vals)))
        if g.startswith("S_"):
            parsed_s += abs(m_sum) if m_sum < 0 and parsed_s == 0 else m_sum
        elif g in ("EXCLUDED", "INV_CAPEX"):
            parsed_excl_inv += abs(m_sum)
        else:
            parsed_tvc_oe += abs(m_sum)

    parsed_s = abs(parsed_s) if parsed_s < 0 else parsed_s
    parsed_exp_all = parsed_tvc_oe + parsed_excl_inv

    reasons: list[str] = []
    severe_fail = False

    if len(an.leaves) < 2:
        severe_fail = True
        reasons.append("Failā tika atrasti mazāk par 2 pamatkontiem.")

    if expected_months > 0 and parsed_months != expected_months:
        if abs(parsed_months - expected_months) >= 2 or parsed_months == 0:
            severe_fail = True
        reasons.append(f"Norādītais mēnešu skaits: {expected_months}, bet failā nolasīti: {parsed_months}.")

    rev_diff_pct = 0.0
    if expected_revenue > 0:
        rev_diff_pct = abs(parsed_s - expected_revenue) / expected_revenue * 100.0
        if rev_diff_pct > 12.0:
            severe_fail = True
            reasons.append(
                f"Ieņēmumi (S) būtiski atšķiras ({rev_diff_pct:.1f}%): norādījāt {expected_revenue:,.0f} €, sistēma nolasīja {parsed_s:,.0f} €.".replace(",", " ")
            )
        elif rev_diff_pct > 6.0:
            reasons.append(
                f"Neliela ieņēmumu (S) novirze ({rev_diff_pct:.1f}%): norādījāt {expected_revenue:,.0f} €, nolasīts {parsed_s:,.0f} €.".replace(",", " ")
            )
    elif parsed_s <= 0:
        severe_fail = True
        reasons.append("Failā netika atrasti realizācijas ieņēmumi (S).")

    exp_diff_pct = 0.0
    best_exp_val = parsed_exp_all
    if expected_expenses > 0:
        diff_all = abs(parsed_exp_all - expected_expenses) / expected_expenses * 100.0
        diff_op = abs(parsed_tvc_oe - expected_expenses) / expected_expenses * 100.0
        if diff_op < diff_all:
            exp_diff_pct, best_exp_val = diff_op, parsed_tvc_oe
        else:
            exp_diff_pct, best_exp_val = diff_all, parsed_exp_all

        if exp_diff_pct > 15.0:
            severe_fail = True
            reasons.append(
                f"Izdevumi būtiski atšķiras ({exp_diff_pct:.1f}%): norādījāt {expected_expenses:,.0f} €, sistēma nolasīja {best_exp_val:,.0f} €.".replace(",", " ")
            )
        elif exp_diff_pct > 8.0:
            reasons.append(
                f"Neliela izdevumu novirze ({exp_diff_pct:.1f}%): norādījāt {expected_expenses:,.0f} €, nolasīts {best_exp_val:,.0f} €.".replace(",", " ")
            )
    elif parsed_tvc_oe <= 0:
        severe_fail = True
        reasons.append("Failā netika atrastas izdevumu pozīcijas (TVC/OE).")

    if severe_fail or ambiguous_count > 6:
        status = "RED"
        if ambiguous_count > 6:
            reasons.append(f"Pārāk daudz neskaidru kontu ({ambiguous_count}), kurus nevar droši automātiski klasificēt.")
    elif ambiguous_count > 0:
        status = "YELLOW"
        reasons.append(f"Nepieciešams precizēt {ambiguous_count} neskaidru(-s) kontu(-s), bet kopējie skaitļi sakrīt.")
    else:
        status = "GREEN"

    return {
        "status": status,
        "parsed_months": parsed_months,
        "parsed_s": round(parsed_s, 2),
        "parsed_exp": round(best_exp_val, 2),
        "parsed_tvc_oe": round(parsed_tvc_oe, 2),
        "rev_diff_pct": round(rev_diff_pct, 1),
        "exp_diff_pct": round(exp_diff_pct, 1),
        "ambiguous_count": ambiguous_count,
        "reasons": reasons,
    }


def leaf_amounts(leaves: list[Leaf], income_ids: set[str] | None) -> tuple[np.ndarray, bool]:
    if not leaves:
        return np.zeros((0, 1)), True
    rows, complete = [], True
    for lf in leaves:
        if income_ids is not None:
            is_inc = lf.id in income_ids
            non_zero = lf.vals[np.abs(lf.vals) > 1e-6]
            median_sign = np.median(non_zero) if len(non_zero) > 0 else 1.0
            m = (1 if median_sign >= 0 else -1) if is_inc else (-1 if median_sign >= 0 else 1)
        elif lf.mult is not None:
            m = lf.mult
        else:
            m, complete = 0, False
        rows.append(m * lf.vals)
    return np.array(rows), complete


def reconcile(an: Analysis, st: Structure, income_ids: set[str] | None = None) -> dict:
    out = {"status": "skip", "table": None, "message": ""}
    if st.result_row is None:
        out["message"] = "Gala rezultāta rinda nav norādīta — salīdzināšana nav iespējama."
        return out
    pos = next((ln.pos for ln in an.ex.lines if ln.row == st.result_row), None)
    if pos is None:
        out["message"] = "Gala rezultāta rinda nav atrasta rindu sarakstā."
        return out
    A, complete = leaf_amounts(an.leaves, income_ids)
    if not complete:
        out["status"] = "deferred"
        out["message"] = "Izdevumu zīme tiks noteikta pēc klasifikācijas."
        return out
    calc = A.sum(axis=0)
    rep = an.ex.lines[pos].vals
    diff = calc - rep
    tbl = pd.DataFrame(
        {"Periods": [p["label"] for p in an.ex.period_cols], "Σ lapas": calc, "Faila rezultāts": rep, "Starpība": diff}
    )
    ok = bool(np.all(np.abs(diff) <= max(an.ex.tol * 3, 1.0)))
    out.update(
        status="ok" if ok else "fail",
        table=tbl,
        message="Visu lapu summa sakrīt ar faila gala rezultātu." if ok else "Lapu summa NESAKRĪT ar faila gala rezultātu.",
    )
    return out


def _tool_input(resp, name: str):
    return next((b for b in resp.content if getattr(b, "type", "") == "tool_use" and b.name == name), None)


def pick_sheet(client, model: str, grids: dict[str, pd.DataFrame]) -> str:
    if len(grids) == 1:
        return next(iter(grids))
    parts = [f"=== SHEET '{n}' ===\n{grid_preview(g, max_rows=30, max_cols=12)}" for n, g in list(grids.items())[:8]]
    resp = client.messages.create(
        model=model,
        max_tokens=300,
        system="Choose the sheet containing the profit and loss statement (PZA / income statement / operāciju konti 6xxx-8xxx).",
        tools=[CHOOSE_SHEET_TOOL],
        tool_choice={"type": "tool", "name": "choose_sheet"},
        messages=[{"role": "user", "content": "\n\n".join(parts)}],
    )
    sheet = _tool_input(resp, "choose_sheet").input["sheet"]
    return sheet if sheet in grids else next(iter(grids))


def request_structure(
    client,
    model: str,
    sheet: str,
    grid: pd.DataFrame,
    max_tries: int = 3,
    formula_rows: set[int] | None = None,
) -> Structure:
    msgs = [{"role": "user", "content": f"Sheet '{sheet}':\n{grid_preview(grid, formula_rows=formula_rows)}"}]
    last_errs: list[str] = []
    for _ in range(max_tries):
        resp = client.messages.create(
            model=model,
            max_tokens=2000,
            system=STRUCTURE_SYSTEM,
            tools=[STRUCTURE_TOOL],
            tool_choice={"type": "tool", "name": STRUCTURE_TOOL["name"]},
            messages=msgs,
        )
        tu = _tool_input(resp, STRUCTURE_TOOL["name"])
        d = dict(tu.input)
        d["sheet"] = sheet
        st = Structure.from_dict(d)
        last_errs = validate_structure(grid, st)
        if not last_errs:
            return st
        msgs += [
            {"role": "assistant", "content": resp.content},
            {
                "role": "user",
                "content": [
                    {
                        "type": "tool_result",
                        "tool_use_id": tu.id,
                        "is_error": True,
                        "content": "Validation failed: " + " ".join(last_errs) + " Fix and resend.",
                    }
                ],
            },
        ]
    raise ValueError("Struktūru neizdevās noteikt automātiski: " + " ".join(last_errs))
