from __future__ import annotations

from pathlib import Path
from dataclasses import dataclass
from typing import Any, List, Tuple, Optional, Dict
import re
import difflib

import numpy as np
import pandas as pd
from openpyxl.styles import PatternFill, Font
from openpyxl.utils import get_column_letter

# ============================================================
# =============== CONFIGURABLE CONSTANTS =====================
# ============================================================
PERFORMANCE_EXCEL = Path(r"Fund wise_DSP FM wise performance report-Mar-26.xlsx")

# We now derive the category from the extracted FILE NAME (stem).
# We will STILL read extracted tables from a single sheet in that file (typically your combined extraction sheet).
EXTRACTED_SHEET = "All Tables"      # change if your extracted tables live on another sheet

OUTPUT_DIR = Path("Output")         # input folder with many extracted excels
COMPARE_DIR = Path("compare")       # per-file outputs go here

# Matching behavior
PRIMARY_THRESHOLD   = 1.00
SECONDARY_THRESHOLD = 0.90
ATOL = 5e-4
RTOL = 1e-3
MIN_OVERLAP_CELLS = 12
MODE = "subset"                     # "subset" (sliding window) or "overlap"

# Alignment controls
ALIGN_COLUMNS = True
ALIGN_ROWS = True
MAX_ROW_PERM = 7

# Consolidated summary (optional)
GLOBAL_SUMMARY_XLSX = Path("arb_compare_summary.xlsx")
# ============================================================


# -----------------------------
# Normalization helpers
# -----------------------------
NULL_STRINGS = {
    "", "na", "n/a", "null", "none", "-", "--", "—", "–", "nan", "nil", "nill", "n.a.", "n.a"
}
CURRENCY_SIGNS = {"₹", "$", "€", "£", "¥"}

def _to_na(val: Any) -> Any:
    if pd.isna(val):
        return np.nan
    if isinstance(val, str) and val.strip().lower() in NULL_STRINGS:
        return np.nan
    return val

def _strip_currency_and_dashes(s: str) -> str:
    s = s.replace("—", "-").replace("–", "-")
    for sym in CURRENCY_SIGNS:
        s = s.replace(sym, "")
    return s

def _parse_number(x: Any) -> Any:
    if x is None or (isinstance(x, float) and np.isnan(x)):
        return np.nan
    if isinstance(x, (int, float, np.integer, np.floating)):
        return float(x)
    if isinstance(x, str):
        s = _strip_currency_and_dashes(x.strip())
        if s == "" or s.lower() in NULL_STRINGS:
            return np.nan
        neg = False
        if s.startswith("(") and s.endswith(")"):
            s = s[1:-1]
            neg = True
        s = s.replace(",", "")
        pct = False
        if s.endswith("%"):
            s = s[:-1]
            pct = True
        try:
            val = float(s)
            if pct:
                val /= 100.0
            if neg:
                val = -val
            return val
        except ValueError:
            return x
    return x

def _normalize_frame_values(df: pd.DataFrame) -> pd.DataFrame:
    out = df.copy()
    for col in out.columns:
        out[col] = out[col].map(_to_na)
        out[col] = out[col].map(lambda v: _strip_currency_and_dashes(v.strip()) if isinstance(v, str) else v)
        out[col] = out[col].map(_parse_number)
    return out

def _is_blank_row(row: pd.Series) -> bool:
    if row.isna().all():
        return True
    vals = [str(x).strip().lower() for x in row.values if not pd.isna(x)]
    return all(v in NULL_STRINGS for v in vals) if vals else True

def _split_blocks_by_blank_rows(df: pd.DataFrame) -> List[pd.DataFrame]:
    blocks: List[pd.DataFrame] = []
    start = None
    for i in range(len(df)):
        blank = _is_blank_row(df.iloc[i])
        if start is None and not blank:
            start = i
        elif start is not None and blank:
            blk = df.iloc[start:i].copy()
            if not blk.dropna(how="all", axis=1).dropna(how="all", axis=0).empty:
                blocks.append(blk)
            start = None
    if start is not None:
        blk = df.iloc[start:].copy()
        if not blk.dropna(how="all", axis=1).dropna(how="all", axis=0).empty:
            blocks.append(blk)
    return blocks

def _header_plus_data_from_block(block: pd.DataFrame, skip_title_row: bool) -> Tuple[List[str] | None, pd.DataFrame]:
    b = block.reset_index(drop=True).dropna(how="all", axis=1)
    if b.empty:
        return None, b
    if skip_title_row:
        if len(b) >= 2:
            header = b.iloc[1].tolist()
            data = b.iloc[2:].copy()
            data.columns = [str(c) if not pd.isna(c) else f"Col{idx+1}" for idx, c in enumerate(header)]
            return header, data
        return None, pd.DataFrame()
    else:
        header = b.iloc[0].tolist()
        data = b.iloc[1:].copy()
        data.columns = [str(c) if not pd.isna(c) else f"Col{idx+1}" for idx, c in enumerate(header)]
        return header, data

def load_tables_from_extracted(excel_path: Path, sheet_name: str) -> List[pd.DataFrame]:
    raw = pd.read_excel(excel_path, sheet_name=sheet_name, header=None, engine="openpyxl")
    blocks = _split_blocks_by_blank_rows(raw)
    tables: List[pd.DataFrame] = []
    for blk in blocks:
        _hdr, data = _header_plus_data_from_block(blk, skip_title_row=True)
        if data is not None and not data.empty:
            tables.append(data.reset_index(drop=True))
    return tables

def load_tables_from_performance(excel_path: Path, sheet_name: str) -> List[pd.DataFrame]:
    raw = pd.read_excel(excel_path, sheet_name=sheet_name, header=None, engine="openpyxl")
    blocks = _split_blocks_by_blank_rows(raw)
    tables: List[pd.DataFrame] = []
    for blk in blocks:
        _hdr, data = _header_plus_data_from_block(blk, skip_title_row=False)
        if data is not None and not data.empty:
            tables.append(data.reset_index(drop=True))
    return tables


# -----------------------------
# Cell compare — integer-aware
# -----------------------------
INT_EPS = 1e-9

def _is_int_like(x: Any) -> bool:
    return isinstance(x, (int, float, np.floating)) and not pd.isna(x) and abs(float(x) - round(float(x))) < INT_EPS

def _cells_equal(a: Any, b: Any, atol: float, rtol: float) -> bool:
    if isinstance(a, str) and a.strip().lower() in NULL_STRINGS:
        a = np.nan
    if isinstance(b, str) and b.strip().lower() in NULL_STRINGS:
        b = np.nan
    if pd.isna(a) and pd.isna(b):
        return True
    if isinstance(a, (int, float, np.floating)) and isinstance(b, (int, float, np.floating)):
        a = float(a); b = float(b)
        if _is_int_like(a) and _is_int_like(b):
            return int(round(a)) == int(round(b))
        return bool(np.isclose(a, b, atol=atol, rtol=rtol, equal_nan=False))
    return str(a) == str(b)


# -----------------------------
# Alignment utilities
# -----------------------------
def _best_column_alignment(A: pd.DataFrame, B: pd.DataFrame, atol: float, rtol: float) -> List[int]:
    r = min(len(A), len(B))
    CA, CB = A.shape[1], B.shape[1]
    scores = np.zeros((CA, CB), dtype=int)
    for i in range(CA):
        for j in range(CB):
            eq = 0
            for k in range(r):
                if _cells_equal(A.iat[k, i], B.iat[k, j], atol, rtol):
                    eq += 1
            scores[i, j] = eq

    used_B = set()
    permAtoB = [-1] * CA
    pairs = [(scores[i, j], i, j) for i in range(CA) for j in range(CB)]
    pairs.sort(reverse=True)
    for sc, i, j in pairs:
        if permAtoB[i] == -1 and j not in used_B:
            permAtoB[i] = j
            used_B.add(j)

    taken = set()
    permB: List[int] = []
    for i in range(CA):
        j = permAtoB[i]
        if j != -1 and j not in taken:
            permB.append(j); taken.add(j)
        else:
            for jj in range(CB):
                if jj not in taken:
                    permB.append(jj); taken.add(jj); break
    for jj in range(CB):
        if jj not in taken:
            permB.append(jj)
    return permB

def _best_row_alignment(A: pd.DataFrame, B: pd.DataFrame, atol: float, rtol: float) -> List[int]:
    rA, cA = A.shape
    rB, cB = B.shape
    r = min(rA, rB)
    C = min(cA, cB)
    sim = np.zeros((rA, rB), dtype=int)
    for i in range(rA):
        for j in range(rB):
            eq = 0
            for k in range(C):
                if _cells_equal(A.iat[i, k], B.iat[j, k], atol, rtol):
                    eq += 1
            sim[i, j] = eq

    import itertools
    if r <= MAX_ROW_PERM:
        best = -1
        best_perm = None
        for js in itertools.permutations(range(rB), r):
            score = sum(sim[i, js[i]] for i in range(r))
            if score > best:
                best, best_perm = score, list(js)
        rest = [x for x in range(rB) if x not in best_perm]
        return best_perm + rest
    else:
        pairs = [(sim[i, j], i, j) for i in range(rA) for j in range(rB)]
        pairs.sort(reverse=True)
        usedB = set(); usedA = set(); order = [-1] * rB
        for sc, i, j in pairs:
            if i in usedA or j in usedB:
                continue
            order[j] = i
            usedA.add(i); usedB.add(j)
            if len(usedA) >= r:
                break
        front: List[int] = []
        for i in range(rA):
            for j in range(rB):
                if order[j] == i:
                    front.append(j)
        rest = [j for j in range(rB) if j not in front]
        return front + rest


# -----------------------------
# Match detail DTO
# -----------------------------
@dataclass
class MatchDetail:
    compared_cells: int
    matched_cells: int
    match_ratio: float
    row_offset: int
    col_offset: int
    rows_compared: int
    cols_compared: int
    mask_matches: Optional[np.ndarray] = None


# -----------------------------
# Core comparers
# -----------------------------
def _aligned_blocks_with_mask(A: pd.DataFrame, B: pd.DataFrame, atol: float, rtol: float
                              ) -> Tuple[pd.DataFrame, pd.DataFrame, MatchDetail]:
    if ALIGN_COLUMNS and A.shape[1] > 1 and B.shape[1] > 1:
        perm = _best_column_alignment(A, B, atol, rtol)
        B = B.iloc[:, perm].reset_index(drop=True)

    if ALIGN_ROWS and A.shape[0] > 1 and B.shape[0] > 1:
        permr = _best_row_alignment(A, B, atol, rtol)
        B = B.iloc[permr, :].reset_index(drop=True)

    r = min(len(A), len(B))
    c = min(A.shape[1], B.shape[1])
    compared = r * c
    mask = np.zeros((r, c), dtype=bool)
    matched = 0
    for i in range(r):
        for j in range(c):
            ok = _cells_equal(A.iat[i, j], B.iat[i, j], atol, rtol)
            mask[i, j] = ok
            matched += int(ok)
    det = MatchDetail(compared, matched, matched/compared if compared else 1.0, 0, 0, r, c, mask)
    return A.iloc[:r, :c].reset_index(drop=True), B.iloc[:r, :c].reset_index(drop=True), det

def _compare_overlap(a: pd.DataFrame, b: pd.DataFrame, atol: float, rtol: float) -> MatchDetail:
    A = _normalize_frame_values(a).dropna(how="all", axis=1).dropna(how="all", axis=0).reset_index(drop=True)
    B = _normalize_frame_values(b).dropna(how="all", axis=1).dropna(how="all", axis=0).reset_index(drop=True)
    if A.empty or B.empty:
        if A.empty and B.empty:
            return MatchDetail(0, 0, 1.0, 0, 0, 0, 0, None)
        return MatchDetail(0, 0, 0.0, 0, 0, 0, 0, None)

    r = min(len(A), len(B))
    c = min(A.shape[1], B.shape[1])
    if r * c < MIN_OVERLAP_CELLS:
        return MatchDetail(r * c, 0, 0.0, 0, 0, r, c, None)

    A = A.iloc[:r, :c]; B = B.iloc[:r, :c]
    _, _, det = _aligned_blocks_with_mask(A, B, atol, rtol)
    return det

def _compare_subset(a: pd.DataFrame, b: pd.DataFrame, atol: float, rtol: float) -> MatchDetail:
    A = _normalize_frame_values(a).dropna(how="all", axis=1).dropna(how="all", axis=0).reset_index(drop=True)
    B = _normalize_frame_values(b).dropna(how="all", axis=1).dropna(how="all", axis=0).reset_index(drop=True)
    if A.empty or B.empty:
        if A.empty and B.empty:
            return MatchDetail(0, 0, 1.0, 0, 0, 0, 0, None)
        return MatchDetail(0, 0, 0.0, 0, 0, 0, 0, None)

    if A.shape[0] * A.shape[1] > B.shape[0] * B.shape[1]:
        A, B = B, A

    rA, cA = A.shape
    rB, cB = B.shape

    best = MatchDetail(0, 0, 0.0, 0, 0, 0, 0, None)
    best_mask = None

    for ro in range(0, max(1, rB - rA + 1)):
        for co in range(0, max(1, cB - cA + 1)):
            r = min(rA, rB - ro)
            c = min(cA, cB - co)
            if r <= 0 or c <= 0:
                continue
            if r * c < MIN_OVERLAP_CELLS:
                continue

            A_slice = A.iloc[:r, :c].reset_index(drop=True)
            B_slice = B.iloc[ro: ro + r, co: co + c].reset_index(drop=True)

            _, _, det = _aligned_blocks_with_mask(A_slice, B_slice, atol, rtol)
            if (det.match_ratio > best.match_ratio) or (
                np.isclose(det.match_ratio, best.match_ratio) and det.compared_cells > best.compared_cells
            ):
                best = MatchDetail(det.compared_cells, det.matched_cells, det.match_ratio,
                                   ro, co, det.rows_compared, det.cols_compared, det.mask_matches)
                best_mask = det.mask_matches

    if best.compared_cells == 0:
        return _compare_overlap(A, B, atol, rtol)
    best.mask_matches = best_mask
    return best

def compare_pair(df1: pd.DataFrame, df2: pd.DataFrame, mode: str, atol: float, rtol: float) -> MatchDetail:
    return _compare_subset(df1, df2, atol, rtol) if (mode or "").lower() == "subset" else _compare_overlap(df1, df2, atol, rtol)


# -----------------------------
# NEW: Category (from FILE NAME) and performance sheet discovery
# -----------------------------
def _normalize_token(s: str) -> str:
    s = s.strip().lower()
    s = s.replace("_", " ").replace("-", " ")
    s = re.sub(r"\s+", " ", s)
    return s

def _category_from_filename(path: Path) -> str:
    """
    Derive a category token from file name (stem).
    Examples:
      'Flexi Cap_output.xlsx' -> 'flexi cap'
      'DSP-FlexiCap-Extract.xls' -> 'dsp flexicap extract' -> best token 'flexi cap'
    Strategy:
      - normalize filename stem to words
      - search for known category keywords as a contiguous phrase
      - if none found, fall back to a cleaned stem (first 3 words typical)
    """
    stem = _normalize_token(path.stem)
    # Known categories (extend as needed for your environment)
    known = [
        "flexi cap", "large cap", "mid cap", "small cap", "multi cap",
        "value fund", "elss", "global equity", "corporate bond", "debt", "banking & psu", "short term", "liquid"
    ]

    # Try to find a known category inside the stem
    for cat in known:
        if cat in stem:
            return cat

    # Try fuzzy (phrase) using difflib against the entire stem
    # We map known category (no spaces variations) to match variants.
    candidates = {cat: cat.replace(" ", "") for cat in known}
    best = None
    best_score = 0.0
    flat_stem = stem.replace(" ", "")
    for cat, flat_cat in candidates.items():
        score = difflib.SequenceMatcher(None, flat_cat, flat_stem).ratio()
        if score > best_score:
            best, best_score = cat, score
    if best and best_score >= 0.6:
        return best

    # Fallback: take first 2–3 words of the stem as a token
    words = stem.split()
    if len(words) >= 2:
        return " ".join(words[:2])
    return stem

def _find_performance_dir_reg_sheets(perf_path: Path, category_token: str) -> Dict[str, Optional[str]]:
    """
    Find performance workbook sheets matching the category token, and classify into DIR and REG.
    Uses explicit tag search first, then fuzzy best matches.
    """
    xls = pd.ExcelFile(perf_path, engine="openpyxl")
    names = xls.sheet_names
    cf_names = [n.lower() for n in names]
    cat = category_token.lower()

    # Helper to rank sheets by closeness to "<category> <plan>"
    def best_fuzzy(target_phrase: str) -> Optional[str]:
        scores = [(n, difflib.SequenceMatcher(None, n.lower(), target_phrase.lower()).ratio()) for n in names]
        scores.sort(key=lambda x: x[1], reverse=True)
        return scores[0][0] if scores and scores[0][1] >= 0.55 else None  # threshold tuned pragmatic

    # Explicit detection (preferred)
    dir_indicators = [" dir", " direct", "-dir", "_dir", "(dir", "(direct", " direct plan", " - dir"]
    reg_indicators = [" reg", " regular", "-reg", "_reg", "(reg", "(regular", " regular plan", " - reg"]

    dir_name = None
    reg_name = None

    # 1) Direct matches where category is contained in sheet name
    for n, cf in zip(names, cf_names):
        if cat in cf:
            if any(tok in cf for tok in dir_indicators):
                dir_name = dir_name or n
            if any(tok in cf for tok in reg_indicators):
                reg_name = reg_name or n

    # 2) If any missing, try fuzzy for specific targets
    if dir_name is None:
        dir_name = best_fuzzy(f"{category_token} dir") or best_fuzzy(f"{category_token} direct")
    if reg_name is None:
        reg_name = best_fuzzy(f"{category_token} reg") or best_fuzzy(f"{category_token} regular")

    # 3) As last resort: if only one category-like sheet exists, use it for both to allow inspection
    if dir_name is None and reg_name is None:
        # pick best fuzzy to just category
        any_cat = best_fuzzy(category_token)
        dir_name = any_cat
        reg_name = any_cat

    return {"dir": dir_name, "reg": reg_name}


# -----------------------------
# Reporting helpers
# -----------------------------
def _fmt_shape(df: pd.DataFrame) -> str:
    return f"{df.shape[0]}x{df.shape[1]}"

def _build_diffs_table(left_slice: pd.DataFrame, right_slice: pd.DataFrame,
                       mask: np.ndarray, atol: float, rtol: float,
                       row_offset: int, col_offset: int) -> pd.DataFrame:
    rows = []
    r, c = mask.shape
    for i in range(r):
        for j in range(c):
            if not mask[i, j]:
                lv = left_slice.iat[i, j]
                rv = right_slice.iat[i, j]
                abs_diff = ""
                rel_diff = ""
                if isinstance(lv, (int, float, np.floating)) and isinstance(rv, (int, float, np.floating)):
                    lvf, rvf = float(lv), float(rv)
                    abs_diff = lvf - rvf
                    denom = max(abs(rvf), 1e-12)
                    rel_diff = abs_diff / denom
                rows.append({
                    "ComparedRow": i + 1,
                    "ComparedCol": j + 1,
                    "OutputValue": lv,
                    "ReferenceValue": rv,
                    "AbsDiff(if numeric)": abs_diff,
                    "RelDiff(if numeric)": rel_diff,
                    "RowOffsetInRight": row_offset,
                    "ColOffsetInRight": col_offset,
                })
    return pd.DataFrame(rows)

def _write_highlighted_pair(writer: pd.ExcelWriter, sheet: str,
                            left: pd.DataFrame, right: pd.DataFrame,
                            detail: MatchDetail, atol: float, rtol: float) -> Optional[pd.DataFrame]:

    L = _normalize_frame_values(left)
    R = _normalize_frame_values(right)

    r, c = detail.rows_compared, detail.cols_compared
    ro, co = detail.row_offset, detail.col_offset
    Ls = L.iloc[:r, :c].reset_index(drop=True)
    Rs = R.iloc[ro: ro + r, co: co + c].reset_index(drop=True)

    if ALIGN_COLUMNS and Ls.shape[1] > 1 and Rs.shape[1] > 1:
        perm = _best_column_alignment(Ls, Rs, atol, rtol)
        Rs = Rs.iloc[:, perm].reset_index(drop=True)
    if ALIGN_ROWS and Ls.shape[0] > 1 and Rs.shape[0] > 1:
        permr = _best_row_alignment(Ls, Rs, atol, rtol)
        Rs = Rs.iloc[permr, :].reset_index(drop=True)

    if detail.mask_matches is None or detail.mask_matches.shape != (r, c):
        _, _, temp = _aligned_blocks_with_mask(Ls, Rs, atol, rtol)
        mask = temp.mask_matches
    else:
        mask = detail.mask_matches

    meta = pd.DataFrame({
        "Output shape": [_fmt_shape(L)],
        "Reference shape": [_fmt_shape(R)],
        "ComparedCells": [detail.compared_cells],
        "MatchedCells": [detail.matched_cells],
        "MismatchCount": [int(detail.compared_cells - detail.matched_cells)],
        "MatchRatio": [round(detail.match_ratio, 6)],
        "RowOffset": [ro],
        "ColOffset": [co],
    })
    meta.to_excel(writer, sheet_name=sheet, index=False, startrow=0)

    startrow = len(meta) + 2
    c = Ls.shape[1]
    Ls.to_excel(writer, sheet_name=sheet, startrow=startrow, startcol=0, index=False)
    Rs.to_excel(writer, sheet_name=sheet, startrow=startrow, startcol=c + 3, index=False)

    ws = writer.sheets[sheet]
    red = PatternFill(start_color="FFF4CCCC", end_color="FFF4CCCC", fill_type="solid")
    bold = Font(bold=True)

    for j in range(1, c + 1):
        ws.cell(row=startrow + 1, column=j).font = bold
        ws.cell(row=startrow + 1, column=c + 4 + j).font = bold

    for i in range(r):
        for j in range(c):
            if not mask[i, j]:
                ws.cell(row=startrow + 1 + 1 + i, column=1 + j).fill = red
                ws.cell(row=startrow + 1 + 1 + i, column=c + 4 + j).fill = red

    total_cols = c + 3 + c
    for col in range(1, total_cols + 2):
        ws.column_dimensions[get_column_letter(col)].width = 12

    return _build_diffs_table(Ls, Rs, mask, atol, rtol, ro, co)


# -----------------------------
# Runner: per-file; plan-wise (DIR/REG) against performance sheets found from FILE NAME
# -----------------------------
def run() -> None:
    COMPARE_DIR.mkdir(parents=True, exist_ok=True)

    if not PERFORMANCE_EXCEL.exists():
        raise RuntimeError(f"Performance workbook not found: {PERFORMANCE_EXCEL.resolve()}")

    if not OUTPUT_DIR.exists() or not OUTPUT_DIR.is_dir():
        raise RuntimeError(f"Output directory not found: {OUTPUT_DIR.resolve()}")
    excel_files = sorted([*OUTPUT_DIR.glob("*.xlsx"), *OUTPUT_DIR.glob("*.xls")])
    if not excel_files:
        raise RuntimeError(f"No Excel files found in {OUTPUT_DIR.resolve()}")

    global_rows: List[Dict[str, Any]] = []

    for f in excel_files:
        # 1) Derive category from FILE NAME
        category_token = _category_from_filename(f)

        # 2) Discover DIR/REG sheets in performance workbook for this category
        perf_sheets = _find_performance_dir_reg_sheets(PERFORMANCE_EXCEL, category_token)
        if perf_sheets["dir"] is None and perf_sheets["reg"] is None:
            print(f"[WARN] No performance sheets found for category '{category_token}' in {PERFORMANCE_EXCEL.name}. Skipping {f.name}.")
            continue

        # 3) Load extracted tables (from the configured extracted sheet)
        try:
            out_tables = load_tables_from_extracted(f, EXTRACTED_SHEET)
        except Exception as e:
            print(f"[WARN] Skipping {f.name}: failed to load extracted sheet '{EXTRACTED_SHEET}': {e}")
            continue

        if not out_tables:
            print(f"[WARN] No tables found in {f.name} (sheet={EXTRACTED_SHEET}); skipping.")
            continue

        # 4) For each plan present (DIR, REG), compare and write per-file outputs
        for plan_key, plan_sheet in [("DIR", perf_sheets["dir"]), ("REG", perf_sheets["reg"])]:
            if plan_sheet is None:
                continue

            try:
                perf_tables = load_tables_from_performance(PERFORMANCE_EXCEL, plan_sheet)
            except Exception as e:
                print(f"[WARN] {f.name}: cannot load performance sheet '{plan_sheet}': {e}")
                continue

            if not perf_tables:
                print(f"[WARN] {f.name}: performance sheet '{plan_sheet}' has no tables; skipping plan {plan_key}.")
                continue

            # Prepare per-file outputs
            cat_tag = re.sub(r"[^a-zA-Z0-9]+", "_", category_token).strip("_").upper() or "CATEGORY"
            per_file_details = COMPARE_DIR / f"{f.stem}_{cat_tag}_{plan_key}_details.xlsx"
            # per_file_summary = COMPARE_DIR / f"{f.stem}_{cat_tag}_{plan_key}_summary.xlsx"

            rows = []
            with pd.ExcelWriter(per_file_details, engine="openpyxl") as writer:
                for ri, r_tbl in enumerate(perf_tables, start=1):
                    best_idx = None
                    best_det: Optional[MatchDetail] = None

                    for oi, o_tbl in enumerate(out_tables, start=1):
                        det = compare_pair(r_tbl, o_tbl, MODE, ATOL, RTOL)
                        if det.compared_cells >= MIN_OVERLAP_CELLS and np.isclose(det.match_ratio, PRIMARY_THRESHOLD):
                            best_idx, best_det = oi, det
                            break
                        if (best_det is None) or (det.match_ratio > best_det.match_ratio) or (
                            np.isclose(det.match_ratio, best_det.match_ratio) and det.compared_cells > best_det.compared_cells
                        ):
                            best_idx, best_det = oi, det

                    if best_idx is None or best_det is None:
                        print(f"[WARN] No viable match for PerfTable {ri} in {f.name} ({plan_sheet}).")
                        continue

                    tier = "100%" if np.isclose(best_det.match_ratio, 1.0) else (">=90%" if best_det.match_ratio >= SECONDARY_THRESHOLD else "<90%")
                    passed = tier != "<90%"
                    mismatch_count = int(best_det.compared_cells - best_det.matched_cells)

                    left_df = out_tables[best_idx - 1]
                    sheet = f"P{ri}_T{best_idx}"
                    if len(sheet) > 31:
                        sheet = sheet[-31:]

                    _ = _write_highlighted_pair(writer, sheet, left_df, r_tbl, best_det, ATOL, RTOL)

                    rec = {
                        "Category": category_token,
                        "Plan": plan_key,
                        "PerfSheet": plan_sheet,
                        "PerfTable": ri,
                        "OutFile": f.name,
                        "OutSheet": EXTRACTED_SHEET,
                        "OutTableWithinSheet": best_idx,
                        "Tier": tier,
                        "MatchRatio": round(best_det.match_ratio, 6),
                        "ComparedCells": best_det.compared_cells,
                        "MatchedCells": best_det.matched_cells,
                        "MismatchCount": mismatch_count,
                        "Rows": best_det.rows_compared,
                        "Cols": best_det.cols_compared,
                        "RowOffset": best_det.row_offset,
                        "ColOffset": best_det.col_offset,
                        "Pass": passed
                    }
                    rows.append(rec)
                    global_rows.append(rec)

            # pd.DataFrame(rows).to_excel(per_file_summary, index=False)
            print(f"[OK] Wrote {plan_key} outputs for {f.name} (category='{category_token}', perf='{plan_sheet}'):\n - {per_file_details}")

    if global_rows:
        pd.DataFrame(global_rows).to_excel(GLOBAL_SUMMARY_XLSX, index=False)
        print(f"[OK] Wrote global summary:\n - {GLOBAL_SUMMARY_XLSX}")
    else:
        print("[INFO] No comparisons were performed; check warnings above.")


if __name__ == "__main__":
    run()