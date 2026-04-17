from __future__ import annotations

import re
from pathlib import Path
from typing import List, Tuple
import pandas as pd
import pypdfium2 as pdfium
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.cell.cell import MergedCell

# ======================
# CONFIG
# ======================
# Batch folders
PDF_DIR   = Path("aPRIL")      # folder containing input PDFs
OUTPUT_DIR = Path("OUTPUT")  # folder to receive the generated .xlsx files

START_PAGE = 3                    # 1-based (page 3 inclusive)

# NOTE: All geometry thresholds are in PDF POINTS (1/72 inch), not pixels.
ROW_TOLERANCE = 3.0               # points tolerance for grouping words into a row
COL_GAP_THRESHOLD = 25.0          # points gap to split columns
MIN_COLS_TO_TREAT_AS_TABLE = 3    # treat a row-group as table if it yields >= this many columns
INCLUDE_EMPTYISH_TABLES = False   # keep tiny/empty tables if True

# We want ALL tables, so no header filtering
REQUIRE_PERIOD_COLUMN = False  # (unused, kept for clarity)

# How far above a table to look for its title (in page points)
LABEL_SEARCH_WINDOW = 140.0

# Match fund/label lines; keeps "(Erstwhile ...)" if present.
# FIX: '&amp;' -> '&'
FUND_REGEX = re.compile(
    r"DSP\s+[A-Za-z0-9 &:+\-/]+?\s+(?:Fund|INDEX FUND)(?:\s*\([^)]*\))?",
    flags=re.IGNORECASE,
)

# ======================
# PyPDFium text utils
# ======================
def extract_char_stream(textpage: pdfium.TextPage) -> List[dict]:
    n = textpage.count_chars()
    chars = []
    for i in range(n):
        ch = textpage.get_text_range(i, 1)  # count=1 (avoid recursion bug)
        if not ch:
            continue
        l, b, r, t = textpage.get_charbox(i)
        yc = 0.5 * (b + t)
        chars.append({"ch": ch, "l": l, "b": b, "r": r, "t": t, "yc": yc})
    return chars

def _chars_to_word(seq: List[dict]) -> dict:
    wl = min(x["l"] for x in seq)
    wb = min(x["b"] for x in seq)
    wr = max(x["r"] for x in seq)
    wt = max(x["t"] for x in seq)
    text = "".join(x["ch"] for x in seq).strip()
    return {"text": text, "x0": wl, "y0": wb, "x1": wr, "y1": wt, "yc": 0.5*(wb+wt)}

def build_words(chars: List[dict], intra_word_gap_pts: float = 6.0) -> List[dict]:
    words, current = [], []
    for c in chars:
        if c["ch"].isspace():
            if current:
                words.append(_chars_to_word(current))
                current = []
            continue
        if current:
            prev = current[-1]
            gap = c["l"] - prev["r"]
            if gap > intra_word_gap_pts:
                words.append(_chars_to_word(current))
                current = [c]
            else:
                current.append(c)
        else:
            current.append(c)
    if current:
        words.append(_chars_to_word(current))
    return words

def cluster_rows(words: List[dict], row_tol: float = ROW_TOLERANCE) -> List[List[dict]]:
    if not words:
        return []
    # Sort by descending yc (top -> bottom in typical PDF coordinate system)
    words_sorted = sorted(words, key=lambda w: -w["yc"])
    rows, cur = [], [words_sorted[0]]
    for w in words_sorted[1:]:
        if abs(w["yc"] - cur[-1]["yc"]) <= row_tol:
            cur.append(w)
        else:
            rows.append(sorted(cur, key=lambda x: x["x0"]))
            cur = [w]
    rows.append(sorted(cur, key=lambda x: x["x0"]))
    return rows

def split_cols_in_row(row_words: List[dict], gap_threshold: float = COL_GAP_THRESHOLD) -> List[str]:
    if not row_words:
        return []
    cols, current = [], [row_words[0]["text"]]
    for prev, cur in zip(row_words, row_words[1:]):
        gap = cur["x0"] - prev["x1"]
        if gap > gap_threshold:
            cols.append(" ".join(current).strip())
            current = [cur["text"]]
        else:
            current.append(cur["text"])
    cols.append(" ".join(current).strip())
    return cols

# ----- table detection WITH SPANS (row indices) -----
def detect_tables_with_spans(rows: List[List[dict]]) -> List[Tuple[List[List[str]], int, int]]:
    """
    Return list of tuples: (table_cells, start_row_index, end_row_index)
    where table_cells is a list of row-lists (columns).
    """
    tables = []
    cur_cells: List[List[str]] = []
    cur_start = None

    for idx, r in enumerate(rows):
        cols = split_cols_in_row(r)
        if len(cols) >= MIN_COLS_TO_TREAT_AS_TABLE:
            if cur_start is None:
                cur_start = idx
            cur_cells.append(cols)
        else:
            if cur_cells:
                tables.append((cur_cells, cur_start, idx - 1))
                cur_cells, cur_start = [], None
    if cur_cells:
        tables.append((cur_cells, cur_start, len(rows) - 1))
    return tables

def normalize_table_rows(tbl: List[List[str]]) -> Tuple[List[List[str]], int]:
    max_len = max((len(r) for r in tbl), default=0)
    norm = []
    for r in tbl:
        if len(r) < max_len:
            r = r + [""] * (max_len - len(r))
        elif len(r) > max_len:
            r = r[:max_len]
        norm.append(r)
    return norm, max_len

# ======================
# Label detection (nearest above + fallbacks)
# ======================
def normalize_fund_label(label: str) -> str:
    """
    Clean small casing issues; keep '(Erstwhile ...)' intact.
    """
    s = " ".join(label.split())
    s = re.sub(r"\bfund\b", "Fund", s, flags=re.IGNORECASE)
    s = re.sub(r"\bindex\s+fund\b", "INDEX FUND", s, flags=re.IGNORECASE)
    return s

def detect_fund_label_from_text(full_text: str | None) -> str | None:
    if not full_text:
        return None
    matches = FUND_REGEX.findall(full_text)
    if matches:
        # prefer the longest (to capture '(Erstwhile …)')
        lbl = sorted(set(m.strip() for m in matches), key=len, reverse=True)[0]
        return normalize_fund_label(lbl)
    return None

def detect_fund_label_from_table(df: pd.DataFrame) -> str | None:
    # headers
    header_line = " ".join(map(str, df.columns))
    m = detect_fund_label_from_text(header_line)
    if m:
        return m
    # first few data rows
    for i in range(min(3, len(df))):
        line = " ".join(map(str, df.iloc[i].values))
        m = detect_fund_label_from_text(line)
        if m:
            return m
    return None

def build_row_text_index(rows: List[List[dict]]) -> List[dict]:
    """
    For each clustered row, return dict(text, yc).
    """
    idx = []
    for r in rows:
        if not r:
            continue
        text = " ".join(w["text"] for w in r).strip()
        if not text:
            continue
        yc_vals = [w["yc"] for w in r]
        yc = sum(yc_vals) / len(yc_vals)
        idx.append({"text": text, "yc": yc})
    return idx

def find_nearest_label_above(row_index: List[dict], table_top_y: float) -> str | None:
    """
    Among all row texts that match FUND_REGEX and are above the table (yc > table_top_y),
    return the one with smallest vertical distance within LABEL_SEARCH_WINDOW.
    """
    candidates = []
    for item in row_index:
        lbl = detect_fund_label_from_text(item["text"])
        if not lbl:
            continue
        dy = item["yc"] - table_top_y
        if dy > 0 and dy <= LABEL_SEARCH_WINDOW:
            candidates.append((dy, lbl))
    if candidates:
        candidates.sort(key=lambda x: x[0])  # smallest dy first
        return candidates[0][1]
    return None

def choose_fund_label(page_text: str | None, df: pd.DataFrame, last_seen: str | None,
                      table_top_y: float, row_index: List[dict],
                      page_num: int, block_idx: int) -> str:
    """
    Priority:
      1) nearest matching label above the table (within window)
      2) sniff inside the table header/first rows
      3) page-level regex
      4) carry-forward last seen
      5) synthetic fallback
    """
    lbl = find_nearest_label_above(row_index, table_top_y)
    if not lbl:
        lbl = detect_fund_label_from_table(df)
    if not lbl:
        lbl = detect_fund_label_from_text(page_text)
    if not lbl:
        lbl = last_seen
    if not lbl:
        lbl = f"Unlabeled Fund (Page {page_num}, Block {block_idx})"
    return normalize_fund_label(lbl)

# ======================
# Excel helpers (one-sheet blocks)
# ======================
def write_block(ws, start_row: int, title: str, df: pd.DataFrame) -> int:
    width = max(1, len(df.columns))
    end_col = width

    # Title row (merged)
    ws.merge_cells(start_row=start_row, start_column=1, end_row=start_row, end_column=end_col)
    title_cell = ws.cell(row=start_row, column=1, value=title)
    title_cell.font = Font(bold=True, size=13)
    title_cell.fill = PatternFill("solid", fgColor="FFF2CC")
    title_cell.alignment = Alignment(vertical="center", wrap_text=True)

    # Header row styling
    hdr_row = start_row + 1
    thin = Side(border_style="thin", color="FFBBBBBB")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for j, col in enumerate(df.columns, start=1):
        c = ws.cell(row=hdr_row, column=j, value=str(col))
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="FFEFEFEF")
        c.border = border
        c.alignment = Alignment(wrap_text=True, vertical="center")

    # Data rows
    for i, row_vals in df.iterrows():
        r = hdr_row + 1 + i
        for j, col in enumerate(df.columns, start=1):
            val = None if pd.isna(row_vals[col]) else row_vals[col]
            c = ws.cell(row=r, column=j, value=val)
            c.border = border
            c.alignment = Alignment(wrap_text=True, vertical="top")

    # Blank row after block
    return hdr_row + 1 + len(df.index) + 1

def autosize_columns(
    ws,
    max_width: int = 55,
    padding: int = 2,
    start_col: int = 1,
    end_col: int | None = None,
    start_row: int = 1,
    end_row: int | None = None,
):
    """
    Safe autosize even with merged cells.
    """
    end_col = end_col or ws.max_column
    end_row = end_row or ws.max_row
    for col_idx in range(start_col, end_col + 1):
        max_len = 0
        for row_idx in range(start_row, end_row + 1):
            cell = ws.cell(row=row_idx, column=col_idx)
            if isinstance(cell, MergedCell):
                continue
            val = cell.value
            if val is None:
                continue
            ln = len(str(val))
            if ln > max_len:
                max_len = ln
        ws.column_dimensions[get_column_letter(col_idx)].width = min(max_len + padding, max_width)

# ======================
# Core single-PDF processor (same behavior as before)
# ======================
def process_pdf_to_excel(input_pdf: Path, output_xlsx: Path) -> None:
    pdf = pdfium.PdfDocument(str(input_pdf))
    try:
        start_idx = max(0, START_PAGE - 1)

        blocks: List[tuple[str, pd.DataFrame]] = []
        last_fund = None

        for i in range(start_idx, len(pdf)):
            try:
                page = pdf[i]
                page_num = i + 1

                # Build text page once
                tp = page.get_textpage()

                # Full page text
                page_text = tp.get_text_range(0, tp.count_chars())

                # Build words → rows → tables (with spans)
                chars = extract_char_stream(tp)
                words = build_words(chars)
                rows = cluster_rows(words)
                row_index = build_row_text_index(rows)  # for nearest-above search
                tables_spans = detect_tables_with_spans(rows)

                block_idx_on_page = 0
                for t_cells, r_start, r_end in tables_spans:
                    t_norm, width = normalize_table_rows(t_cells)

                    # Heuristic: first alpha row as header
                    if t_norm and any(any(ch.isalpha() for ch in cell) for cell in t_norm[0]):
                        header = t_norm[0]
                        data = t_norm[1:]
                        cols = []
                        for j, name in enumerate(header):
                            name = (name or f"Col{j+1}").strip() or f"Col{j+1}"
                            if name in cols:
                                name = f"{name}_{j+1}"
                            cols.append(name)
                        df = pd.DataFrame(data, columns=cols)
                    else:
                        df = pd.DataFrame(t_norm, columns=[f"Col{k+1}" for k in range(width)])

                    # Cleanups (light)
                    df.replace(r"^\s*$", pd.NA, regex=True, inplace=True)
                    if not INCLUDE_EMPTYISH_TABLES:
                        df.dropna(how="all", axis=0, inplace=True)
                        df.dropna(how="all", axis=1, inplace=True)
                        if df.empty:
                            continue

                    block_idx_on_page += 1

                    # Compute table top y using the first row used in the table
                    first_row_words = rows[r_start] if 0 <= r_start < len(rows) else []
                    if first_row_words:
                        table_top_y = max(w["yc"] for w in first_row_words)
                    else:
                        # fallback if unexpected
                        table_top_y = max((w["yc"] for rr in rows for w in rr), default=0.0)

                    # ALWAYS label using nearest-above title with fallbacks
                    title = choose_fund_label(
                        page_text=page_text,
                        df=df,
                        last_seen=last_fund,
                        table_top_y=table_top_y,
                        row_index=row_index,
                        page_num=page_num,
                        block_idx=block_idx_on_page
                    )
                    last_fund = title  # carry forward
                    blocks.append((title, df))
            except Exception as e:
                print(f"[WARN] Skipping page {i+1} of '{input_pdf.name}' due to error: {e}")

        # Write one sheet with titled blocks
        wb = Workbook()
        ws = wb.active
        ws.title = "All Tables"

        cur = 1
        for title, df in blocks:
            cur = write_block(ws, cur, title, df)

        autosize_columns(ws)
        output_xlsx.parent.mkdir(parents=True, exist_ok=True)
        wb.save(output_xlsx)
        print(f"[OK] {input_pdf.name}: {len(blocks)} blocks -> {output_xlsx}")
    finally:
        del pdf

# ======================
# Batch runner
# ======================
def run_batch(pdf_dir: Path = PDF_DIR, out_dir: Path = OUTPUT_DIR) -> None:
    pdf_dir = Path(pdf_dir)
    out_dir = Path(out_dir)
    if not pdf_dir.exists():
        raise FileNotFoundError(f"Input folder not found: {pdf_dir.resolve()}")

    pdf_files = sorted([p for p in pdf_dir.glob("*.pdf") if p.is_file()])
    if not pdf_files:
        print(f"[INFO] No PDFs found in {pdf_dir.resolve()}")
        return

    print(f"[INFO] Found {len(pdf_files)} PDF(s) in {pdf_dir.resolve()}")
    for pdf_path in pdf_files:
        # Output filename mirrors input basename with .xlsx extension in OUTPUT/
        out_xlsx = out_dir / (pdf_path.stem + ".xlsx")
        try:
            process_pdf_to_excel(pdf_path, out_xlsx)
        except Exception as e:
            print(f"[ERROR] Failed '{pdf_path.name}': {e}")

if __name__ == "__main__":
    # Run batch over PDF/ -> OUTPUT/
    run_batch()