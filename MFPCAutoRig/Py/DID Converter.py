"""
docx_table_to_excel_with_posresp_backend.py

Backend-friendly wrapper around the original docx->excel extraction script.

Behavior:
 - Same core logic as original script (header detection, Pos.Resp extraction, post-processing).
 - Accepts command-line arguments (overrides the fixed constants).
 - Arguments (positional):
     1) input DOCX path (required)
     2) output Excel path (required)
     3) heading to find (optional, default "DiagnosticMode")
     4) lookahead lines (optional, default 8)
 - Prints human-readable progress messages.
 - On successful save prints a line that starts with "OK:" so your C# can detect success.

Dependencies:
    pip install python-docx pandas openpyxl
"""
from pathlib import Path
import re
import shutil
import sys

import pandas as pd
from openpyxl import Workbook
from openpyxl.utils.dataframe import dataframe_to_rows
from openpyxl.styles import Border, Side, Alignment

# ----------------- DEFAULT CONFIG - can be overridden by CLI args -----------------
DEFAULT_HEADING = "DiagnosticMode"
DEFAULT_LOOKAHEAD = 8
BACKUP_SUFFIX = ".bak"
# ----------------------------------------------------------------------------------

TOKEN = r"(?:[0-9A-Za-z]{2})"
POSRESP_RE = re.compile(rf"\b({TOKEN}(?:\s+{TOKEN})+)\b", flags=re.IGNORECASE)


# ---------- DOCX helpers ----------
def normalize_text_for_match(s: str) -> str:
    if not isinstance(s, str):
        return ""
    return "".join(" ".join(s.split()).lower().split())


def extract_first_table_after_heading(docx_path: Path, heading: str):
    from docx import Document
    from docx.table import Table as DocxTable
    from docx.text.paragraph import Paragraph as DocxParagraph

    doc = Document(str(docx_path))
    body = doc.element.body
    heading_norm = normalize_text_for_match(heading)
    found_heading = False

    for child in body.iterchildren():
        tag = child.tag
        if tag.endswith('}p'):
            p = DocxParagraph(child, doc)
            txt = " ".join(p.text.split())
            if normalize_text_for_match(txt) == heading_norm:
                found_heading = True
        elif tag.endswith('}tbl'):
            if found_heading:
                tbl = DocxTable(child, doc)
                rows = []
                for r in tbl.rows:
                    cells = []
                    for c in r.cells:
                        cells.append(" ".join(c.text.split()))
                    if any(cell.strip() for cell in cells):
                        rows.append(cells)
                return rows
    return None


def docx_to_ordered_lines(docx_path: Path) -> list:
    from docx import Document
    from docx.table import Table as DocxTable
    from docx.text.paragraph import Paragraph as DocxParagraph

    doc = Document(str(docx_path))
    lines = []
    body = doc.element.body
    for child in body.iterchildren():
        tag = child.tag
        if tag.endswith('}p'):
            p = DocxParagraph(child, doc)
            txt = " ".join(p.text.split())
            if txt.strip():
                lines.append(txt)
        elif tag.endswith('}tbl'):
            tbl = DocxTable(child, doc)
            for r in tbl.rows:
                cells = []
                for c in r.cells:
                    cells.append(" ".join(c.text.split()))
                row_line = " ".join([c for c in cells if c.strip()])
                if row_line.strip():
                    lines.append(row_line)
    return lines


# ---------- token / posresp ----------
def extract_request_tokens(s: str) -> list:
    if not isinstance(s, str):
        return []
    s_norm = re.sub(r"0x", "", s, flags=re.IGNORECASE)
    s_norm = re.sub(r"[^\w]", " ", s_norm)
    tokens = re.findall(r"[0-9A-Za-z]{2}", s_norm)
    return [t.upper() for t in tokens]


def normalize_token_sequence(seq: str) -> str:
    return " ".join(seq.strip().split()).upper()


def strip_leading_request_from_candidate(request_tokens: list, candidate_str: str) -> str:
    cand_tokens = re.findall(r"[0-9A-Za-z]{2}", candidate_str)
    cand_tokens = [t.upper() for t in cand_tokens]
    if len(cand_tokens) >= len(request_tokens) and cand_tokens[:len(request_tokens)] == request_tokens:
        new_tokens = cand_tokens[len(request_tokens):]
    else:
        new_tokens = cand_tokens
    return " ".join(new_tokens)


def find_posresp_near_request_lines(doc_lines: list, request_str: str, lines_lookahead: int) -> str | None:
    tokens = extract_request_tokens(request_str)
    if not tokens:
        return None
    req_pattern = r"\b" + r"\W*".join(re.escape(t) for t in tokens) + r"\b"
    req_upper = " ".join(tokens).upper()

    for i, line in enumerate(doc_lines):
        if re.search(req_pattern, line, flags=re.IGNORECASE):
            block = " ".join(doc_lines[i:i + 1 + lines_lookahead])
            for pm in POSRESP_RE.finditer(block):
                cand = pm.group(1)
                cand_norm = normalize_token_sequence(cand)
                stripped = strip_leading_request_from_candidate([t.upper() for t in tokens], cand_norm)
                if not stripped:
                    continue
                stripped_norm = normalize_token_sequence(stripped)
                if stripped_norm == req_upper:
                    continue
                if len(stripped_norm.split()) >= 2:
                    return stripped_norm
    return None


# ---------- header detection helper ----------
def first_row_looks_like_header(row_values: list) -> bool:
    """
    Heuristic: return True if the first row contains likely header keywords.
    """
    keywords = ("service", "service/job", "prefix", "default session", "programming session", "extended diagnostic", "request")
    lowered = " ".join(str(v).strip().lower() for v in row_values)
    for k in keywords:
        if k in lowered:
            return True
    return False

def autofit_worksheet_columns(ws, min_width=12, max_width=60):
    """
    Auto-adjust column widths based on cell content length.
    OpenPyXL-safe AutoFit workaround.
    """
    for col_cells in ws.columns:
        max_length = 0
        col_letter = col_cells[0].column_letter

        for cell in col_cells:
            if cell.value:
                lines = str(cell.value).split("\n")
                for line in lines:
                    max_length = max(max_length, len(line))

        adjusted_width = min(max(max_length + 2, min_width), max_width)
        ws.column_dimensions[col_letter].width = adjusted_width


def add_preconditions_sheet(wb):
    """
    Creates 'Precondtions' sheet with predefined content and borders.
    Does not affect any existing sheets or logic.
    """
    from openpyxl.styles import Border, Side, Alignment

    ws = wb.create_sheet(title="Precondtions")

    pre_data = {
        "A3": "Test Environment",
        "A4": "Traceability",
        "A5": "Test Mode",
        "A7": "Init",
        "A8": "Clean Up",
        "B3": "VECTOR BENCH",
        "B4": "ASU-ASU-00D0-00000000-001.cdd",
        "B5": "Semi-Automated",
        "B6": "Test Case",
        "B7": (
            "Initialization:-\n"
            "Open CANoe and load the relevant .dbc file.\n"
            "Import the correct CDD file for ASU testing.\n"
            "Set up the test environment and ensure all hardware connections are secure.\n"
            "Set the Battery Voltage to 13.5 V"
        ),
        "B8": (
            "Clean Up:-\n"
            "Set the Battery Voltage to 0 (Zero)"
        ),
        "C6": "Expected",
        "C7": (
            "Verify that CANoe initializes with the correct database file.\n"
            "Verify that the CDD file is successfully imported, and the tool is ready for testing.\n"
            "Verify that all connections are verified, and the setup is ready for testing."
        ),
        "C8": "Verify that Component has Turned off",
    }

    # Write values with wrapping
    for cell, value in pre_data.items():
        ws[cell] = value
        ws[cell].alignment = Alignment(wrap_text=True, vertical="top")

    # Apply borders
    thin = Side(style="thin")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for row in ws.iter_rows(min_row=3, max_row=8, min_col=1, max_col=3):
        for cell in row:
            cell.border = border


# ---------- main ----------
def main():
    # --- Parse CLI args ---
    # Expecting: script.py <docx_path> <excel_out> [heading] [lookahead]
    argv = sys.argv
    if len(argv) < 3:
        print("Usage: python docx_table_to_excel_with_posresp_backend.py <input_docx> <output_xlsx> [heading] [lookahead]")
        sys.exit(1)

    DOCX_PATH = Path(argv[1])
    EXCEL_OUT = Path(argv[2])
    HEADING_TO_FIND = argv[3] if len(argv) >= 4 else DEFAULT_HEADING
    try:
        LINES_LOOKAHEAD = int(argv[4]) if len(argv) >= 5 else DEFAULT_LOOKAHEAD
    except ValueError:
        LINES_LOOKAHEAD = DEFAULT_LOOKAHEAD

    # validate input
    if not DOCX_PATH.exists():
        print(f"ERROR: DOCX file not found at: {DOCX_PATH}")
        sys.exit(1)

    print(f"Extracting table after heading '{HEADING_TO_FIND}' from {DOCX_PATH}")
    table_rows = extract_first_table_after_heading(DOCX_PATH, HEADING_TO_FIND)
    if table_rows is None:
        print(f"Error: Heading '{HEADING_TO_FIND}' not found or no table after heading.")
        sys.exit(1)
    if not table_rows:
        print("Error: extracted table empty.")
        sys.exit(1)

    # Normalize row lengths
    max_cols = max(len(r) for r in table_rows)
    norm_rows = [r + [""] * (max_cols - len(r)) for r in table_rows]
    df = pd.DataFrame(norm_rows)

    # Detect header row using heuristic
    header_row = df.iloc[0].astype(str).tolist()
    has_header = first_row_looks_like_header(header_row)

    if has_header:
        # Use first row as header
        df.columns = header_row
        df = df[1:].reset_index(drop=True)
        print("Header row detected and used from extracted table.")
    else:
        # No header: fallback behavior (use second column as Request)
        print("No header row detected in extracted table.")
        # keep df as-is (numeric columns)

    # ---------- identify request and posresp columns ----------
    col_request = None
    col_response = None
    if has_header:
        for candidate in ("Request", "REQUEST", "request", "Prefix", "prefix", "Req", "req"):
            if candidate in df.columns:
                col_request = candidate
                break
        for candidate in ("Response","Pos.Resp.", "Pos.Resp", "PosResp", "PosResp.", "Pos.Resp", "Pos Resp", "PosResp"):
            if candidate in df.columns:
                col_response = candidate
                break
    else:
        if df.shape[1] >= 2:
            col_request = df.columns[1]
            print(f"No header row with 'Request' found; using second column (index {col_request}) as Request.")
        else:
            print("ERROR: extracted table must have at least two columns.")
            sys.exit(1)

    if col_response is None:
        for c in df.columns:
            s = str(c).strip().lower().replace(" ", "").replace("_", "")
            if "pos" in s and "resp" in s:
                col_response = c
                break
    if col_response is None:
        df["Response"] = ""
        col_response = "Response"

    df.columns = [str(c) for c in df.columns]

    if isinstance(col_request, (int, float)):
        col_request_name = str(df.columns[int(col_request)])
    else:
        col_request_name = str(col_request)

    # ---------- drop rows with empty Request or LL ----------
    def row_has_ll_or_empty(val) -> bool:
        if pd.isna(val):
            return True
        s = str(val).strip()
        if not s:
            return True
        tokens = extract_request_tokens(s)
        if not tokens:
            return True
        for t in tokens:
            if t.upper() == "LL":
                return True
        return False

    mask_drop = df[col_request_name].apply(row_has_ll_or_empty)
    dropped_count = int(mask_drop.sum())
    if dropped_count > 0:
        print(f"Dropping {dropped_count} rows with empty Request or containing 'LL'.")
    df_proc = df.loc[~mask_drop].reset_index(drop=True)

    # Build doc lines once
    doc_lines = docx_to_ordered_lines(DOCX_PATH)

    df_proc.columns = [str(c) for c in df_proc.columns]

    # ---------- find Pos.Resp for each row ----------
    total = len(df_proc)
    found = 0
    print(f"Finding Pos.Resp. for {total} rows...")
    for idx, row in df_proc.iterrows():
        req_val = row.get(col_request_name)
        req_str = str(req_val).strip()
        res = find_posresp_near_request_lines(doc_lines, req_str, LINES_LOOKAHEAD)
        if res:
            df_proc.at[idx, col_response] = res
            found += 1
    print(f"Found {found} responses.")

    # ---------- POST-PROCESS & FORMATTING ----------
    if "Prefix" in df_proc.columns:
        df_proc.rename(columns={"Prefix": "Request"}, inplace=True)
        col_request_name = "Request"
    else:
        if col_request_name not in df_proc.columns:
            if df_proc.shape[1] >= 2:
                df_proc.rename(columns={df_proc.columns[1]: "Request"}, inplace=True)
                col_request_name = "Request"
            else:
                df_proc["Request"] = ""
                col_request_name = "Request"

    if not has_header and len(df_proc) > 0:
        # remove the first data row (preserve previous behavior)
        df_proc = df_proc.drop(df_proc.index[0]).reset_index(drop=True)

    svc_col = df_proc.columns[0]
    df_proc[svc_col] = df_proc[svc_col].astype(str).str.replace(r"^\s*-\s*", "", regex=True).str.strip()
    if svc_col != "Service/Job":
        df_proc.rename(columns={svc_col: "Service/Job"}, inplace=True)

    def find_pos_column_name(cols):
        for c in cols:
            s = str(c).strip().lower().replace(" ", "").replace("_", "")
            # accept "pos" + "resp" patterns OR an explicit "response" column
            if ("pos" in s and "resp" in s) or "response" in s:
                return str(c)
        if "Response" in cols:
            return "Response"
        return None


    pos_col = find_pos_column_name(df_proc.columns)
    if pos_col is None:
        df_proc["Response"] = ""
        pos_col = "Response"

    if "Request" not in df_proc.columns:
        if df_proc.shape[1] >= 2:
            df_proc.rename(columns={df_proc.columns[1]: "Request"}, inplace=True)
        else:
            df_proc["Request"] = ""

    cols = list(df_proc.columns)
    for c in ("Service/Job", "Request", pos_col):
        if c in cols:
            cols.remove(c)
    new_col_order = ["Service/Job", "Request", pos_col] + cols
    final_cols = [c for c in new_col_order if c in df_proc.columns]
    df_proc = df_proc[final_cols]

    # ---------- SAVE to Excel with autofilter & freeze ----------
    if EXCEL_OUT.exists():
        backup_path = EXCEL_OUT.with_name(EXCEL_OUT.name + BACKUP_SUFFIX)
        try:
            shutil.copy2(EXCEL_OUT, backup_path)
            print(f"Backed up existing output to: {backup_path}")
        except Exception as e:
            print(f"Warning: could not backup existing file: {e}")

    wb = Workbook()
    ws = wb.active
    ws.title = "ExtractedTable"

    add_preconditions_sheet(wb) 

    # write header
    ws.append(list(df_proc.columns))

    # write rows
    for r in dataframe_to_rows(df_proc, index=False, header=False):
        ws.append(r)

    # set auto-filter for the entire used range and freeze header row
    try:
        max_col = ws.max_column
        max_col_letter = ws.cell(row=1, column=max_col).column_letter
        last_row = ws.max_row
        ws.auto_filter.ref = f"A1:{max_col_letter}{last_row}"
        ws.freeze_panes = "A2"
    except Exception as e:
        print("Warning: could not set filter/freeze:", e)

    try:
        for ws in wb.worksheets:
            autofit_worksheet_columns(ws)
        wb.save(EXCEL_OUT)
        # IMPORTANT: print an OK: prefix so C# can detect success via output.StartsWith("OK:")
        print(f"OK: Saved Excel to: {EXCEL_OUT}")
    except Exception as e:
        print("Failed to save Excel:", e)
        sys.exit(1)


if __name__ == "__main__":
    main()
