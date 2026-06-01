"""
The Circle Visitor Reconciliation Tool
=======================================
Accepts one Excel workbook (Visitor Report | Card Allocation | Access Log),
reconciles visitor data and produces a downloadable report workbook with:
  - Final Report  (fully populated Check-In, Check-Out, Duration, Card No.)
  - Discrepancies (unmatched visitors, missing check-outs, duplicate entries)
  - Dashboard     (KPI summary + unreturned cards detail)

Branding  →  Yellow #FFCD33 | Black #000000 | White #FFFFFF
"""

import difflib
import io
import re
from datetime import datetime, timedelta

import pandas as pd
import streamlit as st
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

# ──────────────────────────────────────────────────────────────────────────────
# CONSTANTS — exact sheet & column names as found in the workbook
# ──────────────────────────────────────────────────────────────────────────────

SHEET_VISITOR = "Visitor Report"
SHEET_CARD    = "Card Allocation"
SHEET_ACCESS  = "Access Log"
REQUIRED_SHEETS = [SHEET_VISITOR, SHEET_CARD, SHEET_ACCESS]

# Visitor Report columns
VR_DATE     = "Date"
VR_CARD     = "Card No."
VR_CHECKIN  = "Check-In Time"
VR_CHECKOUT = "Check Out Time"
VR_DURATION = "Duration"
VR_VISITOR  = "Visitor Name"
VR_EMAIL    = "Email ID"
VR_HOST     = "Host Name"
VR_COMPANY  = "Company Name"
VR_PURPOSE  = "Purpose of Visit"
REQUIRED_VR_COLS = [VR_DATE, VR_CARD, VR_CHECKIN, VR_CHECKOUT, VR_DURATION,
                    VR_VISITOR, VR_EMAIL, VR_HOST, VR_COMPANY, VR_PURPOSE]

# Card Allocation columns  (trailing spaces are stripped on load)
CA_DATE     = "Date"
CA_CARDNUM  = "Card number"
CA_NAME     = "Name"
CA_COMPANY  = "Company"
CA_RETURNED = "Returned"

REQUIRED_CA_COLS = [
    CA_DATE,
    CA_CARDNUM,
    CA_NAME,
    CA_COMPANY,
    CA_RETURNED,]

# Access Log columns
AL_NAME  = "Name"
AL_DATE  = "Date"
AL_FIRST = "First Swipe"
AL_LAST  = "Last swipe"
REQUIRED_AL_COLS = [AL_NAME, AL_DATE, AL_FIRST, AL_LAST]

# Brand colours (hex without #)
YELLOW  = "FFCD33"
BLACK   = "000000"
WHITE   = "FFFFFF"
LIGHT_Y = "FFF8DC"   # cornsilk — alternating row shading
RED_LT  = "FFE0E0"   # light red — discrepancy category highlight


# ──────────────────────────────────────────────────────────────────────────────
# PAGE CONFIG & CSS
# ──────────────────────────────────────────────────────────────────────────────

st.set_page_config(
    page_title="The Circle – Visitor Reconciliation",
    page_icon="🟡",
    layout="wide",
)

st.markdown(
    """
    <style>
      [data-testid="stAppViewContainer"] { background-color: #FFFFFF; }

      /* ── branded header ── */
      .tc-header {
          background-color: #FFCD33;
          padding: 22px 32px 16px 32px;
          border-radius: 10px;
          margin-bottom: 24px;
      }
      .tc-header h1 { color:#000; font-size:2rem; font-weight:800; margin:0; }
      .tc-header p  { color:#333; font-size:0.95rem; margin:6px 0 0 0; }

      /* ── KPI metric cards ── */
      .metric-card {
          background:#FFCD33; border-radius:8px; padding:16px 22px;
          text-align:center; margin-bottom:8px;
      }
      .metric-card .val { font-size:2.4rem; font-weight:900; color:#000; line-height:1; }
      .metric-card .lbl {
          font-size:0.75rem; font-weight:700; color:#333;
          margin-top:4px; text-transform:uppercase; letter-spacing:0.5px;
      }

      /* ── section sub-headers ── */
      .sec-head {
          font-size:1.05rem; font-weight:700; color:#000;
          border-left:5px solid #FFCD33; padding-left:10px;
          margin:20px 0 10px 0;
      }

      /* ── Generate Report button ── */
      [data-testid="stButton"] > button {
          background-color:#000 !important; color:#FFCD33 !important;
          font-weight:700 !important; border-radius:6px !important;
          border:none !important; padding:10px 28px !important;
      }
      [data-testid="stButton"] > button:hover { background-color:#222 !important; }

      /* ── Download button ── */
      [data-testid="stDownloadButton"] button {
          background-color:#FFCD33 !important; color:#000 !important;
          font-weight:700 !important; border:2px solid #000 !important;
          border-radius:6px !important; padding:10px 28px !important;
      }
      [data-testid="stDownloadButton"] button:hover { background-color:#e6b800 !important; }
    </style>
    """,
    unsafe_allow_html=True,
)

# ──────────────────────────────────────────────────────────────────────────────
# HEADER
# ──────────────────────────────────────────────────────────────────────────────

st.markdown(
    """
    <div class="tc-header">
        <h1>🟡 The Circle Visitor Reconciliation Tool</h1>
        <p>Upload the daily visitor workbook → reconcile cards &amp; access logs → download the completed report.</p>
    </div>
    """,
    unsafe_allow_html=True,
)


# ──────────────────────────────────────────────────────────────────────────────
# UTILITY FUNCTIONS
# ──────────────────────────────────────────────────────────────────────────────

def fmt_time(val) -> str:
    """
    Normalise any time-like value (timedelta, datetime, or string) to "HH:MM".
    Returns "" for NaN / None.
    """
    if pd.isna(val):
        return ""
    if isinstance(val, timedelta):
        total_mins = int(val.total_seconds() // 60)
        return f"{total_mins // 60:02d}:{total_mins % 60:02d}"
    if isinstance(val, datetime):
        return val.strftime("%H:%M")
    # e.g. "05:49:00" or "05:49"
    s = str(val).strip()
    parts = s.split(":")
    if len(parts) >= 2:
        try:
            return f"{int(parts[0]):02d}:{int(parts[1]):02d}"
        except ValueError:
            pass
    return s


def calc_duration(checkin: str, checkout: str) -> str:
    """
    Compute elapsed time as "HH:MM".
    Returns "" if either argument is missing or unparseable.
    """
    if not checkin or not checkout:
        return ""
    try:
        t_in  = datetime.strptime(checkin,  "%H:%M")
        t_out = datetime.strptime(checkout, "%H:%M")
        delta = t_out - t_in
        if delta.total_seconds() < 0:       # handles rare past-midnight case
            delta += timedelta(hours=24)
        total_mins = int(delta.total_seconds() // 60)
        return f"{total_mins // 60:02d}:{total_mins % 60:02d}"
    except ValueError:
        return ""


def _normalise(text: str) -> str:
    """Lowercase + collapse whitespace."""
    return re.sub(r"\s+", " ", str(text).strip().lower())


def _split_tokens(text: str) -> list[str]:
    """
    Split card-name / visitor-name on spaces AND on delimiter chars (+ & / -).
    Filters out tokens shorter than 3 characters to avoid noise.
    """
    cleaned = re.sub(r"[+&/\-]", " ", _normalise(text))
    return [t for t in cleaned.split() if len(t) >= 3]


def smart_match(card_name: str, visitor_name: str) -> bool:
    """
    Multi-strategy matching:

    For every token in card_name, attempt (in order):
      1. Exact token match against any visitor_name token.
      2. Fuzzy similarity ≥ 0.80 (handles typos like purvi/purvy, sweta/shweta).
         A length-ratio guard (visitor token ≥ 75 % of card token length) prevents
         short visitor tokens (e.g. "Anush") from false-matching longer card names
         (e.g. "anushka").
      3. Substring containment — card token appears literally inside visitor_name.

    All card_name tokens must match; any failing token means no overall match.
    """
    cn_tokens = _split_tokens(card_name)
    vn_tokens = _split_tokens(visitor_name)
    vn_full   = _normalise(visitor_name)

    if not cn_tokens:
        return False

    for ct in cn_tokens:
        matched = False

        # Strategy 1 & 2: compare against every visitor token
        for vt in vn_tokens:
            # length-ratio guard: skip if visitor token is too short vs card token
            if len(ct) > 0 and (len(vt) / len(ct)) < 0.75:
                continue
            similarity = difflib.SequenceMatcher(None, ct, vt).ratio()
            if similarity >= 0.80:
                matched = True
                break

        # Strategy 3: substring fallback (e.g. "joseph" inside "Joseph + Scott…")
        if not matched and ct in vn_full:
            matched = True

        if not matched:
            return False  # this card token couldn't be paired → no match

    return True


def find_card_for_visitor(
    visitor_name: str,
    visitor_date,
    card_df: pd.DataFrame,
) -> tuple[int | None, str | None]:
    """
    Search Card Allocation for a row whose Name matches visitor_name.
    Returns (card_number, matched_card_name) or (None, None).
    """
  visitor_date = pd.to_datetime(visitor_date).date()

same_day_cards = card_df[
    pd.to_datetime(card_df[CA_DATE]).dt.date == visitor_date
]
    for _, row in same_day_cards.iterrows():
        card_name = row[CA_NAME]
        if pd.isna(card_name) or str(card_name).strip() == "":
            continue
        if smart_match(str(card_name), visitor_name):
            return int(row[CA_CARDNUM]), str(card_name).strip()
    return None, None


def find_access_record(
    card_no: int,
    visit_date,
    access_df: pd.DataFrame,
) -> pd.Series | None:
    """
    Locate the Access Log row whose Name column equals "{card_no} VISITOR".
    Returns the first matching row Series, or None.
    """
    target = f"{card_no} VISITOR"

visit_date = pd.to_datetime(visit_date).date()

matches = access_df[
    (access_df[AL_NAME].astype(str).str.strip() == target)
    &
    (
        pd.to_datetime(access_df[AL_DATE]).dt.date
        == visit_date
    )
]

return None if matches.empty else matches.iloc[0]


# ──────────────────────────────────────────────────────────────────────────────
# WORKBOOK VALIDATION
# ──────────────────────────────────────────────────────────────────────────────

def validate_workbook(xl: pd.ExcelFile) -> list[str]:
    """
    Check that all required sheets and columns exist.
    Returns a list of human-readable error strings; empty list = valid.
    """
    errors: list[str] = []

    # 1. Verify sheet presence
    for sheet in REQUIRED_SHEETS:
        if sheet not in xl.sheet_names:
            errors.append(f"Missing sheet: '{sheet}'")

    if errors:          # can't check columns if sheets are absent
        return errors

    # 2. Verify column presence (strip trailing spaces from headers)
    col_checks = [
        (SHEET_VISITOR, REQUIRED_VR_COLS),
        (SHEET_CARD,    REQUIRED_CA_COLS),
        (SHEET_ACCESS,  REQUIRED_AL_COLS),
    ]
    for sheet_name, required_cols in col_checks:
        df     = pd.read_excel(xl, sheet_name=sheet_name, nrows=0)
        actual = [str(c).strip() for c in df.columns]
        for col in required_cols:
            if col not in actual:
                errors.append(f"Sheet '{sheet_name}' — missing column: '{col}'")

    return errors


# ──────────────────────────────────────────────────────────────────────────────
# CORE RECONCILIATION ENGINE
# ──────────────────────────────────────────────────────────────────────────────

def reconcile(xl: pd.ExcelFile) -> dict:
    """
    Full reconciliation workflow.

    Steps:
      1. Load and clean all three sheets.
      2. For each visitor, find a matching card (smart_match).
      3. Use the card number to locate the Access Log record.
      4. Populate Check-In, Check-Out and Duration.
      5. Flag discrepancies (unmatched, no log entry, missing check-out, duplicates).
      6. Compute dashboard KPIs.

    Returns a dict with keys:
        report_df       – completed Visitor Report DataFrame
        discrepancies   – DataFrame of all issues
        dashboard       – dict of KPI name → value
        unreturned_df   – subset of Card Allocation where card was not returned
    """

    # ── 1. Load sheets ────────────────────────────────────────────────────────
    visitor_df = pd.read_excel(xl, sheet_name=SHEET_VISITOR)
    card_df    = pd.read_excel(xl, sheet_name=SHEET_CARD)
    access_df  = pd.read_excel(xl, sheet_name=SHEET_ACCESS)

    # Strip trailing whitespace from all column headers
    for df in (visitor_df, card_df, access_df):
        df.columns = [str(c).strip() for c in df.columns]

    # Clean Card Allocation: remove rows with no name or no card number,
    # and drop the sentinel text row "Visitor card" at the bottom
    card_df = card_df[
        card_df[CA_NAME].notna() &
        (card_df[CA_NAME].astype(str).str.strip() != "") &
        card_df[CA_CARDNUM].notna() &
        (card_df[CA_CARDNUM].astype(str).str.strip().str.isnumeric())
    ].copy()
    card_df[CA_CARDNUM] = card_df[CA_CARDNUM].astype(int)
  card_df[CA_DATE] = pd.to_datetime(
    card_df[CA_DATE],
    errors="coerce"
)

    # Normalise Access Log Name column for reliable lookup
    access_df[AL_NAME] = access_df[AL_NAME].astype(str).str.strip()
access_df[AL_DATE] = pd.to_datetime(
    access_df[AL_DATE],
    errors="coerce"
)

    # ── 2-5. Row-by-row reconciliation ───────────────────────────────────────
    report_rows:     list[dict] = []
    unmatched:       list[dict] = []   # no card found in Card Allocation
    card_not_in_log: list[dict] = []   # card found but absent from Access Log
    missing_co:      list[dict] = []   # check-in present, check-out blank
    duplicate_check: dict       = {}   # normalised name → list of row indices

    for idx, vrow in visitor_df.iterrows():
        visitor_name = str(vrow[VR_VISITOR]).strip()
      visitor_date = vrow[VR_DATE]

        # Track occurrences for duplicate detection
        vn_key = _normalise(visitor_name)
        duplicate_check.setdefault(vn_key, []).append(idx)

        # STEP 1 & 2 — match visitor → card number
        card_no, matched_card_name = find_card_for_visitor(
    visitor_name,
    visitor_date,
    card_df,
)

        check_in = check_out = duration = ""

        if card_no is not None:
            # STEP 3 & 4 — locate Access Log record
           acc_row = find_access_record(
    card_no,
    visitor_date,
    access_df,
)

            if acc_row is None:
                card_not_in_log.append({
                    "Visitor Name": visitor_name,
                    "Card No."    : card_no,
                    "Issue"       : f"Card {card_no} not found in Access Log",
                })
            else:
                check_in  = fmt_time(acc_row[AL_FIRST])
                check_out = fmt_time(acc_row[AL_LAST])
                # STEP 5 — compute duration
                duration  = calc_duration(check_in, check_out)

                if not check_out:
                    missing_co.append({
                        "Visitor Name" : visitor_name,
                        "Card No."     : card_no,
                        "Check-In Time": check_in,
                        "Issue"        : "Missing check-out in Access Log",
                    })
        else:
            unmatched.append({
                "Visitor Name": visitor_name,
                "Email ID"    : vrow.get(VR_EMAIL, ""),
                "Host Name"   : vrow.get(VR_HOST,  ""),
                "Issue"       : "No matching card in Card Allocation",
            })

        # Build final report row
        report_rows.append({
            VR_DATE    : vrow[VR_DATE],
            VR_CARD    : card_no if card_no is not None else "",
            VR_CHECKIN : check_in,
            VR_CHECKOUT: check_out,
            VR_DURATION: duration,
            VR_VISITOR : visitor_name,
            VR_EMAIL   : vrow.get(VR_EMAIL,   ""),
            VR_HOST    : vrow.get(VR_HOST,    ""),
            VR_COMPANY : vrow.get(VR_COMPANY, ""),
            VR_PURPOSE : vrow.get(VR_PURPOSE, ""),
        })

    # ── Detect duplicates ─────────────────────────────────────────────────────
    duplicate_visitors: list[dict] = []
    for vn_key, indices in duplicate_check.items():
        if len(indices) > 1:
            display_name = visitor_df.iloc[indices[0]][VR_VISITOR]
            excel_rows   = ", ".join(str(i + 2) for i in indices)
            duplicate_visitors.append({
                "Visitor Name": display_name,
                "Issue"       : f"Visitor appears {len(indices)} times (rows {excel_rows})",
            })

    # ── Build Discrepancies DataFrame ─────────────────────────────────────────
    disc_rows: list[dict] = []

    for r in unmatched:
        disc_rows.append({
            "Category"    : "Unmatched Visitor",
            "Visitor Name": r["Visitor Name"],
            "Card No."    : "",
            "Detail"      : r["Issue"],
        })
    for r in card_not_in_log:
        disc_rows.append({
            "Category"    : "Card Not in Access Log",
            "Visitor Name": r["Visitor Name"],
            "Card No."    : r["Card No."],
            "Detail"      : r["Issue"],
        })
    for r in missing_co:
        disc_rows.append({
            "Category"    : "Missing Check-Out",
            "Visitor Name": r["Visitor Name"],
            "Card No."    : r["Card No."],
            "Detail"      : r["Issue"],
        })
    for r in duplicate_visitors:
        disc_rows.append({
            "Category"    : "Duplicate Visitor",
            "Visitor Name": r["Visitor Name"],
            "Card No."    : "",
            "Detail"      : r["Issue"],
        })

    disc_df = pd.DataFrame(disc_rows) if disc_rows else pd.DataFrame(
        columns=["Category", "Visitor Name", "Card No.", "Detail"]
    )

    # ── Unreturned cards ──────────────────────────────────────────────────────
    # "B" means "borrowed / not returned" in this workbook; blank also means not returned
    unreturned_mask = (
        card_df[CA_RETURNED].isna() |
        card_df[CA_RETURNED].astype(str).str.strip().str.upper().isin(
            ["B", "NO", "NOT RETURNED", "NAN", ""]
        )
    )
    unreturned_df = card_df[unreturned_mask & card_df[CA_NAME].notna()].copy()

    # ── Dashboard KPIs ────────────────────────────────────────────────────────
    report_df      = pd.DataFrame(report_rows)
    total_visitors = len(report_df)
    matched_count  = int((report_df[VR_CARD] != "").sum())

    dashboard = {
        "Total Visitors"    : total_visitors,
        "Matched Visitors"  : matched_count,
        "Unmatched Visitors": total_visitors - matched_count,
        "Missing Checkouts" : len(missing_co),
        "Unreturned Cards"  : len(unreturned_df),
    }

    return {
        "report_df"    : report_df,
        "discrepancies": disc_df,
        "dashboard"    : dashboard,
        "unreturned_df": unreturned_df,
    }


# ──────────────────────────────────────────────────────────────────────────────
# EXCEL OUTPUT BUILDER
# ──────────────────────────────────────────────────────────────────────────────

def _fill(hex_color: str) -> PatternFill:
    return PatternFill("solid", fgColor=hex_color)

def _font(bold=False, color=BLACK, size=10) -> Font:
    return Font(name="Arial", bold=bold, color=color, size=size)

def _border() -> Border:
    side = Side(style="thin", color=BLACK)
    return Border(left=side, right=side, top=side, bottom=side)

def _style_header(cell, bg=BLACK, fg=WHITE) -> None:
    cell.fill      = _fill(bg)
    cell.font      = _font(bold=True, color=fg, size=10)
    cell.alignment = Alignment(horizontal="center", vertical="center",
                               wrap_text=True)
    cell.border    = _border()

def _style_data(cell, bg=WHITE) -> None:
    cell.fill      = _fill(bg)
    cell.font      = _font(size=10)
    cell.alignment = Alignment(horizontal="left", vertical="center")
    cell.border    = _border()

def _auto_col_width(ws, padding: int = 4) -> None:
    """Set each column width to fit its longest value (capped at 48)."""
    for col_cells in ws.columns:
        col_letter = get_column_letter(col_cells[0].column)
        max_len    = max(
            (len(str(cell.value or "")) for cell in col_cells),
            default=0,
        )
        ws.column_dimensions[col_letter].width = min(max_len + padding, 48)


def build_workbook(
    report_df:     pd.DataFrame,
    disc_df:       pd.DataFrame,
    dashboard:     dict,
    unreturned_df: pd.DataFrame,
) -> bytes:
    """
    Construct the three-sheet output workbook and return it as raw bytes.

    Sheet layout:
        Final Report   – completed visitor log with card, times and duration
        Discrepancies  – all flagged issues grouped by category
        Dashboard      – KPI summary table + unreturned card detail
    """
    wb = Workbook()

    # ─────────────────────────────────────────────────────────────────────────
    # SHEET 1 – Final Report
    # ─────────────────────────────────────────────────────────────────────────
    ws = wb.active
    ws.title          = "Final Report"
    ws.freeze_panes   = "A2"   # keep header row visible while scrolling

    columns = [VR_DATE, VR_CARD, VR_CHECKIN, VR_CHECKOUT, VR_DURATION,
               VR_VISITOR, VR_EMAIL, VR_HOST, VR_COMPANY, VR_PURPOSE]

    # Header row
    for col_idx, col_name in enumerate(columns, start=1):
        _style_header(ws.cell(row=1, column=col_idx, value=col_name),
                      bg=BLACK, fg=YELLOW)

    # Data rows with alternating row shading
    for row_idx, (_, row) in enumerate(report_df.iterrows(), start=2):
        row_bg = LIGHT_Y if row_idx % 2 == 0 else WHITE
        for col_idx, col_name in enumerate(columns, start=1):
            val = row.get(col_name, "")
            if col_name == VR_DATE and pd.notna(val):
                try:
                    val = pd.Timestamp(val).strftime("%d-%b-%y")
                except Exception:
                    pass
            cell = ws.cell(row=row_idx, column=col_idx, value=val)
            _style_data(cell, bg=row_bg)

    _auto_col_width(ws)

    # ─────────────────────────────────────────────────────────────────────────
    # SHEET 2 – Discrepancies
    # ─────────────────────────────────────────────────────────────────────────
    ws2 = wb.create_sheet("Discrepancies")
    ws2.freeze_panes = "A2"

    disc_cols = ["Category", "Visitor Name", "Card No.", "Detail"]
    for col_idx, col_name in enumerate(disc_cols, start=1):
        _style_header(ws2.cell(row=1, column=col_idx, value=col_name),
                      bg=BLACK, fg=YELLOW)

    if disc_df.empty:
        cell = ws2.cell(row=2, column=1, value="✅  No discrepancies found")
        cell.font = _font(bold=True, color="007700", size=11)
    else:
        for row_idx, (_, row) in enumerate(disc_df.iterrows(), start=2):
            row_bg = LIGHT_Y if row_idx % 2 == 0 else WHITE
            for col_idx, col_name in enumerate(disc_cols, start=1):
                cell = ws2.cell(row=row_idx, column=col_idx,
                                value=row.get(col_name, ""))
                _style_data(cell, bg=row_bg)
                # Highlight the Category column for visual scanning
                if col_name == "Category":
                    cell.fill = _fill(RED_LT)
                    cell.font = _font(bold=True, size=10)

    _auto_col_width(ws2)

    # ─────────────────────────────────────────────────────────────────────────
    # SHEET 3 – Dashboard
    # ─────────────────────────────────────────────────────────────────────────
    ws3 = wb.create_sheet("Dashboard")
    ws3.column_dimensions["A"].width = 32
    ws3.column_dimensions["B"].width = 20

    # Title banner spanning both columns
    ws3.merge_cells("A1:B1")
    title_cell             = ws3["A1"]
    title_cell.value       = "The Circle — Daily Visitor Dashboard"
    title_cell.fill        = _fill(YELLOW)
    title_cell.font        = _font(bold=True, color=BLACK, size=14)
    title_cell.alignment   = Alignment(horizontal="center", vertical="center")
    title_cell.border      = _border()
    ws3.row_dimensions[1].height = 32

    # Column headers for KPI table
    for col_idx, label in enumerate(["Metric", "Value"], start=1):
        _style_header(ws3.cell(row=2, column=col_idx, value=label),
                      bg=BLACK, fg=YELLOW)

    # KPI rows
    kpi_items = [
        "Total Visitors",
        "Matched Visitors",
        "Unmatched Visitors",
        "Missing Checkouts",
        "Unreturned Cards",
    ]
    for row_idx, key in enumerate(kpi_items, start=3):
        row_bg = LIGHT_Y if row_idx % 2 == 1 else WHITE

        lbl = ws3.cell(row=row_idx, column=1, value=key)
        lbl.fill      = _fill(row_bg)
        lbl.font      = _font(bold=True, size=11)
        lbl.alignment = Alignment(horizontal="left", vertical="center")
        lbl.border    = _border()

        val = ws3.cell(row=row_idx, column=2, value=dashboard[key])
        val.fill      = _fill(YELLOW)
        val.font      = _font(bold=True, color=BLACK, size=14)
        val.alignment = Alignment(horizontal="center", vertical="center")
        val.border    = _border()
        ws3.row_dimensions[row_idx].height = 26

    # Unreturned Cards detail sub-table
    detail_start = len(kpi_items) + 5

    ws3.merge_cells(f"A{detail_start}:B{detail_start}")
    sub_title             = ws3[f"A{detail_start}"]
    sub_title.value       = "Unreturned Cards Detail"
    sub_title.fill        = _fill(BLACK)
    sub_title.font        = _font(bold=True, color=YELLOW, size=11)
    sub_title.alignment   = Alignment(horizontal="center", vertical="center")
    sub_title.border      = _border()

    for col_idx, h in enumerate(["Card No.", "Name"], start=1):
        _style_header(ws3.cell(row=detail_start + 1, column=col_idx, value=h),
                      bg=BLACK, fg=YELLOW)

    if unreturned_df.empty:
        cell       = ws3.cell(row=detail_start + 2, column=1,
                              value="All cards returned ✅")
        cell.font  = _font(bold=True, color="007700")
    else:
        for r_idx, (_, row) in enumerate(unreturned_df.iterrows(),
                                          start=detail_start + 2):
            row_bg = LIGHT_Y if r_idx % 2 == 0 else WHITE
            for col_idx, col_key in enumerate([CA_CARDNUM, CA_NAME], start=1):
                val = int(row[col_key]) if col_key == CA_CARDNUM else str(row[col_key]).strip()
                cell        = ws3.cell(row=r_idx, column=col_idx, value=val)
                cell.fill   = _fill(row_bg)
                cell.font   = _font(size=10)
                cell.border = _border()
                cell.alignment = Alignment(horizontal="left", vertical="center")

    # ── Serialise to bytes ────────────────────────────────────────────────────
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.read()


# ──────────────────────────────────────────────────────────────────────────────
# STREAMLIT UI
# ──────────────────────────────────────────────────────────────────────────────

uploaded_file = st.file_uploader(
    "📂  Upload Visitor Workbook (.xlsx)",
    type=["xlsx"],
    help=(
        "The workbook must contain three sheets: "
        f"'{SHEET_VISITOR}', '{SHEET_CARD}', and '{SHEET_ACCESS}'."
    ),
)

if uploaded_file is not None:
    st.success(f"✅  Workbook uploaded: **{uploaded_file.name}**")
    st.markdown("---")

    col_btn, _ = st.columns([1, 5])
    with col_btn:
        generate = st.button("⚙️  Generate Report", use_container_width=True)

    if generate:
        with st.spinner("Reconciling visitor data…"):
            try:
                xl = pd.ExcelFile(uploaded_file)

                # ── Validate ──────────────────────────────────────────────
                errors = validate_workbook(xl)
                if errors:
                    st.error("**Workbook validation failed:**")
                    for err in errors:
                        st.error(f"• {err}")
                    st.stop()

                # ── Reconcile ─────────────────────────────────────────────
                result        = reconcile(xl)
                report_df     = result["report_df"]
                disc_df       = result["discrepancies"]
                dashboard     = result["dashboard"]
                unreturned_df = result["unreturned_df"]

                # ── KPI Dashboard ─────────────────────────────────────────
                st.markdown(
                    '<div class="sec-head">📊 Reconciliation Summary</div>',
                    unsafe_allow_html=True,
                )
                kpi_keys = list(dashboard.keys())
                cols     = st.columns(len(kpi_keys))
                for col, key in zip(cols, kpi_keys):
                    with col:
                        st.markdown(
                            f'<div class="metric-card">'
                            f'<div class="val">{dashboard[key]}</div>'
                            f'<div class="lbl">{key}</div>'
                            f'</div>',
                            unsafe_allow_html=True,
                        )

                st.markdown("---")

                # ── Final Report Preview ──────────────────────────────────
                st.markdown(
                    '<div class="sec-head">📋 Final Report Preview</div>',
                    unsafe_allow_html=True,
                )
                preview = report_df.copy()
                if VR_DATE in preview.columns:
                    preview[VR_DATE] = (
                        pd.to_datetime(preview[VR_DATE], errors="coerce")
                        .dt.strftime("%d-%b-%y")
                    )
                st.dataframe(preview, use_container_width=True, height=340)

                # ── Discrepancies Preview ─────────────────────────────────
                st.markdown(
                    '<div class="sec-head">⚠️ Discrepancies</div>',
                    unsafe_allow_html=True,
                )
                if disc_df.empty:
                    st.success("🎉  No discrepancies detected!")
                else:
                    st.dataframe(disc_df, use_container_width=True, height=240)

                st.markdown("---")

                # ── Build & offer download ────────────────────────────────
                xlsx_bytes = build_workbook(
                    report_df, disc_df, dashboard, unreturned_df
                )
                today_str = datetime.now().strftime("%Y-%m-%d")
                filename  = f"Circle_Visitor_Report_{today_str}.xlsx"

                st.markdown(
                    '<div class="sec-head">⬇️ Download Completed Report</div>',
                    unsafe_allow_html=True,
                )
                st.download_button(
                    label    = "⬇️  Download Final Report",
                    data     = xlsx_bytes,
                    file_name= filename,
                    mime     = (
                        "application/vnd.openxmlformats-officedocument"
                        ".spreadsheetml.sheet"
                    ),
                )

            except Exception as exc:
                st.error(f"**Unexpected error:** {exc}")
                raise   # surface full traceback in terminal for debugging

else:
    st.info("👆  Upload an Excel workbook above to begin.")

# ── Footer ────────────────────────────────────────────────────────────────────
st.markdown("---")
st.markdown(
    "<p style='text-align:center;color:#999;font-size:0.8rem;'>"
    "The Circle Visitor Reconciliation Tool &nbsp;·&nbsp; "
    "Built for The Circle.Work"
    "</p>",
    unsafe_allow_html=True,
)
