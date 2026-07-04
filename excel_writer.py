"""
excel_writer.py
===============
Opens the monthly Excel tracker (the real template the company uses), matches
each extracted KE bill to the correct existing row by Account No. -> Consumer
No. -> Contract No., and writes the billing values into that row.

We open the actual uploaded workbook with openpyxl and only set cell *values*,
so the template's formatting, column widths, headers, styles and any formulas
in other cells are preserved. Identifier columns (account/consumer/contract,
site code/address) are never overwritten — they are the match keys.
"""

from __future__ import annotations

import io
from statistics import mean, median, pstdev

from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment

import data_cleaning as dc


# columns we WRITE into a matched row (everything mapped, minus the identity keys)
_IDENTITY = {"site_code", "site_address", "account_no", "consumer_no",
             "contract_no", "cycle_day"}


def _build_write_map() -> dict[str, str]:
    """extracted_field -> excel_key for every field we should write."""
    m = dict(dc.PDF_TO_EXCEL)
    m.update(dc.PDF_TO_EXCEL_ASSUMED)
    return {ef: ek for ef, ek in m.items() if ek not in _IDENTITY}


WRITE_MAP = _build_write_map()


# --------------------------------------------------------------------------
# read the template: locate columns and index existing rows by identifier
# --------------------------------------------------------------------------
def load_template(path):
    wb = load_workbook(path)          # keep formatting (not read_only)
    ws = wb.active

    group_row = [c.value for c in ws[1]]
    name_row = [c.value for c in ws[2]]
    ncols = len(name_row)

    # forward-fill merged group header so Peak reading columns keep their group
    filled, last = [], ""
    for i in range(ncols):
        g = dc.norm_header(group_row[i]) if i < len(group_row) else ""
        if g:
            last = g
        filled.append(last)

    col_key_to_idx: dict[str, int] = {}
    for i in range(ncols):
        name = dc.norm_header(name_row[i])
        if not name:
            continue
        group = filled[i]
        if (group, name) in dc.READING_MAP:
            col_key_to_idx[dc.READING_MAP[(group, name)]] = i + 1  # 1-based
        elif name in dc.HEADER_MAP:
            col_key_to_idx[dc.HEADER_MAP[name]] = i + 1

    data_start = 3
    # index rows by identifier variants
    id_index: dict[str, int] = {}
    row_numbers: list[int] = []
    for r in range(data_start, ws.max_row + 1):
        # skip fully blank rows
        if all(ws.cell(row=r, column=c).value in (None, "")
               for c in range(1, ncols + 1)):
            continue
        row_numbers.append(r)
        for key in ("account_no", "consumer_no", "contract_no"):
            idx = col_key_to_idx.get(key)
            if not idx:
                continue
            val = ws.cell(row=r, column=idx).value
            for variant in dc.id_variants(val):
                # first occurrence wins; collisions are rare and handled at match
                id_index.setdefault(f"{key}:{variant}", r)

    return wb, ws, col_key_to_idx, id_index, row_numbers


# --------------------------------------------------------------------------
# match one extracted bill to a row number
# --------------------------------------------------------------------------
def match_row(extracted, id_index) -> tuple[int | None, str | None]:
    for key in ("account_no", "consumer_no", "contract_no"):
        for variant in dc.id_variants(extracted.get(key)):
            r = id_index.get(f"{key}:{variant}")
            if r:
                return r, key
    return None, None


# --------------------------------------------------------------------------
# write one bill's values into a matched row
# --------------------------------------------------------------------------
def _write_value(ws, row, col, excel_key, raw):
    if raw is None or raw == "":
        return
    if excel_key in dc.DATE_FIELDS:
        val = dc.parse_date(raw)
    elif excel_key == "billing_month":
        val = dc.normalise_month(raw)
    elif excel_key in dc.MONEY_FIELDS or excel_key in dc.NUMBER_FIELDS:
        val = dc.clean_amount(raw)
    else:
        val = str(raw).strip()
    if val is not None:
        ws.cell(row=row, column=col).value = val


def write_bill_into_row(ws, row, extracted, col_key_to_idx, billing_month):
    written = 0
    for ef, ek in WRITE_MAP.items():
        col = col_key_to_idx.get(ek)
        if not col:
            continue
        raw = extracted.get(ef)
        if raw in (None, ""):
            continue
        _write_value(ws, row, col, ek, raw)
        written += 1
    # ensure billing month is set (prefer the bill's own month, else the input)
    bm_col = col_key_to_idx.get("billing_month")
    if bm_col:
        month_val = dc.normalise_month(extracted.get("billing_month")) or billing_month
        if month_val:
            ws.cell(row=row, column=bm_col).value = month_val
    return written


# --------------------------------------------------------------------------
# top-level: process a batch of extracted bills against the template
# --------------------------------------------------------------------------
def process_bills(template_path, extracted_list, billing_month):
    """
    Fill the template with all extracted bills.

    Returns:
      completed_bytes : the filled Excel workbook as bytes
      summary         : list of per-PDF dicts (for the summary table + review)
    """
    wb, ws, col_key_to_idx, id_index, row_numbers = load_template(template_path)

    # batch stats for the "unusually high" flag
    within_vals = [dc.clean_amount(e.get("payable_within")) for e in extracted_list]
    within_vals = [v for v in within_vals if isinstance(v, (int, float))]
    amount_stats = None
    if within_vals:
        med = median(within_vals)
        avg = mean(within_vals)
        sd = pstdev(within_vals) if len(within_vals) > 1 else 0
        amount_stats = {"high_cut": max(med * 3, avg + 2 * sd)}

    used_rows: dict[int, str] = {}       # row -> first pdf filename
    summary = []
    unmatched = []

    for e in extracted_list:
        fname = e.get("_filename", "(unknown.pdf)")
        row, matched_by = (None, None)
        duplicate = False

        if e.get("_status") == "ok":
            row, matched_by = match_row(e, id_index)
            if row is not None:
                if row in used_rows:
                    duplicate = True
                else:
                    used_rows[row] = fname
                    write_bill_into_row(ws, row, e, col_key_to_idx, billing_month)

        match_info = {"matched": row is not None, "matched_by": matched_by,
                      "duplicate": duplicate}
        notes = dc.build_review_notes(e, match_info, amount_stats)

        summary.append({
            "PDF filename": fname,
            "Account No.": e.get("account_no") or "",
            "Consumer No.": e.get("consumer_no") or "",
            "Contract No.": e.get("contract_no") or "",
            "Matched Excel row": row if row else "",
            "Matched by": matched_by or "",
            "Amount within due": dc.clean_amount(e.get("payable_within")) or "",
            "Due date": dc.fmt_date(e.get("due_date")),
            "Extraction status": e.get("_status"),
            "Review notes": " | ".join(notes),
        })

        if e.get("_status") == "ok" and row is None:
            unmatched.append(e)

    # add an "Unmatched PDFs" sheet if needed
    if unmatched:
        _add_unmatched_sheet(wb, unmatched)

    completed = io.BytesIO()
    wb.save(completed)
    return completed.getvalue(), summary


def _add_unmatched_sheet(wb, unmatched):
    if "Unmatched PDFs" in wb.sheetnames:
        del wb["Unmatched PDFs"]
    ws = wb.create_sheet("Unmatched PDFs")
    headers = ["PDF filename", "Account No.", "Consumer No.", "Contract No.",
               "Billing month", "Due date", "Payable within", "Payable after",
               "Total units"]
    ws.append(headers)
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="12314C")
    for e in unmatched:
        ws.append([
            e.get("_filename", ""), e.get("account_no") or "",
            e.get("consumer_no") or "", e.get("contract_no") or "",
            dc.normalise_month(e.get("billing_month")),
            dc.fmt_date(e.get("due_date")),
            dc.clean_amount(e.get("payable_within")) or "",
            dc.clean_amount(e.get("payable_after")) or "",
            dc.clean_amount(e.get("total_units")) or "",
        ])
    for i, w in enumerate([26, 16, 14, 14, 12, 13, 14, 14, 11], 1):
        ws.column_dimensions[chr(64 + i)].width = w


# --------------------------------------------------------------------------
# review-issues workbook (separate file)
# --------------------------------------------------------------------------
def build_review_workbook(summary) -> bytes:
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "Review issues"
    headers = ["PDF filename", "Account No.", "Consumer No.", "Contract No.",
               "Matched Excel row", "Extraction status", "Review notes"]
    ws.append(headers)
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="12314C")
        c.alignment = Alignment(vertical="center")

    flagged = [s for s in summary if s["Review notes"]
               or s["Extraction status"] != "ok"]
    for s in flagged:
        ws.append([s["PDF filename"], s["Account No."], s["Consumer No."],
                   s["Contract No."], s["Matched Excel row"],
                   s["Extraction status"], s["Review notes"]])
    for i, w in enumerate([26, 16, 14, 14, 14, 14, 70], 1):
        ws.column_dimensions[chr(64 + i)].width = w
    for r in ws.iter_rows(min_row=2):
        r[-1].alignment = Alignment(wrap_text=True, vertical="top")

    out = io.BytesIO()
    wb.save(out)
    return out.getvalue(), len(flagged)


# --------------------------------------------------------------------------
# extraction-summary workbook
# --------------------------------------------------------------------------
def build_summary_workbook(summary) -> bytes:
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "Extraction summary"
    headers = list(summary[0].keys()) if summary else ["PDF filename"]
    ws.append(headers)
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="0A1A2E")
    for s in summary:
        ws.append([s.get(h, "") for h in headers])
    widths = [26, 16, 14, 14, 16, 11, 16, 13, 15, 60]
    for i, w in enumerate(widths[:len(headers)], 1):
        ws.column_dimensions[chr(64 + i)].width = w
    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()
