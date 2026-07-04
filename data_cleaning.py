"""
data_cleaning.py
================
Shared helpers for the KE Bill -> Excel automation portal:

  * cleaning: dates, amounts, text, identifiers
  * the Excel template's two-row header mapping (so we can locate columns)
  * the map from extracted PDF fields -> Excel columns (with clear assumptions)
  * identifier normalisation used for matching a PDF to an Excel row
  * automatic review flags

Nothing here invents data. Missing values stay empty and are reported.
"""

from __future__ import annotations

import datetime as _dt


# --------------------------------------------------------------------------
# 1. EXCEL TEMPLATE HEADER MAPPING  (same layout as the monthly tracker)
# --------------------------------------------------------------------------
# normalised header text -> internal column key
HEADER_MAP = {
    "site code": "site_code",
    "site address": "site_address",
    "cycle day": "cycle_day",
    "consumer no.": "consumer_no",
    "contract no": "contract_no",
    "account no.": "account_no",
    "due date": "due_date",
    "tariff": "tariff",
    "billing month": "billing_month",
    "mod of billing": "billing_mode",
    "total unit billed": "total_units",
    "total c.o.e": "total_coe",
    "e.d": "electricity_duty",
    "ced / income tax": "ced_income_tax",
    "w/ i/tax, gst": "wht_gst",
    "5 % extra gst": "extra_gst_5",
    "2 % extra gst": "extra_gst_2",
    "fc surcharge": "fc_surcharge",
    "payment amount within due date": "payable_within",
    "payment amount after due date": "payable_after",
    "issue date": "issue_date",
    "meter reading date": "meter_reading_date",
    "sanc load": "sanc_load",
    "mdi": "mdi",
    "arrears": "arrears",
    "remarks": "remarks",
}
READING_MAP = {
    ("previous reading", "energy - off peak"): "prev_off_peak",
    ("previous reading", "energy - peak"): "prev_peak",
    ("present reading", "energy - off peak"): "pres_off_peak",
    ("present reading", "energy - peak"): "pres_peak",
}

# Which Excel columns are dates / money / plain numbers (controls how we write)
DATE_FIELDS = {"due_date", "billing_month", "issue_date", "meter_reading_date"}
MONEY_FIELDS = {"total_coe", "electricity_duty", "ced_income_tax", "wht_gst",
                "extra_gst_5", "extra_gst_2", "fc_surcharge",
                "payable_within", "payable_after", "arrears"}
NUMBER_FIELDS = {"cycle_day", "total_units", "sanc_load", "mdi",
                 "prev_off_peak", "prev_peak", "pres_off_peak", "pres_peak"}
TEXT_IDS = {"account_no", "contract_no", "consumer_no"}


# --------------------------------------------------------------------------
# 2. PDF-FIELD -> EXCEL-COLUMN MAP
# --------------------------------------------------------------------------
# Straightforward, unambiguous mappings.
PDF_TO_EXCEL = {
    "account_no": "account_no",
    "contract_no": "contract_no",
    "consumer_no": "consumer_no",
    "due_date": "due_date",
    "tariff": "tariff",
    "billing_month": "billing_month",
    "billing_mode": "billing_mode",
    "total_units": "total_units",
    "total_coe": "total_coe",
    "electricity_duty": "electricity_duty",
    "payable_within": "payable_within",
    "payable_after": "payable_after",
    "issue_date": "issue_date",
    "meter_reading_date": "meter_reading_date",
    "sanc_load": "sanc_load",
    "mdi": "mdi",
    "prev_off_peak": "prev_off_peak",
    "prev_peak": "prev_peak",
    "pres_off_peak": "pres_off_peak",
    "pres_peak": "pres_peak",
}

# Mappings that involve a labelling ASSUMPTION (KE wording vs the tracker's
# column names differ). These are applied, but flagged once so a human can
# confirm the tracker's intended meaning.
PDF_TO_EXCEL_ASSUMED = {
    "income_tax": "ced_income_tax",       # KE 'Income Tax U/S 235' -> 'CED / Income Tax'
    "sales_tax": "wht_gst",               # KE 'Sales Tax u/s 3(1)' -> 'W/ I-Tax, GST'
    "additional_surcharge": "fc_surcharge",  # KE 'Additional Surcharge (PHL)' -> 'FC Surcharge'
    "previous_dues": "arrears",           # KE 'Previous Dues' -> 'Arrears'
}

ASSUMPTION_NOTE = (
    "Tax/surcharge columns were mapped by assumption: Income Tax -> CED/Income Tax, "
    "Sales Tax -> W/I-Tax GST, Additional Surcharge -> FC Surcharge, "
    "Previous Dues -> Arrears. Confirm these match your tracker's intended meaning."
)


# --------------------------------------------------------------------------
# 3. CLEANING HELPERS
# --------------------------------------------------------------------------
def norm_header(text) -> str:
    if text is None:
        return ""
    s = str(text).replace("\xa0", " ").strip().lower()
    return " ".join(s.split())


def clean_amount(value):
    """'32,543.42' or '-0.08' -> float; None/blank -> None."""
    if value is None:
        return None
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        return float(value)
    s = str(value).replace(",", "").replace("Rs.", "").replace("Rs", "").strip()
    if s in ("", "-"):
        return None
    try:
        return float(s)
    except ValueError:
        return None


def clean_int_text(value):
    """Keep identifiers as text, preserving leading zeros."""
    if value is None:
        return None
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    if isinstance(value, int):
        return str(value)
    s = str(value).strip()
    return s or None


def parse_date(value):
    """
    Convert '24-Jun-2026', '21-Jun-26', Excel serials or datetimes into a
    datetime.date. Returns None when not parseable.
    """
    if value is None or value == "" or value == "-":
        return None
    if isinstance(value, _dt.datetime):
        return value.date()
    if isinstance(value, _dt.date):
        return value
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        try:
            return (_dt.datetime(1899, 12, 30) + _dt.timedelta(days=float(value))).date()
        except (ValueError, OverflowError):
            return None
    s = str(value).strip()
    for fmt in ("%d-%b-%Y", "%d-%b-%y", "%Y-%m-%d", "%d/%m/%Y", "%m/%d/%Y", "%d-%m-%Y"):
        try:
            return _dt.datetime.strptime(s, fmt).date()
        except ValueError:
            continue
    return None


def fmt_date(value) -> str:
    d = parse_date(value)
    return d.strftime("%d-%b-%Y") if d else (str(value) if value else "")


def normalise_month(value) -> str:
    """'Jun-2026' -> 'Jun 2026'; leaves other formats mostly intact."""
    if not value:
        return ""
    s = str(value).strip()
    d = None
    for fmt in ("%b-%Y", "%b %Y", "%B-%Y", "%B %Y"):
        try:
            d = _dt.datetime.strptime(s, fmt)
            break
        except ValueError:
            continue
    return d.strftime("%b %Y") if d else s


# --------------------------------------------------------------------------
# 4. IDENTIFIER NORMALISATION (for matching a PDF to an Excel row)
# --------------------------------------------------------------------------
def norm_id(value) -> str | None:
    """
    Normalise an account/consumer/contract number for reliable matching:
    uppercase, remove spaces/punctuation. (Leading zeros are kept here; a
    zero-stripped variant is compared separately as a fallback.)
    """
    if value is None:
        return None
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    s = "".join(ch for ch in str(value).upper() if ch.isalnum())
    return s or None


def id_variants(value) -> set[str]:
    """Return the normalised id plus a leading-zero-stripped variant."""
    n = norm_id(value)
    if not n:
        return set()
    out = {n}
    stripped = n.lstrip("0")
    if stripped:
        out.add(stripped)
    return out


# --------------------------------------------------------------------------
# 5. REVIEW FLAGS FOR AN EXTRACTED / MATCHED BILL
# --------------------------------------------------------------------------
def build_review_notes(extracted: dict, match_info: dict,
                       amount_stats: dict | None = None) -> list[str]:
    """
    Produce plain-English review notes for one processed PDF.
    `match_info` carries: matched (bool), matched_by (str|None),
    duplicate (bool). `amount_stats` optionally carries mean/std of
    payable_within across this batch for outlier detection.
    """
    notes: list[str] = []
    status = extracted.get("_status")

    if status == "error":
        notes.append("PDF could not be read.")
        return notes
    if status == "ocr_needed":
        notes.append("PDF appears scanned/image-based; text extraction failed (OCR needed).")
        return notes

    # missing identifiers
    if not extracted.get("account_no"):
        notes.append("Account number missing.")
    if not extracted.get("consumer_no"):
        notes.append("Consumer number missing.")
    if not extracted.get("contract_no"):
        notes.append("Contract number missing.")

    # matching
    if not match_info.get("matched"):
        notes.append("No matching row found in the Excel template.")
    if match_info.get("duplicate"):
        notes.append("Multiple PDFs matched the same Excel row.")

    # missing key values
    if not extracted.get("due_date"):
        notes.append("Due date missing.")
    if not extracted.get("payable_within"):
        notes.append("Payable within due date missing.")
    if not extracted.get("payable_after"):
        notes.append("Payable after due date missing.")
    if not extracted.get("total_units"):
        notes.append("Units billed missing.")

    # meter rollback
    po, co = clean_amount(extracted.get("prev_off_peak")), clean_amount(extracted.get("pres_off_peak"))
    pp, cp = clean_amount(extracted.get("prev_peak")), clean_amount(extracted.get("pres_peak"))
    if po is not None and co is not None and co < po:
        notes.append("Present off-peak reading is lower than previous.")
    if pp is not None and cp is not None and cp < pp:
        notes.append("Present peak reading is lower than previous.")

    # billing mode
    mode = (extracted.get("billing_mode") or "").upper()
    if mode and mode not in ("NORM", "NORMAL", ""):
        notes.append(f"Billing mode is {mode} (not a normal meter read).")

    # amounts
    within = clean_amount(extracted.get("payable_within"))
    after = clean_amount(extracted.get("payable_after"))
    if within is not None and after is not None and within > 0 and after > within * 1.25:
        notes.append("Payable after due date is much higher than within due date.")
    if amount_stats and within is not None:
        cut = amount_stats.get("high_cut")
        if cut and within > cut:
            notes.append("Extracted amount looks unusually high vs other bills in this batch.")

    return notes
