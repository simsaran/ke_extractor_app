"""
pdf_extractor.py
================
Reads a real K-Electric (KE) bill PDF and pulls out the billing fields into a
plain dictionary. It NEVER creates or fakes a bill — it only reads one.

Approach:
  1. Extract the text layer with pdfplumber (layout mode keeps each label and
     its amount on the same line, which makes the patterns reliable).
  2. Apply targeted regular expressions for the KE "E-Bill" layout.
  3. If a field is not found, it is left as None (never guessed) and the caller
     records it for review.
  4. If the PDF has no text layer (a scanned image), we report that clearly so
     the worker knows OCR is needed — we do not crash.

Every extracted value keeps the exact wording/number from the PDF.
"""

from __future__ import annotations

import re
import shutil
import subprocess

import pdfplumber

try:
    from pypdf import PdfReader
except Exception:  # pragma: no cover
    PdfReader = None


# --------------------------------------------------------------------------
# low-level text extraction
# --------------------------------------------------------------------------
def extract_text(pdf_path: str) -> tuple[str, bool]:
    """
    Extract the PDF text using several engines and combine them into one blob.

    Different engines capture different parts of a KE bill: pdfplumber's layout
    mode keeps 'Label ....... Amount' lines intact, while pypdf recovers text in
    special (CID) fonts that pdfplumber can miss (e.g. Tariff, Meter No.). We
    concatenate them all. Because every field pattern *requires* the value, a
    label-without-value fragment simply won't match — the engine that placed the
    label and value together is the one that wins.

    Returns (combined_text, has_text_layer).
    """
    blocks: list[str] = []

    # 1) pdfplumber: plain + layout
    try:
        with pdfplumber.open(pdf_path) as pdf:
            for page in pdf.pages:
                blocks.append(page.extract_text() or "")
                try:
                    blocks.append(page.extract_text(layout=True) or "")
                except Exception:
                    pass
    except Exception:
        pass

    # 2) pypdf (recovers CID-font text)
    if PdfReader is not None:
        try:
            for page in PdfReader(pdf_path).pages:
                blocks.append(page.extract_text() or "")
        except Exception:
            pass

    # 3) pdftotext -layout (only if the poppler binary is installed; optional)
    if shutil.which("pdftotext"):
        try:
            out = subprocess.run(
                ["pdftotext", "-layout", pdf_path, "-"],
                capture_output=True, text=True, timeout=30)
            if out.returncode == 0 and out.stdout:
                blocks.append(out.stdout)
        except Exception:
            pass

    combined = "\n".join(b for b in blocks if b)
    has_text = len(combined.strip()) >= 40
    return combined, has_text


# --------------------------------------------------------------------------
# regex helpers
# --------------------------------------------------------------------------
def _search(pattern, text, group=1, flags=re.IGNORECASE):
    m = re.search(pattern, text, flags)
    if not m:
        return None
    try:
        val = m.group(group)
    except IndexError:
        return None
    return val.strip() if val else None


def _all_dates(text):
    """All dd-Mon-YYYY (or dd-Mon-YY) dates in order of appearance."""
    return re.findall(r"\d{1,2}-[A-Za-z]{3}-\d{2,4}", text)


NUM = r"-?[\d,]+(?:\.\d+)?"   # a number possibly with commas / decimals / sign


# --------------------------------------------------------------------------
# main extraction
# --------------------------------------------------------------------------
def extract_bill(pdf_path: str) -> dict:
    """
    Extract all supported fields from one KE bill PDF.
    Returns a dict with the field values (or None), plus:
      _status  : 'ok' | 'ocr_needed' | 'error'
      _error   : message when status != ok
      _missing : list of important fields that were not found
    """
    result: dict = {"_status": "ok", "_error": None, "_missing": []}

    try:
        text, has_text = extract_text(pdf_path)
    except Exception as e:
        result["_status"] = "error"
        result["_error"] = f"Could not open/read PDF: {e}"
        return result

    if not has_text:
        result["_status"] = "ocr_needed"
        result["_error"] = ("No text layer found – the PDF looks scanned. "
                            "OCR is needed for this file.")
        return result

    both = text

    # ---- identifiers ----
    result["account_no"] = _search(r"Account\s*No\.?\s*[:\-]?\s*(\d{6,})", both)
    result["contract_no"] = _search(r"Contract\s*No\.?\s*[:\-]?\s*(\d{3,})", both)
    result["consumer_no"] = _search(r"Consumer\s*No\.?\s*[:\-]?\s*([A-Z0-9]{4,})", both)
    result["invoice_no"] = _search(r"Invoice\s*No\.?\s*[:\-]?\s*(\d{6,})", both)
    result["meter_no"] = _search(r"Meter\s*No\.?\s*[:\-]?\s*([A-Z]{1,3}\d{3,})", both)
    # tariff codes look like A1-R, A2-B, A-2c(06)T — capture up to 'Customer Type'
    # or end of line so we don't swallow following words.
    result["tariff"] = _search(
        r"Tariff\s+([A-Za-z0-9\-\(\)]+?)(?:\s*Customer\s*Type|\s|\n|$)", both)
    result["customer_type"] = _search(r"Customer\s*Type\s+([A-Za-z]+)", both)

    # customer name: the ALL-CAPS name line near the top (best effort)
    result["customer_name"] = _search(
        r"\n\s*((?:MR|MRS|MS|M/S)\s+[A-Z][A-Z .]+?)\s*\n", "\n" + both + "\n")

    # ---- loads / demand ----
    result["sanc_load"] = _search(r"Sanc\s*Load\s*[:\-]?\s*(\d+(?:\.\d+)?)", both)
    result["conn_load"] = _search(r"Conn\s*Load\s*[:\-]?\s*(\d+(?:\.\d+)?)", both)

    # ---- billing mode ----
    result["billing_mode"] = _search(r"Bill\s*Charge\s*Mode\s*[:\-]?\s*([A-Za-z]+)", both)

    # ---- dates ----
    result["billing_month"] = _search(r"\b([A-Za-z]{3}-20\d{2})\b", both)
    result["issue_date"] = _search(
        r"Issue\s*Date\s*[:\-]?\s*(\d{1,2}-[A-Za-z]{3}-\d{2,4})", both)
    if not result["issue_date"]:
        # KE prints the issue date as the first full date on the bill
        dts = _all_dates(both)
        result["issue_date"] = dts[0] if dts else None
    result["meter_reading_date"] = _search(
        r"Reading\s*Date\s*[:\-]?\s*(\d{1,2}-[A-Za-z]{3}-\d{2,4})", both)
    due = _search(r"Till\s+(\d{1,2}-[A-Za-z]{3}-20\d{2})", both)
    if not due:
        due = _search(r"Due\s*Date.*?(\d{1,2}-[A-Za-z]{3}-20\d{2})", both, flags=re.I | re.S)
    result["due_date"] = due

    # ---- meter readings table ----
    off = re.search(rf"Energy\s*-\s*Off\s*Peak\s+(\d+)\s+(\d+)\s+(\d+)\s+({NUM})",
                    both, re.I)
    if off:
        result["prev_off_peak"] = off.group(1)
        result["pres_off_peak"] = off.group(2)
        result["offpeak_units"] = off.group(3)
        result["mdi_offpeak"] = off.group(4)
    pk = re.search(rf"Energy\s*-\s*Peak\s+(\d+)\s+(\d+)\s+(\d+)\s+({NUM})",
                   both, re.I)
    if pk:
        result["prev_peak"] = pk.group(1)
        result["pres_peak"] = pk.group(2)
        result["peak_units"] = pk.group(3)
        result["mdi_peak"] = pk.group(4)

    # MDI for the Excel single column: use the larger of off-peak / peak MDI
    mdis = []
    for k in ("mdi_offpeak", "mdi_peak"):
        try:
            mdis.append(float(str(result.get(k)).replace(",", "")))
        except (TypeError, ValueError):
            pass
    result["mdi"] = max(mdis) if mdis else None

    # total units billed: 'NNN units ='
    result["total_units"] = _search(rf"([\d,]+)\s+units\s*=", both)

    # ---- charges ----
    result["total_coe"] = _search(
        rf"Electricity\s*Charges\s*for\s*current\s*month\s+({NUM})", both)
    result["electricity_duty"] = _search(rf"Electricity\s*Duty\s+({NUM})", both)
    result["sales_tax"] = _search(rf"Sales\s*Tax[^\n]*?\s+({NUM})\s*$", both, flags=re.I | re.M)
    result["income_tax"] = _search(rf"Income\s*Tax[^\n]*?\s+({NUM})\s*$", both, flags=re.I | re.M)
    result["muct"] = _search(rf"MUCT[^\n]*?\s+({NUM})\s*$", both, flags=re.I | re.M)
    result["additional_surcharge"] = _search(
        rf"Additional\s*Surcharge[^\n]*?({NUM})\s*$", both, flags=re.I | re.M)
    result["fca"] = _search(rf"FCA\s*:[^\n]*?({NUM})\s*$", both, flags=re.I | re.M)

    # ---- dues / arrears ----
    result["previous_dues"] = _search(rf"Previous\s*Dues\s+({NUM})", both)
    result["remaining_dues"] = _search(rf"Remaining\s*Dues\s+({NUM})", both)

    # ---- payable amounts ----
    result["payable_within"] = _search(
        rf"Amount\s*Payable\s*within\s*Due\s*Date\s+({NUM})", both)
    result["payable_after"] = _search(
        rf"Amount\s*Payable\s*after[^\n]*?10%\s*LPS\s+({NUM})", both)
    result["payable_5pct"] = _search(
        rf"Amount\s*Payable\s*from[^\n]*?5%\s*LPS\s+({NUM})", both)
    result["lps_5"] = _search(rf"Late\s*Payment\s*Surcharge\s*\(5%\)\s+({NUM})", both)
    result["lps_10"] = _search(rf"Late\s*Payment\s*Surcharge\s*\(10%\)\s+({NUM})", both)

    # ---- note important missing fields (for the review file) ----
    important = ["account_no", "consumer_no", "contract_no", "due_date",
                 "payable_within", "payable_after", "total_units"]
    result["_missing"] = [f for f in important if not result.get(f)]

    return result
