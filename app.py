"""
app.py
======
Continental Enterprises — KE Bill PDF to Excel Automation Portal.

A private web app. A worker logs in, uploads one or more real KE bill PDFs plus
the monthly Excel template, and the app extracts each bill and fills the correct
Excel row (matched by Account/Consumer/Contract number). The worker then reviews
flagged rows and downloads the completed Excel, a review file, and a summary.

This tool ONLY reads real KE bills and copies their data into the tracker.
It never creates or fakes a bill.

Privacy: uploaded files are written to a temp folder and deleted right after
processing; generated files live only in the browser session for download.
Passwords come from .streamlit/secrets.toml, never from the code.
"""

from __future__ import annotations

import os
import shutil
import tempfile

import pandas as pd
import streamlit as st

import pdf_extractor as pe
import excel_writer as ew
import data_cleaning as dc

st.set_page_config(page_title="CE — KE Bill to Excel", page_icon="⚡", layout="wide")

APP_DIR = os.path.dirname(os.path.abspath(__file__))
TEMPLATE_PATH = os.path.join(APP_DIR, "template", "tracker_template.xlsx")

st.markdown(
    """
    <style>
      .block-container {padding-top:2rem; max-width:1200px;}
      h1,h2,h3 {color:#0A1A2E;}
      .ce-band {background:#0A1A2E; border-top:4px solid #E89422;
                padding:18px 22px; border-radius:6px; margin-bottom:8px;}
      .ce-band h1 {color:#fff; font-size:1.35rem; margin:0;}
      .ce-band p {color:#9DB2C6; margin:4px 0 0; font-size:0.85rem;}
      .stDownloadButton button {background:#E89422; color:#0A1A2E; font-weight:600; border:0;}
      .note {background:#FBE9CE; border:1px solid #E89422; color:#8A5200;
             padding:10px 14px; border-radius:6px; font-size:0.9rem;}
    </style>
    """,
    unsafe_allow_html=True,
)


# --------------------------------------------------------------------------
# LOGIN
# --------------------------------------------------------------------------
def _secret(section, key, default=None):
    try:
        return st.secrets[section][key]
    except Exception:
        return default


def check_login():
    if st.session_state.get("role"):
        return st.session_state["role"]

    st.markdown('<div class="ce-band"><h1>Continental Enterprises</h1>'
                '<p>KE Bill PDF to Excel Automation Portal</p></div>',
                unsafe_allow_html=True)
    st.subheader("Sign in")

    admin_pw = _secret("passwords", "admin")
    worker_pw = _secret("passwords", "worker")
    if admin_pw is None and worker_pw is None:
        st.error("No passwords configured. Create `.streamlit/secrets.toml` "
                 "with a `[passwords]` section (see the example file).")
        return None

    pw = st.text_input("Password", type="password")
    if st.button("Sign in"):
        if admin_pw and pw == admin_pw:
            st.session_state["role"] = "admin"; st.rerun()
        elif worker_pw and pw == worker_pw:
            st.session_state["role"] = "worker"; st.rerun()
        else:
            st.error("Incorrect password.")
    return None


# --------------------------------------------------------------------------
# EXTRACTION PREVIEW HELPERS
# --------------------------------------------------------------------------
PREVIEW_FIELDS = [
    ("account_no", "Account No."), ("consumer_no", "Consumer No."),
    ("contract_no", "Contract No."), ("billing_month", "Bill month"),
    ("due_date", "Due date"), ("total_units", "Units"),
    ("payable_within", "Within due"), ("payable_after", "After due"),
    ("billing_mode", "Mode"), ("tariff", "Tariff"),
]


def extracted_to_row(e):
    row = {"PDF": e.get("_filename", "")}
    for key, label in PREVIEW_FIELDS:
        val = e.get(key)
        if key in ("payable_within", "payable_after"):
            val = dc.clean_amount(val)
        elif key == "due_date":
            val = dc.fmt_date(val)
        row[label] = val if val is not None else ""
    row["Status"] = e.get("_status")
    return row


# --------------------------------------------------------------------------
# MAIN
# --------------------------------------------------------------------------
def run_app(role):
    c1, c2 = st.columns([5, 1])
    with c1:
        st.markdown('<div class="ce-band"><h1>Continental Enterprises</h1>'
                    '<p>KE Bill PDF to Excel Automation Portal</p></div>',
                    unsafe_allow_html=True)
    with c2:
        st.write(""); st.caption(f"Signed in as **{role}**")
        if st.button("Sign out"):
            st.session_state.clear(); st.rerun()

    st.write("")
    st.markdown('<div class="note">This tool reads real KE bill PDFs and copies '
                'their data into your Excel tracker. It does not create or alter '
                'official bills.</div>', unsafe_allow_html=True)
    st.write("")

    pdfs = st.file_uploader("1) Upload KE bill PDFs (one or many)",
                            type=["pdf"], accept_multiple_files=True)
    billing_month = st.text_input("2) Billing month", value="Jun 2026",
                                  help="Used if a bill's own month cannot be read.")

    # Workers never upload a template — it's built into the app. Admins may
    # optionally use a different one for a single run (e.g. site list changed).
    template_override = None
    if role == "admin":
        with st.expander("Advanced (admin): use a different site template for this run"):
            st.caption("You normally don't need this — your site template is built "
                       "into the app. Upload here only to use a different template "
                       "for this run. To change it permanently, replace "
                       "`template/tracker_template.xlsx` in the app's code repository.")
            template_override = st.file_uploader("Replacement template (.xlsx)",
                                                 type=["xlsx"], key="tpl_override")

    template_ready = template_override is not None or os.path.exists(TEMPLATE_PATH)
    if not template_ready:
        st.error("The built-in site template is missing. An admin needs to add "
                 "`template/tracker_template.xlsx` to the app.")

    if st.button("Process files", type="primary",
                 disabled=not (pdfs and template_ready)):
        if not pdfs:
            st.warning("Please upload at least one KE bill PDF.")
        else:
            _process(pdfs, template_override, billing_month)

    _show_results()


def _process(pdfs, template, billing_month):
    tmp = tempfile.mkdtemp(prefix="ke_")
    try:
        # extract each PDF
        extracted = []
        prog = st.progress(0.0, text="Extracting bills…")
        for i, up in enumerate(pdfs, 1):
            p = os.path.join(tmp, up.name)
            with open(p, "wb") as f:
                f.write(up.getbuffer())
            e = pe.extract_bill(p)
            e["_filename"] = up.name
            extracted.append(e)
            try:
                os.remove(p)
            except OSError:
                pass
            prog.progress(i / len(pdfs), text=f"Extracted {i} of {len(pdfs)}…")
        prog.empty()

        # write into the template (built-in, unless an admin supplied an override)
        if template is not None:
            tpath = os.path.join(tmp, template.name)
            with open(tpath, "wb") as f:
                f.write(template.getbuffer())
            template_path = tpath
        else:
            template_path = TEMPLATE_PATH
        try:
            completed, summary = ew.process_bills(template_path, extracted, billing_month)
        finally:
            pass  # bundled template stays on disk; temp override is removed with tmp dir

        review_bytes, n_flagged = ew.build_review_workbook(summary)
        summary_bytes = ew.build_summary_workbook(summary)

        st.session_state["completed"] = completed
        st.session_state["review"] = review_bytes
        st.session_state["summary_xlsx"] = summary_bytes
        st.session_state["summary"] = summary
        st.session_state["extracted_rows"] = [extracted_to_row(e) for e in extracted]
        st.session_state["n_flagged"] = n_flagged
        st.session_state["stamp"] = billing_month.replace(" ", "-")
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


def _show_results():
    if not st.session_state.get("summary"):
        return
    summary = st.session_state["summary"]
    n_pdf = len(summary)
    n_matched = sum(1 for s in summary if s["Matched Excel row"] != "")
    n_flagged = st.session_state.get("n_flagged", 0)

    st.subheader("Results")
    m1, m2, m3 = st.columns(3)
    m1.metric("PDFs processed", n_pdf)
    m2.metric("Matched to a row", n_matched)
    m3.metric("Need review", n_flagged)

    st.caption("Extracted data (per PDF)")
    st.dataframe(pd.DataFrame(st.session_state["extracted_rows"]),
                 hide_index=True, use_container_width=True)

    st.caption("Matching & extraction summary")
    st.dataframe(pd.DataFrame(summary), hide_index=True, use_container_width=True)

    flagged = [s for s in summary if s["Review notes"] or s["Extraction status"] != "ok"]
    if flagged:
        st.markdown(f'<div class="note">{len(flagged)} item(s) need manual review '
                    f'before payment.</div>', unsafe_allow_html=True)
        st.dataframe(pd.DataFrame([{
            "PDF": s["PDF filename"], "Matched row": s["Matched Excel row"],
            "Status": s["Extraction status"], "Review notes": s["Review notes"],
        } for s in flagged]), hide_index=True, use_container_width=True)
    else:
        st.success("No review issues detected.")

    st.info(dc.ASSUMPTION_NOTE)

    st.subheader("Downloads")
    stamp = st.session_state.get("stamp", "output")
    st.download_button("⬇ Download completed Excel", st.session_state["completed"],
                       file_name=f"Completed_Tracker_{stamp}.xlsx",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    st.download_button("⬇ Download review/issues Excel", st.session_state["review"],
                       file_name=f"Review_Issues_{stamp}.xlsx",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    st.download_button("⬇ Download extraction summary", st.session_state["summary_xlsx"],
                       file_name=f"Extraction_Summary_{stamp}.xlsx",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

    st.caption("Files are generated for this session only and are not stored on the server.")


# --------------------------------------------------------------------------
role = check_login()
if role:
    run_app(role)
