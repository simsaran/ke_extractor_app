# Continental Enterprises — KE Bill PDF to Excel Automation Portal

A private web app for your father's company. A worker logs in, uploads real
**K-Electric (KE) bill PDFs**, and the app reads each bill and fills the correct
row in the **built-in site tracker** automatically. It then shows anything that
needs checking and lets the worker download the completed file. Workers never
have to upload the template — it lives inside the app.

> **Important:** This tool only *reads* the real KE bills you already receive
> and copies the numbers into your own Excel tracker. It never creates, fakes,
> or alters an official electricity bill.

---

## What it does

1. Reads each KE bill PDF (text-based bills) and extracts the billing fields.
2. Matches each bill to the right row in the **built-in site template** by
   **Account No. → Consumer No. → Contract No.** (workers do not upload a template).
3. Writes the values into that row, keeping the template's formatting.
4. Flags anything that needs a human to check it.
5. Produces three downloads: the completed Excel, a review/issues file, and an
   extraction summary.

Bills it can't match go into an **"Unmatched PDFs"** sheet inside the completed
file, so nothing is silently lost.

---

## The files

| File | What it does |
|------|--------------|
| `app.py` | The web app — login, uploads, process button, preview tables, downloads. |
| `pdf_extractor.py` | Reads the PDF text and pulls out the bill fields with pattern matching. |
| `excel_writer.py` | Opens the Excel template, matches bills to rows, and writes values in. |
| `data_cleaning.py` | Date/amount cleaning, column mapping, ID matching, and review flags. |
| `template/tracker_template.xlsx` | Your site template, built into the app. Workers never upload it. |
| `requirements.txt` | Python packages the app needs. |
| `packages.txt` | One system package (`poppler-utils`) that improves PDF text reading online. |
| `.streamlit/secrets.toml.example` | Template for the login passwords. |
| `temp_uploads/`, `generated_outputs/`, `sample_outputs/` | Working folders; sample outputs included. |

---

## A note on tax columns (please confirm once)

KE's wording doesn't line up one-to-one with your tracker's column names, so a
few fields are mapped by a sensible **assumption**:

- KE **Income Tax (U/S 235)** → **CED / Income Tax**
- KE **Sales Tax (u/s 3(1))** → **W/ I-Tax, GST**
- KE **Additional Surcharge (PHL)** → **FC Surcharge**
- KE **Previous Dues** → **Arrears**

These are applied automatically and noted in the app. If your tracker means
something different by any of these columns, tell me and I'll adjust the mapping
in `data_cleaning.py` (the `PDF_TO_EXCEL_ASSUMED` section).

---

## Part 1 — Run it on your laptop

Do steps 1–4 once.

**1. Install Python** 3.10+ from <https://www.python.org/downloads/>.
On Windows, tick **“Add Python to PATH”** during install.

**2. Open a terminal in this folder.**
- Windows: type `cmd` in the folder's address bar and press Enter.
- Mac: right-click the folder → *New Terminal at Folder*.

**3. Install the packages:**
```bash
pip install -r requirements.txt
```
(Optional but recommended for the most reliable PDF reading, install poppler:
on Mac `brew install poppler`; on Windows it's optional — the app also uses
pure-Python readers and works without it.)

**4. Set your passwords.** Copy the example file and rename the copy to
`secrets.toml` inside the `.streamlit` folder:
```
.streamlit/secrets.toml.example   →   .streamlit/secrets.toml
```
Then edit it:
```toml
[passwords]
admin  = "your-strong-admin-password"
worker = "a-different-worker-password"
```

**5. Start the app:**
```bash
streamlit run app.py
```
It opens at `http://localhost:8501`. Press **Ctrl + C** in the terminal to stop.

---

## Part 2 — Test it

1. Start the app and sign in.
2. Upload one or more KE bill PDFs (you can start with a single real bill).
3. Set the billing month (e.g. `Jun 2026`) and click **Process files**.
4. Check the **Extracted data** and **Summary** tables, then download the files.

The site template is already built into the app, so there is nothing else to
upload. The `sample_outputs/` folder shows the format of the completed files.

**Tip:** a bill only matches if its Account/Consumer/Contract number already
exists in a row of your template. Bills for sites not in the template land in
the **Unmatched PDFs** sheet — that's expected.

---

## Part 3 — Deploy it online (so workers use it in a browser)

Workers only need: the **web link**, a **password**, the **PDFs**, and the
**Excel template**. No Python, no coding.

### Option A — Streamlit Community Cloud (easiest, free)
1. Create free accounts at <https://github.com> and <https://streamlit.io/cloud>
   (sign in to Streamlit with GitHub).
2. Put this project in a **private** GitHub repo. (`.gitignore` already keeps
   your real `secrets.toml` out of GitHub.)
3. On Streamlit Cloud: **Create app → deploy from your repo**, set the main file
   to `app.py`.
4. In **Advanced settings → Secrets**, paste:
   ```toml
   [passwords]
   admin  = "your-strong-admin-password"
   worker = "a-different-worker-password"
   ```
5. **Deploy.** You'll get a link like `https://your-app.streamlit.app`.
   The included `packages.txt` installs `poppler-utils` automatically for better
   PDF reading.
6. To let anyone with the link use it (password still required): open the app →
   **Share → Make this app public**.

### Option B — Render
1. Push the project to a Git repo and create a **New Web Service** at
   <https://render.com>.
2. Build command: `pip install -r requirements.txt`
   Start command:
   ```
   streamlit run app.py --server.port $PORT --server.address 0.0.0.0
   ```
3. Add an **Environment Variable** or a **Secret File** at
   `.streamlit/secrets.toml` with your `[passwords]` block.
4. Add `poppler-utils` via Render's system packages if you want the extra PDF
   reader (optional; the app also works with its built-in Python readers).

### Option C — Railway
1. Create a project at <https://railway.app> from your Git repo.
2. Start command:
   ```
   streamlit run app.py --server.port $PORT --server.address 0.0.0.0
   ```
3. Add your passwords under the service's **Variables** (as a mounted
   `secrets.toml` or environment variables).

---

## Part 4 — Add or change passwords

- **Laptop:** edit `.streamlit/secrets.toml`, save, restart the app.
- **Streamlit Cloud:** app → **Settings → Secrets**, edit, save (auto-restarts).
- **Render/Railway:** edit the environment variable / secret file and redeploy.

Change passwords immediately when a staff member leaves.

---

## Part 5 — How the team uses it each month

1. Collect that month's KE bill PDFs.
2. Open the app link and sign in.
3. Upload all the PDFs.
4. Enter the billing month and click **Process files**.
5. Review the flagged rows and the **Unmatched PDFs** sheet.
6. Download the completed Excel and send it on for checking / payment approval.

That's it — no template to upload.

### Updating the built-in site template

The app fills a template stored at `template/tracker_template.xlsx`, which holds
your site rows and identity columns (Site Code, Address, Account/Consumer/
Contract numbers). You only need to change it when your **site list** changes
(a site added, removed, or an account number corrected):

- **Permanent change:** replace `template/tracker_template.xlsx` in your GitHub
  repo (Add file → Upload files → commit). The live app redeploys automatically.
- **One-off change:** an admin can sign in and use **“Advanced (admin): use a
  different site template for this run”** to process one batch against a
  different template without changing the stored one.

Keep the identity columns filled; leave the monthly billing columns blank — the
app fills those from the PDFs.

---

## Part 6 — Troubleshooting

- **“No passwords configured.”** → Create `.streamlit/secrets.toml` from the
  example (or set secrets on your host).
- **A PDF is flagged “scanned/OCR needed.”** → That bill is an image, not text.
  Re-download the E-Bill (text) version from KE if possible, or add OCR later
  (I can help enable it).
- **A bill shows “No matching row found.”** → Its Account/Consumer/Contract
  number isn't in the template. Add the site row to the template, or check the
  numbers.
- **A value came out blank.** → It wasn't found on that bill; the app never
  guesses. It's listed in the review file.
- **Amounts look off in a tax column.** → See the tax-column assumption note
  above; the mapping can be adjusted.

---

## Privacy & security

- Login is required before any upload.
- Uploaded PDFs and Excel files are written to a temporary folder and **deleted
  right after processing**.
- Generated files exist only in your browser session for download — nothing is
  stored on the server unless you deliberately add storage later.
- Passwords live in `secrets.toml` / host secrets, never in the code, and
  `secrets.toml` is git-ignored.

---

## Later upgrades (optional)

- **OCR** for scanned/image PDFs (adds `pytesseract` + `tesseract-ocr`).
- **Google or Supabase login** for per-person accounts instead of shared
  passwords.
- **Saved archive** of each month's completed files.
