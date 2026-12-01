# Vendor Reconciliation Automation Studio

Automated, repeatable tool to combine **SAP** and **Microsoft Dynamics** vendor exports, eliminate duplicates (`Document Type = UK` and `For IT = Not consider`), adaptively parse **any Vendor ledger format**, and output both an interactive **31-column `Reco` GUI** matching your exact reconciliation format and formatted **Excel (`.xlsx`) / CSV (`.csv`)** exports.

## Quick Start (Web UI)

1. Double-click `start_app.bat` (or run from terminal inside this folder):
   ```powershell
   python -m uvicorn backend.app:app --host 127.0.0.1 --port 8765
   ```
2. Open `http://127.0.0.1:8765` in your browser.
3. Upload:
   - **File 1 — SAP Export** (`.xlsx`, `.xlsm`, `.csv`, `.xls`)
   - **File 2 — Dynamic Export** (`.xlsx`, `.xlsm`, `.csv`, `.xls` — optional if vendor only exists in SAP)
   - **File 3 — Vendor Statement / Tally Ledger** (`.xlsx`, `.xlsm`, `.csv`, `.xls`, `.pdf` — any format)
4. Click **Combine, Deduplicate & Reconcile**.
5. View the **`Reco Sheet`** tab (exact grouped `Particulars | As Per Our Books | As per Vendor | Difference | Offset | Reco Action Columns` layout) and click **Download Reco Excel (.xlsx)** or **Download Reco CSV (.csv)**.

## Deploying the frontend to Netlify

The root `netlify.toml` publishes the `static/` folder, so Netlify serves
`static/index.html` as the site homepage. For a Git-based deploy, use the
repository root as the base directory and leave the build command empty.

This publishes only the frontend. The reconciliation API is a Python FastAPI
application in `backend/`; Netlify's static publish setting does not run it.
To use uploads, reconciliation, profiles, and exports on a deployed site, host
the Python backend on a Python-capable service and configure the frontend to
send its `/api` requests to that backend.

## Command-Line Usage

```powershell
python reconcile_cli.py --sap "<sap_file>" --dynamic "<dynamic_file>" --vendor "<vendor_file>" --out "Vendor_Reco.xlsx" --csv-out "Vendor_Reco.csv"
```

(Omit `--dynamic` if the vendor only has SAP entries.)

## Included Export Sheets (`.xlsx`)

1. **`Reco`** — Exact 31-column statement reconciliation matching your `Reco.csv` format
2. **`Summary & Bridge`** — Executive KPIs and full audit bridge (`Unexplained Variance = 0.00`)
3. **`Match Audit Groups`** — Side-by-side matched/unmatched transaction drilldown
4. **`Combined Our Books`** — Merged Dynamic + deduplicated SAP ledger
5. **`Excluded Duplicates`** — Audit log of rows removed by `UK` & `Not consider` filters
6. **`Parsed Vendor Ledger`** — Normalized vendor transactions with Tally sub-detail breakdown
