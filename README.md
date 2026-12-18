# Meter Billing Tracker — Streamlit Edition

This is the local Streamlit project built around the supplied Code 1 and Code 2 engines. The interface uses a responsive two-column card layout with separate Core Reports, Billing & Communication, and Complaints & Masters tabs.

## What it does

- Multi-file upload for Consumer / DTR / Feeder MI reports.
- Optional SM-to-SM, HES Communication, HES Billing, MDM Master, MDM Billing, Billing Push, Complaints, SAT, PD, TD-PD and Airtel SIM Inventory uploads.
- Uses Code 1 to consolidate source reports into CSV masters.
- Uses Code 2 to generate `Final_MI_Master.csv`.
- Adds Billing Push Status / Remarks / Timestamp to the final output when usable MSN and status columns are found.
- Keeps each report run in an isolated `jobs/<job_id>/` workspace.
- Provides the final CSV, Part2 summary, consolidation summary and processing log in one ZIP.

The project includes a copy of the latest Code 1 SIM header-normalization version and the latest Code 2 SIM / SAT No version. Code 2's HES loader is adapted to combine multiple HES communication workbooks and to allow the HES Communication stage to be skipped.

## Windows local setup

Recommended: Python 3.11 or 3.12.

1. Extract the project ZIP.
2. Open PowerShell in the extracted `Meter_Billing_Tracker_Streamlit` folder.
3. Create and activate a virtual environment:

```powershell
py -3.12 -m venv .venv
.\.venv\Scripts\Activate.ps1
```

If script activation is blocked in PowerShell:

```powershell
Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass
.\.venv\Scripts\Activate.ps1
```

4. Install packages:

```powershell
python -m pip install --upgrade pip
pip install -r requirements.txt
```

5. Run Streamlit:

```powershell
streamlit run app.py
```

6. Open the local URL shown in the terminal, usually `http://localhost:8501`.

No Docker, PostgreSQL or Redis is required for this local first version.

## Upload rules

### MI Report (required)
At least one MI report is required. Use the correct uploader:
- Consumer MI
- DTR MI
- Feeder MI

Multiple files can be uploaded in each category.

### Other optional inputs
- SM-to-SM: ZIP / CSV / XLSX
- HES Communication: one or more XLSX / XLSM workbooks; files are combined by the Code 2 HES lookup loader.
- HES Billing: one workbook or ZIP/CSV source. The existing Code 2 loader selects one HES Billing source.
- MDM Consumer / DTR / Feeder: multiple ZIP / CSV / XLSX files.
- MDM Billing: multiple ZIP / CSV / XLSX files.
- Billing Push: multiple ZIP / CSV / XLSX files. MSN and status columns must be detectable for mapping.
- Consumer / DTR / Feeder Complaints: multiple ZIP / CSV / XLSX files.
- SAT / PD / TD-PD: multiple files.
- Airtel SIM inventory: multiple XLSX / XLSM / CSV files. The app combines SIM_NO/SIM Number/ICCID/SIM ID values into one workbook for Code 2.

## Important engine behavior

- Code 1 classifies source records using report names. The app therefore saves uploads with stable prefixes such as `Consumer Consolidated MI`, `DTR MI Status Report`, `Master Information`, `DTR Information`, `Feeder Master Information`, `Consumer Complaint Report`, `DTR Complaint Report`, `SAT Master`, `PD Master`, and `TD PD`.
- Code 1 and Code 2 use their normal `Input/` and `Output/` folders inside each job workspace.
- After Code 1 runs, its input files are moved to `_Code1_Source_Archive` so Code 2 cannot accidentally identify MDM Billing as HES Billing.
- If optional Code 1 master groups are not uploaded, empty header-only CSVs are created so the existing Code 2 validation can run. The MI Master is not stubbed.
- If Airtel inventory is not supplied, an empty inventory is created to keep the engine running. In that case, the existing Code 2 classification fallback treats nonblank SIMs not found in the inventory as Jio. Upload the Airtel inventory for accurate Airtel/Jio classification.
- Large HES and other workbooks are read in read-only mode by the underlying engines.

## Outputs

Inside each job folder:
- `Output/Final/Final_MI_Master.csv`
- `Output/Final/Part2_Summary.csv`
- `Output/Consolidated/Consolidation_Summary.csv`
- `processing.log`
- `upload_manifest.json`

The app creates a ZIP download containing the report and summaries.

## Known limitations in this first version

- HES Communication supports multiple XLSX/XLSM workbooks. Other HES formats are not yet enabled.
- HES Billing currently uses one selected source, matching the current Code 2 loader behavior. Direct CSV uploads are wrapped as a ZIP for the existing HES Billing loader.
- Billing Push matching is best-effort by MSN / Present MSN using detected header aliases; inspect the processing log and result on first use because the exact Billing Push source schema may vary.
- Engine console output is streamed into the Streamlit processing log while Code 1 and Code 2 run.
- The app is intended for local/private use. Before exposing it publicly, add authentication, HTTPS/reverse proxy, upload quotas, job retention/cleanup and a durable shared storage strategy.
- The current Code 2 engine still expects an Airtel inventory workbook. The app creates an empty header-only inventory when one is not uploaded, with the classification caveat above.

## Data safety

Uploads and generated data are stored in `jobs/` and `outputs/`. These folders are in `.gitignore`; do not commit operational meter, consumer or HES data to a public repository. Back up and delete job data according to your organization's data-retention policy.


## Deploy on Render

Create a **Python Web Service** connected to this GitHub repository.

- Root Directory: leave blank if `app.py` and `requirements.txt` are in the repository root.
- Build Command: `pip install -r requirements.txt`
- Start Command: `python -m streamlit run app.py --server.address 0.0.0.0 --server.port $PORT --server.headless true`
- Add environment variable: `METER_TRACKER_DATA_DIR=/var/data`
- Attach a persistent disk with mount path `/var/data` (requires a paid web service plan).

The app stores job uploads, generated reports and output ZIPs below the configured data directory. For local Windows runs, no environment variable is required; the app uses the project folder's `jobs/` and `outputs/` directories.

Do not use a Free Render instance for live operational uploads: free services have ephemeral filesystems and cannot attach persistent disks. The project includes large HES processing; select a service plan with enough RAM and disk capacity for your actual report sizes.
