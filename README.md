# Meter Billing Tracker — Render + Streamlit

This project keeps the existing Python Code 1 + Code 2 processing pipeline and provides a Streamlit multi-file upload interface.

## Features
- Multiple Consumer / DTR / Feeder MI uploads; each uploaded file is included in source consolidation.
- Multiple SM-to-SM, HES Communication, HES Billing, MDM Master, MDM Billing, Billing Push, Complaints, SAT, PD, TD-PD and Airtel inventory files.
- Automatic upload inventory in the processing log; missing optional source groups are identified and optional master CSV placeholders are created.
- Code 1 consolidates all matching source files. Code 2 builds `Final_MI_Master.csv` from the consolidated masters and available HES sources.
- HES Communication and HES Billing both combine multiple uploaded workbooks/files.
- Billing Push records are matched by MSN where the source has recognizable MSN and status columns.
- Per-job CSV/ZIP downloads. A report creator can share Job ID + Download Key so another user can fetch only that report.

## Upload limits
The app configures `server.maxUploadSize = 2048` and `server.maxMessageSize = 2048`; every uploader explicitly sets `max_upload_size=2048`. This is a **2,048 MB per-file application-level limit**. There is no hard-coded number-of-files limit in multi-file upload categories. Actual total upload/processing capacity is bounded by Render RAM, CPU, disk and network limits. The upload cap does not increase server resources.

Render Free has 512 MB RAM, spins down after 15 minutes idle, and its filesystem is ephemeral. Use Free for UI/small sample testing only, not for large HES operational processing. See Render Free docs: https://render.com/docs/free

## Render deploy
Create a Python Web Service from GitHub.

Build command:
```bash
pip install -r requirements.txt
```

Start command:
```bash
python -m streamlit run app.py --server.address 0.0.0.0 --server.port $PORT --server.headless true
```

Free/testing environment variables:
```text
METER_TRACKER_DATA_DIR=/tmp/meter_tracker_data
METER_TRACKER_UPLOAD_LIMIT_MB=2048
```
Files under `/tmp` disappear when a Free instance restarts, redeploys or spins down.

Paid service with persistent disk mounted at `/var/data`:
```text
METER_TRACKER_DATA_DIR=/var/data
METER_TRACKER_UPLOAD_LIMIT_MB=2048
```
Persistent disks require a paid Render service. Only writes beneath the mount path persist.

## Cross-user downloads
After completion, the creator receives a Job ID and Download Key. Share both with the intended colleague. The colleague enters them in **Download a shared report** and gets buttons for the Final MI Master CSV and complete output ZIP. The app stores only the SHA-256 hash of the key. Anyone with both values can download the job, so share carefully. On Render Free this works only while job files still exist on the current instance; files are not durable across spin-down/restart/redeploy.

## Local Windows run
```powershell
py -3.12 -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install --upgrade pip
pip install -r requirements.txt
python -m streamlit run app.py
```
Open `http://localhost:8501`.

## Security
This first version uses a per-job share key but does not yet provide user accounts or organization-wide role-based access. Add authentication and secure persistent storage before publishing real consumer/HES reports for operational use. Never commit operational source files to GitHub.


## Latest fix

The uploader now filters Streamlit `DeletedFile` placeholders before showing selected filenames or passing files into processing. If a user removes an upload, the deleted entry is ignored; reselect files that should be included in the next report.
