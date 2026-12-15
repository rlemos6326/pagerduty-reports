# Install and run the PagerDuty report scripts

These scripts pull resolved incidents from PagerDuty and write an Excel report (MTTA/MTTR, noisy alerts, per-datacenter analysis).

| Script | What it produces |
|---|---|
| `pagerduty_report_revised.py` | Standalone operational report (13 sheets) |
| `pagerduty_dc_report_revised.py` | Per-datacenter deep-dive (39 sheets). Imports `pagerduty_report_revised.py`, so keep both files in the same folder. |

## 1. Prerequisites

- Python 3.10 or newer (tested on 3.12): `python3 --version`
- Network access to `https://api.pagerduty.com`
- A PagerDuty API token (see step 4)

## 2. Get the files

Clone the repo (or copy both scripts into one folder) and change into it:

```
git clone https://github.com/rlemos6326/pagerduty-reports.git
cd <repo-folder>
```

## 3. Create a virtual environment and install dependencies

macOS / Linux:

```
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
```

Windows (PowerShell):

```
py -m venv .venv
.venv\Scripts\Activate.ps1
pip install -r requirements.txt
```

Tested versions: pandas 3.0.6, numpy 2.5.4, openpyxl 3.1.5, requests 2.34.2. `requirements.txt` sets minimum versions; older pandas may work, but only the versions above were tested. Run `source .venv/bin/activate` again in every new terminal.

## 4. Get a PagerDuty API token

1. In PagerDuty, go to **Integrations > API Access Keys** (or your user profile > **User Settings > API Access**).
2. Create a **read-only** key.
3. Copy it. It is shown only once.

The token must be able to read incidents, incident alerts and incident log entries for the services the scripts query (the service IDs are listed in `TARGET_SERVICE_IDS` in `pagerduty_report_revised.py`).

## 5. Set the token

The scripts read the `PAGERDUTY_API_TOKEN` environment variable. They exit if it is missing.

macOS / Linux, for the current terminal:

```
export PAGERDUTY_API_TOKEN="your-token"
```

Windows (PowerShell):

```
$env:PAGERDUTY_API_TOKEN = "your-token"
```

Do not paste the token into a script, commit it to git, or share it in chat. If you keep it in a `.env` file, add `.env` to `.gitignore`. Load it with `set -a; . ./.env; set +a`.

## 6. Run

Standalone report:

```
python3 pagerduty_report_revised.py --month 2026-10
python3 pagerduty_report_revised.py --quarter 2026-Q4
python3 pagerduty_report_revised.py --start 2026-10-01 --end 2026-10-31
python3 pagerduty_report_revised.py --previous-month
```

With no time-range option the script shows an interactive menu.

Datacenter report (several months at once):

```
python3 pagerduty_dc_report_revised.py --months 2026-09 2026-10 2026-11
```

With no `--months` the script prompts for them.

### Options

| Option | Scripts | Meaning |
|---|---|---|
| `--previous-month`, `--month YYYY-MM`, `--quarter YYYY-Qn` | report | Pick one time range |
| `--start YYYY-MM-DD` / `--end YYYY-MM-DD` | report | Custom range; use both |
| `--months YYYY-MM [YYYY-MM ...]` | dc report | One or more months, not necessarily contiguous |
| `--top-n N` | dc report | Top alerts kept per datacenter (default 10) |
| `--output-dir DIR` | both | Where the Excel file is written (default: current folder) |
| `--workers N` | both | Concurrent API requests (default 8) |
| `--chunk-days N` | both | Days per fetch window (default 2) |
| `--no-body-recovery` | both | Skip reading alert bodies to recover UNKNOWN datacenters. This is faster, but fewer UNKNOWN incidents are recovered. |

### Output files

- `operational_incident_report_revised_<label>.xlsx`
- `datacenter_alert_report_revised_<label>.xlsx`

### How long it takes

A full quarter takes a while. The scripts make one API call per incident for acknowledgements, and one per UNKNOWN incident for alert bodies. Progress is logged every 1,000 incidents. Use `--no-body-recovery` to save time.

## 7. Check it works

Run a short range first:

```
python3 pagerduty_report_revised.py --start 2026-10-14 --end 2026-10-15
```

You should see log lines such as `Fetched ... unique incidents` and `Done: <file>.xlsx`, and the Excel file should appear.

## Troubleshooting

| Problem | Fix |
|---|---|
| `PAGERDUTY_API_TOKEN environment variable is not set` | Set the token in the same terminal (step 5) |
| `401` / `403` from the API | The token is wrong or lacks read access |
| `ModuleNotFoundError` | Activate the virtual environment and rerun `pip install -r requirements.txt` |
| `No module named pagerduty_report_revised` | Keep both scripts in the same folder and run from there |
| `429` / slow responses | Lower `--workers` (for example 4). The scripts already retry automatically. |
| Excel file will not overwrite | Close it in Excel and rerun |
