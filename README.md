# Report Generator

Python GUI wrapper for quote and recurring-invoice reports with bundled resources and PyInstaller packaging.

```
ReportGenerator/
├─ resources/                    # templates, shapefiles, cache seed
├─ src/
│  ├─ report_generator/
│  │  ├─ gui/                    # Tkinter desktop UI
│  │  ├─ reports/
│  │  │  ├─ quote_report.py      # quote workflow (was Quote_Report_V1.py)
│  │  │  ├─ recurring_report.py  # recurring workflow (was RecurringReports_V0.py)
│  │  │  └─ recurring_customer_books.py
│  │  └─ main.py                 # launches the GUI (`python -m report_generator`)
├─ requirements.txt
└─ README.md
```

## Run from source

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install -r requirements.txt
$env:PYTHONPATH="$PWD\src"
python -m report_generator
```

## Run headless for automation

```powershell
$env:PYTHONPATH="$PWD\src"
python -m report_generator.scheduled_run --output-dir "$env:USERPROFILE\Documents\ReportGeneratorOutput"
```

Skip automatically unless the local day-of-month is the 2nd:

```powershell
$env:PYTHONPATH="$PWD\src"
python -m report_generator.scheduled_run --output-dir "$env:USERPROFILE\Documents\ReportGeneratorOutput" --only-on-day 2
```

Windows wrapper script:

```powershell
.\scripts\run_monthly_report.ps1
```

Upload generated workbooks to Zoho WorkDrive after each stage:

```powershell
$env:PYTHONPATH="$PWD\src"
python -m report_generator.scheduled_run --output-dir "$env:USERPROFILE\Documents\ReportGeneratorOutput" --upload-workdrive
```

Fresh installs copy `.env.example`, which now enables WorkDrive uploads by default. Fill the WorkDrive folder and token settings in `.env` before the first real run.

## Configure secrets (.env)

Copy `.env.example` to `.env` (do **not** commit `.env`) and fill:

- Primary org: `ZOHO_CLIENT_ID`, `ZOHO_CLIENT_SECRET`, `ZOHO_REFRESH_TOKEN`, `ZOHO_ORG_ID` (optional `ZOHO_ACCESS_TOKEN`)
- Per-report overrides (optional): `ZOHO_ORG_ID_QUOTES`, `ZOHO_ORG_ID_RECURRING`, `ZOHO_ORG_ID_CUSTOMER_BOOKS`
- Customer org creds (helper): `ZOHO_CLIENT_ID_CUSTOMER`, `ZOHO_CLIENT_SECRET_CUSTOMER`, `ZOHO_REFRESH_TOKEN_CUSTOMER`, optional `ZOHO_ACCESS_TOKEN_CUSTOMER`
- Quote view: `ZOHO_CUSTOM_VIEW_ID` (default provided)
- Google: `GOOGLE_MAPS_API_KEY`
- Domains (optional): `ZOHO_BOOKS_DOMAIN`, `ZOHO_ACCOUNTS_DOMAIN`
- Cache (optional): `REPORT_GENERATOR_CACHE_DIR`

Place `.env` next to the exe when running a bundled build, or set these as system env vars.

## Build an executable

```powershell
pip install pyinstaller
pyinstaller --onefile --name "Report Generator" --add-data "resources;resources" src\main.py
```

The binary appears under `dist/Report Generator.exe` with the same UI as the CLI. Keep `.env` beside the exe. If you edit code, rebuild before redistributing.

## Schedule on Windows

Use Windows Task Scheduler to run `scripts\run_monthly_report.ps1` on the 2nd of each month. The script uses `.venv\Scripts\python.exe` when available, falls back to `python`, sets `PYTHONPATH`, and only performs work on day 2.

## Linux Install / Update

The repository now includes a Linux-first deployment flow:

```bash
git clone git@github.com:yboucherWP/WP_Report_Generator.git /opt/report-generator
cd /opt/report-generator
INSTALL_DIR=/opt/report-generator RUN_USER="$USER" REPORT_TIME=09:00:00 ./install.sh
```

The installer targets `/opt/report-generator` when run as root, or `$HOME/report-generator` otherwise. It clones the GitHub repo, creates `.venv`, installs Python dependencies, creates `.env` from `.env.example`, and can install a `systemd` timer that runs on the 2nd of each month.

Update an existing Linux install:

```bash
cd /opt/report-generator
./update.sh
```

If you prefer not to use `systemd`, you can still run the scheduler manually:

```bash
cd /opt/report-generator
PYTHONPATH=src ./.venv/bin/python -m report_generator.scheduled_run --output-dir /opt/report-generator/output --upload-workdrive --skip-aggregate
```

The Linux scheduler is configured to run in this order:

1. Quote
2. Recurring

It skips the aggregate stage by default.
Generated filenames use the reporting month, not the execution date. By default the scheduled recurring run labels files for the previous month.
