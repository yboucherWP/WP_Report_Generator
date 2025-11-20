# Report Generator

This workspace wraps the existing quoting and recurring-invoice scripts in a
single package that can be launched from the command line or a simple GUI.

```
ReportGenerator/
├─ resources/                # templates, logos, etc.
├─ src/
│   ├─ report_generator/
│   │   ├─ gui/              # GUI entry point
│   │   ├─ reports/          # thin wrappers around existing scripts
│   │   └─ utils/            # shared helpers (logging, config, etc.)
│   └─ main.py               # launches the GUI (`python -m report_generator`)
├─ requirements.txt
└─ README.md
```

## Running the GUI

```powershell
python -m venv .venv
.venv\Scripts\Activate.ps1
pip install -r requirements.txt
python -m report_generator
```

## Building an Executable

PyInstaller can bundle the GUI and the legacy scripts into a single exe:

```powershell
pip install pyinstaller
pyinstaller --onefile --name \"Report Generator\" --add-data \"resources;resources\" src\\main.py
```

The generated binary will appear under `dist/Report Generator.exe`. When the exe
is launched it exposes the same interface as the CLI: pick an output folder,
then run either the quote report or the recurring report.

## Legacy Scripts

The GUI delegates to the existing scripts under
`Py_Apps/Code_Rapport/...` so those workflows remain untouched. If those files
move, update the paths inside `report_generator/reports/*.py`.
