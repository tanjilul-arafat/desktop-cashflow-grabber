# Cash Flow Grabber

Desktop UI automation tool with a Tkinter operator console for scheduling and batch-exporting monthly Cash Flow reports from a Windows desktop ERP client (`ERP Desktop App`).

> **Note:** This repository is a sanitized public showcase. Environment-specific paths, window regexes, server endpoints, and credentials are intentionally replaced with safe placeholders in `config.example.json` and supplied locally via gitignored `grabber_config.json` or environment variables (`ERP_USERNAME`, `ERP_PASSWORD`).

---

## Preview
## Preview

![Sanitized Cash Flow Grabber GUI and Run Completed Summary](./run-summary-demo.jpg)

> *Note: Placeholder paths, sample ERP labels, and mock entity names are used for public demonstration.*

## Problem Solved

Exporting periodic financial reports (Company-wise Cash Flow, Sub-Business Cash Flow, and Group Cash Flow) across multiple subsidiary companies manually requires repetitive company switching, fiscal period/date picker selection, report preview navigation, and Save-As dialog entry â€” often leading to skipped entities, stale files, mis-scaled UI clicks across displays, or incomplete exports in fresh folders.

**Cash Flow Grabber** automates that end-to-end batch workflow with deterministic controls, strict validation, live progress tracking, and verified export accounting.

---

## Key Features

- **Streamlined Operator GUI (`cashflow_grabber_gui.py`)**: Clean Tkinter operator interface with Output Folder / App Path pickers, live period preview (`Period Year`, `Period Month`, FY & month-end range), execution status per workflow stage, and a real-time execution log.
- **Scrollable Batch Job Checkboxes with `ALL` Toggle & Subset Filter**: Interactively enable/disable individual report jobs in a scrollable list, toggle everything via the top `ALL` checkbox, filter by subset expressions (e.g. `1-3,7-8`), and persist non-secret settings into local `grabber_config.json`.
- **Pre-Flight Validation Checks (`run_preflight_checks`)**: Validates config schema, auto-creates missing `output_folder` directories with a write-permission probe, verifies at least one enabled batch job is selected, confirms required credentials when login steps are active, and checks `app_path` availability when auto-launch is enabled â€” before touching UI automation.
- **Windows DPI / Display Scaling Awareness (`enable_dpi_awareness`)**: Initializes `SetProcessDpiAwarenessContext` (`Per-Monitor V2`) prior to `pyautogui` import and Tk initialization (with safe fallback through `shcore.SetProcessDpiAwareness`, `user32.SetProcessDPIAware`, and `"unsupported"` on non-Windows hosts), and logs system DPI scaling at run start so coordinates stay accurate across 100%, 125%, and 150% displays.
- **Direct `Save File As` Entry & Export Verification**: Sanitizes target filenames, auto-creates/navigates to `output_folder` in empty directories, handles Save-As confirmation dialogs, waits for non-zero unlocked `.xls` writes, and fails fast if an export fails.
- **Reconciled Post-Run Export Summary**: Reconciles step-verified exports against newly created/updated `.xls` files between pre-run and post-run folder snapshots (ignoring pre-existing untouched files, `~$` Office locks, and 0-byte files), displaying exact file counts, per-file formatted sizes, total size, and job completion counts in both the Execution Log and Completion Pop-up.
- **Runtime-Only Secrets**: Supports `{{username}}` / `{{password}}` substitution from GUI inputs or `ERP_USERNAME` / `ERP_PASSWORD` environment variables without ever serializing passwords to JSON config files.

---

## Project Structure

```text
Cashflow-Grabber-Public/
â”œâ”€â”€ cashflow_grabber_gui.py   # Main automation engine, Win32 helpers & Tkinter GUI
â”œâ”€â”€ test_cashflow_grabber.py  # Comprehensive unit test suite (70 tests, mocked UI/Win32)
â”œâ”€â”€ config.example.json       # Sanitized example configuration & 9-job batch template schema
â”œâ”€â”€ CashflowGrabber.spec      # PyInstaller build specification
â”œâ”€â”€ .gitignore                # Excludes build outputs, local configs, credentials & .xls reports
â””â”€â”€ README.md                 # Project overview, setup, testing & build instructions
```

---

## Local Setup & Running the GUI

> Credentials and internal environment paths should never be committed. Store them locally in `grabber_config.json` (gitignored) and environment variables.

1. Install Python dependencies (Windows, Python 3.12+ recommended):

   ```powershell
   pip install pyautogui pyperclip pillow numpy opencv-python
   ```

2. Create your local config from the example template:

   ```powershell
   Copy-Item .\config.example.json .\grabber_config.json
   ```

   Edit `grabber_config.json` locally to set your environment's `output_folder`, `app_path`, `window_regex`, and company/report jobs.

3. Launch the operator GUI:

   ```powershell
   python .\cashflow_grabber_gui.py
   ```

   Optionally pass credentials via environment variables instead of typing them each session:

   ```powershell
   $env:ERP_USERNAME = "your_username"
   $env:ERP_PASSWORD = "your_password"
   python .\cashflow_grabber_gui.py
   ```

---

## Running Unit Tests

All tests mock Win32/PyAutoGUI calls and use temporary directories so they run offline without the desktop ERP installed:

```powershell
python -m py_compile cashflow_grabber_gui.py test_cashflow_grabber.py
python -m unittest -v test_cashflow_grabber.py
```

---

## Building an Executable with PyInstaller

To package the GUI into a standalone Windows executable (`dist\CashflowGrabber.exe`):

```powershell
pip install pyinstaller
python -m PyInstaller --clean --noconfirm .\CashflowGrabber.spec
```

Place your local `grabber_config.json` alongside `CashflowGrabber.exe` (or in the project root folder); secrets remain runtime-only via GUI or environment variables.

