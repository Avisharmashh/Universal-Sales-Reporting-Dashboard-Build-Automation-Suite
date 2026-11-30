# Universal-Sales-Reporting-Dashboard-Build-Automation-Suite
Built a multithreaded Python desktop suite (customtkinter, openpyxl) splitting Excel reports by ZONE/MD while keeping styles, formulas, and dashboards intact without VBA, plus a PyInstaller GUI compiler (tkinterdnd2) with drag-and-drop, icon picker, timer, and live logs to package scripts into .exe apps.

File_Splitter_V7.py is a CustomTkinter and OpenPyXL desktop app (AutoReport Center) that scans one or more .xlsx files for a header key (such as ZONE or MD), discovers unique values in that column, and exports separate .xlsx files for each selected value while preserving styles, merged cells, conditional formatting, and remapped formulas.

1. Setup & Run
Install dependencies: Make sure Python is installed along with customtkinter and openpyxl.

Launch the app: Run python File_Splitter_V7.py (on Windows, it automatically hides the console window or relaunches with pythonw.exe when available).

Output folder: Exported files are saved to E:\Output by default (DEFAULT_OUTPUT_DIR), which the script creates automatically if it does not exist.

2. Step-by-Step Workflow in the GUI
Load Excel files: Click OPEN EXCEL FILE in the left sidebar and pick one or more .xlsx files. The app loads the sheets in the background and auto-checks sheets matching keys like md, dealer, sales, stock, primary, secondary, summary, order, wod, or zone.

Select & lock sheets: Check or uncheck sheets (or use Select All / Clear All), then click 🔒 Lock Sheets to snapshot your sheet selection.

Set & lock the header key: Enter the target header name in Header Key (defaults to ZONE) and click 🔒 Lock Header. This runs a background scan of the selected sheets to collect unique values (excluding rows containing TOTAL).

Choose export options & lock all: Pick how to handle Columns Without Data (Keep Columns Without Data or Delete Columns Without Data) and Formulas (Keep Formulas or Remove Formulas), then click 🔒 Lock All to freeze the configuration.

Pick values & run: In the Criteria list on the left, check or uncheck which discovered values should be exported, then click ▶ Run Processing.

Monitor, control, or open results: Watch progress across Stage 1: Scan & Match Header and Stage 2: Strict Isolation Export, view timestamps in LOG / ACTIVITY, use Abort to stop a run or Reset to clear state, and click 📁 Open Output Folder to view the exported <Value> - <SourceFile>.xlsx files.
