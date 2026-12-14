# MISRA Rating Migration & Quality Review v3

## Start on Windows
1. Install Python 3.10+ with Tkinter.
2. Run `python -m pip install -r requirements.txt`.
3. Double-click `run_tool.bat`.
4. Select latest Axivion CSV, previous rated CSV/XLSX/XLSM, output folder, and project metadata.
5. Click **GENERATE REPORT + RATING ANALYSIS**.

## Build executable
Run `build_exe.bat`. The executable is created in `dist/MisraRatingTool_v3.exe`. The Bosch image files are embedded in the EXE.

## Outputs
- XLSX with original v2 sheets plus **Rating Analysis** and **Rating Review**.
- CSV copy of the Report sheet.

## Rating review rules
Flags unrated/invalid ratings, rated items without comments, short/generic comments, missing evaluator/date, NOK comments without obvious action keywords, and required OK findings with missing/generic justification. These are *heuristics*, not engineering judgments. No rating is changed.

## Notes
- Generated code under `Gen/` or any `src_gen/` directory is excluded from both inputs.
- Existing matching and line movement tolerance are inherited from v2. Review ambiguous matches before quality approval.
- Optional component_mapping.json may be selected via the UI; if omitted, internal defaults are used.
- No actual Axivion export or official project report was supplied with this package for end-to-end verification.
