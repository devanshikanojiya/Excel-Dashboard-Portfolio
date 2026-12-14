# Universal Excel Analytics Dashboard

A browser-based dashboard that accepts Excel and CSV files and builds an interactive analytics workspace from the selected workbook.

## Features found in the supplied HTML

- Upload and drag-and-drop support for `.xlsx`, `.xlsm`, `.xls` and `.csv` files.
- Reads workbook worksheets and allows worksheet selection.
- Automatic column/data profiling and dashboard suggestions.
- KPI and chart configuration, filters and a data explorer.
- Data profiling and cleaning tools, including duplicate handling.
- Worksheet append/join workflow.
- Light/dark theme and saved dashboard configuration in browser local storage.
- The workbook is processed in the browser; macros in uploaded workbooks are not executed.

## How to use

1. Download `Universal_Excel_Analytics_Dashboard.html`.
2. Open it in a modern desktop browser.
3. Upload an Excel workbook or CSV file.
4. Use the Dashboard, Data Explorer, Profiling and Cleaning, Worksheets, and Settings sections.

For best results, use a structured table with column headers in the first row.

## Important limitations and verification notes

- `.xlsm` support means reading workbook data; VBA macros are not executed by this HTML application.
- The app is a client-side browser tool, not an Excel add-in. It does not run the workbook's own VBA or Excel formulas as Excel would.
- Very large workbooks may be limited by available browser memory and processing time.
- This source review confirms the listed file types and core interface/data-processing code are present. It does not establish full end-to-end compatibility with every workbook format or dataset shape. Test with representative files before relying on results.
- The HTML includes dynamic DOM rendering and browser-local configuration storage. Before public release, conduct a focused security review of all data-derived HTML rendering and test unusual/malicious cell contents.
- The workbook is intended to stay on the user's device; review any future code changes and third-party dependencies before making privacy claims.

## Project type

Universal, upload-driven Excel/CSV analytics dashboard.

## Screenshots

### Dashboard view

![Dashboard view](screenshots/screenshot-1.png)

### Additional dashboard view

![Additional dashboard view](screenshots/screenshot-2.png)

