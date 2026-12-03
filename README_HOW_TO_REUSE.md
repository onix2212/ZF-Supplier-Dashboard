# How to load your own data into the ZF Supplier Dashboard

The dashboard is a static web page (index.html + app.js + app.css + map.json). It reads one data file, data.json,
which is generated from the Excel workbook ZF_Supplier_Database.xlsx. To use it with other data:

1. Fill in the Excel workbook. Keep the same sheet names and columns. The rules (weights, thresholds) are in the "Settings" sheet.
   Open and save the file in Excel so every formula has a calculated value.
2. Run (needs Python 3 and openpyxl: pip install openpyxl):
       python export.py ZF_Supplier_Database.xlsx data.json
3. Replace data.json in the repository. The dashboard updates by itself.
   Open the dashboard through a web server (for example GitHub Pages), not by double-clicking index.html.

Live dashboard: https://onix2212.github.io/ZF-Supplier-Dashboard/

Notes
- Current data are research, simulated or team assumptions, not ZF data.
- The dashboard has no login. For real company data, make the repository private and host it behind a company-email login (see the implementation budget).
- export.py was tested on this workbook: it reproduces the published data.json exactly.
