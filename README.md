# CIQ Output Generator

Python desktop app that reads the site list CSV, the E2E `.xlsb` report, the HAR RF+2G master workbook, and the CIQ output template. It writes a new workbook with the six sheets from the template: `site`, `srbts`, `lnbts`, `lncel`, `nrbts`, and `nrcel`.

## Start the app

1. Install Python 3.10 or newer from python.org. During setup, enable **Add Python to PATH**.
2. Double-click `Start_CIQ_App.bat`. It installs required libraries on first start, then opens the app.

Or open PowerShell in this project folder and run:

   ```powershell
   py -m pip install -r requirements.txt
   py app.py
   ```

3. Select the four input files. All file fields start blank; use **Browse...** for each one.
4. Select **Generate CIQ workbook**. The app creates an `Output` folder beside the chosen template and saves the file with the input circle name first, such as `HAR_CIQ_Output_YYYYMMDD_HHMMSS.xlsx`.
5. Select **Open output workbook** to open the generated file in Excel and review it. This button becomes active after generation completes.

Workbook processing runs in the background, so the app window stays responsive while the E2E report is being searched. The app reads `ATOM Report_Overall` with the faster Calamine reader, matches `NSS_ID`, and shows row-by-row progress. It caches selected E2E rows, so a later run with the same E2E file and site list can reuse them.

## Current processing rules

- Site codes are read from Column A of `input.csv` and matched with the `Site Details` sheet in the HAR master.
- If `5G=Y`, the app fills 5G IP planning and `nrcel`, keeps the HAR master fields, and skips 4G IP planning plus `lncel` even when `4G=Y`.
- If `5G` is not `Y` and `4G=Y`, the app includes the 4G IP planning and matching `lncel` rows. `2G=NA` skips the 2G data sheet entirely.
- `srbts.mrbts_id_to_merge` uses the HAR `LNBTS ID`; when `Merging Site-MRBTSID` is present, the value is `LNBTS ID/Merging Site-MRBTSID`.
- A technology is included only when its input flag is `Y`. For `Mplane IPV6`, IPv6 output fields are included only when the flag is `Y`; values such as `N` or `NA` leave them blank.
- CSV `circle_name` is written to the `site` sheet. The `project` column in that sheet is kept blank.
- Each selected site is matched to HAR `NSS/SAP - ID`, then E2E `ATOM Report_Overall` is searched by `NSS_ID`. If HAR has no NSS ID for a selected site, E2E `SITE_ID` is used to resolve that site's NSS ID first.
- E2E IP and VLAN planning values map into the matching `srbts`, `lnbts`, and `nrbts` fields. Other E2E values are used where their column heading matches an output CIQ heading.
- Missing site or technology records are skipped; processing continues for the other sites and sheets. Skipped items appear in the completion message.

The app writes to a new output file and leaves the selected template unchanged.
