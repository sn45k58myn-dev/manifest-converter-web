# Manifest Converter Web

A browser edition of the proven Manifest Converter, prepared for GitHub Pages.

The page converts one manifest CSV at a time and downloads the formatted Excel
workbook. Processing happens in the browser. The CSV is not sent to a server by
this application.

## Preserved output behaviour

- Six standard columns, with the optional `Items` column.
- Code128 order barcodes.
- E-prefix removal and Trade/Redelivery note.
- `STH&BULK` note.
- Bulky-first sorting per vehicle using editable keywords.
- Standalone `Retail` in vehicle names displayed as `Hertz`.
- Optional medium dark-grey horizontal delivery separators.
- Hidden worksheet gridlines.
- A4 landscape print setup, fitted to one page wide.
- One worksheet per vehicle.
- Preferences saved in the current browser.
- `Developed by Chris Ryan` credit.

The browser version cannot watch an Incoming folder or save automatically into
the dated Converted hierarchy. Keep the Windows edition for unattended folder
automation.

## Run locally

Install Node.js 20.19 or newer, then run:

```powershell
npm ci
npm run dev
```

The development address appears in the terminal.

## Verify and build

```powershell
npm run lint
npm test
npm run build
```

The production website is created in `dist`.

## Publish with GitHub Pages

1. Create a GitHub repository and add the project files to its root.
2. Push the files to the `main` branch.
3. Open the repository's **Settings**, then **Pages**.
4. Set **Source** to **GitHub Actions**.
5. Open the **Actions** tab and confirm the deployment succeeds.

The included `.github/workflows/deploy.yml` checks, tests, builds and publishes
the site automatically after each push to `main`.

The packaged handover also includes a `sample` folder with a synthetic manifest
and its expected workbook output.

## Data and access notes for IT

- The web application has no backend and makes no request containing CSV data.
- The production JavaScript dependencies are included in the built site rather
  than loaded from a third-party CDN at runtime.
- Browser preferences are stored in local storage on the user's device.
- GitHub Pages access and repository visibility should be approved by the
  organisation before workplace use.

## Printing without Excel

Download today's CSV from the Outlook email with a subject starting `[EXTERNAL] 1172 - Load Manifest from`. Open the converter, select that CSV from Downloads, then click **Print all run sheets**. Choose the printer in Edge's print window and print all pages. Each vehicle starts on a separate page; longer runs continue across pages with repeated headings. Delivery borders are always enabled. No installation, OneDrive upload or background watcher is needed. Excel download remains available as a secondary action.

Bookmark the converter with Ctrl+D on the shared PC. The website does not read Outlook or automatically select a downloaded file. Check the date and vehicle count before printing. Verify barcode scanning and page layout on the work printer before everyday use.


## Run-date check

The expected run date defaults to tomorrow using the computer's local calendar. Choose today when printing morning runs. Every parsed order must have a readable scheduled date matching the selected day before printing is enabled; missing or mixed dates keep printing paused. The check uses CSV contents, not the filename or email date. Excel download remains available for inspection when dates differ.

CSV selection is the only input method. No backend or external report retrieval is used.


## Dispatch Report support

Use the **Dispatch Report CSV** to include every vehicle in that report. The converter recognises its five column headers (including reordered columns), retains each report entry separately, groups by vehicle and sorts by numeric Order Priority. Entries with the same cleaned barcode/order ID are not merged in dispatch reports. Vehicle names still use the established Retail-to-Hertz display replacement.

Dispatch print and Excel outputs contain Order barcode, Notes, Order ID, Customer (first stop), Order priority and First stop time. The customer field is the source first-stop name, not the delivery recipient. No weights, item quantities or inventory details are inferred. Bulky sorting and inventory settings are hidden for dispatch reports; order-ID-based notes still apply. Run-date validation, per-vehicle page breaks and mandatory delivery borders remain enabled. The original 12-column Load Manifest is also supported with its existing detailed columns.


## One-page vehicle printing

The Print action measures each rendered vehicle table after all barcode images decode, then finds the largest scale that fits within 180mm of printable A4 landscape height. Typography and width are shared between measurement and printing; every row is retained and no content is clipped. Larger runs can produce smaller text and barcodes. Printer settings can still override page size, orientation or scale. Excel worksheets now set fitToWidth=1 and fitToHeight=1 as well.
