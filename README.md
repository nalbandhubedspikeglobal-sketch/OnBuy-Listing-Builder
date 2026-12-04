# OnBuy Listing Builder

A native Windows desktop side panel for preparing OnBuy XLSX product rows.

## Build a downloadable Windows EXE (no Python installation on your PC)

1. Open the **Actions** tab.
2. Select **Build Windows EXE**.
3. Click **Run workflow** (or let a push to main run it).
4. Open the latest completed run and download the **OnBuy-Listing-Builder-Windows** artifact.
5. Extract the ZIP and double-click **OnBuy Listing Builder.exe**.

GitHub Actions compiles the Windows executable on a GitHub-hosted Windows runner. Python is only used by that remote build runner, not on your computer.

## Important template note

The application embeds `main onbuy file template.xlsx` if that workbook is present in the repository at build time. If it is not present, select your copy using the Browse button in the app. To have the workbook embedded, add the official XLSX file to the repository root, then run the workflow again.

## Current functionality

- Always-on-top desktop window.
- Clicking outside or switching applications does not close it.
- The X button in the app header closes it; Windows' normal close request is intercepted.
- Remembers window size and position.
- Parses labelled product details and maps supported fields.
- Maps the first valid image URL to Default_Image and the next ten to additional image columns.
- Reads category IDs and paths from the selected workbook's Categories sheet.
- Previews parsed fields and required-field/category warnings.
- Creates a new workbook or appends to the first available Template row in an existing workbook.
- Keeps the original source template unchanged by saving to a separate output file.

Review every generated workbook before uploading to OnBuy. The preview is a read-only field summary; edit source text and preview again to correct values.
