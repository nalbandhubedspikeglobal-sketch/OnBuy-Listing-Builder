# OnBuy Listing Builder

A native Windows desktop side panel for preparing OnBuy XLSX product rows.

## Download the Windows application (no Python installation)

Open the repository's **Actions** tab, choose **Build Windows EXE**, open the latest successful run and download **OnBuy-Listing-Builder-Windows** under Artifacts. Extract the ZIP and double-click **OnBuy Listing Builder.exe**.

GitHub Actions compiles the Windows executable on a hosted Windows runner. Python is not required on your PC.

## Official OnBuy workbook

Keep `main onbuy file template.xlsx` in the same folder as the EXE. The app checks for the workbook next to itself automatically. You can also choose another workbook through Browse.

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
- Saves to a separate output file; does not overwrite the source template.

Review generated workbooks before uploading to OnBuy. The preview is a read-only field summary; edit source text and preview again to correct values.
