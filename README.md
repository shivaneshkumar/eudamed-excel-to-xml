# EUDAMED Excel to XML Converter

Turns an Excel device list into XML files for the EUDAMED bulk upload. It is one VBA module that runs inside Excel, so there is nothing to install and your data stays on your computer.

It is meant for regulatory teams who keep their device data in Excel and have no developer to write EUDAMED XML by hand.

## What it covers

| | |
|---|---|
| IVDR devices | Yes |
| IVDD legacy devices | Yes |
| MDR / MDD devices | Not yet |
| Package levels (higher-level UDI-DIs) | Not yet: add them in EUDAMED after the upload |
| Updating devices already registered | No |

The schema version written to the file defaults to `3.0.30`, which EUDAMED production accepted in December 2026. The playground used `3.0.36.1` in late November 2026. Set the one you need in the settings: output from both sample files is valid against the 3.0.36.1 schema with that label. Changing it only changes the label, not the file structure.

## Set up (once)

1. Download `src/XmlConverter.bas`.
2. Open a new, empty workbook in Excel for Windows. Press `Alt+F11`, choose **File > Import File** and pick the `.bas` file.
3. Press `Alt+F8`, run **SetupConverter**, and save as a macro-enabled workbook (`.xlsm`).

## Use

1. Put your data in the same columns as `samples/sample-ivdr.xlsx` or `samples/sample-ivdd-legacy.xlsx`.
2. Click **Convert Excel file to XML** and choose your file.
3. Read the **Check** sheet. "Must fix" devices are left out of the XML until you correct them. "Please check" and "Fixed automatically" entries are in the XML, so confirm they are right.
4. Upload to the EUDAMED **playground** first. Upload *Part 1* (devices), and once it succeeds, *Part 2* (extra UDI-DIs), if there is one.

Files are split at 300 devices each.

## Important

- You are responsible for your device data, regulatory decisions and uploads. Always validate the files before a production upload.
- This is an independent project. It is not affiliated with or endorsed by the European Commission.
- The sample files are fictional. EUDAMED will reject their identifiers.

## Licence

MIT, see [LICENSE](LICENSE). Built by Shivanesh Kumar.
