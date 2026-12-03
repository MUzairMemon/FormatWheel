# Format Wheel

A tiny Windows tray app: select a file in File Explorer, press **Alt+U**, and a round wheel of formats pops up at your mouse. Click one and the file is converted instantly, saved next to the original with the same name.

## Download
Get `FormatWheel.exe` from the **Releases** page (right side of this repo). Double-click it — it runs in the system tray and starts with Windows automatically (toggle in the tray menu).

## Conversions
| From | To |
|---|---|
| PNG, JPG, WEBP, BMP, GIF, TIFF, ICO, HEIC | PNG, JPG, WEBP, BMP, TIFF, ICO, PDF, Text (OCR) |
| Several images | One merged PDF |
| PDF | PNG / JPG (one per page), Text (OCR), Word* |
| DOC, DOCX, ODT, RTF, TXT | PDF, DOCX, DOC, ODT, RTF, TXT* |
| XLS, XLSX, ODS, CSV | PDF, XLSX, XLS, ODS, CSV* |
| PPT, PPTX, ODP | PDF, PPTX, PPT, ODP* |

\* Needs Microsoft Office or the free [LibreOffice](https://www.libreoffice.org) installed.

OCR uses the OCR engine built into Windows 10/11 and works for the languages installed in Windows.

## Shortcuts
- **Alt+U** – open the wheel (falls back to Ctrl+Alt+U if Alt+U is taken)
- **1–9** – pick a format by number
- **Esc** / click the middle – cancel

## Build it yourself
```
dotnet publish FormatWheel.csproj -c Release -o out
```
Every push to `main` also builds the exe automatically with GitHub Actions.
