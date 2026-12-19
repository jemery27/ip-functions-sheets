# ip-functions for Google Sheets

IPv4 subnet formulas (`=IPNETWORK`, `=IPISIN`, `=IPFILL`, …) and tools (Subnet Fill, IP Fill, IP Sort) for Google Sheets, published as the unlisted **ip-functions** Editor add-on. The Excel version lives in [jemery27/ip-functions](https://github.com/jemery27/ip-functions).

## Layout

| Path | What it is |
|---|---|
| `addon/Code.gs`, `addon/appsscript.json` | The Editor add-on (standalone Apps Script project "ip-functions"). Menu under Extensions → ip-functions, notes instead of pop-ups, only the `spreadsheets.currentonly` scope. |
| `Code.gs`, `appsscript.json` | The same functions as a sheet-bound script (top-level "IPFunctions" menu), used by the original "IP Functions Demo" sheet. |
| `site/` | Help, privacy and terms pages. Copies of `src/site/sheets*.html` in the Excel repo, served at https://jemery27.github.io/ip-functions/sheets.html. |
| `listing/` | Marketplace icons, card banner and screenshots (1280×800). |
| `build_test_sheet.py` | Builds `IP Functions Test.xlsx`, a self-checking workbook (116 formula tests and 8 menu tests). Import it into Sheets and attach `Code.gs`. |
| `make_icons.py` | Regenerates the icons and banner in `listing/` (needs Pillow). |

## Releasing a change to the add-on

1. Update `addon/Code.gs` here, then paste it into the "ip-functions" Apps Script project.
2. In Apps Script: Deploy → New deployment → Library, to create a new version.
3. Google Cloud console (project `ip-functions`) → Google Workspace Marketplace SDK → App Configuration: enter the new version number, then Save.
4. Store Listing → Submit for review.

## License

MIT, as in the Excel repo.
