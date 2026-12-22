# ip-functions for Google Sheets

IPv4 subnet formulas (`=IPNETWORK`, `=IPISIN`, `=IPFILL`, …) and tools (Subnet Fill, IP Fill, IP Sort) for Google Sheets, published as the unlisted **ip-functions** Editor add-on. **[Install it from the Google Workspace Marketplace](https://workspace.google.com/marketplace/app/ipfunctions/367195827367)** (unlisted, so it does not appear in search). The Excel version lives in [jemery27/ip-functions](https://github.com/jemery27/ip-functions).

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

### 1. Change and test the code

1. Edit `addon/Code.gs` here. Add a line to the history comment at the top with the date and what changed.
2. If the change affects formulas, update `build_test_sheet.py`, rebuild `IP Functions Test.xlsx`, import it into Sheets, attach `Code.gs`, and confirm every test shows PASS. Copy the same changes into the bound `Code.gs` at the repo root if they apply.
3. Open the "ip-functions" Apps Script project (the standalone add-on project, not a sheet-bound script). Replace `Code.gs` with `addon/Code.gs`, then save. A failed save means a syntax error.
4. Keep `appsscript.json` on the `spreadsheets.currentonly` scope only. Adding `script.container.ui` (pop-ups, dialogs, `ui.prompt`) or any other sensitive scope triggers Google's OAuth verification.
5. Test the menu tools: Deploy → Test deployments → pick a test sheet → Execute. The sheet opens with Extensions → ip-functions. In a test deployment custom functions show `#NAME?`. That is expected and is not a bug. Check:
   - Subnet Fill and IP Fill on an empty cell write an example and explain the next step.
   - Subnet Fill and IP Fill on valid input fill correctly.
   - IP Sort works.
   - Insert example sheet adds the tab.

   Delete any test tabs afterward.

### 2. Update the help pages (if needed)

The live pages are served from the Excel repo, not this one.

1. Edit `site/sheets.html`, `site/sheets-privacy.html` or `site/sheets-terms.html` here.
2. Copy them into `src/site/` in [jemery27/ip-functions](https://github.com/jemery27/ip-functions), then commit and push there. GitHub Pages redeploys in about a minute.
3. Check https://jemery27.github.io/ip-functions/sheets.html.
4. Keep the Google trademark rule: mark the first use of a Google product name with ™ (for example "Google Sheets™"), and keep the footnote saying Google Sheets, Google Workspace and Google Workspace Marketplace are trademarks of Google LLC.

### 3. Publish a new version

1. In Apps Script: Deploy → New deployment → type **Library** → describe the change → Deploy. Note the version number.
2. Google Cloud console, project `ip-functions` → Google Workspace Marketplace SDK → **App Configuration**: set the Apps Script version to the new number, then Save. Reload the page to confirm the new number stuck.
3. Marketplace SDK → **Store Listing**: update the descriptions or screenshots if the features changed. Keep ™ on Google product names and the trademark footnote in the detailed description. If the page says the draft is in review and can't be edited, click **Cancel review** first.
4. Click **Publish**. The page should show "Updates published". The app is already approved, so version 3 went live this way with no new review. If the button says **Submit for review** instead, click that; the page should show "Review submitted".
5. Check the [public listing](https://workspace.google.com/marketplace/app/ipfunctions/367195827367). The app is unlisted, so this link is the only way to find it.
6. Commit and push this repo.

If a review is needed, Google emails the decision. An approved version publishes automatically to the unlisted listing. If it is rejected, fix every item in the email. Earlier reviews flagged:
- Missing trademark attribution.
- Tools that needed data in a format the add-on didn't set up.
- Help that wasn't step-by-step.
- Two Help items in the menu. Google adds its own, so ours must not be called "Help".

Then publish another version, resubmitting it if the console asks for that.

## License

MIT, as in the Excel repo.
