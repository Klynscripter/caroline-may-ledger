# MaCar Outfits

MaCar Outfits has a public clothing catalogue and a separate, password-protected partner ledger. The public website does not contain sales, costs, supplier details, the ledger password, or finance totals.

## Connect the shared Google Sheet

The owner's Sheet is linked in `config.js`, but it is not editable from this repository. The owner needs to run the one-time setup below in that Google Sheet before the interface can save entries there.

1. Open the linked Sheet and choose **Extensions → Apps Script**.
2. Replace the starter `Code.gs` with [`apps-script/Code.gs`](apps-script/Code.gs). Add an HTML file named `Ledger` and copy in [`apps-script/Ledger.html`](apps-script/Ledger.html).
3. Save, return to the spreadsheet and reload it. From the **MaCar Outfits** menu, select **Set up / refresh workbook**. This creates `Inventory`, `Ledger`, `Private Dashboard`, `Photo Notes`, and `Read Me`, and seeds readable notebook amounts as `Review` entries. Review entries are excluded from stock and financial totals.
4. Choose **Set / change ledger password** and set a new, unique password of at least 14 characters. Do not put a password in this repository. Share the Sheet privately with Caroline and May as Editors.
5. Deploy the Apps Script as a web app that executes as the owner. Copy its deployment URL into `config.js` as `ledgerUrl`. The password-protected ledger will then appear inside the public site's Partner ledger section and save entries directly to the Sheet.
6. To publish stock availability, choose **File → Share → Publish to web**, select only the `Inventory` tab as CSV, and set its URL as `inventoryCsvUrl`.

## Connect the public catalogue

In the Sheet, choose **File → Share → Publish to web**, select only the `Inventory` tab and publish it as CSV. Do not publish the whole spreadsheet or the `Private Dashboard` / `Ledger` tabs.

The supplied Google Sheet URL is stored as `spreadsheetUrl` in [`config.js`](config.js). The config has separate fields for the published stock feed and deployed private ledger:

```js
window.MACAR_CONFIG = Object.freeze({
  inventoryCsvUrl: "YOUR_PUBLISHED_INVENTORY_CSV_URL",
  spreadsheetUrl: "OWNER'S_GOOGLE_SHEET_URL",
  ledgerUrl: "YOUR_APPS_SCRIPT_WEB_APP_URL",
  businessPhone: "+254 708 865 996"
});
```

Only the published Inventory CSV is fetched by the public catalogue. The public site includes WhatsApp order/delivery links and a social sharing image. Keep supplier information in the private Ledger tab. The Google Sheet itself stays private; the embedded ledger checks its password before displaying financial records.

The hero, story section, and social preview use the two fashion photos supplied by the business owner in `assets/`. Keep these assets with the site when publishing.

## Publish the website

The repository is configured to deploy with GitHub Pages. In repository **Settings → Pages**, choose **GitHub Actions** as the build and deployment source, then run the `Deploy dashboard to GitHub Pages` workflow. The public catalogue is separate from the password-protected ledger.

## Notebook figures

The script loads the readable notebook amounts and transactions into the Ledger as `Review`, with source and uncertainty notes. Amounts include the KSh 200,000 received from May, a separate KSh 4,200, transfers and fees, a KSh 238,135 physical tally, and a KSh 1,160 fee summary. Some arithmetic overlaps, dates are unclear, and the stock tally has no reliable item breakdown; Caroline and May should reconcile these before changing any entry to verified or using it for decisions.
