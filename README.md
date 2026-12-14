# MaCar Outfits

MaCar Outfits has a public clothing catalogue and a separate, password-protected partner ledger. The public website does not contain sales, costs, supplier details, the ledger password, or finance totals.

## Set up the private shared ledger

1. Create a Google Sheet in the owner's Google account and open **Extensions → Apps Script**.
2. Replace the starter `Code.gs` with [`apps-script/Code.gs`](apps-script/Code.gs). Add an HTML file named `Ledger` and copy in [`apps-script/Ledger.html`](apps-script/Ledger.html).
3. Save, return to the spreadsheet and reload it. From the **MaCar Outfits** menu, select **Set up / refresh workbook**. Then choose **Set / change ledger password** and set a new, unique password of at least 14 characters. Do not put a password in this repository.
4. Share the Google Sheet privately with Caroline and May as Editors. Deploy the Apps Script as a web app that executes as the owner. Its web app URL is the private ledger link; share that URL and the password privately with the partners.
5. Add stock items and ledger transactions. The private dashboard calculates sales, purchases, expenses, and profit from entered sales. Supplier and clothing-category details are captured per transaction. Photo figures are kept as unverified notes and are not silently included in profit.

The notebook images are not clear enough to reconcile all transfers, withdrawals and balances with purchases. The script records the readable amounts as verification notes rather than inventing individual transactions.

## Connect the public catalogue

In the Sheet, choose **File → Share → Publish to web**, select only the `Inventory` tab and publish it as CSV. Do not publish the whole spreadsheet or the `Private Dashboard` / `Ledger` tabs.

Edit [`config.js`](config.js) in the repository:

```js
window.MACAR_CONFIG = Object.freeze({
  inventoryCsvUrl: "YOUR_PUBLISHED_INVENTORY_CSV_URL",
  ledgerUrl: "YOUR_APPS_SCRIPT_WEB_APP_URL"
});
```

Only the published Inventory CSV is fetched by the public catalogue. Keep supplier information in the private Ledger tab.

The public site's **Partner ledger** button currently opens the Google Sheet link provided by the owner. Google account sharing controls who can open or edit it. To use the separate password screen instead, deploy the Apps Script web app and replace `ledgerUrl` with its deployment URL.

## Publish the website

The repository is configured to deploy with GitHub Pages. In repository **Settings → Pages**, choose **GitHub Actions** as the build and deployment source, then run the `Deploy dashboard to GitHub Pages` workflow. The public catalogue is separate from the password-protected ledger.

## Notebook figures

The spreadsheet setup notes the legible amounts from the provided photos: KSh 200,000 mentioned as received from May, a separate KSh 4,200, a physical tally of KSh 238,135, and transaction costs totalling KSh 1,160. The notes do not clearly reconcile what the tally includes, or every transfer and balance. Confirm them together before adding verified figures to the ledger.
