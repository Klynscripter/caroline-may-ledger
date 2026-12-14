# MaCar Outfits

The public catalogue is separate from the private partner portal. The portal accepts entries through its own forms, writes them to the Google Sheet in the background, and never links to or embeds the Sheet. Only two Google accounts configured by the owner can open the portal.

## One-time partner portal setup

The Google Sheet itself cannot be changed from this repository. The owner must complete this setup in the supplied Sheet once:

1. Open the Sheet and choose **Extensions → Apps Script**.
2. Replace `Code.gs` with [`apps-script/Code.gs`](apps-script/Code.gs). Add an HTML file named `Ledger` and paste in [`apps-script/Ledger.html`](apps-script/Ledger.html).
3. Save, return to the Sheet, and reload it. Choose **MaCar Outfits → Set up / refresh workbook**. This creates the private tabs and loads readable notebook entries as `Review` rows.
4. Choose **Set authorized partner accounts** and enter Caroline's and May's Google account emails. Then choose **Set / change ledger password** and enter the agreed password (at least 10 characters). It is stored as a private hash, not in this repository. Share the Sheet privately with only those two accounts as Editors; do not publish the finance tabs.
5. Deploy the script as a web app with **Execute as: User accessing the web app** and **Who has access: Anyone with Google account**. The script's private allow-list blocks every account except the two configured above.
6. Put the deployment URL in `config.js` as `ledgerUrl`. The public site will then show the custom portal; entries made there save to the private Sheet without showing the Sheet interface.

The portal includes the verified sales/expense dashboard, inventory, transaction forms, and a separate notebook breakdown for initial capital and readable outflows. Unverified notebook rows do not affect verified totals. Ambiguous dates, overlapping opening amounts, transfer purposes, and the unclear stock tally are labelled for review rather than silently treated as confirmed.

## Public catalogue

To publish stock availability, choose **File → Share → Publish to web** in the Sheet and publish only `Inventory` as CSV. Do not publish the whole spreadsheet, `Private Dashboard`, or `Ledger`. Set the resulting CSV URL as `inventoryCsvUrl` in `config.js`.

The public config contains the inventory feed URL, Apps Script portal URL, and business phone only—never the Google Sheet URL or finance data. The hero, story section, and social preview use the owner-provided fashion photos in `assets/`.

## Publish the website

GitHub Pages deploys from the `main` branch through the `Deploy dashboard to GitHub Pages` workflow.
