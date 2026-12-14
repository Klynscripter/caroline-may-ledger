# MaCar Outfits

The public catalogue is separate from the private partner portal. The public site does not show a ledger section or link to the portal or Sheet. The portal accepts entries through private forms and writes them to the Google Sheet in the background. Only the three configured Google accounts can open it.

## One-time partner portal setup

The Google Sheet itself cannot be changed from this repository. The owner must complete this setup in the supplied Sheet once:

1. Open the Sheet and choose **Extensions → Apps Script**.
2. Replace `Code.gs` with [`apps-script/Code.gs`](apps-script/Code.gs). Add an HTML file named `Ledger` and paste in [`apps-script/Ledger.html`](apps-script/Ledger.html).
3. Save, return to the Sheet, and reload it. Choose **MaCar Outfits → Set up / refresh workbook**. This creates the private tabs and loads readable notebook entries as `Review` rows.
4. Choose **Set authorized partner accounts** and enter three distinct Google emails: your account, Caroline's, and May's. Then choose **Set / change ledger password** and enter the agreed password (at least 10 characters). It is stored as a private hash, not in this repository. Share the Sheet privately with only those three accounts as Editors; do not publish the finance tabs.
5. Deploy the script as a web app with **Execute as: User accessing the web app** and **Who has access: Anyone with Google account**. Google Apps Script does not offer a per-address deployment setting for personal accounts; the private allow-list in the script blocks every account except the three entered above.
6. Share the web app URL ending in `/exec` privately with the three authorized partners. Do not add it to the public site or share it publicly. Entries made in the private portal save to the Sheet in the background.

The portal includes the verified sales/expense dashboard, inventory, transaction forms, and a separate notebook breakdown for initial capital and readable outflows. Partners can choose a suggested category or type a new one in the private item/transaction forms. Unverified notebook rows do not affect verified totals. Ambiguous dates, overlapping opening amounts, transfer purposes, and the unclear stock tally are labelled for review rather than silently treated as confirmed.

## Public catalogue

To publish stock availability, choose **File → Share → Publish to web** in the Sheet and publish only `Inventory` as CSV. Do not publish the whole spreadsheet, `Private Dashboard`, or `Ledger`. Set the resulting CSV URL as `inventoryCsvUrl` in `config.js`.

The public config contains only the inventory feed URL and business phone—never the Apps Script portal URL, Google Sheet URL, or finance data. The hero, story section, and social preview use the owner-provided fashion photos in `assets/`.

## Publish the website

GitHub Pages deploys from the `main` branch through the `Deploy dashboard to GitHub Pages` workflow.
